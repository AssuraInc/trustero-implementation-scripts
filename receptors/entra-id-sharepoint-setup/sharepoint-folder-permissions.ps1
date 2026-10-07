#Requires -Modules Microsoft.Graph.Authentication, Microsoft.Graph.Sites, Microsoft.Graph.Files
param(
    [Parameter(Mandatory = $true, HelpMessage = "Enter the SharePoint site URL (e.g., https://yourtenant.sharepoint.com/sites/yoursite)")]
    [ValidateScript({
            $uri = $null
            if (-not [uri]::TryCreate($_, [System.UriKind]::Absolute, [ref]$uri) -or
                $uri.Scheme -ne 'https' -or
                $uri.Host -notmatch '^[a-z0-9-]+\.sharepoint\.com$' -or
                $uri.AbsolutePath -notmatch '^/(sites|teams)/[^/]+/?$') {
                throw "SiteUrl must look like https://<tenant>.sharepoint.com/sites/<site> or https://<tenant>.sharepoint.com/teams/<site>."
            }
            $true
        })]
    [string]$SiteUrl,
    [Parameter(Mandatory = $true, HelpMessage = "Enter the Application (client) ID from the Entra ID app registration (e.g., 00000000-0000-0000-0000-000000000000).")]
    [ValidateScript({
            $guid = [guid]::Empty
            if (-not [guid]::TryParse($_, [ref]$guid)) { throw "AppId must be a GUID, e.g. 00000000-0000-0000-0000-000000000000." }
            $true
        })]
    [string]$AppId,
    [Parameter(Mandatory = $true, HelpMessage = "Enter list of folder paths to give permission separated by comma")]
    [ValidateScript({ if ([string]::IsNullOrWhiteSpace($_)) { throw "FolderPaths cannot be empty. Provide one or more folder paths (comma-separated)." } $true })]
    [string]$FolderPaths,
    [Parameter(Mandatory = $false, HelpMessage = "Enter the Drive name (e.g., Documents). Defaults to 'Documents' if not supplied.")]
    [ValidateNotNullOrEmpty()]
    [string]$DriveName = "Documents"
)

function Get-DriveByName {
    param (
        [string]$SiteId,
        [string]$DriveName
    )
    $drives = Get-MgSiteDrive -SiteId $SiteId -All
    $drive = $drives | Where-Object { $_.Name -eq $DriveName }
    return $drive
}

# Normalizes a folder path to "/Seg1/Seg2" and URL-encodes each segment so names with '#' or '%' resolve correctly
function ConvertTo-GraphFolderPath {
    param ([string]$Path)
    $segments = $Path -replace '\\', '/' -split '/' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
    return '/' + (($segments | ForEach-Object { [uri]::EscapeDataString($_) }) -join '/')
}

# Throws if a folder path is empty or contains '.'/'..' segments or characters SharePoint doesn't allow in names
function Assert-ValidFolderPath {
    param ([string]$Path)
    $segments = $Path -replace '\\', '/' -split '/' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
    if (-not $segments) { throw "Folder path '$Path' is empty. Granting on the library root is not allowed." }
    foreach ($segment in $segments) {
        if ($segment -eq '.' -or $segment -eq '..') { throw "Folder path '$Path' must not contain '.' or '..' segments." }
        if ($segment -match '[\x00-\x1F"*:<>?|]') { throw "Folder path '$Path' contains characters that are not allowed in SharePoint folder names (`" * : < > ? |)." }
    }
}

# Split and validate the folder paths before signing in so typos fail fast
$folderPathArray = @($FolderPaths -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })
try {
    if ($folderPathArray.Count -eq 0) { throw "FolderPaths did not contain any folder paths." }
    foreach ($folderPath in $folderPathArray) { Assert-ValidFolderPath $folderPath }
}
catch {
    Write-Host $_.Exception.Message -ForegroundColor Red
    exit 1
}

Connect-MgGraph -Scopes "Sites.Read.All", "Files.ReadWrite.All"

# Always sign out of Graph when the script ends, including on errors or Ctrl+C
try {
    # Get the Site ID by looking up the exact host and path (e.g. contoso.sharepoint.com:/sites/yoursite)
    try {
        $siteUri = [uri]$SiteUrl
        $sitePath = $siteUri.AbsolutePath.TrimEnd('/')
        $site = Get-MgSite -SiteId "$($siteUri.Host):$sitePath" -ErrorAction Stop
    }
    catch {
        Write-Host "Site not found. Please check the URL and try again." -ForegroundColor Red
        exit 1
    }
    $siteId = $site.Id
    Write-Host "Sharepoint Site Found" -ForegroundColor Cyan -nonewline
    $site | Format-Table -AutoSize | Out-Host

    # Get the Drive by name from the Site ID
    $drive = Get-DriveByName -SiteId $siteId -DriveName $DriveName
    if (-not $drive) {
        Write-Host "Drive '$DriveName' not found. Please check the Drive name and try again." -ForegroundColor Red
        exit 1
    }
    Write-Host "Sharepoint Drive '$DriveName' found" -ForegroundColor Cyan -nonewline
    $drive | Format-Table -AutoSize | Out-Host

    $itemsResult = @()

    foreach ($folderPath in $folderPathArray) {
        $step = "retrieving folder"
        try {
            $item = Get-MgDriveItem -DriveId $drive.Id -DriveItemId "root:$(ConvertTo-GraphFolderPath $folderPath)" -ErrorAction Stop
            if (-not $item.Folder) { throw "'$folderPath' is a file, not a folder." }
            Write-Host "Folder retrieved successfully: $folderPath" -ForegroundColor Cyan
            $item | Format-Table -AutoSize | Out-Host
            $permissionParams = @{
                roles       = @("read")
                grantedToV2 = @{
                    application = @{
                        id = $AppId
                    }
                }
            }
            $step = "granting permission on folder"
            $permission = New-MgDriveItemPermission -DriveId $drive.Id -DriveItemId $item.Id -BodyParameter $permissionParams -ErrorAction Stop
            $itemsResult += [PSCustomObject]@{
                FolderPath      = $folderPath
                PermissionId    = $permission.Id
                PermissionRoles = $permission.Roles -join ', '
                PermissionAdded = $true
            }
        }
        catch {
            Write-Host "Error $step '$folderPath'. $_" -ForegroundColor Red
            $itemsResult += [PSCustomObject]@{
                FolderPath      = $folderPath
                PermissionId    = $null
                PermissionRoles = $null
                PermissionAdded = $false
            }
        }
    }
    Write-Host "Results:" -ForegroundColor Green
    $itemsResult | Format-Table -AutoSize | Out-Host

    $failedCount = @($itemsResult | Where-Object { -not $_.PermissionAdded }).Count
    if ($failedCount -gt 0) {
        Write-Host "Script completed with $failedCount failed folder(s)." -ForegroundColor Yellow
        exit 1
    }
    Write-Host "Script completed." -ForegroundColor Green
}
finally {
    Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
}
