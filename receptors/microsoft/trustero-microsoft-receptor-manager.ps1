<#
.SYNOPSIS
Trustero Microsoft receptor manager: registers the Entra ID apps that Trustero's
Azure and SharePoint receptors use, manages their Microsoft Graph permissions,
and grants, finds, and removes the SharePoint app's access to folders.

.DESCRIPTION
Run with no -Action for an interactive menu. Any other parameters you pass
(for example -TenantId or -AppId) prefill the menu's prompts.

Pass -Action plus its parameters to run one action directly:

  RegisterApp           Creates (or reuses) one app registration per service,
                        named "Trustero - <CompanyName> - <Service>", requests
                        Trustero's documented permissions, grants admin consent,
                        creates a client secret, and for SharePoint configures
                        the Microsoft File Picker redirect URI.
                        Needs -TenantId, -CompanyName, -Service.
  SetupAppPermissions   Adds a service's Trustero permissions to an existing app
                        registration and grants admin consent. Needs -AppId.
                        -Service SharePoint (default): Sites.Selected and
                        Files.SelectedOperations.Selected; add -IncludeDelegated
                        for the File Picker's delegated Sites.Read.All.
                        -Service Azure: the nine read-only application
                        permissions Trustero's Azure receptor uses.
  GrantFolders          Gives the app read access to folders.
                        Needs -AppId, -SiteUrl, -FolderPaths.
  FindFolderGrants      Lists the app's permission entries on folders. Read-only.
                        Needs -AppId, -SiteUrl, -FolderPaths.
  RemoveFolderGrants    Removes the app's permission entries on folders.
                        Needs -Targets (output of FindFolderGrants), or
                        -AppId, -SiteUrl, -FolderPaths to find and remove in one step.
  RevokeAppPermissions  Revokes admin consent for all of a service's Trustero
                        permissions and removes them from the app registration,
                        after a destructive-action warning that requires typing
                        REVOKE (pass -Confirm:$false for unattended runs).
                        Needs -AppId. -Service SharePoint
                        (default) also revokes the File Picker's tenant-wide
                        delegated Sites.Read.All; -Service Azure revokes the nine
                        Azure application permissions.
  ListAppAccess         Lists every site, library, and folder the app has been
                        granted, across all sites you can access or one -SiteUrl.
                        Read-only. Needs -AppId; -SiteUrl and -DriveName narrow it.
                        Microsoft Graph cannot list every site in the tenant for
                        a signed-in user, so sites are found through search, which
                        only returns sites you can access. Sites you can't access
                        are not scanned. Folder grants only; grants on individual
                        files are not checked.

Required roles:
  RegisterApp, SetupAppPermissions, RevokeAppPermissions: Global Administrator
    or Privileged Role Administrator. Cloud Application Administrator and
    Application Administrator cannot consent to Microsoft Graph application
    permissions, which every Trustero receptor app requests.
  Folder actions: an owner of the SharePoint site (Full Control).
  ListAppAccess: an owner of each site you want fully scanned. Sites where you
    are not an owner are reported as incomplete.

Every action that changes something supports -WhatIf. Removals and revocations
ask for confirmation unless you pass -Confirm:$false.

.PARAMETER Action
The action to run. Omit it to get the menu.

.PARAMETER TenantId
Directory (tenant) ID to sign in to. Required for RegisterApp; optional for
other actions (without it, Graph signs in to your account's home tenant).

.PARAMETER CompanyName
Company name used in the app registration name. Letters, digits, spaces, and
& . , ' ( ) - only, up to 80 characters.

.PARAMETER Service
SharePoint, Azure, or both. For RegisterApp, the apps to register. For
SetupAppPermissions and RevokeAppPermissions, the set of permissions to add or
revoke; defaults to SharePoint.

.PARAMETER NewSecret
For RegisterApp: create a new client secret when the app registration already
exists. A new app, or an existing one with no secrets, always gets one.

.PARAMETER SecretDelivery
For RegisterApp: Console (default) shows the secret on screen once; Clipboard
copies it to the clipboard instead. Clipboard works with one -Service at a time.

.PARAMETER SecretLifetimeMonths
For RegisterApp: client secret lifetime, 1 to 24 months. Defaults to 12.

.PARAMETER AppId
Application (client) ID of the app registration.

.PARAMETER SiteUrl
SharePoint site URL, e.g. https://yourtenant.sharepoint.com/sites/yoursite

.PARAMETER DriveName
Document library (drive) name. Defaults to 'Documents'.

.PARAMETER FolderPaths
Folder paths inside the library, as an array ('Folder A','Folder A/Sub B') or
one comma-separated string ("Folder A, Folder A/Sub B"). Use '/' for the
library root.

.PARAMETER Targets
For RemoveFolderGrants: the output of FindFolderGrants.

.PARAMETER IncludeDelegated
For SetupAppPermissions with SharePoint: also add the tenant-wide delegated
Sites.Read.All grant the File Picker uses. (RevokeAppPermissions always
revokes it.)

.PARAMETER ResourceUnitsPerMinute
For ListAppAccess: SharePoint's per-minute budget for this app in the tenant,
in Microsoft's "resource units". Defaults to 1250, the limit for tenants with
up to 1,000 licenses. Use 2500 for 1,001 to 5,000 licenses. The scan starts at
about 70% of this, because Graph PowerShell's sign-in app shares the budget
with anyone else in the tenant using Graph PowerShell, and slows down further
if Microsoft throttles it.

.PARAMETER UseDeviceCode
Sign in with a device code instead of a browser window.

.EXAMPLE
./trustero-microsoft-receptor-manager.ps1

.EXAMPLE
./trustero-microsoft-receptor-manager.ps1 -Action RegisterApp -TenantId 00000000-0000-0000-0000-000000000000 `
    -CompanyName 'Virginia Lottery' -Service SharePoint -SecretDelivery Clipboard

.EXAMPLE
$targets = ./trustero-microsoft-receptor-manager.ps1 -Action FindFolderGrants -AppId 70d96320-e711-4e0e-94cf-53e43b557b0a `
    -SiteUrl https://yourtenant.sharepoint.com/sites/yoursite -FolderPaths '/Virginia Lottery'
./trustero-microsoft-receptor-manager.ps1 -Action RemoveFolderGrants -Targets $targets -WhatIf
./trustero-microsoft-receptor-manager.ps1 -Action RemoveFolderGrants -Targets $targets

.EXAMPLE
./trustero-microsoft-receptor-manager.ps1 -Action RevokeAppPermissions -AppId 70d96320-e711-4e0e-94cf-53e43b557b0a -Service SharePoint

.EXAMPLE
./trustero-microsoft-receptor-manager.ps1 -Action SetupAppPermissions -TenantId 00000000-0000-0000-0000-000000000000 `
    -AppId 70d96320-e711-4e0e-94cf-53e43b557b0a -Service Azure

.EXAMPLE
$access = ./trustero-microsoft-receptor-manager.ps1 -Action ListAppAccess -AppId 70d96320-e711-4e0e-94cf-53e43b557b0a
$access | Format-Table Scope, Site, Library, Path, Roles -AutoSize
$access | Export-Csv ./app-access.csv -NoTypeInformation
# Library and folder rows can be passed straight to RemoveFolderGrants:
./trustero-microsoft-receptor-manager.ps1 -Action RemoveFolderGrants -Targets $access
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [ValidateSet('RegisterApp', 'SetupAppPermissions', 'GrantFolders', 'FindFolderGrants', 'RemoveFolderGrants', 'RevokeAppPermissions', 'ListAppAccess')]
    [string]$Action,

    [string]$TenantId,

    [string]$CompanyName,

    [ValidateSet('SharePoint', 'Azure')]
    [string[]]$Service,

    [switch]$NewSecret,

    [ValidateSet('Console', 'Clipboard')]
    [string]$SecretDelivery = 'Console',

    [ValidateRange(1, 24)]
    [int]$SecretLifetimeMonths = 12,


    [string]$AppId,

    [string]$SiteUrl,

    [string]$DriveName = 'Documents',

    [string[]]$FolderPaths,

    [object[]]$Targets,

    [switch]$IncludeDelegated,

    [ValidateRange(100, 100000)]
    [int]$ResourceUnitsPerMinute = 1250,

    [switch]$UseDeviceCode
)

$ErrorActionPreference = 'Stop'

$GraphResourceAppId    = '00000003-0000-0000-c000-000000000000'
$FilePickerRedirectUri = 'https://app.trustero.com'

# Permissions per Trustero's documentation. Each service gets its own app
# registration so the Azure app's broad read access is not shared with the
# SharePoint integration.
$ServicePermissions = @{
    Azure      = @{
        Application = @(
            'DeviceManagementManagedDevices.Read.All',
            'DeviceManagementConfiguration.Read.All',
            'Policy.Read.All',
            'AuditLog.Read.All',
            'Reports.Read.All',
            'Domain.Read.All',
            'User.Read.All',
            'Directory.Read.All',
            'Group.Read.All'
        )
        Delegated   = @()
    }
    SharePoint = @{
        Application = @('Sites.Selected', 'Files.SelectedOperations.Selected')
        Delegated   = @('Sites.Read.All')
    }
}
$RequiredAppRoles = $ServicePermissions.SharePoint.Application

# Folder actions: Sites.ReadWrite.All and Files.ReadWrite.All cover the site,
# drive, and folder lookups; Sites.FullControl.All is needed to add or remove
# an application permission on a folder. These are delegated scopes, so they
# never exceed what the signed-in site owner can already do.
# User.Read (in both sets) lets the script read the tenant's name; any user
# can consent to it, so it doesn't change who can run either set of actions.
$SiteScopes      = @('Sites.ReadWrite.All', 'Files.ReadWrite.All', 'Sites.FullControl.All', 'User.Read')
$DirectoryScopes = @('Application.ReadWrite.All', 'AppRoleAssignment.ReadWrite.All', 'DelegatedPermissionGrant.ReadWrite.All', 'User.Read')

$script:Failures = 0

# Pacing for ListAppAccess permission checks. SharePoint limits each app per
# tenant per minute in "resource units", charges every request inside a batch
# separately, and documents permission reads at 5 units each (6 has been
# observed in practice, so 6 is assumed). Start at 70% of the budget, since
# Graph PowerShell's sign-in app shares it with anyone else in the tenant
# using Graph PowerShell. When throttled, slow down and lower the ceiling the
# pace may climb back to, so the scan settles below whatever the real limit is.
$script:RuCost    = 6
$script:RuTarget  = [int]($ResourceUnitsPerMinute * 0.7)
$script:RuCeiling = $script:RuTarget
$script:RuFloor   = [Math]::Max(60, [int]($ResourceUnitsPerMinute * 0.1))
$script:RuRate    = $script:RuTarget
$script:Throttle  = @{ Events = 0; PausedSeconds = 0.0 }

$script:State = [ordered]@{
    TenantId    = $TenantId
    CompanyName = $CompanyName
    CompanyFromApp = $false
    AppId       = $AppId
    SiteUrl     = $SiteUrl
    DriveName   = $DriveName
    FolderPaths = ($FolderPaths -join ', ')
}

#region Helpers and input validation

# Readability: whatever the script prints after the user answers a prompt
# starts after a blank line, so results don't run straight on from the
# answer. Read-Host notes that a prompt was just answered; the first
# Write-Host, Write-Warning, or results table after it adds the blank line.
# These wrap the built-in cmdlets for this script only.
$script:AfterPrompt = $false
$script:Interactive = $false

function Write-PromptGap {
    if ($script:AfterPrompt) {
        $script:AfterPrompt = $false
        Microsoft.PowerShell.Utility\Write-Host ''
    }
}

function Read-Host {
    param([string]$Prompt)
    $answer = if ($Prompt) { Microsoft.PowerShell.Utility\Read-Host -Prompt $Prompt } else { Microsoft.PowerShell.Utility\Read-Host }
    $script:AfterPrompt = $true
    $answer
}

function Write-Host {
    # A call that is itself a blank line counts as the gap.
    if ($script:AfterPrompt -and $args.Count -ge 1 -and [string]$args[0] -eq '') { $script:AfterPrompt = $false }
    Write-PromptGap
    Microsoft.PowerShell.Utility\Write-Host @args
}

function Write-Warning {
    param([string]$Message)
    Write-PromptGap
    Microsoft.PowerShell.Utility\Write-Warning -Message $Message
}

function Write-Field {
    param([string]$Label, [string]$Value)
    Write-Host $Label -ForegroundColor Cyan -NoNewline
    Write-Host $Value -ForegroundColor Green
}

function Get-ErrorText {
    # Exception text plus Graph's own error message, which explains what a
    # bare "BadRequest" or "Forbidden" does not.
    param([System.Management.Automation.ErrorRecord]$ErrorRecord)
    $text    = $ErrorRecord.Exception.Message
    $details = $ErrorRecord.ErrorDetails.Message
    if (-not $details) { return $text }

    # Invoke-MgGraphRequest can put a request line and headers ahead of the
    # JSON body, so try each line that looks like JSON, last line first.
    $graphMessage = $null
    $lines        = @($details -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    [array]::Reverse($lines)
    foreach ($line in @($details.Trim()) + $lines) {
        if (-not $line.StartsWith('{')) { continue }
        try {
            $err = ($line | ConvertFrom-Json -ErrorAction Stop).error
            if ($err.message) {
                $graphMessage = if ($err.code) { "[$($err.code)] $($err.message)" } else { [string]$err.message }
                break
            }
        }
        catch { continue }
    }
    if (-not $graphMessage -and $lines.Count -gt 0) {
        # Not parseable: use the last non-empty line, capped in length.
        $graphMessage = $lines[0].Substring(0, [Math]::Min(300, $lines[0].Length))
    }
    if ($graphMessage -and -not $text.Contains([string]$graphMessage)) { $text = "$text $graphMessage" }
    $text
}

function Test-Guid {
    param([string]$Value)
    $g = [guid]::Empty
    [guid]::TryParse($Value, [ref]$g)
}

function Test-SiteUrl {
    param([string]$Value)
    $u = $null
    [Uri]::TryCreate($Value, [UriKind]::Absolute, [ref]$u) -and $u.Scheme -eq 'https'
}

function Test-CompanyName {
    # Allowlist: the name goes into an app registration display name and an
    # OData filter, so keep it to ordinary company-name characters.
    param([string]$Value)
    $Value -match "^[\p{L}\p{N}][\p{L}\p{N} &.,'()-]{0,79}$"
}

function ConvertTo-ODataLiteral {
    # Doubling a single quote is the OData string-literal escape.
    param([string]$Value)
    $Value.Replace("'", "''")
}

function ConvertTo-FolderPathList {
    # Accepts an array or comma-separated strings, normalizes backslashes, and
    # rejects '.' and '..' segments so a path can't resolve somewhere other
    # than the folder that was named.
    param([string[]]$Paths)
    $list = @(
        $Paths |
            ForEach-Object { $_ -split ',' } |
            ForEach-Object { ($_ -replace '\\', '/').Trim() } |
            Where-Object { $_ }
    )
    if ($list.Count -eq 0) { throw "FolderPaths is empty. Pass at least one folder path, or '/' for the library root." }
    foreach ($p in $list) {
        $segments = @($p.Trim('/') -split '/' | Where-Object { $_ })
        if ($segments | Where-Object { $_ -eq '.' -or $_ -eq '..' }) {
            throw "Folder path '$p' contains a '.' or '..' segment, which is not allowed."
        }
    }
    $list
}

function Assert-Targets {
    param([object[]]$Rows)
    if (-not $Rows -or $Rows.Count -eq 0) { throw "-Targets is empty. Pass the output of -Action FindFolderGrants." }
    foreach ($t in $Rows) {
        foreach ($name in 'DriveId', 'ItemId', 'PermissionId') {
            if (-not $t.PSObject.Properties[$name] -or [string]::IsNullOrWhiteSpace([string]$t.$name)) {
                throw "Each target needs a non-empty $name. Pass the output of -Action FindFolderGrants."
            }
        }
    }
}

#endregion

#region Graph session

function Import-GraphModules {
    param([string[]]$Names)
    foreach ($m in $Names) {
        if (Get-Module -Name $m) { continue }
        if (-not (Get-Module -ListAvailable -Name $m)) {
            throw "PowerShell module $m is not installed. Install it with: Install-Module $m -Scope CurrentUser"
        }
        Import-Module $m -ErrorAction Stop
    }
}

$script:TenantNames = @{}

function Get-TenantLabel {
    # "Name; default.domain" for a tenant ID this session has looked up, or ''.
    param([string]$TenantId)
    if ($TenantId -and $script:TenantNames.ContainsKey($TenantId)) { return $script:TenantNames[$TenantId] }
    ''
}

function Update-TenantName {
    # Reads the signed-in tenant's name and default domain. Never starts a
    # sign-in; a failed lookup just leaves the name blank.
    if (-not (Get-Module -Name Microsoft.Graph.Authentication)) { return }
    $ctx = Get-MgContext
    if (-not $ctx -or -not $ctx.TenantId -or $script:TenantNames.ContainsKey($ctx.TenantId)) { return }
    try {
        $org    = Invoke-MgGraphRequest -Method GET -Uri 'v1.0/organization?$select=displayName,verifiedDomains' -OutputType PSObject -ErrorAction Stop
        $first  = @($org.value)[0]
        $domain = @($first.verifiedDomains | Where-Object { $_.isDefault })[0].name
        # Tenant names come from the directory, so drop control characters
        # (such as terminal escape sequences) before printing them (CWE-150).
        $clean  = { param($v) if ($v) { ([string]$v) -replace '\p{C}', '' } }
        $label  = (@((& $clean $first.displayName), (& $clean $domain)) | Where-Object { $_ }) -join '; '
        if ($label) { $script:TenantNames[$ctx.TenantId] = $label }
    }
    catch { }
}

function Connect-ReceptorGraph {
    # Folder and directory actions sign in separately with only the scopes they
    # need, so a site owner is never asked to consent to Application.ReadWrite.All.
    param([ValidateSet('Site', 'Directory')][string]$Mode)

    if ($Mode -eq 'Site') {
        $modules = 'Microsoft.Graph.Authentication', 'Microsoft.Graph.Sites', 'Microsoft.Graph.Files'
        $scopes  = $SiteScopes
    }
    else {
        $modules = 'Microsoft.Graph.Authentication', 'Microsoft.Graph.Applications', 'Microsoft.Graph.Identity.SignIns'
        $scopes  = $DirectoryScopes
    }
    Import-GraphModules $modules

    $tenant   = $script:State.TenantId
    $ctx      = Get-MgContext
    $tenantOk = (-not $tenant) -or ($ctx -and $ctx.TenantId -eq $tenant)
    if ($ctx -and $tenantOk -and -not ($scopes | Where-Object { $_ -notin $ctx.Scopes })) { return }
    if ($ctx) { Disconnect-MgGraph | Out-Null }

    # ContextScope Process keeps the sign-in in memory for this PowerShell
    # session only. The default (CurrentUser) writes tokens for these
    # high-privilege scopes to a cache on disk, and Disconnect-MgGraph can fail
    # to clear that cache.
    $connect = @{ Scopes = $scopes; NoWelcome = $true; ContextScope = 'Process'; ErrorAction = 'Stop' }
    if ($tenant) { $connect.TenantId = $tenant }
    if ($UseDeviceCode) {
        $connect.UseDeviceCode = $true
        Write-Host 'A sign-in code will be shown. Open the link, enter the code, and sign in.' -ForegroundColor Yellow
    }
    Connect-MgGraph @connect

    $ctx = Get-MgContext
    Update-TenantName
    $name = Get-TenantLabel $ctx.TenantId
    $tenantText = if ($name) { "$name, $($ctx.TenantId)" } else { $ctx.TenantId }
    Write-Host "Signed in to Microsoft Graph as $($ctx.Account) (tenant $tenantText)." -ForegroundColor DarkGray
}

#endregion

#region SharePoint lookups

function Get-SiteByUrl {
    # Resolve the site by hostname + server-relative path. A tenant root site
    # has no path, so address it by hostname alone.
    param([string]$SiteUrl)
    $uri      = [Uri]$SiteUrl
    $sitePath = $uri.AbsolutePath.TrimEnd('/')
    $siteKey  = if ($sitePath) { "$($uri.Host):$sitePath" } else { $uri.Host }
    try {
        Get-MgSite -SiteId $siteKey -ErrorAction Stop
    }
    catch {
        throw "Site not found for '$SiteUrl'. Check the URL and that you have access to the site. $(Get-ErrorText $_)"
    }
}

function Get-SiteDrive {
    param([string]$SiteUrl, [string]$DriveName)

    $site   = Get-SiteByUrl -SiteUrl $SiteUrl
    $drives = @(Get-MgSiteDrive -SiteId $site.Id -All -ErrorAction Stop)
    $drive  = $drives | Where-Object { $_.Name -eq $DriveName } | Select-Object -First 1
    if (-not $drive) {
        throw "Library '$DriveName' not found on $SiteUrl. Libraries on this site: $(($drives | ForEach-Object Name) -join ', ')"
    }

    Write-Host "Site: $($site.WebUrl)  Library: $($drive.Name)" -ForegroundColor Cyan
    [PSCustomObject]@{ Site = $site; Drive = $drive }
}

function Get-FolderItem {
    # Address the folder by path with each segment percent-encoded, so names
    # with spaces, '#', '%', or '&' resolve.
    param([string]$DriveId, [string]$Path)
    $segments = @($Path.Trim('/') -split '/' | Where-Object { $_ })
    $encoded  = ($segments | ForEach-Object { [Uri]::EscapeDataString($_) }) -join '/'
    $itemUri  = if ($encoded) { "v1.0/drives/$DriveId/root:/$encoded" } else { "v1.0/drives/$DriveId/root" }
    Invoke-MgGraphRequest -Method GET -Uri $itemUri -OutputType PSObject -ErrorAction Stop
}

function Get-PermissionAppName {
    # The app's display name as recorded on a SharePoint permission entry.
    param([object]$Permission)
    $candidates = @($Permission.GrantedToV2.Application.DisplayName, $Permission.GrantedTo.Application.DisplayName) +
                  @($Permission.GrantedToIdentitiesV2 | ForEach-Object { $_.Application.DisplayName }) +
                  @($Permission.GrantedToIdentities | ForEach-Object { $_.Application.DisplayName })
    $candidates | Where-Object { $_ } | Select-Object -First 1
}

function Set-CompanyFromAppName {
    # In the menu, fill in Company from an app named "Trustero - <Company> - <Service>"
    # when Company isn't set yet. Typed-in values are never overwritten.
    param([string]$DisplayName)
    if (-not $script:Interactive -or $script:State.CompanyName -or -not $DisplayName) { return }
    if ($DisplayName -match '^Trustero - (.+) - (SharePoint|Azure)$' -and (Test-CompanyName $Matches[1])) {
        $script:State.CompanyName   = $Matches[1]
        $script:State.CompanyFromApp = $true
        Write-Host "Company set to '$($Matches[1])' from the app's name, '$DisplayName'." -ForegroundColor DarkGray
    }
}

function Update-CompanyFromAppId {
    # Looks up the app's name for the menu header, but only when the current
    # sign-in can already read app registrations: this never starts a sign-in
    # or asks for more permissions. Folder actions sign in without that
    # access, so in that case Company is filled in from the first permission
    # entry they find for the app instead. Best effort: a failed lookup just
    # leaves Company unset.
    if (-not $script:Interactive -or $script:State.CompanyName -or -not (Test-Guid $script:State.AppId)) { return }
    if (-not (Get-Module -Name Microsoft.Graph.Authentication)) { return }
    $ctx = Get-MgContext
    $canRead = $ctx -and ($ctx.Scopes | Where-Object { $_ -in 'Application.Read.All', 'Application.ReadWrite.All', 'Directory.Read.All', 'Directory.ReadWrite.All' })
    if (-not $canRead) { return }
    try {
        $id = ([guid]$script:State.AppId).ToString()
        $sp = Invoke-MgGraphRequest -Method GET -Uri "v1.0/servicePrincipals(appId='$id')?`$select=displayName" -OutputType PSObject -ErrorAction Stop
        Set-CompanyFromAppName -DisplayName $sp.displayName
    }
    catch { }
}

function Get-AppPermissionsOnItem {
    param([string]$DriveId, [string]$ItemId, [string]$AppId)
    Get-MgDriveItemPermission -DriveId $DriveId -DriveItemId $ItemId -All -ErrorAction Stop |
        Where-Object { $_.GrantedToV2.Application.Id -eq $AppId -or $_.GrantedTo.Application.Id -eq $AppId } |
        ForEach-Object {
            Set-CompanyFromAppName -DisplayName (Get-PermissionAppName $_)
            $_
        }
}

#endregion

#region Directory lookups and permission plumbing

function Get-GraphServicePrincipal {
    $sp = Get-MgServicePrincipal -Filter "appId eq '$GraphResourceAppId'" -ErrorAction Stop | Select-Object -First 1
    if (-not $sp) { throw "Microsoft Graph service principal not found in this tenant." }
    $sp
}

function Resolve-GraphPermissions {
    # Turns permission names into {Name, Id, Type} using the tenant's Microsoft
    # Graph service principal. Type is 'Role' (application) or 'Scope' (delegated).
    param([object]$GraphSp, [string[]]$Application = @(), [string[]]$Delegated = @())
    foreach ($name in $Application) {
        $r = $GraphSp.AppRoles | Where-Object { $_.Value -eq $name -and $_.AllowedMemberTypes -contains 'Application' } | Select-Object -First 1
        if (-not $r) { throw "Microsoft Graph application permission '$name' is not available in this tenant." }
        [PSCustomObject]@{ Name = $name; Id = $r.Id; Type = 'Role' }
    }
    foreach ($name in $Delegated) {
        $s = $GraphSp.Oauth2PermissionScopes | Where-Object { $_.Value -eq $name } | Select-Object -First 1
        if (-not $s) { throw "Microsoft Graph delegated permission '$name' is not available in this tenant." }
        [PSCustomObject]@{ Name = $name; Id = $s.Id; Type = 'Scope' }
    }
}

function Format-PermissionName {
    param([object]$Permission)
    $kind = if ($Permission.Type -eq 'Role') { 'Application' } else { 'Delegated' }
    "$($Permission.Name) ($kind)"
}

function Get-AppByAppId {
    # $AppId has been validated as a GUID before it reaches this filter.
    param([string]$AppId)
    Get-MgApplication -Filter "appId eq '$AppId'" -ErrorAction Stop | Select-Object -First 1
}

function Find-AppsByDisplayName {
    param([string]$DisplayName)
    $literal = ConvertTo-ODataLiteral -Value $DisplayName
    @(Get-MgApplication -Filter "displayName eq '$literal'" -All -ErrorAction Stop)
}

function Get-AppServicePrincipal {
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    param([string]$AppId, [switch]$Create)

    $sp = Get-MgServicePrincipal -Filter "appId eq '$AppId'" -ErrorAction Stop | Select-Object -First 1
    if ($sp -or -not $Create) { return $sp }
    if (-not $PSCmdlet.ShouldProcess("app $AppId", 'Create enterprise application (service principal)')) { return }

    # A new app registration can take a few seconds to replicate before a
    # service principal can be created for it.
    for ($attempt = 1; $attempt -le 4; $attempt++) {
        try {
            $sp = New-MgServicePrincipal -AppId $AppId -Confirm:$false -ErrorAction Stop
            Write-Host '  Created enterprise application (service principal).' -ForegroundColor Yellow
            return $sp
        }
        catch {
            if ($attempt -eq 4) { throw }
            Start-Sleep -Seconds (5 * $attempt)
        }
    }
}

function ConvertTo-RequiredAccessHash {
    # Rebuild requiredResourceAccess as plain hashtables so the update sends
    # exactly what is listed.
    param([object[]]$Entries)
    foreach ($e in $Entries) {
        if (-not $e) { continue }
        @{
            ResourceAppId  = $e.ResourceAppId
            ResourceAccess = @($e.ResourceAccess | ForEach-Object { @{ Id = $_.Id; Type = $_.Type } })
        }
    }
}

function Add-RequestedPermissions {
    # Portal equivalent: API permissions > Add a permission. Merges into the
    # existing list; other APIs and other Graph permissions are kept.
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    param([object]$App, [object[]]$Permissions)

    $current = Get-MgApplication -ApplicationId $App.Id -ErrorAction Stop
    $entries = @(ConvertTo-RequiredAccessHash $current.RequiredResourceAccess)
    $graph   = $entries | Where-Object { $_.ResourceAppId -eq $GraphResourceAppId } | Select-Object -First 1
    if (-not $graph) {
        $graph   = @{ ResourceAppId = $GraphResourceAppId; ResourceAccess = @() }
        $entries = @($entries) + @($graph)
    }

    $added = @()
    foreach ($p in $Permissions) {
        if ($graph.ResourceAccess | Where-Object { $_.Id -eq $p.Id -and $_.Type -eq $p.Type }) { continue }
        $graph.ResourceAccess = @($graph.ResourceAccess) + @(@{ Id = $p.Id; Type = $p.Type })
        $added += Format-PermissionName $p
    }

    if ($added.Count -eq 0) {
        Write-Host "  Permissions already requested on '$($current.DisplayName)'." -ForegroundColor DarkGray
        return
    }
    if (-not $PSCmdlet.ShouldProcess("app registration '$($current.DisplayName)'", "Request $($added -join ', ')")) { return }

    Update-MgApplication -ApplicationId $current.Id -RequiredResourceAccess $entries -Confirm:$false -ErrorAction Stop | Out-Null
    $added | ForEach-Object { Write-Host "  Requested: $_" -ForegroundColor Green }
}

function Remove-RequestedPermissions {
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
    param([object]$App, [object[]]$Permissions)

    $current = Get-MgApplication -ApplicationId $App.Id -ErrorAction Stop
    $entries = @(ConvertTo-RequiredAccessHash $current.RequiredResourceAccess)
    $graph   = $entries | Where-Object { $_.ResourceAppId -eq $GraphResourceAppId } | Select-Object -First 1

    $present = @(
        $Permissions | Where-Object {
            $p = $_
            $graph -and ($graph.ResourceAccess | Where-Object { $_.Id -eq $p.Id -and $_.Type -eq $p.Type })
        }
    )
    if ($present.Count -eq 0) {
        Write-Host "'$($current.DisplayName)' does not request $(($Permissions | ForEach-Object { Format-PermissionName $_ }) -join ' or ')." -ForegroundColor Cyan
        return
    }

    $names = ($present | ForEach-Object { Format-PermissionName $_ }) -join ', '
    if (-not $PSCmdlet.ShouldProcess("app registration '$($current.DisplayName)'", "Remove requested permissions $names")) { return }

    $graph.ResourceAccess = @(
        $graph.ResourceAccess | Where-Object {
            $a = $_
            -not ($present | Where-Object { $_.Id -eq $a.Id -and $_.Type -eq $a.Type })
        }
    )
    $newList = @($entries | Where-Object { $_.ResourceAppId -ne $GraphResourceAppId -or $_.ResourceAccess.Count -gt 0 })

    Update-MgApplication -ApplicationId $current.Id -RequiredResourceAccess $newList -Confirm:$false -ErrorAction Stop | Out-Null
    Write-Host "Removed requested permissions from '$($current.DisplayName)': $names" -ForegroundColor Green
}

function Get-TenantWideGrant {
    # Only the tenant-wide (AllPrincipals) grant: per-user grants for the same
    # app are separate objects and are left alone.
    param([object]$ServicePrincipal, [object]$GraphSp)
    Get-MgOauth2PermissionGrant -Filter "clientId eq '$($ServicePrincipal.Id)'" -All -ErrorAction Stop |
        Where-Object { $_.ResourceId -eq $GraphSp.Id -and $_.ConsentType -eq 'AllPrincipals' } |
        Select-Object -First 1
}

function Grant-AdminConsent {
    # Portal equivalent: Grant admin consent for <tenant>. Application
    # permissions become app role assignments on the app's service principal;
    # delegated permissions become one tenant-wide OAuth2 permission grant.
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    param([object]$ServicePrincipal, [object]$GraphSp, [object[]]$Permissions)

    $roles  = @($Permissions | Where-Object { $_.Type -eq 'Role' })
    $scopes = @($Permissions | Where-Object { $_.Type -eq 'Scope' })

    if ($roles.Count -gt 0) {
        $assignments = @(Get-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $ServicePrincipal.Id -All -ErrorAction Stop)
        foreach ($r in $roles) {
            if ($assignments | Where-Object { $_.AppRoleId -eq $r.Id -and $_.ResourceId -eq $GraphSp.Id }) {
                Write-Host "  Already consented: $(Format-PermissionName $r)" -ForegroundColor DarkGray
                continue
            }
            if (-not $PSCmdlet.ShouldProcess("app $($ServicePrincipal.AppId)", "Grant admin consent for $(Format-PermissionName $r)")) { continue }
            try {
                New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $ServicePrincipal.Id -PrincipalId $ServicePrincipal.Id `
                    -ResourceId $GraphSp.Id -AppRoleId $r.Id -Confirm:$false -ErrorAction Stop | Out-Null
                Write-Host "  Consented: $(Format-PermissionName $r)" -ForegroundColor Green
            }
            catch {
                $script:Failures++
                Write-Warning "Failed to grant admin consent for $(Format-PermissionName $r). Microsoft Graph application permissions need a Global Administrator or Privileged Role Administrator. $(Get-ErrorText $_)"
            }
        }
    }

    if ($scopes.Count -gt 0) {
        $grant   = Get-TenantWideGrant -ServicePrincipal $ServicePrincipal -GraphSp $GraphSp
        $current = @(if ($grant) { $grant.Scope -split ' ' | Where-Object { $_ } })
        $missing = @($scopes | Where-Object { $_.Name -notin $current } | ForEach-Object Name)

        if ($missing.Count -eq 0) {
            Write-Host "  Already consented: $(($scopes | ForEach-Object { Format-PermissionName $_ }) -join ', ')" -ForegroundColor DarkGray
        }
        elseif ($PSCmdlet.ShouldProcess("app $($ServicePrincipal.AppId)", "Grant tenant-wide admin consent for delegated $($missing -join ', ')")) {
            $scopeString = (@($current) + $missing) -join ' '
            try {
                if ($grant) {
                    Update-MgOauth2PermissionGrant -OAuth2PermissionGrantId $grant.Id -Scope $scopeString -Confirm:$false -ErrorAction Stop | Out-Null
                }
                else {
                    New-MgOauth2PermissionGrant -BodyParameter @{
                        clientId    = $ServicePrincipal.Id
                        consentType = 'AllPrincipals'
                        resourceId  = $GraphSp.Id
                        scope       = $scopeString
                    } -Confirm:$false -ErrorAction Stop | Out-Null
                }
                Write-Host "  Consented: $($missing -join ', ') (Delegated)" -ForegroundColor Green
            }
            catch {
                $script:Failures++
                Write-Warning "Failed to grant delegated consent for $($missing -join ', '): $(Get-ErrorText $_)"
            }
        }
    }
}

function Revoke-AdminConsent {
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
    param([object]$ServicePrincipal, [object]$GraphSp, [object[]]$Permissions)

    $roles  = @($Permissions | Where-Object { $_.Type -eq 'Role' })
    $scopes = @($Permissions | Where-Object { $_.Type -eq 'Scope' })

    if ($roles.Count -gt 0) {
        $roleIds     = @($roles | ForEach-Object Id)
        $assignments = @(
            Get-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $ServicePrincipal.Id -All -ErrorAction Stop |
                Where-Object { $_.ResourceId -eq $GraphSp.Id -and $_.AppRoleId -in $roleIds }
        )
        if ($assignments.Count -eq 0) {
            Write-Host "No admin consent for $(($roles | ForEach-Object Name) -join ' or ') to revoke." -ForegroundColor Cyan
        }
        foreach ($a in $assignments) {
            $name = ($roles | Where-Object { $_.Id -eq $a.AppRoleId }).Name
            if (-not $PSCmdlet.ShouldProcess("app $($ServicePrincipal.AppId)", "Revoke admin consent for $name (Application)")) { continue }
            try {
                Remove-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $ServicePrincipal.Id -AppRoleAssignmentId $a.Id -Confirm:$false -ErrorAction Stop
                Write-Host "Revoked admin consent for $name (Application)." -ForegroundColor Green
            }
            catch {
                $script:Failures++
                Write-Warning "Failed to revoke admin consent for ${name}: $(Get-ErrorText $_)"
            }
        }
    }

    if ($scopes.Count -gt 0) {
        $grant   = Get-TenantWideGrant -ServicePrincipal $ServicePrincipal -GraphSp $GraphSp
        $current = @(if ($grant) { $grant.Scope -split ' ' | Where-Object { $_ } })
        $remove  = @($scopes | Where-Object { $_.Name -in $current } | ForEach-Object Name)

        if ($remove.Count -eq 0) {
            Write-Host "No tenant-wide delegated consent for $(($scopes | ForEach-Object Name) -join ' or ') to revoke." -ForegroundColor Cyan
        }
        elseif ($PSCmdlet.ShouldProcess("app $($ServicePrincipal.AppId)", "Revoke tenant-wide delegated consent for $($remove -join ', ')")) {
            $remaining = @($current | Where-Object { $_ -notin $remove })
            try {
                if ($remaining.Count -eq 0) {
                    Remove-MgOauth2PermissionGrant -OAuth2PermissionGrantId $grant.Id -Confirm:$false -ErrorAction Stop
                }
                else {
                    Update-MgOauth2PermissionGrant -OAuth2PermissionGrantId $grant.Id -Scope ($remaining -join ' ') -Confirm:$false -ErrorAction Stop | Out-Null
                }
                Write-Host "Revoked tenant-wide delegated consent for $($remove -join ', ')." -ForegroundColor Green
            }
            catch {
                $script:Failures++
                Write-Warning "Failed to revoke delegated consent for $($remove -join ', '): $(Get-ErrorText $_)"
            }
        }
        Write-Host 'Consent that individual users granted for themselves is a separate grant and is not changed here.' -ForegroundColor DarkGray
    }
}

#endregion

#region App registration (RegisterApp)

function Set-FilePickerPlatform {
    # Adds Trustero's File Picker redirect URI to the SPA platform. Implicit
    # grant is never turned on: Trustero's picker lists SharePoint through
    # Trustero's own servers using the app registration, and its only
    # browser sign-in that uses this app asks for an authorization code
    # (checked in Trustero's web app, December 2026). The implicit grant
    # returns tokens in the redirect URL and should not be used (RFC 9700).
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    param([object]$App)

    $current   = Get-MgApplication -ApplicationId $App.Id -ErrorAction Stop
    $redirects = @($current.Spa.RedirectUris | Where-Object { $_ })
    $implicit  = $current.Web.ImplicitGrantSettings

    if ($redirects -contains $FilePickerRedirectUri) {
        Write-Host "  File Picker already configured (SPA redirect URI $FilePickerRedirectUri)." -ForegroundColor DarkGray
    }
    elseif ($PSCmdlet.ShouldProcess("app registration '$($current.DisplayName)'", 'Configure the Microsoft File Picker platform settings')) {
        Update-MgApplication -ApplicationId $current.Id -Spa @{ redirectUris = @($redirects + $FilePickerRedirectUri) } -Confirm:$false -ErrorAction Stop | Out-Null
        Write-Host "  File Picker configured (SPA redirect URI $FilePickerRedirectUri)." -ForegroundColor Green
    }

    if ($implicit.EnableAccessTokenIssuance -or $implicit.EnableIdTokenIssuance) {
        Write-Warning ("The older, less secure sign-in method (implicit grant) is turned on for '$($current.DisplayName)'. " +
            "Trustero doesn't need it. To turn it off, open the app registration in Entra ID, go to Authentication, " +
            "and clear 'Access tokens' and 'ID tokens' under implicit grant.")
    }
}

function Send-ClientSecret {
    param(
        [string]$DisplayName,
        [string]$TenantId,
        [string]$ClientId,
        [string]$SecretText,
        [datetime]$Expires,
        [ValidateSet('Console', 'Clipboard')][string]$Delivery,
        [switch]$WaitToClearClipboard
    )

    Write-Host ''
    Write-Host "=== $DisplayName credentials ===" -ForegroundColor Magenta
    Write-Field 'Tenant ID:     ' $TenantId
    Write-Field 'Client ID:     ' $ClientId
    if ($Delivery -eq 'Clipboard') {
        # The secret already exists at this point and can't be read back, so
        # never let a clipboard failure lose it. Set-Clipboard isn't available
        # everywhere (on Linux it needs xclip or wl-clipboard, and there is no
        # clipboard over SSH), so fall back to showing it.
        try {
            Set-Clipboard -Value $SecretText -ErrorAction Stop
            Write-Field 'Client Secret: ' '(copied to the clipboard)'
        }
        catch {
            Write-Warning "Could not copy the secret to the clipboard ($($_.Exception.Message)). Showing it here instead."
            $Delivery = 'Console'
            Write-Field 'Client Secret: ' $SecretText
        }
    }
    else {
        Write-Field 'Client Secret: ' $SecretText
    }
    Write-Field 'Expires:       ' ($Expires.ToLocalTime().ToString('yyyy-MM-dd'))
    Write-Host "Save the secret now in your password manager, labeled '$DisplayName'. It cannot be shown again." -ForegroundColor Yellow

    if ($Delivery -eq 'Console') {
        Write-Host 'If this session is being recorded (Start-Transcript or terminal logging), the secret is in that record.' -ForegroundColor Yellow
    }
    elseif ($WaitToClearClipboard) {
        Read-Host 'Press Enter after you have saved it, and the clipboard will be cleared' | Out-Null
        try {
            Set-Clipboard -Value ' ' -ErrorAction Stop
            Write-Host 'Clipboard cleared.' -ForegroundColor DarkGray
        }
        catch {
            Write-Warning 'Could not clear the clipboard. Copy something else to overwrite the secret.'
        }
    }
    else {
        Write-Host 'Clear the clipboard after you have saved it.' -ForegroundColor Yellow
    }
}

function Register-TrusteroApp {
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    param(
        [ValidateSet('Azure', 'SharePoint')][string]$ServiceType,
        [string]$CompanyName,
        [switch]$NewSecret,
        [ValidateSet('Console', 'Clipboard')][string]$SecretDelivery = 'Console',
        [int]$SecretLifetimeMonths = 12,
        [switch]$WaitToClearClipboard
    )

    $failuresBefore = $script:Failures
    Connect-ReceptorGraph -Mode Directory
    $graphSp     = Get-GraphServicePrincipal
    $spec        = $ServicePermissions[$ServiceType]
    $permissions = @(Resolve-GraphPermissions -GraphSp $graphSp -Application $spec.Application -Delegated $spec.Delegated)
    $displayName = "Trustero - $CompanyName - $ServiceType"
    $tenant      = (Get-MgContext).TenantId

    Write-Host ''
    Write-Host "--- $ServiceType ---" -ForegroundColor Magenta
    Write-Field 'App registration: ' $displayName

    $result = [PSCustomObject]@{
        Service       = $ServiceType
        DisplayName   = $displayName
        TenantId      = $tenant
        ClientId      = $null
        SecretCreated = $false
        SecretExpires = $null
        Status        = $null
    }

    $existing = @(Find-AppsByDisplayName -DisplayName $displayName)
    if ($existing.Count -gt 1) {
        throw "$($existing.Count) app registrations are named '$displayName' in this tenant. Delete or rename the extras first, so the right one is updated."
    }

    if ($existing.Count -eq 1) {
        $app = $existing[0]
        Write-Host "  Reusing the existing app registration ($($app.AppId))." -ForegroundColor Yellow
        $createSecret = $NewSecret -or -not $app.PasswordCredentials
        $result.Status = 'Updated'
    }
    else {
        if (-not $PSCmdlet.ShouldProcess("tenant $tenant", "Create single-tenant app registration '$displayName'")) {
            $result.Status = 'Skipped'
            return $result
        }
        $app = New-MgApplication -DisplayName $displayName -SignInAudience 'AzureADMyOrg' -Confirm:$false -ErrorAction Stop
        Write-Host '  App registration created.' -ForegroundColor Green
        $createSecret  = $true
        $result.Status = 'Created'
    }
    $result.ClientId = $app.AppId

    Add-RequestedPermissions -App $app -Permissions $permissions
    $sp = Get-AppServicePrincipal -AppId $app.AppId -Create
    if ($sp) {
        Grant-AdminConsent -ServicePrincipal $sp -GraphSp $graphSp -Permissions $permissions
    }

    if ($ServiceType -eq 'SharePoint') {
        Set-FilePickerPlatform -App $app
    }

    # The secret comes last, so it is never created for an app whose setup
    # failed partway.
    if ($createSecret -and $PSCmdlet.ShouldProcess("app registration '$displayName'", "Create a client secret valid for $SecretLifetimeMonths month(s)")) {
        $expires    = (Get-Date).ToUniversalTime().AddMonths($SecretLifetimeMonths)
        $credential = Add-MgApplicationPassword -ApplicationId $app.Id -PasswordCredential @{
            displayName = "Trustero-$ServiceType-$(Get-Date -Format 'yyyyMMdd')"
            endDateTime = $expires
        } -ErrorAction Stop

        Send-ClientSecret -DisplayName $displayName -TenantId $tenant -ClientId $app.AppId -SecretText $credential.SecretText `
            -Expires $credential.EndDateTime -Delivery $SecretDelivery -WaitToClearClipboard:$WaitToClearClipboard
        $credential = $null

        $result.SecretCreated = $true
        $result.SecretExpires = $expires.ToLocalTime().ToString('yyyy-MM-dd')
    }
    elseif (-not $createSecret) {
        Write-Host '  No new client secret created. Use the existing secret from your records, or rerun with a new secret.' -ForegroundColor Cyan
    }

    if ($script:Failures -gt $failuresBefore) { $result.Status = "$($result.Status) with errors" }
    $result
}

#endregion

#region App access inventory (ListAppAccess)

function Get-SearchableSites {
    # Graph has no delegated call that lists every site in the tenant
    # (getAllSites is application-only). Microsoft Search's site results are
    # the supported delegated way to find them, so use that first. It returns
    # only sites the signed-in user can access. Personal OneDrive sites are
    # skipped.
    #
    # GET /sites?search=* is not used: Graph PowerShell's request is parsed as
    # an OData $search, which rejects '*' ("Syntax error: character '*' is not
    # valid at position 0"). A blank /sites?search= is kept as a fallback.
    $seen  = @{}
    $found = [System.Collections.Generic.List[object]]::new()

    $addSite = {
        param($id, $webUrl, $displayName)
        if (-not $id -or -not $webUrl) { return }
        if ($webUrl -match '-my\.sharepoint\.' -or $seen.ContainsKey($id)) { return }
        $seen[$id] = $true
        $found.Add([PSCustomObject]@{ Id = $id; WebUrl = $webUrl; DisplayName = $displayName })
    }

    try {
        $from = 0
        $size = 500
        while ($true) {
            $body = @{
                requests = @(@{
                    entityTypes = @('site')
                    query       = @{ queryString = 'contentclass:STS_Site OR contentclass:STS_Web' }
                    from        = $from
                    size        = $size
                })
            } | ConvertTo-Json -Depth 6

            $result    = Invoke-MgGraphRequest -Method POST -Uri 'v1.0/search/query' -Body $body -ContentType 'application/json' -OutputType PSObject -ErrorAction Stop
            $container = @($result.value | ForEach-Object { $_.hitsContainers } | Where-Object { $_ }) | Select-Object -First 1
            $hits      = @($container.hits)
            foreach ($h in $hits) { & $addSite $h.resource.id $h.resource.webUrl $h.resource.displayName }

            if (-not $container.moreResultsAvailable -or $hits.Count -eq 0) { break }
            $from += $hits.Count
        }
    }
    catch {
        Write-Warning "Microsoft Search could not list sites, trying the sites search endpoint instead: $(Get-ErrorText $_)"
    }

    if ($found.Count -eq 0) {
        $uri = 'v1.0/sites?search='
        while ($uri) {
            $page = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType PSObject -ErrorAction Stop
            foreach ($s in $page.value) { & $addSite $s.id $s.webUrl $s.displayName }
            $uri = $page.'@odata.nextLink'
        }
    }

    $found
}

function Invoke-GraphBatch {
    # Sends GET requests through Graph JSON batching, 20 per batch, paced to
    # stay under SharePoint's per-app resource-unit budget instead of running
    # into it. Throttled requests still count against the budget, so hitting
    # the limit costs more time than pacing does.
    #   - Each batch waits for its share of the per-minute budget.
    #   - When SharePoint sends RateLimit headers (it starts at about 80% of
    #     the budget), slow to what the remaining budget allows, and pause
    #     until it resets if it is nearly gone.
    #   - If requests are throttled anyway, honor Retry-After, retry them, cut
    #     the pace by a quarter, and lower the ceiling to 85% of the pace that
    #     was throttled. After 10 clean batches, raise the pace by 10%, but
    #     never above that ceiling.
    # Pace and ceiling carry over between libraries and sites in one scan.
    # Returns a hashtable of request index -> response.
    param([string[]]$Urls, [string]$Activity = 'Checking permissions', [int]$CostPerRequest = $script:RuCost)

    $results = @{}
    $timer   = [System.Diagnostics.Stopwatch]::StartNew()
    $nextAt  = [datetime]::UtcNow
    $calm    = 0

    for ($start = 0; $start -lt $Urls.Count; $start += 20) {
        $end     = [Math]::Min($start + 19, $Urls.Count - 1)
        $pending = @{}
        for ($i = $start; $i -le $end; $i++) { $pending["$i"] = $Urls[$i] }

        for ($attempt = 1; $pending.Count -gt 0; $attempt++) {
            $delay = ($nextAt - [datetime]::UtcNow).TotalMilliseconds
            if ($delay -gt 0) { Start-Sleep -Milliseconds ([int][Math]::Ceiling($delay)) }

            Write-Progress -Id 2 -ParentId 1 -Activity $Activity `
                -Status ("Checking permissions: {0:N0} of {1:N0} folders, about {2:N0} folders/min, throttled {3} time(s), {4:mm\:ss} elapsed" -f `
                    $start, $Urls.Count, ($script:RuRate / $CostPerRequest), $script:Throttle.Events, $timer.Elapsed) `
                -PercentComplete ([int](100 * $start / [Math]::Max($Urls.Count, 1)))

            $sentAt   = [datetime]::UtcNow
            $sent     = $pending.Count
            $requests = @($pending.Keys | ForEach-Object { @{ id = $_; method = 'GET'; url = $pending[$_] } })
            $body     = @{ requests = $requests } | ConvertTo-Json -Depth 4
            $response = Invoke-MgGraphRequest -Method POST -Uri 'v1.0/$batch' -Body $body -ContentType 'application/json' -OutputType PSObject -ErrorAction Stop

            $retry       = @{}
            $retryAfter  = 0
            $budgetReset = 0
            $headerRate  = 0
            foreach ($r in $response.responses) {
                $h = $r.headers
                if ($h -and $h.'RateLimit-Remaining') {
                    $remaining = 0
                    $reset     = 0
                    if ([int]::TryParse([string]$h.'RateLimit-Remaining', [ref]$remaining)) {
                        if (-not [int]::TryParse([string]$h.'RateLimit-Reset', [ref]$reset) -or $reset -lt 1) { $reset = 5 }
                        # Spend at most 80% of what's left before the window resets.
                        $allowed = [int](0.8 * $remaining * 60 / $reset)
                        if ($headerRate -eq 0 -or $allowed -lt $headerRate) { $headerRate = $allowed }
                        if ($remaining -lt (2 * 20 * $CostPerRequest)) { $budgetReset = [Math]::Max($budgetReset, $reset) }
                    }
                }

                if ($r.status -in 429, 503, 504 -and $attempt -lt 6) {
                    $retry[[string]$r.id] = $pending[[string]$r.id]
                    $after = 0
                    if ($h -and $h.'Retry-After') { [void][int]::TryParse([string]$h.'Retry-After', [ref]$after) }
                    $retryAfter = [Math]::Max($retryAfter, [Math]::Max($after, [Math]::Pow(2, $attempt)))
                }
                else {
                    $results[[string]$r.id] = $r
                }
            }

            if ($retry.Count -gt 0) {
                $script:Throttle.Events++
                $script:RuCeiling = [Math]::Max($script:RuFloor, [int]($script:RuRate * 0.85))
                $script:RuRate    = [Math]::Max($script:RuFloor, [int]($script:RuRate * 0.75))
                $calm = 0
            }
            else {
                $calm++
                if ($calm -ge 10 -and $script:RuRate -lt $script:RuCeiling) {
                    $script:RuRate = [Math]::Min($script:RuCeiling, [int]($script:RuRate * 1.1) + 1)
                    $calm = 0
                }
            }
            if ($headerRate -gt 0 -and $headerRate -lt $script:RuRate) {
                $script:RuRate = [Math]::Max($script:RuFloor, $headerRate)
            }

            # The next batch may start once this one's share of the budget has passed,
            # or after any pause Microsoft asked for, whichever is later.
            $nextAt    = $sentAt.AddSeconds(60.0 * $sent * $CostPerRequest / $script:RuRate)
            $holdUntil = [datetime]::UtcNow.AddSeconds([Math]::Max($retryAfter, $budgetReset))
            if ($holdUntil -gt $nextAt) { $nextAt = $holdUntil }
            if ($retryAfter -gt 0 -or $budgetReset -gt 0) {
                $pause = [Math]::Max(0, ($nextAt - [datetime]::UtcNow).TotalSeconds)
                $script:Throttle.PausedSeconds += $pause
                Write-Progress -Id 2 -ParentId 1 -Activity $Activity `
                    -Status ("Pausing {0:N0} second(s) for Microsoft's rate limit, then continuing at about {1:N0} folders/min" -f `
                        [Math]::Ceiling($pause), ($script:RuRate / $CostPerRequest))
            }

            $pending = $retry
        }
    }
    $results
}

function Get-DriveFolders {
    # Lists every folder in a library, plus its root, with a path for each.
    # Uses delta, which pages through the whole library in far fewer calls
    # than walking folder by folder. Delta doesn't return paths, so they are
    # rebuilt from parent IDs.
    # Delta returns files as well as folders, so a large library means many
    # pages. Ask for big pages and report progress after each one, so a long
    # listing doesn't look frozen.
    param([string]$DriveId, [string]$Activity = 'Listing folders')

    $map     = @{}
    $baseUri = "v1.0/drives/$DriveId/root/delta?`$select=id,name,folder,root,parentReference,deleted"
    $uri     = "$baseUri&`$top=1000"
    $items   = 0
    $pages   = 0
    $timer   = [System.Diagnostics.Stopwatch]::StartNew()
    while ($uri) {
        try {
            $page = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType PSObject -ErrorAction Stop
        }
        catch {
            # If this library refuses the larger page size, start over without it.
            if ($pages -eq 0 -and $uri -like "*`$top=*" -and (Get-ErrorText $_) -match 'BadRequest') {
                $uri = $baseUri
                continue
            }
            throw
        }
        $pages++
        foreach ($it in $page.value) {
            $items++
            if ($null -ne $it.deleted) { continue }
            $isRoot = $null -ne $it.root
            if (-not $isRoot -and $null -eq $it.folder) { continue }
            $map[$it.id] = [PSCustomObject]@{ Id = $it.id; Name = $it.name; ParentId = $it.parentReference.id; IsRoot = $isRoot }
        }
        Write-Progress -Id 2 -ParentId 1 -Activity $Activity `
            -Status ("Listing folders: {0:N0} items read, {1:N0} folders found, {2:mm\:ss} elapsed" -f $items, $map.Count, $timer.Elapsed)
        $uri = $page.'@odata.nextLink'
    }

    if (-not ($map.Values | Where-Object { $_.IsRoot })) {
        $root = Invoke-MgGraphRequest -Method GET -Uri "v1.0/drives/$DriveId/root?`$select=id,name" -OutputType PSObject -ErrorAction Stop
        $map[$root.id] = [PSCustomObject]@{ Id = $root.id; Name = $root.name; ParentId = $null; IsRoot = $true }
    }

    foreach ($f in $map.Values) {
        $names    = [System.Collections.Generic.List[string]]::new()
        $cur      = $f
        $steps    = 0
        $complete = $true
        while (-not $cur.IsRoot) {
            $names.Insert(0, $cur.Name)
            $steps++
            if (-not $cur.ParentId -or -not $map.ContainsKey($cur.ParentId) -or $steps -gt 500) {
                $complete = $false
                break
            }
            $cur = $map[$cur.ParentId]
        }
        $path = '/' + ($names -join '/')
        if (-not $complete) { $path = "(unknown parent)$path" }
        [PSCustomObject]@{ Id = $f.Id; Path = $path; Depth = $names.Count }
    }
}

function Test-PathUnder {
    param([string]$Child, [string]$Parent)
    if ($Parent -eq '/') { return $Child -ne '/' }
    $Child.StartsWith("$Parent/", [StringComparison]::OrdinalIgnoreCase)
}

function Get-SiteAppGrants {
    # Site-level grants (Sites.Selected) are listed under /sites/{id}/permissions.
    # The list doesn't always include roles, so each match is read individually.
    param([object]$Site, [string]$AppId)

    $list = Invoke-MgGraphRequest -Method GET -Uri "v1.0/sites/$($Site.Id)/permissions" -OutputType PSObject -ErrorAction Stop
    foreach ($p in $list.value) {
        $ids = @($p.grantedToIdentitiesV2 | ForEach-Object { $_.application.id }) +
               @($p.grantedToIdentities | ForEach-Object { $_.application.id }) +
               @($p.grantedToV2.application.id)
        if ($ids -notcontains $AppId) { continue }
        Set-CompanyFromAppName -DisplayName (Get-PermissionAppName $p)

        $roles = $p.roles
        if (-not $roles) {
            $full  = Invoke-MgGraphRequest -Method GET -Uri "v1.0/sites/$($Site.Id)/permissions/$([Uri]::EscapeDataString($p.id))" -OutputType PSObject -ErrorAction Stop
            $roles = $full.roles
        }
        [PSCustomObject]@{
            Scope        = 'Site'
            Site         = $Site.WebUrl
            Library      = $null
            Path         = $null
            Roles        = @($roles) -join ', '
            PermissionId = $p.id
            SiteId       = $Site.Id
            DriveId      = $null
            ItemId       = $null
        }
    }
}

function Get-AppAccessInventory {
    param([string]$AppId, [string]$SiteUrl, [string]$DriveName)

    Connect-ReceptorGraph -Mode Site

    if ($SiteUrl) {
        $sites = @(Get-SiteByUrl -SiteUrl $SiteUrl)
    }
    else {
        Write-Host 'Finding the sites you can access...' -ForegroundColor Cyan
        try {
            $sites = @(Get-SearchableSites)
        }
        catch {
            throw "SharePoint site search failed, so the list of sites could not be built. Scanning one site at a time still works. Details: $(Get-ErrorText $_)"
        }
        Write-Host "Found $($sites.Count) site(s). Sites you can't access are not listed, so they are not scanned." -ForegroundColor Cyan
    }

    # Throttling counts are per scan; the learned pace carries over within
    # this PowerShell session.
    $script:Throttle = @{ Events = 0; PausedSeconds = 0.0 }
    Write-Host ("Checking folder permissions at about {0:N0} folders per minute, to stay under Microsoft's limit (-ResourceUnitsPerMinute {1})." -f ($script:RuRate / $script:RuCost), $ResourceUnitsPerMinute) -ForegroundColor DarkGray

    $stats = @{ Sites = 0; Libraries = 0; Folders = 0; Grants = 0; Incomplete = 0 }
    $n = 0
    foreach ($site in $sites) {
        $n++
        $stats.Sites++
        Write-Progress -Id 1 -Activity "Scanning for app $AppId" -Status "$($site.WebUrl) ($n of $($sites.Count))" `
            -PercentComplete ([int](100 * ($n - 1) / [Math]::Max($sites.Count, 1)))
        Write-Host "Site: $($site.WebUrl)" -ForegroundColor Cyan

        try {
            foreach ($row in @(Get-SiteAppGrants -Site $site -AppId $AppId)) {
                $stats.Grants++
                $row
            }
        }
        catch {
            $stats.Incomplete++
            $script:Failures++
            Write-Warning "Could not read site-level grants on $($site.WebUrl) (this needs a site owner): $(Get-ErrorText $_)"
        }

        try {
            $drives = @(Get-MgSiteDrive -SiteId $site.Id -All -ErrorAction Stop)
        }
        catch {
            $stats.Incomplete++
            $script:Failures++
            Write-Warning "Could not list libraries on $($site.WebUrl): $(Get-ErrorText $_)"
            continue
        }
        if ($DriveName) { $drives = @($drives | Where-Object { $_.Name -eq $DriveName }) }

        foreach ($drive in $drives) {
            $stats.Libraries++
            try {
                # Shallowest first, so a grant is seen on its own folder before
                # it is seen again, inherited, on the folders under it.
                $activity  = "Library '$($drive.Name)'"
                $folders   = @(Get-DriveFolders -DriveId $drive.Id -Activity $activity | Sort-Object Depth, Path)
                $urls      = @($folders | ForEach-Object { "/drives/$($drive.Id)/items/$($_.Id)/permissions" })
                $responses = Invoke-GraphBatch -Urls $urls -Activity $activity
            }
            catch {
                $stats.Incomplete++
                $script:Failures++
                Write-Warning "Could not scan library '$($drive.Name)' on $($site.WebUrl): $(Get-ErrorText $_)"
                continue
            }

            $kept       = [System.Collections.Generic.List[object]]::new()
            $unreadable = 0
            for ($i = 0; $i -lt $folders.Count; $i++) {
                $r = $responses["$i"]
                if (-not $r -or $r.status -ne 200) {
                    $unreadable++
                    continue
                }
                $folder = $folders[$i]
                foreach ($p in @($r.body.value)) {
                    $grantee = $p.grantedToV2.application.id
                    if (-not $grantee) { $grantee = $p.grantedTo.application.id }
                    if ($grantee -ne $AppId) { continue }
                    Set-CompanyFromAppName -DisplayName (Get-PermissionAppName $p)

                    # Report each grant once, on the folder it was made on:
                    # skip copies inherited from a folder above.
                    if ($p.inheritedFrom -and ($p.inheritedFrom.id -or $p.inheritedFrom.path)) { continue }
                    $roles     = @($p.roles) -join ', '
                    $inherited = $kept | Where-Object {
                        $_.PermissionId -eq $p.id -and $_.Roles -eq $roles -and (Test-PathUnder -Child $folder.Path -Parent $_.Path)
                    }
                    if ($inherited) { continue }

                    $scope = if ($folder.Depth -eq 0) { 'Library' } else { 'Folder' }
                    $kept.Add([PSCustomObject]@{
                        Scope        = $scope
                        Site         = $site.WebUrl
                        Library      = $drive.Name
                        Path         = $folder.Path
                        Roles        = $roles
                        PermissionId = $p.id
                        SiteId       = $site.Id
                        DriveId      = $drive.Id
                        ItemId       = $folder.Id
                    })
                }
            }

            $stats.Folders += $folders.Count
            $stats.Grants  += $kept.Count
            Write-Host "  Library '$($drive.Name)': $($folders.Count) folder(s) checked, $($kept.Count) grant(s)." -ForegroundColor DarkGray
            if ($unreadable -gt 0) {
                $stats.Incomplete++
                $script:Failures++
                Write-Warning "Could not read permissions on $unreadable folder(s) in '$($drive.Name)' on $($site.WebUrl)."
            }
            $kept
        }
        Write-Progress -Id 2 -ParentId 1 -Activity 'Library' -Completed
    }
    Write-Progress -Id 1 -Activity "Scanning for app $AppId" -Completed

    Write-Host "Scanned $($stats.Sites) site(s), $($stats.Libraries) library(ies), and $($stats.Folders) folder(s). Found $($stats.Grants) grant(s) for app $AppId." -ForegroundColor Green
    if ($script:Throttle.Events -gt 0) {
        Write-Host ("Rate limit: Microsoft throttled the scan {0} time(s), for {1:N1} minute(s) of pauses in total. The pace settled at about {2:N0} folders/min." -f `
            $script:Throttle.Events, ($script:Throttle.PausedSeconds / 60), ($script:RuRate / $script:RuCost)) -ForegroundColor DarkGray
    }
    else {
        Write-Host ("Rate limit: Microsoft did not throttle the scan. Final pace about {0:N0} folders/min." -f ($script:RuRate / $script:RuCost)) -ForegroundColor DarkGray
    }
    if ($stats.Incomplete -gt 0) {
        Write-Host "$($stats.Incomplete) site(s) or library(ies) could not be fully read, so this list may be incomplete. See the warnings above." -ForegroundColor Yellow
    }
}

function Select-RemovableRows {
    # Site-level grants are not folder grants; RemoveFolderGrants skips them.
    param([object[]]$Rows)
    $siteRows = @($Rows | Where-Object { $_.PSObject.Properties['Scope'] -and $_.Scope -eq 'Site' })
    if ($siteRows.Count -gt 0) {
        Write-Warning "$($siteRows.Count) site-level grant(s) skipped. This action removes library and folder grants only."
    }
    @($Rows | Where-Object { -not ($_.PSObject.Properties['Scope'] -and $_.Scope -eq 'Site') })
}

#endregion

#region Folder actions

function Find-FolderGrants {
    param([string]$AppId, [string]$SiteUrl, [string]$DriveName, [string[]]$Paths)

    Connect-ReceptorGraph -Mode Site
    $sd = Get-SiteDrive -SiteUrl $SiteUrl -DriveName $DriveName

    $found = 0
    foreach ($path in $Paths) {
        try {
            $item  = Get-FolderItem -DriveId $sd.Drive.Id -Path $path
            $perms = @(Get-AppPermissionsOnItem -DriveId $sd.Drive.Id -ItemId $item.id -AppId $AppId)
        }
        catch {
            $script:Failures++
            Write-Warning "Could not read '$path': $(Get-ErrorText $_)"
            continue
        }

        if ($perms.Count -eq 0) {
            Write-Warning "No permission for app $AppId found on '$path'."
            continue
        }

        foreach ($p in $perms) {
            $found++
            [PSCustomObject]@{
                Path         = $path
                ItemName     = $item.name
                Roles        = $p.Roles -join ', '
                PermissionId = $p.Id
                ItemId       = $item.id
                DriveId      = $sd.Drive.Id
            }
        }
    }
    Write-Host "Found $found permission entry(ies) for app $AppId." -ForegroundColor Green
}

function Grant-FolderAccess {
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    param([string]$AppId, [string]$SiteUrl, [string]$DriveName, [string[]]$Paths)

    Connect-ReceptorGraph -Mode Site
    $sd = Get-SiteDrive -SiteUrl $SiteUrl -DriveName $DriveName

    foreach ($path in $Paths) {
        try {
            $item     = Get-FolderItem -DriveId $sd.Drive.Id -Path $path
            if ($null -eq $item.folder -and $null -eq $item.root) {
                throw "'$path' is a file, not a folder. Grant the folder that contains it."
            }
            $existing = @(Get-AppPermissionsOnItem -DriveId $sd.Drive.Id -ItemId $item.id -AppId $AppId)
            if ($existing.Count -gt 0) {
                Write-Host "'$path' already grants app ${AppId} access." -ForegroundColor Cyan
                [PSCustomObject]@{ Path = $path; Roles = ($existing | ForEach-Object { $_.Roles -join ', ' }) -join '; '; PermissionId = $existing[0].Id; Status = 'AlreadyGranted'; Error = $null }
                continue
            }

            if (-not $PSCmdlet.ShouldProcess("'$path'", "Grant app $AppId read access")) {
                [PSCustomObject]@{ Path = $path; Roles = $null; PermissionId = $null; Status = 'Skipped'; Error = $null }
                continue
            }

            # grantedToV2 is the documented grantee shape for driveItem permissions.
            $body = @{
                roles       = @('read')
                grantedToV2 = @{ application = @{ id = $AppId } }
            }
            $perm = New-MgDriveItemPermission -DriveId $sd.Drive.Id -DriveItemId $item.id -BodyParameter $body -Confirm:$false -ErrorAction Stop
            if (-not $perm -or -not $perm.Id) { throw "Graph returned no permission for the folder." }

            $grantee = $perm.GrantedToV2.Application.Id
            if (-not $grantee) { $grantee = $perm.GrantedTo.Application.Id }
            Set-CompanyFromAppName -DisplayName (Get-PermissionAppName $perm)
            if ($grantee -ne $AppId) {
                Write-Warning "Permission $($perm.Id) was created on '$path', but Graph reports grantee '$grantee', not $AppId. Check it with FindFolderGrants."
            }

            Write-Host "Granted read access on '$path'." -ForegroundColor Green
            [PSCustomObject]@{ Path = $path; Roles = $perm.Roles -join ', '; PermissionId = $perm.Id; Status = 'Granted'; Error = $null }
        }
        catch {
            $script:Failures++
            Write-Warning "Failed to grant '$path': $(Get-ErrorText $_)"
            [PSCustomObject]@{ Path = $path; Roles = $null; PermissionId = $null; Status = 'Failed'; Error = (Get-ErrorText $_) }
        }
    }
}

function Get-GrantLabel {
    param([object]$Row)
    $label = if ($Row.PSObject.Properties['Path'] -and $Row.Path) { $Row.Path } else { $Row.ItemId }
    if ($Row.PSObject.Properties['Site'] -and $Row.Site) { $label = "$($Row.Site) | $($Row.Library) | $label" }
    $label
}

function Read-GrantSelection {
    # Lets the user pick some or all of the listed grants. Returns the chosen
    # rows, or nothing if they cancel.
    param([object[]]$Rows)
    if ($Rows.Count -eq 1) { return $Rows }
    while ($true) {
        $answer = "$(Read-Host 'Enter the numbers of the grants to remove (e.g. 1,3), A for all, or press Enter to cancel')".Trim()
        if (-not $answer) { return }
        if ($answer -match '^[Aa]$') { return $Rows }

        $picked = [System.Collections.Generic.List[object]]::new()
        $valid  = $true
        foreach ($part in ($answer -split '[,\s]+' | Where-Object { $_ })) {
            $n = 0
            if (-not [int]::TryParse($part, [ref]$n) -or $n -lt 1 -or $n -gt $Rows.Count) { $valid = $false; break }
            if (-not $picked.Contains($Rows[$n - 1])) { $picked.Add($Rows[$n - 1]) }
        }
        if ($valid -and $picked.Count -gt 0) { return $picked.ToArray() }
        Write-Host "Enter numbers from 1 to $($Rows.Count), separated by commas, or A for all." -ForegroundColor Yellow
    }
}

function Remove-FolderGrants {
    # Lists the grants, lets the user choose which to remove, shows a
    # destructive-action warning, and requires typing REMOVE. PowerShell's
    # standard confirmation defaults to Yes on Enter, which is too easy for
    # this. -WhatIf only describes the removals; -Confirm:$false removes every
    # listed grant without prompting (for unattended runs).
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
    param([object[]]$Rows)

    if ($WhatIfPreference) {
        foreach ($t in $Rows) {
            Write-Host "What if: would remove permission $($t.PermissionId) from '$(Get-GrantLabel $t)'." -ForegroundColor Yellow
        }
        Write-Host 'Nothing was changed.' -ForegroundColor Yellow
        return
    }

    $selected = $Rows
    if ($ConfirmPreference -ne 'None') {
        Write-Host ''
        Write-Host 'Grants found:' -ForegroundColor Cyan
        for ($i = 0; $i -lt $Rows.Count; $i++) {
            $roles = if ($Rows[$i].PSObject.Properties['Roles'] -and $Rows[$i].Roles) { "  [$($Rows[$i].Roles)]" } else { '' }
            Write-Host ("  {0}) {1}{2}" -f ($i + 1), (Get-GrantLabel $Rows[$i]), $roles)
        }

        $selected = @(Read-GrantSelection -Rows $Rows)
        if ($selected.Count -eq 0) {
            Write-Host 'Cancelled. Nothing was changed.' -ForegroundColor Yellow
            return
        }

        Write-Host ''
        Write-Host 'WARNING: THIS IS A DESTRUCTIVE ACTION.' -ForegroundColor Red
        Write-Host "  - The app loses access to the $($selected.Count) selected location(s) immediately, and Trustero" -ForegroundColor Red
        Write-Host '    can no longer collect anything from them.' -ForegroundColor Red
        Write-Host '  - Removing a grant does not restore permission inheritance on the folder.' -ForegroundColor Red
        Write-Host '  - To restore access, grant the folders again (option 3).' -ForegroundColor Red
        Write-Host ''
        $typed = Read-Host "Type REMOVE to remove the $($selected.Count) selected grant(s), or press Enter to cancel"
        if ($typed -cne 'REMOVE') {
            Write-Host 'Cancelled. Nothing was changed.' -ForegroundColor Yellow
            return
        }
    }

    Connect-ReceptorGraph -Mode Site

    $removed = 0
    $failed  = 0
    foreach ($t in $selected) {
        $label = Get-GrantLabel $t
        $roles = if ($t.PSObject.Properties['Roles']) { $t.Roles } else { $null }

        try {
            Remove-MgDriveItemPermission -DriveId $t.DriveId -DriveItemId $t.ItemId -PermissionId $t.PermissionId -Confirm:$false -ErrorAction Stop
            $removed++
            Write-Host "Removed permission $($t.PermissionId) from '$label'." -ForegroundColor Green
            [PSCustomObject]@{ Path = $label; Roles = $roles; PermissionId = $t.PermissionId; Status = 'Removed'; Error = $null }
        }
        catch {
            $script:Failures++
            $failed++
            Write-Warning "Failed to remove permission $($t.PermissionId) from '$label': $(Get-ErrorText $_)"
            [PSCustomObject]@{ Path = $label; Roles = $roles; PermissionId = $t.PermissionId; Status = 'Failed'; Error = (Get-ErrorText $_) }
        }
    }

    if ($failed -gt 0) {
        Write-Host "$failed permission(s) NOT removed. The app still has access through those entries." -ForegroundColor Red
    }
    if ($removed -gt 0) {
        Write-Host "If a folder inherited permissions before it was granted, use 'Delete unique permissions' in SharePoint to restore inheritance." -ForegroundColor Yellow
    }
}

#endregion

#region App permission actions on an existing app

function Get-ServicePermissionSet {
    param([object]$GraphSp, [ValidateSet('SharePoint', 'Azure')][string]$ServiceType, [switch]$IncludeDelegated)
    $spec      = $ServicePermissions[$ServiceType]
    $delegated = if ($IncludeDelegated) { $spec.Delegated } else { @() }
    @(Resolve-GraphPermissions -GraphSp $GraphSp -Application $spec.Application -Delegated $delegated)
}

function Test-AppServiceMismatch {
    # Trustero receptor apps keep SharePoint and Azure permissions in separate
    # registrations, so the Azure app's broad directory read access is never
    # shared with the SharePoint integration. Flag an app whose name says it
    # belongs to the other service.
    param([object]$App, [string]$ServiceType)
    $other = if ($ServiceType -eq 'SharePoint') { 'Azure' } else { 'SharePoint' }
    if ($App.DisplayName -match "^Trustero - .+ - $other$") {
        Write-Warning "'$($App.DisplayName)' looks like the $other app. Trustero receptor apps keep SharePoint and Azure permissions in separate app registrations."
        return $true
    }
    $false
}

function Set-AppGraphPermissions {
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    param(
        [string]$AppId,
        [ValidateSet('SharePoint', 'Azure')][string]$ServiceType = 'SharePoint',
        [switch]$IncludeDelegated,
        [switch]$ConfirmMismatch
    )

    Connect-ReceptorGraph -Mode Directory
    $graphSp     = Get-GraphServicePrincipal
    $permissions = @(Get-ServicePermissionSet -GraphSp $graphSp -ServiceType $ServiceType -IncludeDelegated:$IncludeDelegated)

    $app = Get-AppByAppId -AppId $AppId
    if (-not $app) { throw "No app registration with Application (client) ID $AppId in this tenant." }
    Set-CompanyFromAppName -DisplayName $app.DisplayName

    Write-Host "Setting up $ServiceType permissions on '$($app.DisplayName)':" -ForegroundColor Cyan
    $permissions | ForEach-Object { Write-Host "  $(Format-PermissionName $_)" -ForegroundColor Cyan }

    if ((Test-AppServiceMismatch -App $app -ServiceType $ServiceType) -and $ConfirmMismatch) {
        if (-not (Read-YesNo -Prompt "Add $ServiceType permissions to this app anyway?" -Default $false)) {
            Write-Host 'Skipped. Nothing was changed.' -ForegroundColor Yellow
            return
        }
    }

    Add-RequestedPermissions -App $app -Permissions $permissions
    $sp = Get-AppServicePrincipal -AppId $AppId -Create
    if ($sp) {
        Grant-AdminConsent -ServicePrincipal $sp -GraphSp $graphSp -Permissions $permissions
    }
}

function Revoke-AppGraphPermissions {
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
    # Always revokes the service's whole permission set (for SharePoint, the
    # File Picker's delegated Sites.Read.All too), after one confirmation, so
    # consent and the app registration's requested permissions stay in step.
    param(
        [string]$AppId,
        [ValidateSet('SharePoint', 'Azure')][string]$ServiceType = 'SharePoint'
    )

    Connect-ReceptorGraph -Mode Directory
    $graphSp     = Get-GraphServicePrincipal
    $permissions = @(Get-ServicePermissionSet -GraphSp $graphSp -ServiceType $ServiceType -IncludeDelegated)
    Write-Host "Revoking all $ServiceType permissions from app ${AppId}:" -ForegroundColor Cyan
    $permissions | ForEach-Object { Write-Host "  $(Format-PermissionName $_)" -ForegroundColor Cyan }

    if ($WhatIfPreference) {
        Write-Host "What if: would revoke all $($permissions.Count) $ServiceType permissions listed above from app $AppId. Nothing was changed." -ForegroundColor Yellow
        return
    }

    # PowerShell's standard confirmation defaults to Yes on Enter, which is too
    # easy for this. Require the word REVOKE instead, unless the caller passed
    # -Confirm:$false (for unattended runs).
    if ($ConfirmPreference -ne 'None') {
        Write-Host ''
        Write-Host 'WARNING: THIS IS A DESTRUCTIVE ACTION.' -ForegroundColor Red
        Write-Host "  - Trustero's $ServiceType receptor stops working for this tenant once the app's current" -ForegroundColor Red
        Write-Host '    tokens expire, usually within 60 to 90 minutes.' -ForegroundColor Red
        if ($ServiceType -eq 'SharePoint') {
            Write-Host "  - The File Picker loses the tenant-wide consent it uses to browse SharePoint." -ForegroundColor Red
        }
        Write-Host '  - Restoring access means setting the permissions up again (option 2), which needs a' -ForegroundColor Red
        Write-Host '    Global Administrator or Privileged Role Administrator.' -ForegroundColor Red
        Write-Host ''
        $typed = Read-Host 'Type REVOKE to proceed, or press Enter to cancel'
        if ($typed -cne 'REVOKE') {
            Write-Host 'Cancelled. Nothing was changed.' -ForegroundColor Yellow
            return
        }
    }

    $sp = Get-AppServicePrincipal -AppId $AppId
    if ($sp) {
        Revoke-AdminConsent -ServicePrincipal $sp -GraphSp $graphSp -Permissions $permissions -Confirm:$false
    }
    else {
        Write-Host "No enterprise application (service principal) for $AppId in this tenant, so there is no admin consent to revoke." -ForegroundColor Cyan
    }

    $app = Get-AppByAppId -AppId $AppId
    Set-CompanyFromAppName -DisplayName $(if ($app) { $app.DisplayName } elseif ($sp) { $sp.DisplayName })
    if ($app) {
        Remove-RequestedPermissions -App $app -Permissions $permissions -Confirm:$false
    }
    else {
        Write-Host "No app registration for $AppId in this tenant (it may be registered in another tenant), so only consent was handled." -ForegroundColor Cyan
    }

    Write-Host 'Tokens the app already holds stay valid until they expire, usually within 60 to 90 minutes.' -ForegroundColor Yellow
    if ($ServiceType -eq 'SharePoint') {
        Write-Host 'Folder grants are not removed by this action; use Remove folder grants for those.' -ForegroundColor Yellow
    }
}

#endregion

#region Interactive menu

function Read-Value {
    param([string]$Prompt, [string]$Current, [scriptblock]$Test, [string]$Problem, [switch]$AllowBlank)
    while ($true) {
        $shown = if ($Current) { " [$Current]" } else { '' }
        $value = Read-Host "$Prompt$shown"
        if ([string]::IsNullOrWhiteSpace($value)) { $value = $Current }
        if ([string]::IsNullOrWhiteSpace($value)) {
            if ($AllowBlank) { return '' }
        }
        else {
            $value = $value.Trim()
            if (& $Test $value) { return $value }
        }
        Write-Host $Problem -ForegroundColor Yellow
    }
}

function Read-YesNo {
    param([string]$Prompt, [bool]$Default)
    $hint = if ($Default) { 'Y/n' } else { 'y/N' }
    while ($true) {
        $answer = "$(Read-Host "$Prompt ($hint)")".Trim()
        if (-not $answer) { return $Default }
        if ($answer -match '^[Yy]') { return $true }
        if ($answer -match '^[Nn]') { return $false }
    }
}

function Request-TenantId {
    param([switch]$Required)
    $prompt = if ($Required) { 'Tenant ID' } else { "Tenant ID (Enter with no value for your account's home tenant)" }
    $value  = Read-Value -Prompt $prompt -Current $script:State.TenantId -AllowBlank:(-not $Required) `
        -Test { Test-Guid $args[0] } -Problem 'Enter a tenant ID GUID, e.g. 00000000-0000-0000-0000-000000000000.'
    $script:State.TenantId = if ($value) { ([guid]$value).ToString() } else { '' }
}

function Request-CompanyName {
    $script:State.CompanyFromApp = $false
    $script:State.CompanyName = Read-Value -Prompt 'Company name' -Current $script:State.CompanyName `
        -Test { Test-CompanyName $args[0] } -Problem "Use letters, digits, spaces, and & . , ' ( ) - only, up to 80 characters."
}

function Request-AppId {
    Request-TenantId
    $previous = $script:State.AppId
    $script:State.AppId = Read-Value -Prompt 'App (client) ID' -Current $script:State.AppId `
        -Test { Test-Guid $args[0] } -Problem 'Enter a GUID, e.g. 70d96320-e711-4e0e-94cf-53e43b557b0a.'
    if ($script:State.CompanyFromApp -and $previous -and $previous -ne $script:State.AppId) {
        $script:State.CompanyName    = ''
        $script:State.CompanyFromApp = $false
    }
    Update-CompanyFromAppId
}

function Request-FolderInputs {
    Request-AppId
    $script:State.SiteUrl = Read-Value -Prompt 'Site URL' -Current $script:State.SiteUrl `
        -Test { Test-SiteUrl $args[0] } -Problem 'Enter an https URL, e.g. https://yourtenant.sharepoint.com/sites/yoursite.'
    $script:State.DriveName = Read-Value -Prompt 'Library name' -Current $script:State.DriveName `
        -Test { $true } -Problem 'Enter a library name, e.g. Documents.'
    $script:State.FolderPaths = Read-Value -Prompt "Folder paths (comma-separated, '/' for the library root)" -Current $script:State.FolderPaths `
        -Test { try { $null = ConvertTo-FolderPathList @($args[0]); $true } catch { $false } } `
        -Problem "Enter one or more folder paths without '.' or '..' segments."
}

function Get-StateAppId { ([guid]$script:State.AppId).ToString() }
function Get-StatePaths { @(ConvertTo-FolderPathList @($script:State.FolderPaths)) }

function Show-Results {
    param([object[]]$Rows)
    if (-not $Rows -or $Rows.Count -eq 0) { return }
    # Tables already begin with a blank line, which serves as the gap.
    $script:AfterPrompt = $false
    $props = @($Rows[0].PSObject.Properties.Name | Where-Object { $_ -notin 'SiteId', 'DriveId', 'ItemId' })
    $Rows | Format-Table -Property $props -AutoSize | Out-Host
}

function Invoke-MenuRegister {
    # Same flow as the original Trustero App Registration script: pick a
    # service, configure it, and come back to this list until you're done.
    Request-TenantId -Required
    Request-CompanyName

    Write-Host ''
    Write-Host 'Add services one at a time. Each service gets its own app registration.' -ForegroundColor Yellow

    while ($true) {
        Write-Host ''
        Write-Host 'Select a service to configure:' -ForegroundColor Cyan
        Write-Host '  1) SharePoint' -ForegroundColor Yellow
        Write-Host '  2) Azure' -ForegroundColor Yellow
        Write-Host '  3) Both' -ForegroundColor Yellow
        Write-Host '  4) Back to the main menu' -ForegroundColor Yellow

        $choice = "$(Read-Host 'Enter choice (1-4)')".Trim()
        if ($choice -eq '4') { return }

        $services = @(
            switch ($choice) {
                '1' { 'SharePoint' }
                '2' { 'Azure' }
                '3' { 'SharePoint'; 'Azure' }
            }
        )
        if ($services.Count -eq 0) {
            Write-Host 'Invalid selection. Enter 1, 2, 3, or 4.' -ForegroundColor Red
            continue
        }

        foreach ($svc in $services) {
            $script:Failures = 0
            try {
                Invoke-MenuRegisterService -ServiceType $svc
            }
            catch {
                Write-Host "Error configuring ${svc}: $(Get-ErrorText $_)" -ForegroundColor Red
            }
        }
    }
}

function Invoke-MenuRegisterService {
    param([ValidateSet('SharePoint', 'Azure')][string]$ServiceType)
    $svc = $ServiceType

    Connect-ReceptorGraph -Mode Directory
    $displayName = "Trustero - $($script:State.CompanyName) - $svc"
    $existing    = @(Find-AppsByDisplayName -DisplayName $displayName)

    $newSecret    = $false
    $createSecret = $true
    if ($existing.Count -eq 1) {
        Write-Host "An app registration named '$displayName' already exists (App ID $($existing[0].AppId))." -ForegroundColor Yellow
        if (-not (Read-YesNo -Prompt 'Reuse it?' -Default $true)) {
            Write-Host "Skipped $svc. Nothing was changed." -ForegroundColor Yellow
            return
        }
        if ($existing[0].PasswordCredentials) {
            $newSecret    = Read-YesNo -Prompt 'Generate a new client secret?' -Default $false
            $createSecret = $newSecret
        }
    }

    $delivery = 'Console'
    if ($createSecret -and (Read-YesNo -Prompt 'Copy the client secret to the clipboard instead of showing it on screen?' -Default $true)) {
        $delivery = 'Clipboard'
    }

    $result = Register-TrusteroApp -ServiceType $svc -CompanyName $script:State.CompanyName -NewSecret:$newSecret `
        -SecretDelivery $delivery -WaitToClearClipboard
    Show-Results @($result)

    if ($svc -eq 'SharePoint' -and $result.ClientId) {
        $script:State.AppId = $result.ClientId
        Write-Host 'The App ID for folder actions is now set to this SharePoint app.' -ForegroundColor Cyan
    }
}

function Read-PermissionService {
    param([string]$Verb)
    while ($true) {
        Write-Host ''
        Write-Host "Which app permissions do you want to ${Verb}?" -ForegroundColor Cyan
        $sharePointText = if ($Verb -eq 'revoke') { 'SharePoint' } else { 'SharePoint (Sites.Selected and Files.SelectedOperations.Selected; File Picker permission optional)' }
        Write-Host "  1) $sharePointText" -ForegroundColor Yellow
        $azureText = if ($Verb -eq 'revoke') { 'Azure' } else { 'Azure (nine read-only application permissions: Intune, policies, audit logs, reports, directory)' }
        Write-Host "  2) $azureText" -ForegroundColor Yellow
        Write-Host '  3) Back to the main menu' -ForegroundColor Yellow
        switch ("$(Read-Host 'Enter choice (1-3)')".Trim()) {
            '1' { return 'SharePoint' }
            '2' { return 'Azure' }
            '3' { return $null }
            default { Write-Host 'Invalid selection. Enter 1, 2, or 3.' -ForegroundColor Red }
        }
    }
}

function Get-TenantHeader {
    Update-TenantName
    $ctx = if (Get-Module -Name Microsoft.Graph.Authentication) { Get-MgContext } else { $null }
    if ($script:State.TenantId) {
        $name = Get-TenantLabel $script:State.TenantId
        if ($name) { return "$($script:State.TenantId) ($name)" }
        return $script:State.TenantId
    }
    if ($ctx -and $ctx.TenantId) {
        $name = Get-TenantLabel $ctx.TenantId
        $what = if ($name) { "$name, $($ctx.TenantId)" } else { $ctx.TenantId }
        return "(home tenant of the signed-in account: $what)"
    }
    '(home tenant of the signed-in account)'
}

function Format-Heading {
    # Bold and underlined where the terminal supports it; plain text otherwise
    # (Windows PowerShell 5.1 in an old console, or output set to plain text).
    param([string]$Text)
    if ($PSStyle) {
        if ($PSStyle.OutputRendering -eq 'PlainText') { return $Text }
        return "$($PSStyle.Bold)$($PSStyle.Underline)$Text$($PSStyle.Reset)"
    }
    if ($Host.UI.SupportsVirtualTerminal) {
        $esc = [char]27
        return "$esc[1m$esc[4m$Text$esc[0m"
    }
    $Text
}

function Write-MenuTable {
    # Prints the numbered functions and their minimum roles in two columns,
    # with a heading centered over each. Widths come from the items, so the
    # headings stay centered if an item is added or reworded.
    param([object[]]$Items)

    $indent      = '  '
    $gap         = '  '
    $labels      = @($Items | ForEach-Object { "$($_[0])) $($_[1])" })
    $roles       = @($Items | ForEach-Object { "[$($_[2])]" })
    $labelWidth  = ($labels | Measure-Object -Property Length -Maximum).Maximum
    $roleWidth   = ($roles | Measure-Object -Property Length -Maximum).Maximum

    # Center on the plain text; add the formatting afterward, since its
    # escape codes take up no space on screen.
    $center = {
        param([string]$Text, [int]$Width)
        $left  = [Math]::Max(0, [int][Math]::Floor(($Width - $Text.Length) / 2))
        $right = [Math]::Max(0, $Width - $Text.Length - $left)
        (' ' * $left) + (Format-Heading $Text) + (' ' * $right)
    }

    Write-Host ($indent + (& $center 'Select a function' $labelWidth) + $gap + (& $center 'Minimum role required' $roleWidth))
    for ($i = 0; $i -lt $Items.Count; $i++) {
        Write-Host ($indent + $labels[$i].PadRight($labelWidth) + $gap + $roles[$i])
    }
}

function Show-Menu {
    $script:Interactive = $true
    while ($true) {
        Update-CompanyFromAppId
        $notSet = '(not set)'
        Write-Host ''
        Write-Host 'Trustero Microsoft receptor manager' -ForegroundColor Magenta
        Write-Host "  Tenant:   $(Get-TenantHeader)"
        Write-Host "  Company:  $(if ($script:State.CompanyName) { $script:State.CompanyName } else { $notSet })"
        Write-Host "  App ID:   $(if ($script:State.AppId) { $script:State.AppId } else { $notSet })"
        Write-Host "  Site:     $(if ($script:State.SiteUrl) { $script:State.SiteUrl } else { $notSet })"
        Write-Host "  Library:  $(if ($script:State.DriveName) { $script:State.DriveName } else { $notSet })"
        Write-Host "  Folders:  $(if ($script:State.FolderPaths) { $script:State.FolderPaths } else { $notSet })"
        Write-Host ''
        Write-MenuTable -Items @(
            @('1', 'Register Trustero apps (SharePoint, Azure, or both)', 'Global Admin or Privileged Role Admin'),
            @('2', 'Set up app permissions on an existing app (SharePoint or Azure)', 'Global Admin or Privileged Role Admin'),
            @('3', 'Grant the app read access to folders', 'site owner'),
            @('4', 'Find folder grants (read-only)', 'site owner'),
            @('5', 'List the sites and folders the app can access (read-only)', 'site owner of each site'),
            @('6', 'Remove folder grants', 'site owner'),
            @('7', 'Revoke app permissions (SharePoint or Azure)', 'Global Admin or Privileged Role Admin')
        )
        Write-Host '  Q) Quit'
        Write-Host 'At each prompt, press Enter to keep the value in brackets.' -ForegroundColor DarkGray

        $choice = "$(Read-Host 'Choose an option')".Trim()
        $script:Failures = 0
        try {
            switch ($choice) {
                '1' { Invoke-MenuRegister }
                '2' {
                    $svc = Read-PermissionService -Verb 'set up'
                    if (-not $svc) { break }
                    Request-AppId
                    $delegated = $false
                    if ($svc -eq 'SharePoint') {
                        $delegated = Read-YesNo -Prompt 'Also add the delegated Sites.Read.All permission the File Picker uses?' -Default $true
                    }
                    Set-AppGraphPermissions -AppId (Get-StateAppId) -ServiceType $svc -IncludeDelegated:$delegated -ConfirmMismatch
                }
                '3' {
                    Request-FolderInputs
                    Show-Results @(Grant-FolderAccess -AppId (Get-StateAppId) -SiteUrl $script:State.SiteUrl -DriveName $script:State.DriveName -Paths (Get-StatePaths))
                }
                '4' {
                    Request-FolderInputs
                    Show-Results @(Find-FolderGrants -AppId (Get-StateAppId) -SiteUrl $script:State.SiteUrl -DriveName $script:State.DriveName -Paths (Get-StatePaths))
                }
                '5' {
                    Request-AppId
                    $site = ''
                    $scope = ''
                    while ($scope -notin 's', 'a') {
                        $scope = "$(Read-Host 'Scan a [s]ingle site or [a]ll sites (Enter for a single site)')".Trim().ToLowerInvariant()
                        if (-not $scope) { $scope = 's' }

                        if ($scope -eq 'a') {
                            Write-Host ''
                            Write-Host 'WARNING: This scans every SharePoint site your account can access, and every' -ForegroundColor Yellow
                            Write-Host 'library and folder in them. On a large tenant it can take a long time to finish' -ForegroundColor Yellow
                            Write-Host '(possibly an hour or more). It only reads permissions and changes nothing.' -ForegroundColor Yellow
                            if (-not (Read-YesNo -Prompt 'Scan all sites? Answer N to go back' -Default $false)) {
                                $scope = ''
                                continue
                            }
                        }
                        elseif ($scope -ne 's') {
                            Write-Host 'Enter s for a single site or a for all sites.' -ForegroundColor Yellow
                        }
                    }
                    if ($scope -eq 's') {
                        $script:State.SiteUrl = Read-Value -Prompt 'Site URL' -Current $script:State.SiteUrl `
                            -Test { Test-SiteUrl $args[0] } -Problem 'Enter an https URL, e.g. https://yourtenant.sharepoint.com/sites/yoursite.'
                        $site = $script:State.SiteUrl
                    }
                    $library = Read-Value -Prompt 'Library name (Enter with no value for all libraries)' -Current '' -AllowBlank `
                        -Test { $true } -Problem ''

                    $access = @(Get-AppAccessInventory -AppId (Get-StateAppId) -SiteUrl $site -DriveName $library)
                    Show-Results $access

                    $removable = @($access | Where-Object { $_.Scope -ne 'Site' })
                    if ($removable.Count -gt 0 -and (Read-YesNo -Prompt 'Remove any of these library or folder grants? You can choose which ones' -Default $false)) {
                        Show-Results @(Remove-FolderGrants -Rows $removable)
                    }
                }
                '6' {
                    Request-FolderInputs
                    $found = @(Find-FolderGrants -AppId (Get-StateAppId) -SiteUrl $script:State.SiteUrl -DriveName $script:State.DriveName -Paths (Get-StatePaths))
                    if ($found.Count -eq 0) {
                        Write-Host 'Nothing to remove.' -ForegroundColor Cyan
                    }
                    else {
                        Show-Results @(Remove-FolderGrants -Rows $found)
                    }
                }
                '7' {
                    $svc = Read-PermissionService -Verb 'revoke'
                    if (-not $svc) { break }
                    Request-AppId
                    Revoke-AppGraphPermissions -AppId (Get-StateAppId) -ServiceType $svc
                }
                'q' {
                    if ((Get-Module -Name Microsoft.Graph.Authentication) -and (Get-MgContext)) {
                        Disconnect-MgGraph | Out-Null
                        Write-Host 'Disconnected from Microsoft Graph.' -ForegroundColor Cyan
                    }
                    return
                }
                default { Write-Host 'Choose 1 to 7, or Q to quit.' -ForegroundColor Yellow }
            }
        }
        catch {
            Write-Host "Error: $(Get-ErrorText $_)" -ForegroundColor Red
        }
    }
}

#endregion

#region Entry point

if (-not $Action -and $Targets) { $Action = 'RemoveFolderGrants' }

if (-not $Action) {
    Show-Menu
    return
}

if ($TenantId) {
    if (-not (Test-Guid $TenantId)) { throw "TenantId must be a GUID, e.g. 00000000-0000-0000-0000-000000000000." }
    $script:State.TenantId = ([guid]$TenantId).ToString()
}

$usesTargets  = $Action -eq 'RemoveFolderGrants' -and $Targets
$needsAppId   = $Action -in 'SetupAppPermissions', 'GrantFolders', 'FindFolderGrants', 'RevokeAppPermissions', 'ListAppAccess' -or ($Action -eq 'RemoveFolderGrants' -and -not $usesTargets)
$needsFolders = $Action -in 'GrantFolders', 'FindFolderGrants' -or ($Action -eq 'RemoveFolderGrants' -and -not $usesTargets)

if ($Action -eq 'RegisterApp') {
    if (-not $TenantId) { throw "-TenantId is required for -Action RegisterApp, so app registrations are never created in the wrong tenant." }
    if (-not $CompanyName) { throw "-CompanyName is required for -Action RegisterApp." }
    if (-not (Test-CompanyName $CompanyName)) { throw "CompanyName may use letters, digits, spaces, and & . , ' ( ) - only, up to 80 characters." }
    if (-not $Service) { throw "-Service is required for -Action RegisterApp (SharePoint, Azure, or both)." }
    $Service = @($Service | Select-Object -Unique)
    if ($SecretDelivery -eq 'Clipboard' -and $Service.Count -gt 1) {
        throw "-SecretDelivery Clipboard works with one -Service at a time, because the second secret would overwrite the first."
    }
}

# SetupAppPermissions and RevokeAppPermissions default to SharePoint.
$permissionServices = if ($Service) { @($Service | Select-Object -Unique) } else { @('SharePoint') }

if ($needsAppId) {
    if (-not $AppId) { throw "-AppId is required for -Action $Action." }
    if (-not (Test-Guid $AppId)) { throw "AppId must be a GUID, e.g. 70d96320-e711-4e0e-94cf-53e43b557b0a." }
    $AppId = ([guid]$AppId).ToString()
}

if ($needsFolders) {
    if (-not $SiteUrl) { throw "-SiteUrl is required for -Action $Action." }
    if (-not (Test-SiteUrl $SiteUrl)) { throw "SiteUrl must be an absolute https URL, e.g. https://yourtenant.sharepoint.com/sites/yoursite." }
    if ([string]::IsNullOrWhiteSpace($DriveName)) { throw "-DriveName cannot be empty." }
    if (-not $FolderPaths) { throw "-FolderPaths is required for -Action $Action. Use '/' for the library root." }
    $paths = @(ConvertTo-FolderPathList $FolderPaths)
}

switch ($Action) {
    'RegisterApp' {
        foreach ($svc in $Service) {
            Register-TrusteroApp -ServiceType $svc -CompanyName $CompanyName -NewSecret:$NewSecret -SecretDelivery $SecretDelivery `
                -SecretLifetimeMonths $SecretLifetimeMonths
        }
    }
    'SetupAppPermissions' {
        foreach ($svc in $permissionServices) {
            Set-AppGraphPermissions -AppId $AppId -ServiceType $svc -IncludeDelegated:$IncludeDelegated
        }
    }
    'GrantFolders' {
        Grant-FolderAccess -AppId $AppId -SiteUrl $SiteUrl -DriveName $DriveName -Paths $paths
    }
    'FindFolderGrants' {
        Find-FolderGrants -AppId $AppId -SiteUrl $SiteUrl -DriveName $DriveName -Paths $paths
    }
    'RemoveFolderGrants' {
        if ($usesTargets) {
            $rows = @(Select-RemovableRows -Rows $Targets)
            if ($rows.Count -eq 0) {
                Write-Host 'Nothing to remove.' -ForegroundColor Cyan
            }
            else {
                Assert-Targets $rows
                Remove-FolderGrants -Rows $rows
            }
        }
        else {
            $found = @(Find-FolderGrants -AppId $AppId -SiteUrl $SiteUrl -DriveName $DriveName -Paths $paths)
            if ($found.Count -eq 0) { Write-Host 'Nothing to remove.' -ForegroundColor Cyan }
            else { Remove-FolderGrants -Rows $found }
        }
    }
    'RevokeAppPermissions' {
        foreach ($svc in $permissionServices) {
            Revoke-AppGraphPermissions -AppId $AppId -ServiceType $svc
        }
    }
    'ListAppAccess' {
        if ($SiteUrl -and -not (Test-SiteUrl $SiteUrl)) { throw "SiteUrl must be an absolute https URL, e.g. https://yourtenant.sharepoint.com/sites/yoursite." }
        # -DriveName defaults to 'Documents' for the folder actions; here,
        # leaving it out means every library.
        $library = if ($PSBoundParameters.ContainsKey('DriveName')) { $DriveName } else { '' }
        Get-AppAccessInventory -AppId $AppId -SiteUrl $SiteUrl -DriveName $library
    }
}

if ($script:Failures -gt 0) { exit 1 }

#endregion
