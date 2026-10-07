# Entra ID SharePoint Setup

`sharepoint-folder-permissions.ps1` gives an Entra ID application **read-only** access to specific folders in a SharePoint document library, and nothing else. Use it when setting up the Trustero SharePoint receptor, so the receptor can read only the folders it needs instead of the whole site or tenant.

The script:

1. Checks your inputs before signing in.
2. Signs you in to Microsoft Graph (delegated, as you).
3. Finds the SharePoint site and document library.
4. Adds a `read` permission for the application on each folder you list.
5. Prints a results table, then signs you out of Graph.

## Prerequisites

- **PowerShell 7+** (recommended) or Windows PowerShell 5.1.
- **Microsoft Graph PowerShell modules** (v2):
  ```powershell
  Install-Module Microsoft.Graph.Authentication, Microsoft.Graph.Sites, Microsoft.Graph.Files -Scope CurrentUser
  ```
- **An account that can manage the site**, such as a site owner or SharePoint administrator.
- **Consent to these delegated Graph permissions** the first time you sign in (an admin may need to approve them):

  | Permission | Why |
  | --- | --- |
  | `Sites.Read.All` | Find the site and list its document libraries |
  | `Files.ReadWrite.All` | Look up folders and add the folder permission |

  Delegated permissions mean the script can never do more than your account already can.
- **The application (client) ID** of the Entra ID app registration the receptor uses. Find it in the Entra admin center under **App registrations** (or **Enterprise applications**) → the app → **Overview**. The all-zeros ID in the examples below is a placeholder; replace it with the ID from the tenant you're setting up.

## Usage

```powershell
.\sharepoint-folder-permissions.ps1 `
    -SiteUrl "https://contoso.sharepoint.com/sites/Compliance" `
    -AppId "00000000-0000-0000-0000-000000000000" `
    -FolderPaths "Policies, Audit/2026, Security/Evidence"
```

If you leave out a required parameter, the script prompts for it.

### Parameters

| Parameter | Required | Description |
| --- | --- | --- |
| `SiteUrl` | Yes | Full site URL. Must be `https://<tenant>.sharepoint.com/sites/<site>` or `/teams/<site>`. |
| `AppId` | Yes | Application (client) ID of the app registration, as a GUID. |
| `FolderPaths` | Yes | Comma-separated folder paths, relative to the library root. See [Folder paths](#folder-paths). |
| `DriveName` | No | Name of the document library. Defaults to `Documents`, the site's default library (shown as "Documents" or "Shared Documents"). |

### Folder paths

- Paths are relative to the **root of the library**. Don't include the site URL or library name: use `Audit/2026`, not `Shared Documents/Audit/2026`.
- `/` and `\` both work as separators, and leading or trailing slashes are ignored.
- Spaces and special characters such as `#` and `%` are fine: `"#Archive/100% Complete"`.
- Each path must point to a **folder** that already exists. The script doesn't create folders.
- The script rejects these before signing in:
  - empty paths, which would grant access to the whole library
  - `.` or `..` segments
  - characters SharePoint doesn't allow in names: `" * : < > ? |`
- Commas separate paths, so folder names containing a comma can't be used.

## Output

The script prints the site, the library, and then a results table:

```
FolderPath      PermissionId          PermissionRoles PermissionAdded
----------      ------------          --------------- ---------------
Policies        aTowaS50fG1zLnNw...   read                       True
Audit/2026      aTowaS50fG1zLnNw...   read                       True
Securty                                                         False
```

Errors for individual folders are printed in red above the table, with the step that failed ("retrieving folder" or "granting permission on folder"). One failing folder doesn't stop the others.

| Exit code | Meaning |
| --- | --- |
| `0` | Every folder was granted. |
| `1` | Bad input, site or library not found, or at least one folder failed. |

**Keep the results table.** You need the `PermissionId` values to audit or remove access later.

## Checking or removing access

List the permissions on a folder:

```powershell
Connect-MgGraph -Scopes "Sites.Read.All", "Files.ReadWrite.All"
$site  = Get-MgSite -SiteId "contoso.sharepoint.com:/sites/Compliance"
$drive = Get-MgSiteDrive -SiteId $site.Id -All | Where-Object Name -eq "Documents"
$item  = Get-MgDriveItem -DriveId $drive.Id -DriveItemId "root:/Audit/2026"
Get-MgDriveItemPermission -DriveId $drive.Id -DriveItemId $item.Id
```

Remove the app's access to that folder:

```powershell
Remove-MgDriveItemPermission -DriveId $drive.Id -DriveItemId $item.Id -PermissionId "<PermissionId from the results table>"
Disconnect-MgGraph
```

## Troubleshooting

| Message | Likely cause |
| --- | --- |
| `SiteUrl must look like https://<tenant>.sharepoint.com/sites/<site>…` | URL uses `http`, has extra path segments (for example a page or library URL), or isn't a SharePoint Online site. Copy the URL only up to the site name. |
| `AppId must be a GUID…` | Use the **Application (client) ID** from the app registration's Overview page, not the object ID or display name. |
| `Site not found…` | Typo in the URL, or your account can't access the site. |
| `Drive '…' not found…` | Library name is wrong. Use the library's name as shown in the site's **Site contents**. |
| `Error retrieving folder '…'` | Folder doesn't exist at that path, the path includes the library name, or the path points to a file (the message then says `is a file, not a folder`). |
| `Error granting permission on folder '…'` with **403 / accessDenied** | Your account can't manage permissions on the site, or the Graph permissions weren't consented. |
| Other `Error granting permission on folder '…'` errors | Check that `AppId` is the correct app registration for this tenant. |
| `The script '…' cannot be run because the following modules … are not installed` | Install the modules listed under [Prerequisites](#prerequisites). |
