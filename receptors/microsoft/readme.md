# Trustero Microsoft Receptor Manager

`trustero-microsoft-receptor-manager.ps1` sets up and maintains the Microsoft Entra ID app registrations that Trustero's **SharePoint** and **Azure** receptors use, and controls which SharePoint folders the SharePoint receptor can read. It covers the whole lifecycle in one script:

- registering a receptor's app and granting its Microsoft Graph permissions
- granting, finding, listing, and removing the app's access to SharePoint folders
- revoking the app's permissions when a receptor is retired

Run it with no parameters for an interactive menu, or pass `-Action` and its parameters to run one function directly (for automation or repeat work).

## Contents

- [What it does](#what-it-does)
- [Prerequisites](#prerequisites)
- [Running the script](#running-the-script)
- [Parameters](#parameters)
- [How it works](#how-it-works)
- [Teams sites and channels](#teams-sites-and-channels)
- [Exit codes](#exit-codes)
- [Troubleshooting](#troubleshooting)

## What it does

| Menu | `-Action` | What it does | Minimum role |
| --- | --- | --- | --- |
| 1 | `RegisterApp` | Creates (or reuses) one app registration per service, named `Trustero - <Company> - <Service>`, requests Trustero's documented permissions, grants admin consent, configures the File Picker redirect URI (SharePoint), and creates a client secret. | Global Administrator or Privileged Role Administrator |
| 2 | `SetupAppPermissions` | Adds the SharePoint or Azure permission set to an app registration that already exists, and grants admin consent. | Global Administrator or Privileged Role Administrator |
| 3 | `GrantFolders` | Gives the app read access to specific folders (or a whole library) in a SharePoint site. | Site owner |
| 4 | `FindFolderGrants` | Lists the app's permission entries on specific folders. Read-only. | Site owner |
| 5 | `ListAppAccess` | Lists every site, library, and folder the app has been granted, across one site or every site you can access. Read-only. | Site owner of each site scanned |
| 6 | `RemoveFolderGrants` | Removes the app's access to folders or libraries. | Site owner |
| 7 | `RevokeAppPermissions` | Revokes all of a service's permissions from the app (admin consent and the requested permissions). | Global Administrator or Privileged Role Administrator |

Microsoft Graph **application** permissions can only be consented to by a Global Administrator or Privileged Role Administrator. Cloud Application Administrator and Application Administrator can't consent to them, so they can't complete options 1, 2, or 7.

## Prerequisites

- **PowerShell 7.2 or later**, on Windows, macOS, or Linux. Windows PowerShell 5.1 may work but hasn't been tested.
- **Microsoft Graph PowerShell modules.** The script checks for them and tells you which are missing, but doesn't install them:

  ```powershell
  Install-Module Microsoft.Graph.Authentication, Microsoft.Graph.Sites, Microsoft.Graph.Files, Microsoft.Graph.Applications, Microsoft.Graph.Identity.SignIns -Scope CurrentUser
  ```

  Folder functions (3 to 6) need only the first three. App functions (1, 2, and 7) need Authentication, Applications, and Identity.SignIns.
- **The right role** for the function you're running (see the table above).
- **On Windows:** a script downloaded from email, a browser, or Teams is blocked by default. Unblock it once:

  ```powershell
  Unblock-File ./trustero-microsoft-receptor-manager.ps1
  ```
- **On Linux without a browser** (a server, or over SSH): start the script with `-UseDeviceCode`. Copying a client secret to the clipboard needs `xclip` or `wl-clipboard`; without them, the script shows the secret on screen instead.

## Running the script

### Interactive menu

```powershell
./trustero-microsoft-receptor-manager.ps1
```

The menu shows the values it will use (tenant, company, app ID, site, library, and folders) above the list of functions. Each function prompts only for what it needs, and **pressing Enter keeps the value shown in brackets**. Values are remembered until you quit, so you don't retype them between functions.

Once you're signed in, the header shows the tenant's name and default domain, for example `7092249a-... (Assura, Inc.; assurainc.com)`. If the app follows the `Trustero - <Company> - <Service>` naming pattern, **Company** is filled in from the app's name.

Any parameter you pass when starting the script prefills the menu:

```powershell
./trustero-microsoft-receptor-manager.ps1 -TenantId 00000000-0000-0000-0000-000000000000 -AppId 00000000-0000-0000-0000-000000000000
```

### Direct mode

Pass `-Action` to run one function without the menu. The examples use all-zeros placeholders; replace them with real values.

**Register both receptor apps for a client:**

```powershell
./trustero-microsoft-receptor-manager.ps1 -Action RegisterApp -TenantId 00000000-0000-0000-0000-000000000000 `
    -CompanyName 'Fubar, Inc.' -Service SharePoint, Azure
```

**Add the SharePoint permissions (including the File Picker's) to an existing app:**

```powershell
./trustero-microsoft-receptor-manager.ps1 -Action SetupAppPermissions -AppId 00000000-0000-0000-0000-000000000000 `
    -Service SharePoint -IncludeDelegated
```

**Grant folders:**

```powershell
./trustero-microsoft-receptor-manager.ps1 -Action GrantFolders -AppId 00000000-0000-0000-0000-000000000000 `
    -SiteUrl https://contoso.sharepoint.com/sites/Compliance -FolderPaths 'Policies, Audit/2026'
```

**Find grants, preview their removal, then remove them:**

```powershell
$targets = ./trustero-microsoft-receptor-manager.ps1 -Action FindFolderGrants -AppId 00000000-0000-0000-0000-000000000000 `
    -SiteUrl https://contoso.sharepoint.com/sites/Compliance -FolderPaths 'Policies, Audit/2026'
./trustero-microsoft-receptor-manager.ps1 -Action RemoveFolderGrants -Targets $targets -WhatIf
./trustero-microsoft-receptor-manager.ps1 -Action RemoveFolderGrants -Targets $targets
```

**List everything the app can access and save it:**

```powershell
$access = ./trustero-microsoft-receptor-manager.ps1 -Action ListAppAccess -AppId 00000000-0000-0000-0000-000000000000
$access | Export-Csv ./app-access.csv -NoTypeInformation
```

**Revoke the Azure receptor's permissions:**

```powershell
./trustero-microsoft-receptor-manager.ps1 -Action RevokeAppPermissions -AppId 00000000-0000-0000-0000-000000000000 -Service Azure
```

Run the script in the same PowerShell window when you chain actions (such as finding and then removing). The sign-in is kept in memory for that window only.

For full built-in help: `Get-Help ./trustero-microsoft-receptor-manager.ps1 -Full`

## Parameters

| Parameter | Used by | Description |
| --- | --- | --- |
| `-Action` | All | The function to run. Omit it for the menu. |
| `-TenantId` | All | Directory (tenant) ID to sign in to, as a GUID. **Required for `RegisterApp`**, so apps are never created in the wrong tenant. Otherwise optional; without it, you sign in to your account's home tenant. |
| `-CompanyName` | `RegisterApp` | Company name used in the app name. Letters, digits, spaces, and `& . , ' ( ) -` only, up to 80 characters. |
| `-Service` | `RegisterApp`, `SetupAppPermissions`, `RevokeAppPermissions` | `SharePoint`, `Azure`, or both. Setup and revoke default to `SharePoint`. |
| `-NewSecret` | `RegisterApp` | Create a new client secret when the app already exists. A new app, or an existing app with no secrets, always gets one. |
| `-SecretDelivery` | `RegisterApp` | `Console` (default) shows the secret on screen once. `Clipboard` copies it instead, and works with one `-Service` at a time. |
| `-SecretLifetimeMonths` | `RegisterApp` | Client secret lifetime, 1 to 24 months. Defaults to 12. |
| `-IncludeDelegated` | `SetupAppPermissions` | With SharePoint, also add the File Picker's delegated `Sites.Read.All`. (The menu asks, defaulting to yes.) |
| `-AppId` | All except `RegisterApp` | Application (client) ID of the app registration, as a GUID. |
| `-SiteUrl` | Folder functions | Site URL, for example `https://contoso.sharepoint.com/sites/Compliance`. Optional for `ListAppAccess` (without it, every site you can access is scanned). |
| `-DriveName` | Folder functions | Library name as SharePoint displays it. Defaults to `Documents`. For `ListAppAccess`, leaving it out scans every library. |
| `-FolderPaths` | Folder functions | Folder paths inside the library, as an array (`'A','A/B'`) or one comma-separated string (`'A, A/B'`). Use `/` for the whole library. |
| `-Targets` | `RemoveFolderGrants` | The output of `FindFolderGrants` or `ListAppAccess`. |
| `-ResourceUnitsPerMinute` | `ListAppAccess` | SharePoint's per-minute request budget for the tenant. Defaults to 1250 (tenants with up to 1,000 licenses). Use 2500 for 1,001 to 5,000 licenses. |
| `-UseDeviceCode` | All | Sign in with a code entered on another device instead of a browser window. |
| `-WhatIf` | All that change something | Describe the changes without making them. |
| `-Confirm:$false` | `RemoveFolderGrants`, `RevokeAppPermissions` | Skip the typed confirmation, for unattended runs. |

### Folder paths

- Paths are relative to the **root of the library**. Use `Audit/2026`, not `Shared Documents/Audit/2026`.
- `/` and `\` both work as separators; leading and trailing slashes are ignored.
- Spaces and characters such as `#`, `%`, and `&` are fine.
- Commas separate paths, so a folder name containing a comma can't be used.
- `.` and `..` segments are rejected.

## How it works

### Signing in

The script signs in to Microsoft Graph as **you** (delegated permissions), so it can never do more than your account can. It uses two separate sign-ins, each asking only for what its functions need:

| Functions | Delegated permissions requested |
| --- | --- |
| Folder functions (3 to 6) | `Sites.ReadWrite.All`, `Files.ReadWrite.All`, `Sites.FullControl.All`, `User.Read` |
| App functions (1, 2, and 7) | `Application.ReadWrite.All`, `AppRoleAssignment.ReadWrite.All`, `DelegatedPermissionGrant.ReadWrite.All`, `User.Read` |

`Sites.FullControl.All` is needed because adding or removing an application's permission on a folder is a permission-management operation; without it, the request fails with 403. `User.Read` lets the script read the tenant's name.

Switching between folder and app functions signs you in again, so a site owner is never asked to approve directory permissions. The sign-in is kept **in memory for the current PowerShell window only**; nothing is written to disk, and closing the window signs you out. Quitting the menu (`Q`) also signs you out.

After each sign-in, the script prints the account and tenant it signed in to. Check it before continuing, especially when you work in several clients' tenants.

### Registering apps (option 1, `RegisterApp`)

Each service gets **its own single-tenant app registration**, named `Trustero - <Company> - <Service>`. Keeping them separate means the Azure app's broad directory read access is never shared with the SharePoint integration.

| Service | Application permissions | Delegated permissions |
| --- | --- | --- |
| SharePoint | `Sites.Selected`, `Files.SelectedOperations.Selected` | `Sites.Read.All` (for the File Picker) |
| Azure | `DeviceManagementManagedDevices.Read.All`, `DeviceManagementConfiguration.Read.All`, `Policy.Read.All`, `AuditLog.Read.All`, `Reports.Read.All`, `Domain.Read.All`, `User.Read.All`, `Directory.Read.All`, `Group.Read.All` | None |

For each service, the script:

1. Creates the app registration, or **reuses** one with the same name (the menu asks first). If more than one app has that name, it stops rather than guess.
2. Adds the permissions above to the app's requested permissions, keeping any it already has.
3. Creates the enterprise application (service principal) if needed, retrying for a few seconds while a new app replicates.
4. Grants admin consent: application permissions as app role assignments, and delegated permissions as one tenant-wide grant.
5. For SharePoint, adds Trustero's File Picker redirect URI (`https://app.trustero.com`) to the app's single-page application settings.
6. Creates a **client secret last**, so a secret is never created for an app whose setup failed partway.

**The client secret** expires after 12 months by default (`-SecretLifetimeMonths`). It's shown **once**: on screen, or copied to the clipboard (the menu's default), after which the menu clears the clipboard when you press Enter. It never appears in the summary or in the script's output objects. Save it in your password manager immediately; it can't be retrieved later. If clipboard copying fails, the script shows the secret on screen instead, so it's never lost.

Give Trustero the **Tenant ID**, **Client ID**, and **Client Secret** for each service.

The script **never turns on implicit grant** (the older sign-in method that returns tokens in the browser's address bar). Trustero's SharePoint picker reads SharePoint through Trustero's servers using the app registration, and doesn't need it. If an existing app has it on, the script warns you and explains how to turn it off.

### Setting up permissions on an existing app (option 2, `SetupAppPermissions`)

Adds the SharePoint or Azure permission set from the table above to an app that already exists, then grants admin consent. Use it for apps registered by hand or with older scripts.

For SharePoint, the menu asks whether to include the File Picker's delegated `Sites.Read.All` (default: yes); in direct mode, add `-IncludeDelegated`. If the app's name says it belongs to the other service (for example, adding Azure permissions to `Trustero - Contoso - SharePoint`), the script warns you, and the menu asks before continuing.

### Granting folder access (option 3, `GrantFolders`)

For each folder, the script adds a **read** permission for the app, the same thing an app with `Sites.Selected` and `Files.SelectedOperations.Selected` needs to read that folder and everything under it.

- A folder that already grants the app access is reported as `AlreadyGranted` and left alone.
- A path that points to a file is rejected.
- `/` grants the whole library.
- Adding a grant gives the folder its own permissions (it stops inheriting from its parent). Removing the grant later **doesn't restore inheritance**; see [Removing folder grants](#removing-folder-grants-option-6-removefoldergrants).

### Finding grants (option 4, `FindFolderGrants`)

Lists the app's permission entries on the folders you name, with their roles and permission IDs. It's read-only. In direct mode, capture the output (`$targets = ...`) and pass it to `RemoveFolderGrants`.

### Listing everything the app can access (option 5, `ListAppAccess`)

Scans one site, or every site you can access, and lists each grant once, on the place it was made:

- **Site**: access to a whole site (these scripts never create these, but another tool might)
- **Library**: access to a whole library
- **Folder**: access to a folder

Folders that only inherit a grant from a folder above are not listed again. Grants on individual files are not checked.

Things to know:

- **Only sites you can access are scanned.** Microsoft Graph can't list every site in the tenant for a signed-in user, so the script finds sites through Microsoft Search. The menu warns you and asks you to confirm before scanning all sites.
- **Site-level grants can only be read by a site owner.** Sites where you aren't one are reported as incomplete.
- **Large libraries take time.** The script reads every item in each library to find its folders, then checks each folder's permissions. Progress shows items read, folders found, folders checked, and the current pace.
- **It paces itself to stay under Microsoft's rate limit.** SharePoint limits each app's requests per minute, and permission checks are expensive. The script starts at about 70% of the limit, slows down if it's throttled anyway, and learns a pace it can sustain. Expect roughly 145 folders a minute in a tenant with up to 1,000 licenses. For larger tenants, pass `-ResourceUnitsPerMinute 2500`. The summary reports how often the scan was throttled.
- In the menu, after listing, you can choose grants to remove.

### Removing folder grants (option 6, `RemoveFolderGrants`)

The script lists the grants it found and lets you pick some (`1,3`) or all (`A`). It then shows a **destructive-action warning** and requires you to type **`REMOVE`** exactly. Anything else, including Enter, cancels without changes.

- The app loses access immediately.
- **Removing a grant doesn't restore permission inheritance.** If the folder inherited its permissions before it was granted, open it in SharePoint and use **Manage access** > **Advanced settings** > **Delete unique permissions**. Only do this if the folder had no deliberate permissions of its own.
- Site-level grants (from `ListAppAccess`) are skipped; this function removes library and folder grants only.
- `-WhatIf` lists what would be removed; `-Confirm:$false` removes everything passed to it without asking.

### Revoking app permissions (option 7, `RevokeAppPermissions`)

Revokes **all** of a service's permissions from the app, both the admin consent and the requested permissions, so the two always match:

- **SharePoint:** `Sites.Selected`, `Files.SelectedOperations.Selected`, and the File Picker's tenant-wide `Sites.Read.All`
- **Azure:** all nine application permissions

It shows a destructive-action warning and requires you to type **`REVOKE`** exactly.

- The receptor stops working once the app's current access tokens expire, usually within **60 to 90 minutes**.
- Folder grants aren't removed; use option 6 for those.
- Consent that individual users granted for themselves is a separate grant and isn't changed.
- Restoring access means running option 2 again.

## Teams sites and channels

Every Teams team has a SharePoint site behind it, and the script works with it like any other site. What differs is where channel files live:

| Channel type | Where its files are | What to give the script |
| --- | --- | --- |
| Standard | A folder named after the channel, in the **team's** site, in its Documents library | The team's site URL, with the channel name as the folder path (for example `/General`) |
| Private or shared | Its **own** site (usually `TeamName-ChannelName`), in that site's Documents library | The channel site's URL |

- Granting the team site's whole Documents library (`/`) covers every standard channel, but **no private or shared channels**. Those need grants on their own sites.
- On a private or shared channel's site, the site owners are the **channel's** owners. A team owner isn't automatically one.
- Option 5 only finds channel sites you're a member of.
- Renaming a channel doesn't break a grant (grants are tied to the folder's ID), but the folder path you type may change. Don't rename, move, or delete channel folders in SharePoint; Teams depends on them.

## Exit codes

In direct mode, the script ends with exit code `1` when at least one step failed or couldn't be completed (for example, a folder that couldn't be granted, or a site that couldn't be fully scanned), and `0` otherwise. Check it with `$LASTEXITCODE` after the script finishes.

Bad input (a missing parameter or a malformed ID) stops the script with an error before it signs in or changes anything. Run with `pwsh -File`, that also gives exit code `1`.

The menu doesn't set an exit code; it reports each result on screen.

## Troubleshooting

Graph errors are shown with Microsoft's own code and message in brackets, for example `[accessDenied] Access denied`. Use that code to find the matching row below.

### Starting the script

| Message | Cause and fix |
| --- | --- |
| `... cannot be loaded. The file ... is not digitally signed.` | Windows blocked a downloaded script. Run `Unblock-File ./trustero-microsoft-receptor-manager.ps1` once. |
| `PowerShell module <name> is not installed. Install it with: ...` | Run the `Install-Module` command shown, or the one under [Prerequisites](#prerequisites). |
| `A parameter cannot be found that matches parameter name '<name>'.` | The parameter name is misspelled (for example `-SitUrl`). PowerShell accepts shortened names only if they match the start of a real name. See [Parameters](#parameters). |
| `Cannot validate argument on parameter 'Action'...` | `-Action` must be one of the names in [What it does](#what-it-does). Press Tab after `-Action ` to cycle through them. |

### Signing in

| Message | Cause and fix |
| --- | --- |
| "Need admin approval" page, or `AADSTS65001` or `AADSTS90094` | Your account can't approve the permissions the script requests. An administrator must approve them for the "Microsoft Graph Command Line Tools" app, or sign in with an account that can. |
| `AADSTS50020: User account ... does not exist in tenant` | You're signing in to a tenant your account isn't a member or guest of. Check the Tenant ID, or sign in with an account from that tenant. |
| The script signed in to the wrong tenant | Leaving Tenant ID blank uses your account's home tenant. Check the "Signed in to Microsoft Graph as ..." line and the header, then enter the client's Tenant ID. |
| No browser window opens, or you're on a server or SSH session | Start the script with `-UseDeviceCode`, then enter the code it shows at the link it gives, on any device. |
| `WARNING: Failed to clear the persisted MSAL token cache during Disconnect-MgGraph` | A Microsoft Graph PowerShell issue when signing out, left by older versions of this script, which saved the sign-in to disk. It's harmless. This version keeps the sign-in in memory only. To remove the old saved sign-in, close all PowerShell windows and delete the `.mg` folder in your home folder. |

### Input checks

| Message | Cause and fix |
| --- | --- |
| `TenantId must be a GUID ...` or `AppId must be a GUID ...` | Use the ID in GUID form. For an app, use the **Application (client) ID** from the app registration's **Overview** page, not its Object ID or display name. |
| `-TenantId is required for -Action RegisterApp ...` | Registration always needs an explicit tenant, so apps are never created in the wrong one. |
| `CompanyName may use letters, digits, spaces, and & . , ' ( ) - only ...` | Remove other characters, or shorten the name to 80 characters or fewer. |
| `SiteUrl must be an absolute https URL ...` | Copy the site URL only up to the site's name, for example `https://contoso.sharepoint.com/sites/Compliance`, not a page or library URL. |
| `Folder path '...' contains a '.' or '..' segment ...` | Give the path from the library root without `.` or `..`. |
| `FolderPaths is empty ...` | Pass at least one folder path, or `/` for the whole library. |
| `-SecretDelivery Clipboard works with one -Service at a time ...` | Register one service at a time, or use `-SecretDelivery Console`. |
| `Each target needs a non-empty DriveId ...` or `-Targets is empty ...` | Pass the output of `FindFolderGrants` or `ListAppAccess` to `-Targets`, captured in the same PowerShell window. |

### Registering apps and managing permissions (options 1, 2, and 7)

| Message | Cause and fix |
| --- | --- |
| `Failed to grant admin consent for <permission> ... need a Global Administrator or Privileged Role Administrator.` | Your account can't consent to Microsoft Graph application permissions. Sign in as a Global Administrator or Privileged Role Administrator, then run option 2 to finish (the app and its other settings are kept). |
| `[Authorization_RequestDenied] Insufficient privileges to complete the operation.` when creating an app | Your tenant doesn't let your role create app registrations. A Global Administrator, Application Administrator, or Cloud Application Administrator can. |
| `<n> app registrations are named 'Trustero - ...' in this tenant.` | Delete or rename the extra apps in Entra ID, so the script updates the right one. |
| `No app registration with Application (client) ID <id> in this tenant.` | The App ID is wrong, you're signed in to a different tenant, or the app is registered in another tenant. Check the ID on the app's **Overview** page, and the tenant in the sign-in line. |
| `No app registration for <id> in this tenant (it may be registered in another tenant) ...` | Revoke only removed the consent in your tenant, because the app's registration lives elsewhere. That's expected for apps owned by another organization. |
| `Microsoft Graph application permission '<name>' is not available in this tenant.` | Microsoft hasn't made that permission available in this tenant's cloud (for example, some government clouds). Check with Trustero. |
| `'Trustero - ... - SharePoint' looks like the SharePoint app ...` (or Azure) | You chose the other service's permissions for this app. Usually you picked the wrong app or service; check before continuing. |
| `The older, less secure sign-in method (implicit grant) is turned on ...` | The app was set up by an older script. Trustero doesn't need it. In Entra ID, open the app, go to **Authentication**, and clear **Access tokens** and **ID tokens** under implicit grant. |
| `Could not copy the secret to the clipboard ... Showing it here instead.` | No clipboard is available (common on Linux and over SSH). Copy the secret from the screen. |
| Lost a client secret, or it expired | Secrets can't be retrieved. Run option 1 again, reuse the app, and answer yes to a new secret (or use `-NewSecret`), then give Trustero the new one. Delete the old secret in Entra ID under **Certificates & secrets**. |
| The receptor still works after revoking | Access tokens it already has stay valid until they expire, usually within 60 to 90 minutes. |

### Folder functions (options 3, 4, and 6)

| Message | Cause and fix |
| --- | --- |
| `Site not found for '<url>' ...` | The URL is mistyped, or your account can't access the site. Open it in a browser with the same account to check. |
| `Library '<name>' not found on <url>. Libraries on this site: ...` | Use the library's name exactly as SharePoint displays it; the message lists the names. The default library is **Documents**, even though its web address says `Shared Documents`. The name selects an existing library; it can't create or rename one. |
| `Could not read '<path>': [itemNotFound] ...` | The folder doesn't exist at that path. Check that the path starts at the library root and doesn't include the library name. For a Teams channel, check whether it's a private or shared channel, which has its own site. |
| `'<path>' is a file, not a folder.` | Give the folder that contains the file. |
| `Failed to grant '<path>': [accessDenied] ...` or `Failed to remove ...: [accessDenied] ...` | You aren't an owner of this site (for a private or shared channel, an owner of the **channel**), or the `Sites.FullControl.All` permission wasn't approved when you signed in. |
| `No permission for app <id> found on '<path>'.` | That folder doesn't grant this app access, or the App ID or tenant is wrong. A grant on a folder above this one also covers it, but is reported on that folder. Use option 5 to see where the app's grants actually are. |
| `Permission <id> was created on '<path>', but Graph reports grantee '...'` | The grant was created but Microsoft returned a different app. Check the App ID, then confirm with option 4. |
| `<n> permission(s) NOT removed. The app still has access through those entries.` | See the warning above it for each failure (usually `accessDenied`). |
| `<n> site-level grant(s) skipped ...` | Option 6 removes library and folder grants only. Site-level grants have to be removed separately. |
| The folder still has its own permissions after removing the grant | Expected; see [Removing folder grants](#removing-folder-grants-option-6-removefoldergrants). |

### Listing everything the app can access (option 5)

| Message | Cause and fix |
| --- | --- |
| `SharePoint site search failed ...` | Microsoft Search couldn't list sites for your account. Scan one site at a time instead. |
| `Microsoft Search could not list sites, trying the sites search endpoint instead ...` | Informational: the script switched to a second way of finding sites. |
| `Could not read site-level grants on <url> (this needs a site owner) ...` | You aren't an owner of that site, so its site-level grants weren't checked. Its libraries and folders may still have been scanned. |
| `Could not list libraries on <url> ...` | Often a recently deleted site that search still knows about. Otherwise, you don't have access to the site. |
| `Could not read permissions on <n> folder(s) ...` | Some folders couldn't be read, usually because of permissions or repeated throttling. The summary marks the list as possibly incomplete; scan that site again. |
| The progress bar shows `Pausing <n> second(s) for Microsoft's rate limit` | Microsoft is throttling the requests. The script waits as long as Microsoft asks, then continues more slowly. A few pauses early in a scan are normal. |
| The scan seems frozen | Check the progress bar's counts. If items read or folders checked are still rising, it's working; large libraries take a long time. If nothing changes for several minutes, stop with Ctrl+C (the scan only reads, so nothing is changed) and scan one site at a time. |
| The scan is very slow | It can't go faster than Microsoft's limit for the tenant. For a tenant with more than 1,000 licenses, use `-ResourceUnitsPerMinute 2500`. Otherwise, scan only the sites you need, or one library (`-DriveName`). |
| A site you expected wasn't scanned | Only sites you can access are found, and a site created in the last few minutes may not be in search yet. Scan it by URL. |

### Display

| Symptom | Cause and fix |
| --- | --- |
| Odd characters such as `[1m[4m` around the menu headings | The console can't display formatting. Use PowerShell 7 in Windows Terminal, macOS Terminal, or a Linux terminal. |
| Company stays "(not set)" | It's only filled in when the app's name follows the `Trustero - <Company> - <Service>` pattern, and once the script has seen the name, after option 2 or 7, or after a folder function finds a grant. Type it yourself in option 1 if needed. |
| The tenant's name isn't shown | It appears once you've signed in to that tenant during this session. |
