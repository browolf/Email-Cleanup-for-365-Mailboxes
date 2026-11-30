# Microsoft 365 Email Cleanup App

A Windows PowerShell/WPF application that allows a signed-in Microsoft 365 user to find old messages in their own mailbox and move selected messages to **Deleted Items**.

The application uses delegated Microsoft Graph access. It does not contain a tenant ID, application ID, client secret, certificate, username, password, or access token.

## Features

- Interactive Microsoft 365 sign-in
- Searches the signed-in user's mailbox by message age
- Displays matching messages before any action is taken
- Supports selecting individual messages or all displayed results
- Moves selected messages to Deleted Items
- Excludes configurable folders from searches
- Uses Microsoft Graph JSON batching, with configurable retry behaviour
- Keeps deployment settings in a separate JSON file

## Repository files

| File | Purpose |
| --- | --- |
| `launcher.bat` | Recommended Windows launcher; checks prerequisites and starts the application |
| `EmailCleanupApp.ps1` | PowerShell 7 WPF application |
| `EmailCleanupApp.config.json` | Application, search, folder, and retry settings |
| `README.md` | Installation and Microsoft 365 configuration instructions |

## Requirements

### Client computer

- Windows 10 or Windows 11
- PowerShell 7 (`pwsh.exe`)
- Internet access to Microsoft 365 sign-in and Microsoft Graph endpoints
- A Microsoft 365 account with an Exchange Online mailbox
- Permission to run PowerShell scripts
- Microsoft Graph PowerShell modules:
  - `Microsoft.Graph.Authentication`
  - `Microsoft.Graph.Mail`

The WPF interface requires Windows and will not run on Linux or macOS.

### Microsoft 365 tenant

The tenant must permit the user to authenticate to Microsoft Graph PowerShell and grant, or have been granted, the delegated Microsoft Graph permission:

```text
Mail.ReadWrite
```

`Mail.ReadWrite` allows the application to create, read, update, and delete mail in the **signed-in user's mailbox**. This application does not request application permissions and cannot silently process every mailbox in the tenant.

## Microsoft 365 and Entra configuration

### Authentication model

The script connects with:

```powershell
Connect-MgGraph -Scopes 'Mail.ReadWrite' -ContextScope Process
```

This is delegated interactive authentication. Access is performed as the signed-in user and is limited by that user's mailbox access.

No custom Entra app registration is required for the supplied version. Microsoft Graph PowerShell uses its Microsoft-managed client application for interactive authentication.

### Option 1: User consent is allowed

If the tenant permits user consent for `Mail.ReadWrite`, no preliminary administrator action is normally required.

On first use:

1. Start the application.
2. Select **Connect**.
3. Sign in with a Microsoft 365 account.
4. Review the requested permission.
5. Accept the consent prompt.

Whether users are allowed to provide consent is controlled by the tenant's Entra consent settings and consent policies.

### Option 2: Administrator consent is required

Many organisations disable or restrict user consent. In that case, the sign-in may report that administrator approval is required.

A Microsoft 365/Entra administrator should:

1. Sign in to the **Microsoft Entra admin center**.
2. Open **Identity > Applications > Enterprise applications**.
3. Find the Microsoft Graph PowerShell enterprise application created or used by the sign-in attempt. It may appear as **Microsoft Graph Command Line Tools**.
4. Review its requested delegated permissions.
5. Grant tenant-wide administrator consent for only:

   ```text
   Mail.ReadWrite
   ```

6. If the application should only be available to approved staff, configure assignment under **Properties** and **Users and groups**, then enable **Assignment required** where appropriate.

Do not add `Mail.ReadWrite.All` as an application permission. The supplied script does not use app-only authentication and does not need a client secret or certificate.

### Conditional Access considerations

Normal Entra Conditional Access policies still apply. Depending on the tenant, users may be required to:

- Complete multifactor authentication
- Use a compliant or Entra-joined device
- Sign in from an approved network or location
- Satisfy sign-in risk controls

If authentication is blocked, review the user's Entra sign-in log before changing the script.

### Exchange Online considerations

The user must have:

- An active Exchange Online mailbox
- Access to their mailbox through Microsoft Graph
- Sufficient mailbox quota to continue moving messages

Retention policies, retention labels, Litigation Hold, eDiscovery holds, and single-item recovery can preserve mailbox data after the user moves a message to Deleted Items. This tool is not a Purview retention or records-management bypass.

## Installing the prerequisites

### 1. Install PowerShell 7

Install PowerShell 7 from Microsoft:

https://learn.microsoft.com/powershell/scripting/install/installing-powershell-on-windows

Confirm installation:

```powershell
pwsh.exe --version
```

### 2. Install the Microsoft Graph modules

Open PowerShell 7 and run:

```powershell
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
Install-Module Microsoft.Graph.Mail -Scope CurrentUser
```

If prompted to trust PowerShell Gallery, review the prompt and approve it if permitted by your organisation.

To update existing installations:

```powershell
Update-Module Microsoft.Graph.Authentication
Update-Module Microsoft.Graph.Mail
```

### 3. Download the repository

Clone the repository:

```powershell
git clone https://github.com/YOUR-USERNAME/YOUR-REPOSITORY.git
Set-Location .\YOUR-REPOSITORY
```

Alternatively, download the repository as a ZIP and extract it. Keep the script and JSON configuration file in the same folder.

## Configuration

Edit `EmailCleanupApp.config.json` before deployment.

```json
{
  "Application": {
    "Title": "Email Cleanup",
    "Subtitle": "Find old messages in your Microsoft 365 mailbox",
    "WindowWidth": 1180,
    "WindowHeight": 720,
    "MinimumWindowWidth": 900,
    "MinimumWindowHeight": 560
  },
  "Graph": {
    "Scopes": [
      "Mail.ReadWrite"
    ]
  },
  "Search": {
    "DefaultAgeOptionIndex": 5,
    "AgeOptions": [
      { "Label": "6 months", "Months": 6 },
      { "Label": "1 year", "Months": 12 },
      { "Label": "2 years", "Months": 24 },
      { "Label": "3 years", "Months": 36 },
      { "Label": "5 years", "Months": 60 },
      { "Label": "7 years", "Months": 84 }
    ],
    "ExcludedWellKnownFolders": [
      "deleteditems",
      "drafts"
    ]
  },
  "Move": {
    "DestinationFolder": "deleteditems",
    "BatchSize": 20,
    "MaximumRetries": 5,
    "MaximumRetryDelaySeconds": 30
  }
}
```

### Configuration reference

| Setting | Description |
| --- | --- |
| `Application.Title` | Window and application title |
| `Application.Subtitle` | Subtitle displayed in the interface |
| `Application.WindowWidth` | Initial window width |
| `Application.WindowHeight` | Initial window height |
| `Application.MinimumWindowWidth` | Minimum allowed window width |
| `Application.MinimumWindowHeight` | Minimum allowed window height |
| `Graph.Scopes` | Delegated Graph scopes requested during sign-in |
| `Search.DefaultAgeOptionIndex` | Zero-based index of the initially selected age option |
| `Search.AgeOptions` | Labels and age thresholds, in months |
| `Search.ExcludedWellKnownFolders` | Well-known Graph folders excluded from searches |
| `Move.DestinationFolder` | Well-known destination folder for selected messages |
| `Move.BatchSize` | Messages per Graph batch; the script clamps this to a maximum of 20 |
| `Move.MaximumRetries` | Maximum retry attempts for retryable Graph responses |
| `Move.MaximumRetryDelaySeconds` | Maximum exponential backoff delay |

For public deployments, do not add tenant IDs, credentials, secrets, access tokens, or private URLs to the JSON file.

## Using the launcher (recommended)

For Windows users, `launcher.bat` is the easiest way to start the application. It contains no organisation-specific server names, network shares, tenant IDs, or deployment paths.

Keep these three files together in the same folder:

```text
launcher.bat
EmailCleanupApp.ps1
EmailCleanupApp.config.json
```

The launcher uses its own folder (`%~dp0`) as the application location. A cloned or extracted repository can therefore be run from any normal local folder without editing the batch file.

### What the launcher does

When `launcher.bat` is opened, it:

1. Checks whether PowerShell 7 (`pwsh.exe`) is available.
2. If PowerShell 7 is missing, checks for WinGet and attempts to install `Microsoft.PowerShell`.
3. Confirms that `EmailCleanupApp.ps1` exists beside the launcher.
4. Confirms that `EmailCleanupApp.config.json` exists beside the launcher.
5. Checks for `Microsoft.Graph.Authentication` and `Microsoft.Graph.Mail`.
6. Installs missing Graph modules from PowerShell Gallery for the current user.
7. Starts the application in PowerShell 7 using STA mode.
8. Passes the JSON file to the script using `-ConfigPath`.

The launcher runs the equivalent of:

```powershell
pwsh.exe -NoLogo -NoProfile -STA -ExecutionPolicy Bypass -File .\EmailCleanupApp.ps1 -ConfigPath .\EmailCleanupApp.config.json
```

### First run

1. Download or clone the repository.
2. Keep the three application files in the same folder.
3. Double-click `launcher.bat`.
4. If PowerShell 7 is missing, allow its installation where permitted.
5. Allow any missing Microsoft Graph modules to install for the current user.
6. When Email Cleanup opens, connect and complete the Microsoft 365 sign-in.

The first run can take longer because prerequisites may need to be installed. Subsequent launches normally just check the prerequisites and start the application.

### WinGet and administrator rights

WinGet is required by the launcher only when PowerShell 7 is not already installed. If neither PowerShell 7 nor WinGet is available, the launcher stops and asks the user to install PowerShell 7 manually.

Normal application use does not deliberately require administrator rights. Graph modules use `-Scope CurrentUser`. Installing PowerShell 7 through WinGet may cause a Windows elevation prompt depending on the device and its management policies.

### Managed devices and execution policy

PowerShell 7 and the Graph modules can be deployed in advance using Intune, Group Policy, Configuration Manager, or another software-management platform. The launcher detects existing installations rather than deliberately reinstalling them.

The launcher's `-ExecutionPolicy Bypass` applies only to the processes it starts. It does not permanently change the computer's PowerShell execution policy. Organisations that require signed scripts should code-sign `EmailCleanupApp.ps1` and adjust the launcher to follow their approved execution policy.

### Portable design

The launcher does not use a network share or copy the application into an organisation-specific folder. It runs directly from the folder containing the repository files, making it suitable for publication on GitHub.

## Running the application

The recommended Windows method is to double-click `launcher.bat`.

To start the script manually instead:

```powershell
pwsh.exe -NoProfile -STA -File .\EmailCleanupApp.ps1
```

To use a configuration file in another location:

```powershell
pwsh.exe -NoProfile -STA -File .\EmailCleanupApp.ps1 `
    -ConfigPath 'C:\ProgramData\EmailCleanupApp\EmailCleanupApp.config.json'
```

The script restarts itself in an STA PowerShell process when required because WPF needs a single-threaded apartment.

## Typical workflow

1. Start the application.
2. Connect and complete Microsoft 365 sign-in.
3. Select an email age.
4. Search the mailbox.
5. Review the returned messages carefully.
6. Select the messages to remove.
7. Move them to Deleted Items.
8. Empty Deleted Items separately only if appropriate for the organisation's retention requirements.

## Security and privacy

- Authentication is handled by Microsoft Entra ID.
- The repository contains no credentials or tenant-specific information.
- Authentication is scoped to the current PowerShell process.
- The application requests delegated `Mail.ReadWrite` access.
- Users should review results before moving messages.
- Do not commit Graph tokens, exported sign-in data, mailbox content, logs containing message details, or customised configuration containing private information.
- Review third-party code before granting Microsoft Graph permissions.

## Troubleshooting

### Running scripts is disabled

For a one-time launch without changing the machine-wide policy:

```powershell
pwsh.exe -NoProfile -ExecutionPolicy Bypass -STA -File .\EmailCleanupApp.ps1
```

In managed environments, prefer a signed script and an approved execution policy rather than permanently setting `Unrestricted` or `Bypass`.

### A required Microsoft Graph module is missing

Run in PowerShell 7:

```powershell
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
Install-Module Microsoft.Graph.Mail -Scope CurrentUser
```

### Administrator approval is required

The tenant's user-consent policy is blocking `Mail.ReadWrite`. Ask an Entra administrator to review the enterprise application and grant delegated administrator consent if the tool is approved.

### The connection does not include Mail.ReadWrite

Disconnect any existing Graph session and reconnect:

```powershell
Disconnect-MgGraph
Connect-MgGraph -Scopes 'Mail.ReadWrite' -ContextScope Process
```

Then close the test session and start the application again.

### Sign-in succeeds but mailbox search fails

Check:

- The account has an Exchange Online mailbox
- The signed-in identity is the intended account
- Conditional Access did not partially interrupt authentication
- The `Microsoft.Graph.Mail` module is current
- Exchange Online or Microsoft Graph service health
- Entra sign-in logs for the user and enterprise application

### Configuration file not found

Keep `EmailCleanupApp.config.json` next to `EmailCleanupApp.ps1`, or supply its full path with `-ConfigPath`.

### Invalid configuration

Validate the JSON in PowerShell:

```powershell
Get-Content .\EmailCleanupApp.config.json -Raw | ConvertFrom-Json
```

## Uninstalling or revoking access

To remove the local application, delete its repository folder and optionally uninstall its modules:

```powershell
Uninstall-Module Microsoft.Graph.Mail -AllVersions
Uninstall-Module Microsoft.Graph.Authentication -AllVersions
```

Only uninstall shared Graph modules if no other scripts require them.

A user can review or revoke consent through their Microsoft account application permissions where permitted. A tenant administrator can review or remove the enterprise application or its permission grant in the Microsoft Entra admin center.

## Important limitations

- The application is intended for interactive use by the mailbox owner.
- It does not process mailboxes tenant-wide.
- It does not permanently purge messages from Exchange recoverable storage.
- It does not override Microsoft Purview retention, labels, or legal holds.
- Results and move operations remain subject to Microsoft Graph throttling.
- Shared and delegated mailboxes are not an explicit feature of this version.

## Microsoft documentation

- [Connect-MgGraph](https://learn.microsoft.com/powershell/module/microsoft.graph.authentication/connect-mggraph)
- [Install the Microsoft Graph PowerShell SDK](https://learn.microsoft.com/powershell/microsoftgraph/installation)
- [Microsoft Graph mail permissions](https://learn.microsoft.com/graph/permissions-reference#mail-permissions)
- [Configure user consent in Microsoft Entra ID](https://learn.microsoft.com/entra/identity/enterprise-apps/configure-user-consent)
- [Grant tenant-wide admin consent](https://learn.microsoft.com/entra/identity/enterprise-apps/grant-admin-consent)
- [Microsoft Graph JSON batching](https://learn.microsoft.com/graph/json-batching)
- [Microsoft Graph throttling guidance](https://learn.microsoft.com/graph/throttling)

## Disclaimer

Test the application with a non-production mailbox before wider deployment. The repository owner and contributors are not responsible for messages moved or removed through its use. Organisations should assess the code, requested permission, retention obligations, and deployment method before approval.
