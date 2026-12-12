# Company Portal Downloader 7.0.0

One PowerShell file runs the Windows interface and the command line. It queries Microsoft Store Retail for product `9WZDNCRFJ3PZ`. The app version and delivery link are resolved at runtime.

## Open the window

```powershell
.\CompanyPortalDownloader.ps1
```

You can also open the window with a destination already selected.

```powershell
.\CompanyPortalDownloader.ps1 -UI -DownloadFolder C:\Temp\CompanyPortal
```

Use Windows PowerShell 5.1 or PowerShell 7 on Windows. The desktop interface requires an STA thread. If the current host uses MTA, launch `powershell.exe -STA -File .\CompanyPortalDownloader.ps1 -UI`.

The first scan runs automatically. It does not install or download a package. The default action is **Download only** with **Include dependencies** enabled. The destination defaults to CompanyPortalDownloads on the desktop, or under the user profile when there is no desktop.

1. Compare the installed version, the highest version seen, the two FE3 results, SFS and the catalog.
2. Keep **Latest** in the version box and click **Download latest**. The script runs a new scan and verifies the newest package it can identify. To get a particular version, enter it in the version box or highlight the exact offer and click **Download selected**.
3. Use **Open folder** for the saved package. When enabled, verified frameworks go in the Dependencies subfolder.
4. Use **Check folder** to check existing files without downloading. **Export scan** writes a JSON report without temporary delivery links. **Copy fresh URL** copies a temporary Microsoft address for the selected offer. Downloads performed separately need their own verification.

An exact selection is checked against a new scan. If the selected offer has changed, rescan and choose a current offer. The script never substitutes an older build when the latest download fails.

## Use the command line

Pass an action switch for unattended use. Supplying a download folder without `-UI` also starts an unattended download. The command line saves just the app unless dependencies or installation are requested.

```powershell
# Download the latest offered app and its dependencies
.\CompanyPortalDownloader.ps1 -Download -DownloadFolder C:\Temp\CompanyPortal -IncludeDependencies -Verbose

# Show what each Store request returned
$scan = .\CompanyPortalDownloader.ps1 -ListVersions
$scan.Diagnostics | Format-Table Source, Query, OSVersion, Versions, Status -AutoSize
$scan.Offers | Format-Table Version, Provider, Query, Architecture, Recommended -AutoSize

# Check an existing download without transferring any packages
.\CompanyPortalDownloader.ps1 -CheckOnly -DownloadFolder C:\Temp\CompanyPortal -IncludeDependencies

# Require this exact version if the Store still offers it
.\CompanyPortalDownloader.ps1 -Download -Version 11.2.2115.0 -DownloadFolder C:\Temp\CompanyPortal
```

A successful download returns the file path, version, SHA256, provider, transfer method and dependency paths. A matching existing package can return `Current` after verification. A check that finds a missing file reports `UpdateAvailable`. Check `DependencyStatus` for the framework result.

## Install or update

Select **Install or update** or **Update existing app only** in the window, then click the corresponding action and confirm. For unattended deployment, use one of the following commands in the intended user's Windows session.

```powershell
.\CompanyPortalDownloader.ps1 -Install -DownloadFolder C:\Temp\CompanyPortal
.\CompanyPortalDownloader.ps1 -Update -DownloadFolder C:\Temp\CompanyPortal
```

Both modes download and verify the app and its dependencies first. Only missing or outdated frameworks are passed to Add-AppxPackage. Installation requires the native Windows architecture. Update leaves an absent app uninstalled. Both modes preserve an equal or newer installed version. They do not provision for other users or run as SYSTEM. Use `-ForceClose` only if Company Portal may be closed during deployment.

## Scan and transfer options

| Option | Effect |
| --- | --- |
| `-Market NL` | Select the product market. NL is the default. |
| `-Channel Retail` | Retail is the only channel in this version. |
| `-Architecture x64` | Target x64, x86 or arm64. The default is the native architecture. |
| `-OSVersion 10.0.26300.10185` | Override the target Windows version for package discovery. |
| `-CurrentOSOnly` | Omit the extra Windows 11 build 22631 acquisition for newer targets. |
| `-RequireComplete` | Stop if a configured lookup is incomplete. Otherwise, failures are reported as warnings. |
| `-DownloadMethod Auto` | Try Windows curl.exe when available and then HttpClient on transfer failure. Curl or HttpClient can be selected individually. |
| `-HttpsOnly` | Allow HTTPS delivery only and disable WinGet fallback. |
| `-Force` | Transfer the package again even when a verified copy exists. |
| `-SecurityInfo` | Report local PowerShell settings and script zone. No policy changes are made. |

## Why the versions can differ

The Microsoft Store product catalog, Store file service (SFS) and Windows Update (FE3) can report different builds. On 12 December 2026 a Dutch x64 Retail scan returned 11.2.2115.0 for FE3 acquisition on Windows builds 26300 and 22631. FE3 update, SFS and the catalog returned 11.2.2044.0. This was the result of that scan. It does not establish a global latest build or the cause of the difference.

The script keeps the 1.1.0 acquisition request and transfer logic. Version 7 adds the window and restores exact selection and deployment. The older third party index, manual package import and Insider channels are excluded from this Store Retail workflow.

Direct transfers check Microsoft delivery hosts, file digests, package name, publisher ID, version, architecture and Windows minimum version. HTTPS is attempted first. Only an HTTP address explicitly supplied by Microsoft can be used as a fallback, and only with a SHA256 obtained through Microsoft HTTPS metadata. Files are verified before being moved into place. A failed transfer can use WinGet's msstore source only when the exact target can be checked against the catalog SHA256. The script does not automatically accept WinGet agreements.

## Test coverage

The installer is not bundled. Only CompanyPortalDownloader.ps1 is needed to run the tool. The following optional tests run beside it.

```powershell
.\Test-CompanyPortalTransfer.ps1
.\Test-PortalDeployment.ps1
.\Test-PortalWindow.ps1
```

The window test loads the WPF template when run under Windows STA and simulates the controls and Store requests. These additional tests require the original Microsoft bundles, supplied separately.

```powershell
$files = @{ Bundle2044 = 'C:\Test\2044.appxbundle'; Bundle2115 = 'C:\Test\2115.appxbundle' }
.\Test-LatestCompanyPortal.ps1 @files
.\Test-PortalVersionChoice.ps1 @files
.\Test-PortalWindow.ps1 @files
.\Test-CompanyPortalDependencies.ps1 -App .\CompanyPortalDownloader.ps1 -Bundle2115 $files.Bundle2115
```

Local validation used PowerShell 7.4.19 on Linux. It included 69 offline checks with simulated Store responses, deployment and window controls, plus seven local HTTP transfer checks. Native WPF rendering, actual Windows installation and a live CDN download remain unverified. In this environment the catalog was reachable but FE3 and SFS returned HTTP 503.
