# Company Portal Downloader

A standalone PowerShell script to download, install or update Microsoft Company Portal directly from Microsoft. It can be used with a graphical interface or from the command line.

The script queries Microsoft Store and Windows Update metadata to find available Company Portal versions, resolves fresh Microsoft CDN download URLs and verifies the downloaded packages. No WinGet installation or external PowerShell modules are required for downloading.

## Features

* Graphical interface and unattended download mode
* Download the latest observed Company Portal version or a specific available version
* Scan Retail, Release Preview and Insider Store channels
* Support for x64, x86 and ARM64 packages
* Automatically discover dependencies from the application and framework manifests
* Fast file transfers using .NET HttpClient or Windows curl.exe
* Verify file hashes, package identities, versions and publishers
* Reuse previously downloaded and verified files
* Install or update Company Portal without uninstalling the existing app
* Prevent downgrades and skip deployment when the same or a newer version is installed

## Requirements

* Windows with Windows PowerShell 5.1 or PowerShell 7
* Internet access to Microsoft Store, Windows Update and Microsoft delivery endpoints
* Windows Appx module for installation and updates
* An STA PowerShell session for the graphical interface
* `curl.exe` available on the device when using the optional Curl download method

Installation must run in the context of the Windows user who needs Company Portal. The script does not install for all users or provision Company Portal for future users. Do not use SYSTEM for installation or updates.

## Getting started

Save `CompanyPortalDownloader_v5.ps1` to a local folder and open PowerShell in that folder.

### Open the graphical interface

```powershell
.\CompanyPortalDownloader_v5.ps1
```

To open the interface with a predefined download folder:

```powershell
.\CompanyPortalDownloader_v5.ps1 -UI -DownloadFolder 'C:\Temp\CompanyPortal'
```

If the interface cannot open because the session is not running in STA mode, start it using:

```powershell
powershell.exe -STA -File .\CompanyPortalDownloader_v5.ps1
```

Select the architecture, Store channel and destination folder, then click **Reliable Scan**. The interface displays available packages and the installed Company Portal version, if it can be detected.

You can select a version, download the latest package, include dependencies, choose the download method, install or update the app, copy a fresh download URL or export the package mapping.

For production devices, select **Retail** before installing.

### Download the latest Company Portal package

```powershell
.\CompanyPortalDownloader_v5.ps1 -DownloadFolder 'C:\Temp\CompanyPortal'
```

This downloads the highest version observed across the selected Store channels. By default, download mode uses all channels, including Insider channels, and the x64 architecture.

To download only the latest Retail version:

```powershell
.\CompanyPortalDownloader_v5.ps1 -DownloadFolder 'C:\Temp\CompanyPortal' -Channel Retail
```

### Download Company Portal including dependencies

```powershell
.\CompanyPortalDownloader_v5.ps1 -DownloadFolder 'C:\Temp\CompanyPortal' -Channel Retail -IncludeDependencies
```

The script reads the `AppxManifest.xml` files inside the application package and identifies the required frameworks, their minimum versions, publishers and architectures. It also checks for dependencies required by those frameworks.

Dependency names and versions are not hardcoded. Only matching packages found in the selected Microsoft Store metadata are considered. If a required dependency cannot be resolved and verified, the download operation fails rather than silently returning an incomplete set.

The dependencies are stored in a separate `Dependencies` subfolder. An example folder structure is shown below. The actual filenames, versions and required frameworks depend on the package returned by Microsoft.

```text
C:\Temp\CompanyPortal\
    Microsoft.CompanyPortal_<version>_<architecture>.appxbundle
    Dependencies\
        <framework>_<version>_<architecture>_<digest>.appx
        <framework>_<version>_<architecture>_<digest>.appx
```

### Install or update Company Portal

```powershell
.\CompanyPortalDownloader_v5.ps1 -DownloadFolder 'C:\Temp\CompanyPortal' -Install
```

The `-Install` switch automatically enables dependency resolution. There is no need to specify `-IncludeDependencies` separately.

The script installs Company Portal if it is missing, updates it if an older version is installed, and skips deployment if the installed version is equal to or newer than the downloaded version.

Unattended installation defaults to the Retail channel and the native Windows architecture.

### Update an existing installation only

```powershell
.\CompanyPortalDownloader_v5.ps1 -Update
```

The `-Update` switch does not install Company Portal if the app is not already registered for the current user. Package downloads can still take place before the installed version is checked.

Without a specified download folder, the script normally uses `CompanyPortalDownloads` on the user's desktop.

### Allow Company Portal to close during installation

```powershell
.\CompanyPortalDownloader_v5.ps1 -Update -ForceClose
```

This allows Windows to close the target application if required during deployment. It does not uninstall the app or force a downgrade.

## How dependencies are installed

Windows supports passing dependency packages directly to `Add-AppxPackage` through its `DependencyPath` parameter. This parameter accepts an array of package file paths, not a folder path.

The script handles this automatically:

1. Download or reuse a verified Company Portal package.
2. Read the manifests and resolve the required frameworks, including nested dependencies.
3. Download or reuse verified framework packages in the `Dependencies` folder.
4. Check whether Company Portal needs to be installed or updated.
5. Check whether the required frameworks are already installed for the current user.
6. Pass the file paths of missing or outdated frameworks to `Add-AppxPackage`.
7. Verify that the expected Company Portal version is registered after deployment.

The resulting Windows deployment command is equivalent to:

```powershell
Add-AppxPackage -Path $CompanyPortalPackage -DependencyPath $DependencyFiles
```

If all required dependencies are already installed, the script uses:

```powershell
Add-AppxPackage -Path $CompanyPortalPackage
```

`$CompanyPortalPackage` and `$DependencyFiles` are illustrative variables representing the verified package paths selected by the script.

The current version resolves and downloads dependencies before checking the installed frameworks. Existing verified files can be reused, but the script does not yet skip the initial dependency download based on installed frameworks alone.

Company Portal is never explicitly uninstalled by the script. Windows enforces package signing and applicable deployment policies.

## Download performance

The package download uses streaming .NET HttpClient by default instead of `Invoke-WebRequest -OutFile`. It writes directly to disk and reports download progress, transferred size and speed.

You can also use the native Windows curl.exe executable:

```powershell
.\CompanyPortalDownloader_v5.ps1 -DownloadFolder 'C:\Temp\CompanyPortal' -IncludeDependencies -DownloadMethod Curl
```

To download and install or update Company Portal using curl:

```powershell
.\CompanyPortalDownloader_v5.ps1 -DownloadFolder 'C:\Temp\CompanyPortal' -Install -DownloadMethod Curl -ForceClose
```

Both methods use the same URL resolution, retry and package validation logic. HttpClient is preferred in environments that rely on the Windows or .NET proxy configuration, since curl uses its own proxy settings.

The download method only changes package transfers. The Store metadata scan is still performed separately and sequentially. Actual transfer speed depends on the network, proxy and Microsoft CDN.

## Additional examples

### Check whether the latest package is already downloaded

```powershell
.\CompanyPortalDownloader_v5.ps1 -CheckOnly -DownloadFolder 'C:\Temp\CompanyPortal' -Channel Retail
```

Add `-IncludeDependencies` to check the required dependency files as well. This mode checks local package files, not the installed Company Portal version.

### Download for ARM64

```powershell
.\CompanyPortalDownloader_v5.ps1 -DownloadFolder 'C:\Temp\CompanyPortal' -Architecture arm64 -Channel Retail -IncludeDependencies
```

### Download using a different Store market

```powershell
.\CompanyPortalDownloader_v5.ps1 -DownloadFolder 'C:\Temp\CompanyPortal' -Market US -Channel Retail
```

### Download a specific version

```powershell
.\CompanyPortalDownloader_v5.ps1 -DownloadFolder 'C:\Temp\CompanyPortal' -Version '11.2.2044.0'
```

The version above is an example, not a claim about the current latest version. The requested version must be present in the selected scan results.

## Parameters

| Parameter | Description |
| --- | --- |
| `-UI` | Open the graphical interface. |
| `-Download` | Download without opening the interface, even when no folder is specified. |
| `-DownloadFolder` | Destination folder. Defaults to `Desktop\CompanyPortalDownloads`, with a profile or current directory fallback. Aliases: `Destination`, `OutputFolder`. |
| `-IncludeDependencies` | Download and verify the required framework packages. Automatically enabled for installation and updates. |
| `-Install` | Install or update Company Portal for the current user. Alias: `InstallOrUpdate`. |
| `-Update` | Only update an existing Company Portal installation. |
| `-ForceClose` | Allow Windows to close Company Portal during deployment. |
| `-Channel` | `All`, `Retail`, `RP`, `WIS` or `WIF`. Defaults to `All` for downloads and `Retail` for unattended deployment. |
| `-Architecture` | `x64`, `x86`, `arm64` or `All`. Defaults to `x64` for downloads and the native architecture for unattended deployment. `All` is for downloads only. |
| `-Version` | `Latest` or an exact four part package version found in the scan. |
| `-Market` | Two letter Microsoft Store market. Defaults to `NL`. |
| `-OSVersion` | Override the four part Windows version used in Store queries. Defaults to the local Windows build and revision. |
| `-DownloadMethod` | `HttpClient` (default) or `Curl`. |
| `-DownloadTimeoutSec` | Maximum duration per package transfer attempt. Defaults to 900 seconds. Valid range: 30 to 3600. |
| `-CheckOnly` | Scan and validate local files without downloading or installing. |
| `-Force` | Download files again instead of reusing verified local files. |
| `-AllowPartialScan` | Permit selection from an incomplete Store scan. A newer version might have been missed. |
| `-Verbose` | Display additional troubleshooting information. |

## Exit codes

| Exit code | Meaning |
| --- | --- |
| `0` | Success, including when deployment is skipped because the same or a newer version is already installed, or when update mode finds no existing installation. |
| `1` | An error occurred during scanning, downloading, validation or deployment. |
| `10` | Check mode found a missing or invalid package or dependency file. |

Unattended mode also returns a PowerShell object with properties such as `Version`, `FilePath`, `Verified`, `DependencyStatus`, `DependencyPaths`, `InstallStatus`, `Deployment` and `ScanComplete`.

## How the resolver works

The script uses the Microsoft Store product ID `9WZDNCRFJ3PZ` and the package family `Microsoft.CompanyPortal_8wekyb3d8bbwe`.

It checks nine date offsets for each selected Store channel and architecture profile. A scan across all four channels for a single architecture performs 36 probes. A scan across all channels and all three architecture profiles performs 108 probes.

The returned metadata is used to select the highest observed package version. When several candidates share that version, the resolver prefers a bundle. It resolves fresh CDN URLs before downloading, retries failed transfers and validates the file digest, package identity, publisher, version and architecture before saving the package under its final filename.

```mermaid
flowchart TD
    A[Microsoft Store catalog] --> B[Windows Update metadata]
    B --> C[Select Company Portal version]
    C --> D[Resolve Microsoft CDN URL]
    D --> E[Download and validate package]
    E --> F{Dependencies requested?}
    F -->|Yes| G[Read manifests and resolve frameworks]
    G --> H[Download and validate dependencies]
    F -->|No| I[Download complete]
    H --> J{Install or update requested?}
    J -->|No| I
    J -->|Yes| K[Check installed app and frameworks]
    K --> L[Install, update or skip]
```

## Important information

* `Latest` means the highest version found within the selected channels, market, Windows version and architecture profiles. It is not a guarantee of the latest version available globally.
* `All` includes Insider channels and may return prerelease versions. Use `Retail` for production deployments.
* `-Architecture All` scans three architecture profiles but selects one application package, preferably a bundle. It does not download three separate application packages.
* A failed Store probe stops package selection by default. Use `-AllowPartialScan` only if you accept an incomplete scan.
* The script discovers static `PackageDependency` entries from the manifests. Dynamic runtime dependencies are not resolved.
* The file validation checks Microsoft metadata and manifest identity. It is not a separate Authenticode signature validation or an offline Store license download.
* The Microsoft Store service endpoints used by the resolver are not a supported public API contract. Microsoft may change their behavior or availability.
* No scheduled task or automatic recurring update mechanism is created. Run the script again to check for and install a newer version.

## Testing status

The script has undergone structural and UI XML checks. Windows runtime testing, live Microsoft Store downloads, dependency deployment and download speed comparisons have not yet been verified. Test the script on a nonproduction device before using it for production deployment.

## Credits

The original Store SOAP request templates are retained from the supplied reliable resolver. The script credits [MattiasC85's OSD scripts](https://github.com/MattiasC85/Scripts/tree/master/OSD) as their original source.

Microsoft documentation: [Add-AppxPackage](https://learn.microsoft.com/powershell/module/appx/add-appxpackage).
