![Image](https://raw.githubusercontent.com/Pax8-Pro-Services/Public-Docs/master/Main%400.5x.png)
# Pax8 Professional Services File Share Discovery Tool

## Overview

This repository is maintained by the Pax8 Professional Services team and contains utilities used during file share discovery engagements.

## Purpose

The File Share Discovery Tool inventories Windows-based file shares and file shares accessible from Windows through a mapped drive or UNC path in preparation for migration.

The information collected helps Pax8 Professional Services assess the source environment, identify potential migration challenges, and plan migration activities.

## What the Tool Collects

The discovery tool gathers the following information:

- File and folder inventory
- Size of root-level folders
- Long file paths that may require remediation before migration
- Unique folder paths
- NTFS file and folder permissions

The tool is intended for discovery and assessment purposes. It does not perform file migrations.

## Available Versions

Three versions are available to accommodate different Windows environments.

### Advanced (.ps1)

The recommended version for environments that support PowerShell and have internet access.

- Provides a graphical user interface (GUI).
- Uses the `ImportExcel` PowerShell module.
- Consolidates discovery results into an Excel workbook.
- May download and install required PowerShell dependencies.

### Offline (.ps1)

An alternative for environments with restricted or unavailable internet access.

- Provides a text-based console interface.
- Does not require downloading additional PowerShell modules.
- Exports discovery results as CSV files.

### Legacy

A compatibility option for older Windows file servers that cannot run the current PowerShell-based versions.

- Uses Windows command-line batch scripts.
- Does not require additional PowerShell modules.
- Exports discovery results as text files.

**Recommendation:** Use the Advanced version when possible. If the Advanced version cannot run because of connectivity or dependency restrictions, use Offline. Use Legacy for older Windows environments where the PowerShell versions are not supported.

## Requirements

Before running the discovery tool, verify the following:

- A supported Windows operating system is available.
- Windows PowerShell 5 or later is available for the Advanced and Offline versions.
- The script can be run with administrator privileges.
- The account running the tool has access to the target file shares.
- The account has sufficient permissions to enumerate files, folders, and NTFS permissions.
- Internet connectivity is available if using the Advanced version to download required dependencies.

**Important:** Local administrator privileges do not automatically provide access to remote file shares. The account running the discovery must have appropriate share and NTFS permissions on the source environment.

If the Advanced version encounters errors related to PowerShell modules or internet connectivity, try the Offline version.

## Before You Begin

For the most complete discovery results, run the tool directly on the Windows file server whenever possible.

The tool can also run from another Windows server or workstation that can access the target file shares through a mapped drive or UNC path.

Before starting:

1. Confirm that the target file shares are accessible.
2. Confirm that the system meets the requirements for the selected version.
3. Ensure sufficient disk space is available for the discovery output.

**Note:** Incomplete permissions or inaccessible folders may result in an incomplete inventory.

## Instructions

1. Download the appropriate discovery script.
2. Save the script locally on the Windows server or workstation where it will be run.
3. Run the script with administrator privileges.
4. Enter or select the target file share location when prompted.
5. Allow the discovery process to complete.
6. Locate the generated output files in `C:\TempPax8`.
7. Compress the output files into a ZIP file.
8. Provide the ZIP file to your Pax8 Professional Services contact using the agreed-upon transfer method.

Discovery duration depends on the number of files and folders, source storage performance, and network connectivity.

## Discovery Output

The tool creates the following directory for discovery results:

`C:\TempPax8`

The output format depends on the version used.

| **Version** | **Output Format** |
|---|---|
| Advanced | Excel (.xlsx) |
| Offline | CSV (.csv) |
| Legacy | Text (.txt) |

The generated files contain information used by Pax8 Professional Services to assess the source file share environment.

### Data Handling

Discovery output may contain sensitive environment information, including:

- File and folder names
- Directory paths
- User and group names
- NTFS permission assignments

Review and transfer the output files using the method agreed upon with Pax8 Professional Services.

## Changes Made to the Local System

The discovery tool makes certain local configuration changes depending on the version used.

### Advanced Version

The Advanced version performs the following actions:

- Creates `C:\TempPax8` for discovery output.
- Configures HTTPS/TLS connectivity required for PowerShell Gallery access.
- Configures PowerShell Gallery as a trusted repository.
- Records the current PowerShell execution policy.
- Temporarily sets the execution policy to `Bypass` and attempts to restore the original policy when the script completes.
- Installs the NuGet package provider for the current user, if required.
- Installs the `ImportExcel` PowerShell module for the current user, if required.
- Exports discovery results to an Excel workbook.

**Important:** Installed PowerShell dependencies and changes to PowerShell Gallery trust settings may remain after the discovery completes.

### Offline Version

The Offline version performs the following actions:

- Creates `C:\TempPax8` for discovery output.
- Records the current PowerShell execution policy.
- Temporarily sets the execution policy to `Bypass` and attempts to restore the original policy when the script completes.
- Exports discovery results as CSV files to `C:\TempPax8`.

The Offline version does not require downloading or installing additional PowerShell modules.

### Legacy Version

The Legacy version performs the following actions:

- Creates `C:\TempPax8` for discovery output.
- Exports discovery results as text files to `C:\TempPax8`.

## Troubleshooting

### Advanced Version Fails to Start

If the Advanced version encounters errors:

1. Verify that the required PowerShell version is installed.
2. Confirm that the script is running with administrator privileges.
3. Verify internet connectivity if the script needs to download dependencies.
4. Confirm that the environment allows access to PowerShell Gallery.

If the issue persists, use the Offline version.

### PowerShell Reports That the Script Is Not Digitally Signed

If PowerShell displays an error such as `PSSecurityException`, `UnauthorizedAccess`, or **"is not digitally signed"** when starting the PowerShell script, the Windows PowerShell execution policy is preventing the script from running. This happens before the discovery tool starts, so the tool cannot change the policy itself.

1. Confirm that the script was obtained from the Pax8 Professional Services GitHub site.
2. In File Explorer, right-click the downloaded `.ps1` file and select **Properties**. If an **Unblock** checkbox appears on the **General** tab, select it, click **Apply**, and try running the script again.
3. If the script is still blocked, open Windows PowerShell with the required permissions, navigate to the folder containing the script, and check the effective execution policy:

   ```powershell
   Get-ExecutionPolicy -List
   ```

4. If your organization's policy permits it, start a separate PowerShell process with a process-scoped bypass and run the downloaded script:

   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\Pax8-FileShareDiscovery.ps1"
   ```

   Run this command from the folder containing the script. The bypass applies only to the new PowerShell process and does not permanently change the execution policy.

**Important:** Only use the bypass after confirming the script's source and following your organization's security requirements. A Group Policy-enforced execution policy may override this option. If the script remains blocked, contact your IT administrator or Pax8 Professional Services engineer rather than changing organization-managed settings.

For more information, see [Microsoft Learn: About Execution Policies](https://learn.microsoft.com/en-us/powershell/module/microsoft.powershell.core/about/about_execution_policies).

### Access Denied or Missing Files

If files or folders are missing from the discovery results:

1. Verify that the account running the tool has access to the target share.
2. Confirm that the account has sufficient NTFS permissions.
3. Verify that the target path is accessible.
4. Run the discovery again after resolving permission or connectivity issues.

### Discovery Takes Longer Than Expected

Discovery time varies depending on:

- Total number of files and folders
- File share size and directory structure
- Storage performance
- Network latency when accessing remote shares

Large file shares may require additional time to complete.

## Support

If you encounter issues running the discovery tool, contact your Pax8 Professional Services engineer.

When reporting an issue, include:

- The version of the discovery tool used
- The Windows operating system
- Any error messages received
- A brief description of the issue

Do not include passwords, credentials, or other sensitive authentication information.

## Disclaimer
THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE, TITLE AND NON-INFRINGEMENT. IN NO EVENT SHALL THE COPYRIGHT HOLDERS OR ANYONE DISTRIBUTING THE SOFTWARE BE LIABLE FOR ANY DAMAGES OR OTHER LIABILITY, WHETHER IN CONTRACT, TORT OR OTHERWISE, ARISING FROM, OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE SOFTWARE.

## *********** OLO VERSION BELOW ************


## Welcome to the Pax8 Pro Services File Share Discovery Tool

This is a GitHub Repository managed by the Pax8 Professional Services Team. If you're on this page, you probably found us by mistake.
Your Pro Servies engineer should send you a direct link to the document they need you to refer to.

PURPOSE
  - Inventory the local windows based, or windows mapped, file share content in preparation for migration.
    
DESCRIPTION
  - Find Size of the "root" folders in file share
  - Gathers all files and folders in file share
  - Find long file paths
  - Find ALL unique folder paths
  - Gather NTFS Security Permissions

VERSIONS:
  - [Advanced - ps1](https://github.com/Pax8-Pro-Services/Public-Docs/blob/master/Discovery/Advanced/Pax8-FileShareDiscovery.ps1) -- Compiled PowerShell with PS Forms for an intuitive and informative UI.
  - [Offline - ps1](https://github.com/Pax8-Pro-Services/Public-Docs/blob/master/Discovery/Offline/FileShareDiscovery-Offline.ps1) -- Text based console app that does not need to download any modules or updates from the web.
  - [Legacy](https://github.com/Pax8-Pro-Services/Public-Docs/tree/master/Discovery/Legacy) -- CMD batch files for OLDER Windows based file servers

REQUIREMENTS
  - Must run as administrator (Right Click > 'Run As Administrator')
  - .Net Framework v4.0.30319
  - PowerShell 5
  - **If you encounter errors running the Advanced app, try [Offline](https://github.com/Pax8-Pro-Services/Public-Docs/blob/master/Discovery/Offline/) or [Legacy](https://github.com/Pax8-Pro-Services/Public-Docs/tree/master/Discovery/Legacy) to gather the required data**

INSTRUCTIONS
1. Save .PS1 file locally
1. Right Click > 'Run As Administrator'
1. Zip the output files and send to your Pax8 contact
    
Changes made during script run -- Advanced app:
  - Creates folder 'C:\TempPax8'
  - Allow connections to HTTPS
  - Sets MS PowerShell Gallery as trusted repository
  - Collects ExecutionPolicy, sets ExecutionPolicy to ByPass and sets back to original at the end of script
  - Installs NuGet Package Manager at the Current User scope
  - Instals PS Module 'ImportExcel' at Current User Scope to allow exporting discovery to single XLSX file

Changes made during script run -- Offline app:
  - Creates folder 'C:\TempPax8'
  - Collects ExecutionPolicy, sets ExecutionPolicy to ByPass and sets back to original at the end of script
  - Exports CSV files to the 'TempPax8' directory

Changes made during script run -- GUI app:
  - Creates folder 'C:\TempPax8'
  - Exports TXT files to the 'TempPax8' directory

**Best if run on file server, can be run on any Windows based PC that can connect to file share content via mapped drive or UNC path
MUST RUN SCRIPT AS ADMINISTRATOR!

