# Macro Ripper 0.1.0 (PREVIEW)

"OOPS! I forgot my password to my VBA project!"  If that sounds familiar, this is for you.

Macro Ripper is a Read-only VBA source recovery for `.xlsm` workbooks you own or are authorized to inspect.

**Not a workbook unprotector.** It does not remove VBA passwords, rebuild an Excel workbook, export UserForm visual resources, or execute macros. The tool may read VBA source stored in a project locked for viewing; legal and licensing review of that use is pending. Do not use it where you lack authorization.

## Permission and ethical use

**Ask first.** Before extracting VBA from a workbook you did not create, strongly consider contacting the original author or current rights holder and obtaining explicit written permission. Having a copy of the workbook does not necessarily give you the right to inspect, reuse, or distribute its VBA source. If permission is unclear, do not proceed until it is resolved. Macro Ripper displays this guidance and asks users to affirm authorization before extraction. This confirmation is not independent verification of rights.

## Install

### Option 1: Windows executable (Recommended)

**No installation or Python knowledge required.**

1. Open the [Macro Ripper Releases](https://github.com/CAMX001/macro-ripper/releases/tag/v0.1.0) page.
2. Under **Assets**, download `Macro-Ripper-Windows.exe`.
3. Double-click the downloaded executable.
4. Select a local `.xlsm` workbook.
5. Review the authorization warning and confirm you have permission to inspect the workbook.

**That's it!**

The executable is packaged as a standalone Windows application using PyInstaller.

Users do not need to install:
- Python
- PyInstaller
- PowerShell
- Additional Python packages
- Microsoft Excel

Only `Macro-Ripper-Windows.exe` is required to run the application on a compatible Windows computer.

**Windows security notice:** Because this preview executable is not digitally signed, Windows SmartScreen or antivirus software may display a warning. Only run executables downloaded from sources you trust. Do not bypass security warnings without verifying the file's origin.

### Option 2: Run from Python source

For developers or users who prefer running the source code directly:

**Requirements:**
- Python 3.10+
- Windows

Open Windows PowerShell in the project directory:

```powershell
py -m pip install -r requirements.txt
py macro_ripper.py
