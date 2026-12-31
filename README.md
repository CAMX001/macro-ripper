# Macro Ripper 0.1.0 (PREVIEW)

Read-only VBA source recovery for `.xlsm` workbooks you own or are authorized to inspect.

**Not a workbook unprotector.** It does not remove VBA passwords, rebuild an Excel workbook, export UserForm visual resources, or execute macros. The tool may read VBA source stored in a project locked for viewing; legal and licensing review of that use is pending. Do not use it where you lack authorization.

## Permission and ethical use

**Ask first.** Before extracting VBA from a workbook you did not create, strongly consider contacting the original author or current rights holder and obtaining explicit written permission. Having a copy of the workbook does not necessarily give you the right to inspect, reuse, or distribute its VBA source. If permission is unclear, do not proceed until it is resolved. Macro Ripper displays this guidance and asks users to affirm authorization before extraction. This confirmation is not independent verification of rights.

## Install

Python 3.10+ recommended. On Windows PowerShell:

```powershell
py -m pip install -r requirements.txt
py macro_ripper.py
```

Choose a local `.xlsm`. Confirm authorized use. The tool writes a new `WORKBOOK - VBA SOURCE` directory beside the selected file with one `.txt` per recovered module and `manifest.json`. Existing output directories are never overwritten.

## Security and limitations

- Does not use Excel COM, change Trust Center settings, patch `DPB`, or execute macros.
- Parses untrusted document data. Use an isolated environment for unknown workbooks.
- Input limit: 50 MiB; per-module text limit: 5 MiB; 500 modules maximum. These are preliminary limits, not a guarantee against resource exhaustion.
- Extracted VBA can contain secrets, credentials, proprietary code, or malicious instructions. Do not upload recovered content without permission.
- Some workbook features, UserForm designer resources, references and binary components are not recovered.
- This preview is not security-audited or production-certified.

## Release status

**Preview only, not a production release.** Validate on disposable workbooks and review Microsoft licensing and applicable anti-circumvention rules before distributing password-protected recovery as a supported feature.

## Dependencies

Uses `oletools`, licensed separately under BSD-style terms; consult its license and notices. No dependency code is vendored here.
