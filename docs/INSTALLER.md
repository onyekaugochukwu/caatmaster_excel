# Installer plan

`installer/install.ps1` is an interim per-user installer for testing. The
distributable installer is a signed MSI (WiX Toolset v4/v5) with the same behaviour:

- Per-user install to `%LOCALAPPDATA%\Programs\CaatMaster`; no admin rights.
- Installs both `.xll` builds and registers the one matching Office's bitness
  under `HKCU\Software\Microsoft\Office\16.0\Excel\Options\OPENn` (a small custom
  action picks the first free `OPENn`, as `install.ps1` does).
- Engine folder from the PyInstaller build.
- Uninstall removes files and the `OPENn` value, renumbers the rest, deletes
  saved AI keys from Credential Manager, and offers to keep or delete projects/settings.
- Silent install for IT: `msiexec /i CaatMaster.msi /qn`, deployable via Intune/SCCM.
- Everything signed with the organisation's code-signing certificate: MSI, both
  `.xll` files and `caatmaster-engine.exe`.
- Major upgrades in place; settings and projects kept.

Excel blocks XLLs that carry the Mark of the Web; files installed by an MSI do not.
