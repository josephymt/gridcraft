# GridCraft+ for Windows — Installation & Policy

## Installing GridCraft+

GridCraft+ is distributed for Windows (`x64` and `arm64`) in two formats under `dist/release/`:

1. **MSI Installer (`gridcraft-<version>-windows-<arch>.msi`)** — recommended for desktop use:
   - Installs `gridcraft.exe` (GUI) and `gridcraft-cli.exe` (headless CLI), both statically linked against the MSVC C runtime (no Visual C++ Redistributable required).
   - Registers **GridCraft+** in Start Menu, Settings › Default apps, and Explorer "Open with" for `.xlsx`, `.xlsm`, `.xlsb`, `.ods`, `.csv`, and `.tsv` without overriding your existing default spreadsheet app.
   - Defaults to a per-user install (`%LOCALAPPDATA%\Programs\ArtCraft\GridCraft`, no administrator prompt) and offers a machine-wide install (`%ProgramFiles%\ArtCraft\GridCraft`, requires elevation) on the first wizard screen.
   - Optional Desktop shortcut (`GridCraft+.lnk`) can be enabled in the wizard or via `msiexec /i gridcraft-<version>-windows-x64.msi DESKTOPSHORTCUT=1`.
2. **Portable ZIP (`gridcraft-<version>-windows-<arch>-portable.zip`)**:
   - Extract anywhere and run `gridcraft.exe` or `gridcraft-cli.exe` directly with no installer or registry changes.

### Unsigned builds & Windows SmartScreen

If you download or build an unsigned release (when code-signing certificates are not configured), Windows Defender SmartScreen may display *"Windows protected your PC"* on first launch:
- Click **More info** → **Run anyway** after verifying the file's SHA-256 hash against `SHA256SUMS.txt` from the GitHub Release.
- Signed releases signed with a trusted Authenticode certificate run without SmartScreen warnings.

### `.xlsm` & VBA Macro Security

GridCraft+ includes a pure-Rust sandboxed VBA engine (`VbaPolicy`):
- Opening any `.xlsm` workbook keeps macros **disabled by default**.
- A yellow **Macro Security Trust Bar** lets you inspect macro modules first or explicitly click **Enable Macros** for the current workbook.
- Dangerous host operations (shell execution, arbitrary filesystem/network access, Windows COM/ActiveX, and `Declare` Win32 API calls) are blocked by default, and execution is bounded by an instruction budget.

---

## Windows installation policy checks

New installations default to the current account under `Programs\ArtCraft\<App>`.
The first setup page offers installation for everyone. Scope is selected before duplicate
checks and directory costing. An update uses the existing context's remembered exact folder;
`INSTALLFOLDER` supplied explicitly is never replaced. It is a secure MSI property so the
chosen folder reaches the elevated installer. Silent machine updates pass `ALLUSERS=1`.
A cross-context copy is refused; changing context means uninstalling the old copy first.

App registration follows the selected context. Existing optional shortcuts and file-handler
choices stay app-owned. No new cleanup operation or model/settings migration is introduced.
Packaged resources remain package-owned; separately downloaded shared models are not caches
and are outside this installer's ownership.

## Repeatable metadata tests

On Windows with WiX 5.0.2 and its matching UI/Util extensions:

```powershell
./packaging/windows/test-install-policy.ps1 -OutputDirectory ./target/install-policy-tests
```

The script builds x64, x86 and arm64 packages with deliberately non-executable payloads. It
uses the actual package source and compiled database. A safe Windows Installer session checks
24 scope/registration/maintenance cases, remembered and explicit custom folders, sequencing,
upgrade identity and the original registration inventory recorded in `install-policy.json`.
The release packaging script runs the compiled checker before signing. Packaging CI runs the
small fixture builds without compiling the Rust application.

Never install or distribute the `NOT-INSTALLABLE.msi` fixtures as an app. Passing these checks
does not prove real installation, elevation, legacy-version upgrades, registry writes, optional
shortcut/menu behaviour, cancellation, rollback or uninstall. Those still require the real
payload in an authorised clean Windows test environment. Cross-architecture metadata is not
execution evidence on those architectures. Existing open installer/association PRs must be
reconciled before publication. Nothing here changes macOS/Linux native packaging conventions.
