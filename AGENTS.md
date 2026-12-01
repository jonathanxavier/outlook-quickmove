# AGENTS.md — Outlook QuickMove

> **Canonical Project Instructions (SSOT):** This file (`AGENTS.md`) is the Single Source of Truth for project architecture, conventions, build commands, and rules in this repository. `CLAUDE.md` is strictly an `@AGENTS.md` import bridge — never add rules directly to `CLAUDE.md`.

## Project Overview

**Outlook QuickMove** is a VSTO Add-in for **Classic Microsoft Outlook for Windows** (`outlook.exe`) that provides keyboard-driven email/conversation filing (`QuickMove`) and folder navigation (`QuickBrowse`) via a searchable WPF folder picker and configurable keyboard shortcuts.

- **Target Runtime:** .NET Framework 4.8 (`v4.8`), VSTO Runtime 4.0 (`VSTO40`), Office / Outlook PIA 15.0 (`EmbedInteropTypes=true`)
- **UI Stack:** Office Ribbon XML (`IRibbonExtensibility`) + WPF dialogs (`PresentationFramework`) + WinForms `MessageBox`
- **Host Compatibility:** Classic Windows Desktop Outlook only. **Incompatible with the New Outlook** (WebView2-based).
- **Remotes:** `origin` (`jonathanxavier/outlook-quickmove`), `upstream` (`Kwimbee/outlook-quickmove`), License: GPLv3.

---

## Repository Structure & Architecture

```text
C:\GitHub\outlook-quickmove
├── AGENTS.md                                 # Canonical project guide (SSOT)
├── CLAUDE.md                                 # @AGENTS.md bridge for Claude Code
├── README.md                                 # End-user documentation
└── src/
    ├── QuickMove/
    │   ├── QuickMove.sln                     # VS 2022 solution (QuickMove + QuickMoveSetup)
    │   ├── QuickMove.csproj                  # Classic MSBuild VSTO Outlook add-in project
    │   ├── ThisAddIn.cs                      # VSTO lifecycle, folder enumeration, move/browse flows
    │   ├── ThisAddIn.Designer.cs / .xml      # VSTO-generated host plumbing (do not hand-edit)
    │   ├── CustomRibbon.cs                   # [ComVisible(true)] IRibbonExtensibility callbacks
    │   ├── CustomRibbon.xml                  # Release Ribbon & context menu UI (EmbeddedResource)
    │   ├── CustomRibbon.Debug.xml            # Debug Ribbon & context menu UI (EmbeddedResource)
    │   ├── KeyboardShortcutManager.cs        # Thread-scoped Win32 WH_KEYBOARD hook + Dispatcher hop
    │   ├── ShortcutBinding.cs                # Shortcut parsing, validation, formatting, equality
    │   ├── FolderSelector.xaml / .cs         # WPF folder search/select modal dialog (dark/light)
    │   ├── ShortcutSettingsWindow.xaml / .cs # WPF shortcut configuration modal dialog (dark/light)
    │   └── Properties/
    │       ├── AssemblyInfo.cs               # Assembly metadata & version
    │       ├── Settings.settings / .cs       # User-scoped QuickMoveShortcut & QuickBrowseShortcut
    │       └── Resources.resx / .cs          # Embedded resources
    └── AddInSetup/
        └── AddInSetup.vdproj                 # VS Installer Project producing QuickMoveSetup.msi + setup.exe
```

### Key Runtime Flows

1. **Startup & Shortcut Hook (`ThisAddIn.cs` -> `KeyboardShortcutManager.cs`)**
   - `ThisAddIn_Startup` loads `QuickMoveShortcut` (default `Ctrl+Alt+M`) and `QuickBrowseShortcut` (default `Ctrl+Alt+B`) from `Properties.Settings.Default` via `ShortcutBinding.ParseOrDefault`. If both resolve to the same non-empty binding, `QuickBrowse` is cleared to `ShortcutBinding.Empty`.
   - `KeyboardShortcutManager.Install()` installs a thread-local Win32 hook (`SetWindowsHookEx` with `WH_KEYBOARD = 2` on `GetCurrentThreadId()`).
   - On initial key-down (`!isKeyUp && !wasAlreadyDown`, no Windows key pressed, `!_isModalOpen`, `!_isDispatchPending`), if a binding matches and `IsActiveMailExplorerReady()` confirms the active foreground Win32 window (`IOleWindow`) is an enabled `Outlook.Explorer` with a `CurrentFolder`, the callback is marshaled via `Dispatcher.BeginInvoke` and `(IntPtr)1` is returned to swallow the keystroke.
   - `ThisAddIn_Shutdown` disposes `KeyboardShortcutManager` (`UnhookWindowsHookEx`).

2. **Ribbon & Context Menus (`CustomRibbon.cs` + `CustomRibbon*.xml`)**
   - Adds group `grpQuickMove` to `TabMail` (`Home` tab) with large buttons:
     - `btnQuickMove` (KeyTip `ZM`)
     - `btnQuickBrowse` (KeyTip `ZB`)
     - `btnShortcutSettings` (KeyTip `ZS`)
   - Adds `QuickMove` to right-click menus `ContextMenuMailItem` (`btnQuickMoveContext`) and `ContextMenuMultipleItems` (`btnQuickMoveContextConv`).
   - `GetSupertip` dynamically renders current shortcut bindings; `InvalidateRibbon()` refreshes tooltips after settings changes.
   - `#if DEBUG` loads `QuickMove.CustomRibbon.Debug.xml` (appends `DEBUG` to labels) so Debug builds are visually distinguishable inside Outlook.

3. **Move & Browse Execution (`ThisAddIn.cs` + `FolderSelector.xaml.cs`)**
   - `quickMoveCalled()` and `quickBrowseCalled()` currently execute only when `activeExplorer.CurrentFolder` uses an `OlViewType.olTableView` with `TableView.ShowConversationByDate == true`, enumerating `OlItemType.olMailItem` folders under `Application.Session.DefaultStore.GetRootFolder()`.
   - `FolderSelector` strips the root mailbox prefix for display, precomputes normalized search keys via `NormalizeForSearch` (Unicode `FormD` decomposition stripping `NonSpacingMark` diacritics + common Latin ligature/letter folding + lowercasing) for full case- and accent-insensitive substring filtering, and supports wrap-around `Up`/`Down`, `Home`/`End`, `Enter`/double-click, and `Esc`.
   - `quickMoveCalled()` checks `selection.GetSelection(OlSelectionContents.olConversationHeaders)` first (moving all `MailItem` entries in each `ConversationHeader.GetItems()`), falling back to iterating `selection` directly. `quickBrowseCalled()` assigns `activeExplorer.CurrentFolder = foundFolder`.

---

## Build, Debug & Packaging Commands

> **Important:** `QuickMove.csproj` is a legacy .NET Framework / VSTO MSBuild project (`ToolsVersion="17.0"`). **Do not use `dotnet build`** — always use Visual Studio's `MSBuild.exe` (and `devenv.com` for `.vdproj` installer builds).

### 1. Build the Add-in (`MSBuild.exe`)

Locate MSBuild via `vswhere.exe` (on VS 2022 Community: `C:\Program Files\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\MSBuild.exe`).

`QuickMove.csproj` enables `<SignManifests>true</SignManifests>` with `<ManifestKeyFile>QuickMove_1_TemporaryKey.pfx</ManifestKeyFile>`, while `*.pfx` files are gitignored. For CLI compilation checks when the signing certificate is absent, pass `/p:SignManifests=false`:

```powershell
# Compile check (Debug)
& "C:\Program Files\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\MSBuild.exe" `
  "C:\GitHub\outlook-quickmove\src\QuickMove\QuickMove.csproj" `
  /p:Configuration=Debug /p:SignManifests=false /v:minimal

# Compile check (Release)
& "C:\Program Files\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\MSBuild.exe" `
  "C:\GitHub\outlook-quickmove\src\QuickMove\QuickMove.csproj" `
  /p:Configuration=Release /p:SignManifests=false /v:minimal
```

When a valid `.pfx` / test certificate is configured in Visual Studio, omit `/p:SignManifests=false` so VSTO generates signed `.vsto` and `.dll.manifest` artifacts.

### 2. Build the MSI Installer (`devenv.com`)

`AddInSetup.vdproj` cannot be built by `MSBuild.exe`; it requires Visual Studio (`devenv.com`) with the **Microsoft Visual Studio Installer Projects** extension installed:

```powershell
& "C:\Program Files\Microsoft Visual Studio\2022\Community\Common7\IDE\devenv.com" `
  "C:\GitHub\outlook-quickmove\src\QuickMove\QuickMove.sln" `
  /Build "Release|Any CPU" `
  /Project "C:\GitHub\outlook-quickmove\src\AddInSetup\AddInSetup.vdproj"
```

- Installer outputs are written to `src\AddInSetup\Release\QuickMoveSetup.msi` and `src\AddInSetup\Release\setup.exe` (gitignored via `[Rr]elease/` and `*.msi`).
- The installer registers `HKPU\Software\Microsoft\Office\Outlook\Addins\QuickMove.QuickMove` with `Manifest = file:///[TARGETDIR]QuickMove.vsto|vstolocal` and `LoadBehavior = 3`.

### 3. Debugging & Verification

- There is currently no automated test project in the solution.
- Launching `Debug|Any CPU` from Visual Studio (`F5`) registers the add-in locally and starts `outlook.exe` (`#Software\Microsoft\Office\16.0\Outlook\InstallRoot\Path#outlook.exe`). Look for the `DEBUG` suffix on the Ribbon group/buttons and WPF dialog titles to confirm the development build is loaded rather than an installed MSI version.

---

## Project Conventions & Gotchas

1. **Modal Dialog Hook Suppression:**
   Every modal dialog (`ShowDialog()`) invoked while the add-in is running **must** wrap its lifetime with `shortcutManager?.SetModalOpen(true)` and a `finally { shortcutManager?.SetModalOpen(false); }` block so the `WH_KEYBOARD` hook does not re-trigger actions while a dialog is open.

2. **Ribbon XML Parity (`CustomRibbon.xml` & `CustomRibbon.Debug.xml`):**
   Keep control IDs, callbacks (`onAction`, `getSupertip`), `imageMso` icons, and `keytip` attributes synchronized between `CustomRibbon.xml` and `CustomRibbon.Debug.xml` (preserving the `DEBUG` label suffix in the Debug file). Any new Ribbon XML file must have `<EmbeddedResource Include="..." />` in `QuickMove.csproj`.

3. **Shortcut Validation Invariants (`ShortcutBinding.cs`):**
   - Function keys (`F1`–`F24`) are valid with or without modifiers.
   - All other keys require `Ctrl` and/or `Alt` (so plain typing or `Shift+<Key>` in Outlook editors/search boxes is never intercepted).
   - The `Windows` modifier key is never allowed.
   - `QuickMove` and `QuickBrowse` must not share the same non-empty shortcut.

4. **Outlook COM Interop Safety:**
   - Outlook COM collections (`Folders`, `Selection`, `SimpleItems`) are **1-based** (`for (int i = 1; i <= items.Count; i++)`), not 0-based.
   - Folders and selections in Outlook can contain non-mail items (`MeetingItem`, `AppointmentItem`, `ReportItem`, `PostItem`). Always type-check (`is Outlook.MailItem`) rather than blindly casting COM collection elements.
   - Keep `WH_KEYBOARD` hook callbacks fast and non-blocking; never call Outlook COM methods inside `HookCallback` except lightweight foreground-readiness checks, and dispatch actual Outlook operations via `_dispatcher.BeginInvoke`.

5. **Dark Mode Support in WPF Windows:**
   WPF windows check `HKCU\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize` (`AppsUseLightTheme == 0`) on construction and apply explicit dark brushes in `ApplyDarkTheme()`. Follow the same pattern when adding controls or new dialogs.

6. **Version Bump Checklist:**
   When releasing a new version, update all three locations together:
   - `src/QuickMove/ThisAddIn.cs` -> `public static string version = "X.Y.Z";`
   - `src/QuickMove/Properties/AssemblyInfo.cs` -> `AssemblyVersion("X.Y.Z.0")` & `AssemblyFileVersion("X.Y.Z.0")`
   - `src/AddInSetup/AddInSetup.vdproj` -> `"ProductVersion" = "8:X.Y.Z"` and rotate `"ProductCode"` + `"PackageCode"` GUIDs (keep `"UpgradeCode"` constant so existing installations upgrade cleanly).

7. **Generated / Designer Files:**
   Do not manually edit `ThisAddIn.Designer.cs`, `ThisAddIn.Designer.xml`, `Properties/Resources.Designer.cs`, or `Properties/Settings.Designer.cs` unless updating `Settings.settings` / `Resources.resx` in tandem with Visual Studio's single-file generators.
