# AIMC (AI Mail Checker) — Changelog

**Author:** Oleksandr Shevchuk

---

## v0.6.9 (2026-12-13) — Dynamic Gemini 404 Fallback & Uniform Sidebar Labels

### Improved
- **Dynamic Gemini Model Fallback (`src/ai.py`):**
  - Removed hardcoded model version lists in favor of Google's rolling aliases (`gemini-flash-lite-latest`, `gemini-flash-latest`).
  - When a deprecated Gemini model returns `HTTP 404` recommending a replacement (`models/gemini-...`), AIMC automatically extracts and falls back to the suggested model without failing the check.
- **Uniform Navigation Rail Labels (`src/ui_i18n.py`):**
  - Standardized all 5 sidebar navigation items across all 10 languages to clean single-word labels without parentheses or mixed punctuation (e.g., `Home · Provider · Outlook · Schedule · Criteria` / `Головна · Провайдер · Outlook · Розклад · Критерії`).

---

## v0.6.8 (2026-12-13) — Unified "Test Connection & Load Models" Action

### Improved
- **Unified AI Check & Model Refresh (`src/ui.py`, `src/ui_i18n.py`):**
  - Merged **Test AI Connection** and **Refresh list** into a single **Test connection & load models** button (localized across all 10 UI languages).
  - One click fetches the latest models from the selected provider API, auto-fills the first available model if the field is empty, and verifies live AI connectivity.
  - Expanded the Model selector combobox to full card width for a cleaner layout.

---

## v0.6.7 (2026-12-13) — Live 10-Language Desktop UI, Reordered AI Setup & Trusted Protocol Fix

### New & Improved
- **Full 10-Language Live Desktop UI Localization (`src/ui_i18n.py`, `src/ui.py`):**
  - Added a complete 10-language UI translation catalog (`en`, `uk`, `pl`, `de`, `es`, `fr`, `it`, `pt`, `tr`, `ru`) covering `SettingsWindow`, `InstallerWindow`, right-click clipboard menus, update banners, and dynamic `TrayMonitor` context menus.
  - Selecting a language in **Criteria & Language** now updates the entire interface immediately without restarting, preserves unsaved form edits and loaded mailboxes/models, and persists the selected language to `config.json`.
  - `InstallerWindow` automatically matches an existing `config.json` language or the current Windows UI language.
- **Streamlined AI Provider Tab (`src/ui.py`):**
  - Reordered setup into a natural 3-step flow: **1. AI Provider (+ Get API)** → **2. API Key (+ Paste / Show / Test Connection)** → **3. Model (+ Refresh list & tier filter)**.
  - Automatically refreshes the available model list after a successful connection test.
  - Hides the `Base URL` field for standard cloud providers (`Gemini`, `OpenAI`, `Claude`) and displays it dynamically only for `OpenAI-compatible / Local Ollama`.
- **Trusted Protocols Removal & Card Subtitle Wrapping (`src/core.py`, `src/ui.py`):**
  - Fixed `remove_trust_aimail_protocol()` on Windows policy-restricted registry keys (`HKCU\Software\Policies\...`) by avoiding `KEY_ALL_ACCESS` and launching an elevated `.reg` deletion fallback when needed.
  - Added proper subtitle wrapping (`wraplength=540`) in settings cards so long descriptions never clip at the right edge.

---

## v0.6.6 (2026-12-13) — Clean PyInstaller 6 Restart After Self-Update

### Fixed
- **PyInstaller 6 `_PYI_*` Environment Isolation (`src/core.py`, `src/updater.py`):**
  - Updated `clean_subprocess_env()` and the `.vbs` self-update helper to strip all PyInstaller 6 bootloader variables (`_PYI_APPLICATION_HOME_DIR`, `_PYI_ARCHIVE_FILE`, `_PYI_PARENT_PROCESS_LEVEL`, `_PYI_SPLASH_IPC`, `_MEI*`), preventing `Failed to load Python DLL ...\_MEI...\python312.dll` when relaunching after an auto-update or installer finish.

---

## v0.6.5 (2026-12-13) — Critical PyInstaller `win32timezone` Fix & Universal Clipboard

### Fixed & Improved
- **Fixed Outlook Reading in Portable `.exe` (`src/outlook.py`, `.github/workflows/release.yml`, `build_exe.bat`):**
  - Added explicit `import win32timezone` and `--hidden-import win32timezone` so PyInstaller bundles `win32timezone` required by `pywin32` COM datetime properties (`ReceivedTime`, `SentOn`).
  - Import errors during email reading are no longer swallowed silently, and item read errors now log at `WARNING` level.
- **Layout-Independent Clipboard & Right-Click Menu (`src/ui.py`):**
  - Fixed `Ctrl+V`, `Ctrl+C`, `Ctrl+X`, and `Ctrl+A` in Tkinter when using non-English keyboard layouts (Ukrainian, Russian, etc.) via virtual keycodes, with automatic newline stripping on single-line inputs.
  - Added a right-click context menu (`Cut / Copy / Paste / Select All`) on all text inputs plus a dedicated **«Вставити»** button next to the API key field.
- **Clearer Empty-Result Messages (`src/ai.py`):**
  - Distinguishes between 0 emails in the lookback window, all emails filtered out, and all emails already analyzed.

---

## v0.6.4 (2026-12-13) — Zero-Flash `wscript` Self-Updater & PyInstaller `_MEI` Fix

### Fixed
- **Zero Console / Windows Terminal Flash (`src/updater.py`, `src/core.py`):**
  - Replaced `cmd.exe` swap/uninstall helpers with native Windows GUI host `wscript.exe` (UTF-16 `.vbs` for full Unicode path support), completely eliminating console and Windows Terminal popups.
- **Eliminated PyInstaller `_MEI` Cleanup Warning (`src/core.py`, `src/updater.py`, `src/ui.py`):**
  - Added `clean_subprocess_env()` to strip `_MEIPASS2`, `TCL_LIBRARY`, `TK_LIBRARY`, and `_MEI*` from `PATH` across all child spawns.
  - Removed the blocking `messagebox` after staging an update so the old `.exe` exits immediately and cleanly releases `%TEMP%\_MEI*` before the new version launches.

---

## v0.6.3 (2026-12-13) — Silent Auto-Update Swap & Auto-Selected Digest Mailbox

### Fixed & Improved
- **Zero Console Flash During Auto-Update & Uninstall (`src/updater.py`, `src/core.py`):**
  - Removed `DETACHED_PROCESS` and replaced `timeout` with hidden `ping` + `STARTF_USESHOWWINDOW` (`SW_HIDE`) so swapping `AIMailChecker.exe` never flashes a console window.
- **Auto-Selected Target Mailbox for `AI Digest` (`src/core.py`, `src/ui.py`):**
  - During installation (and in Settings when stores load), automatically selects the default Classic Outlook mailbox for `AI Digest` whenever `target_store` is empty, without overwriting an already configured mailbox.

---

## v0.6.2 (2026-12-13) — Direct "Get API" Button in AI Provider Settings

### New & Improved
- **Direct "Get API" Button (`src/ui.py`):**
  - Added an **«Отримати API»** button directly next to the AI Provider selector (aligned cleanly above **«Оновити список»** in a 3-column grid) that opens the official API key page for the selected provider (Google AI Studio, OpenAI Platform, Anthropic Console, or Ollama).

---

## v0.6.1 (2026-12-13) — Fluent Installer Wizard, 10-Language Digest & English Prompt

### New & Improved
- **Guided Windows 11 Fluent Installer Wizard (`src/ui.py`, `src/core.py`, `main.py`):**
  - Double-clicking a downloaded `AIMailChecker.exe` (or running `--install`) now launches a dedicated Fluent Installer Wizard with installation details, autostart/settings options, and a live `0% → 100%` progress bar.
  - Added `InstallDate` and `QuietUninstallString` to the per-user Windows **Installed Apps** registry entry (`HKCU\...\Uninstall\AIMailChecker`).
- **10-Language Localized HTML Digest (`src/i18n.py`, `src/outlook.py`, `src/ai.py`):**
  - Expanded digest language selector to 10 popular languages (`uk`, `en`, `pl`, `de`, `es`, `fr`, `it`, `pt`, `tr`, `ru`).
  - All email digest UI chrome (subject counters, KPI tiles, section titles, invoice strip, table headers, turnaround badges like `Replied same day` / `Replied in N days`, and footer) now dynamically adapts to the selected digest language.
  - Multi-language tray urgent-subject detection (`URGENT_SUBJ_RE`) works across all 10 languages.
- **English Default AI Prompt (`src/core.py`, `src/ai.py`, `config.example.json`):**
  - Switched `DEFAULT_PROMPT` and JSON schema instructions to crisp English while instructing the AI to output summaries strictly in the selected digest language.
- **Clickable GitHub Link (`src/ui.py`):**
  - Clicking the author name in the sidebar footer opens the `sanchshevchuk/AIMC` GitHub repository in the default browser.

---

## v0.6 (2026-12-13) — GitHub Releases Auto-Updater & Public AIMC Release

### Highlights
- **Built-in Self-Updater (`src/updater.py`, `src/ui.py`, `main.py`):**
  - Automatic background check against GitHub Releases (`sanchshevchuk/AIMC`) every 24 hours, plus manual checks from the sidebar button, tray menu, and CLI (`--check-update`).
  - One-click in-app update banner on the Home dashboard with live download progress, PE header check, and SHA-256 checksum verification.
  - Safe executable swap-and-restart helper that replaces only `AIMailChecker.exe` while preserving `config.json`, `state.json`, and `logs/`, and syncs `DisplayVersion` in Windows Apps & Features.
  - Added automated GitHub Actions release workflow (`.github/workflows/release.yml`) to build `AIMailChecker.exe` + `.sha256` on `v*` tag pushes.
- **Windows 11 Fluent Desktop UI & System Tray (`src/ui.py`):**
  - DPI-aware layout with left Fluent navigation rail, card surfaces, 3-tile configuration summary, scrollable settings pages, and pinned footer bar.
  - Reliable AIMC taskbar icon via multi-size `iconphoto` and explicit Win32 `WM_SETICON`.
  - Guaranteed Outlook-start mail check after system boot/restart and Windows toast notifications for all tray actions and check outcomes.
  - Windows autostart enabled by default on installation (`autostart_windows: true`).
- **Compact Executive Outlook HTML Digest (`src/outlook.py`, `src/ai.py`):**
  - Classic Outlook Word-engine compatible HTML layout with brand header, semantic KPI strip, and section order: `Urgent & Deadlines → Needs Attention → Invoices & Payments → FYI`.
  - Clean single-paragraph recap per card (clickable full-width subject, structured `Amount | Due` strip for invoices, human-readable reply/forward turnaround badges, zero visual clutter).
  - Deterministic AI classification (`temperature: 0.0`) with chunked 20-email batching and thread deduplication.
- **Documentation:**
  - Complete English documentation ([README.md](README.md), [PROJECT_LOG.md](PROJECT_LOG.md)) and privacy-verified clean repository baseline.
