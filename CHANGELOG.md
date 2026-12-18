# Changelog

All notable changes to **AIMC (AI Mail Checker)** are documented in this file.
Format based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/).

---

## [0.8.7] — 2026-12-18

### Improved
- **Carry Over Still-Unread Emails Into Newer Digests (`src/outlook.py`, `src/ai.py`, `src/core.py`, `src/ui.py`, `src/ui_i18n.py`):**
  - Added `outlook.reinclude_unread` (enabled by default, configurable in Outlook → Advanced Filters across all 10 languages): previously analyzed emails that are still **unread**, **unanswered / not forwarded**, and within the configured `lookback_hours` window are automatically included in the next digest so the latest digest always reflects all current unread mail for the period (older emails outside `lookback_hours` are never pulled).
  - Added a duplicate-digest guard in `run_check()` (including per-mailbox scope): if no new emails arrived since the last check, AI is skipped and no duplicate digest is created because the latest digest already contains the unread items.
  - Added 3 regression tests covering lookback cutoff enforcement, duplicate-digest suppression, and per-mailbox unread carry-over (52 tests total).

---

## [0.8.6] — 2026-12-15

### Security & Stability Hardening (Full Codebase Audit)
- **Tkinter GUI & System Tray Reliability (`src/ui.py`):**
  - Fixed a `bind_all` clipboard/context-menu leak on `TrayMonitor`'s shared Tk host that could raise `tk.TclError` after closing and reopening Settings or Feedback.
  - Unbound `<MouseWheel>` scroll handlers and cancelled pending `after()` timers on window close and live language switches; made `_safe_ui()` strictly main-thread-safe across `SettingsWindow`, `SetupWizardWindow`, `FeedbackDialog`, and `InstallerWindow`.
  - Guarded `InstallerWindow` against mid-install window close (`WM_DELETE_WINDOW`) and reset error styling on retry; prevented stale async provider test/model responses from overwriting a newly selected provider; fixed Outlook tab staying stuck on "Loading mailbox list..." after language change when Outlook is closed.
  - Hardened `TrayMonitor` against `_on_ready` registry errors, `_refresh_unread_indicator` racing with `"busy"` state, `_animator_loop` shutdown lost-wakeup, Win32 `HICON` handle leaks, and unhandled `os.startfile` errors.
- **AI Classification, Privacy & Digest Security (`src/ai.py`, `src/outlook.py`):**
  - Blocked arbitrary URL injection (`https://`, `file://`) from unmatched AI output by stripping AI-supplied `open_url` values and enforcing `aimail://open/` scheme validation in HTML digest rendering; validated `attachments` types before rendering.
  - Fixed negated invoice phrases (`"ще не оплачено"`, `"not yet paid"`, `"to be paid"`) being misclassified as paid/settled, and prevented older handled emails in the same thread/chunk from superseding newer urgent follow-ups.
  - Preserved `last_run_ts` on failed runs and `--offline-preview` so weekend/outage lookback extension keeps working; defaulted blank `openai_compatible` `base_url` to `http://localhost:11434/v1` across analysis and tests; filtered Gemini `thought` parts, handled `content: null`, and sanitized `fetch_available_models()` errors.
  - Improved Outlook COM reliability: pass `StoreID` to `GetItemFromID` when marking posted digests unread, sort unread digests newest-first before checking urgent flags, index Sent Items across stores for cross-store attachment forwards, preserve forward timestamps/labels, fix `_reply_badge` word-boundary check, and explicitly type Win32 Toolhelp handles.
- **Core Storage, Self-Updater & CI (`src/core.py`, `src/updater.py`, `.github/workflows/`, `build_exe.bat`):**
  - Eliminated intra-process `state.json` write races via unique per-write temp files, `os.replace` retries, and `STATE_LOCK` serialization; added midnight schedule catch-up, null-field state recovery, HKCU/HKLM trust separation, safer `install_per_user` binary replacement and config preservation, and localized window closing.
  - Validated every GitHub update redirect target *before* following and validated `release_url` before opening in browser; closed sibling `AIMailChecker.exe` windows before swapping and added an `Else` restart/cleanup fallback in the update `.vbs` helper.
  - Added pre-build `__version__ == tag` verification and test execution in `release.yml`, `errorlevel` checks in `build_exe.bat`, and 8 new regression tests (49 total).

---

## [0.8.5] — 2026-12-15

### Added & Improved
- **Animated Glanceable Tray Status Icons (`src/ui.py`):**
  - Added 4× supersampled, in-memory cached animated tray icon states with a zero-CPU-at-rest animator thread (`_animator_loop()`):
    - `waiting` (dimmed desaturated icon when Classic Outlook is closed),
    - `idle` (crisp full-color brand icon when Outlook is active and all digests are read),
    - `pending` (rotating sky-blue sweep arc while waiting for Outlook sync),
    - `busy` (rotating amber spinner during mail check / AI analysis),
    - `unread` (gentle emerald breathing indicator),
    - `urgent` (pulsing crimson `!` heartbeat),
    - `error` (pulsing red `✕` badge, now also triggered accurately when `run_check()` returns `ok=False`).

---

## [0.8.4] — 2026-12-15

### Improved
- **High-Contrast Sidebar Update Button (`src/ui.py`, `src/ui_i18n.py`):**
  - Replaced the subtle pale-blue Home update banner with an unmistakable emerald (`#059669`) sidebar CTA button (`↑ Update to vX.Y.Z`, localized across all 10 languages) right in place of "Check for updates", visible across all 5 tabs with live download progress (`0%…100%`) and a compact "What's new ↗" link underneath.

---

## [0.8.3] — 2026-12-15

### Improved
- **Instant In-Process Tray Window Opening (`src/ui.py`):**
  - Switched `TrayMonitor` to `pystray.run_detached()` with a lightweight hidden main-thread Tk host (`_ui_queue`) so clicking the tray icon opens the Control Center (`SettingsWindow`, ~0.3s) and Feedback dialog (`FeedbackDialog`, ~0.1s) directly in-process without spawning a new 26.5 MB PyInstaller `--onefile` subprocess or re-extracting `%TEMP%\_MEI*` DLLs.
  - Added instant `bring_to_front()` focusing when the window is already open, clean shutdown coordination for 1-click self-updates/uninstalls, and `_safe_ui()` guards across all `SettingsWindow` background worker callbacks.

---

## [0.8.2] — 2026-12-15

### Added
- **Built-In Feedback & Bug Report Dialog (`src/ui.py`, `src/outlook.py`, `src/core.py`, `main.py`, `src/ui_i18n.py`):**
  - Added a dedicated "Feedback / Report bug" button in the Control Center sidebar footer, tray menu, and `--feedback` CLI flag opening a clean Windows 11 Fluent `FeedbackDialog` (localized across all 10 languages).
  - Added `create_feedback_draft()` to open a pre-filled Classic Outlook email draft addressed to `oleksandr@shevchuk.vn.ua` with optional `aimc_diagnostics.txt` attached (with automatic clipboard fallback if Outlook COM is unavailable).
  - Added `build_diagnostic_report()` and `sanitize_diagnostic_text()` to attach technical metadata and recent logs while strictly scrubbing API keys, tokens, email addresses, payment cards, IBANs, OTP codes, and Windows usernames.

---

## [0.8.1] — 2026-12-15

### Improved
- **Quiet Background Tray Notifications (`src/ui.py`):**
  - Removed noisy Windows toast popups on Outlook startup, minimum-interval skips (`min_interval_minutes`), silent scheduled Outlook launches, and empty automatic checks (status remains visible in the tray tooltip and logs).
  - Automatic checks now notify only when a new digest is actually delivered or an error occurs, while manual tray actions continue to provide immediate feedback.
- **Trigger Mode in Digest Email Subject (`src/outlook.py`, `src/ai.py`, `src/i18n.py`):**
  - Added localized trigger tags (`On Startup`, `Schedule HH:MM`, `Manual` across all 10 languages) directly in the `AI Digest` email subject so users can see at a glance how each digest was triggered.

---

## [0.8.0] — 2026-12-15

### Improved
- **Smart 2-Minute Windows Boot Grace Period (`src/core.py`, `src/ui.py`):**
  - Added `get_windows_uptime_seconds()` (`kernel32.GetTickCount64`) and `boot_grace_remaining_seconds(120.0)` so `TrayMonitor` automatically waits until Windows has been up for at least 2 minutes before silently launching Classic Outlook, running scheduled checks, or polling Outlook COM for the unread badge.
  - Prevents early-boot Outlook Object Model Guard prompts caused by Windows Security Center and antivirus services (Windows Defender / ESET) still initializing right after reboot, while keeping the fast `45s` check delay throughout the rest of the day.
  - Kept `schedule.launch_outlook_on_schedule` enabled by default so scheduled checks run reliably even when Outlook is closed.

---

## [0.7.9] — 2026-12-15

### Added & Improved
- **Silent Minimized Outlook Launch on Scheduled Checks (`src/outlook.py`, `src/ui.py`, `src/core.py`):**
  - Added `find_outlook_exe()` (Windows `App Paths` registry + standard Office installation fallback) and `launch_outlook_minimized()` using `/recycle` and `SW_SHOWMINNOACTIVE` so scheduled morning/afternoon checks still run when Classic Outlook is closed without stealing focus.
  - Added `schedule.launch_outlook_on_schedule` (enabled by default) with a dedicated toggle in both the Schedule tab and Setup Wizard Step 5, localized across all 10 languages (`src/ui_i18n.py`).
  - Coordinated silent-launch handoff in `TrayMonitor._background_loop()` so `OUTLOOK.EXE` completes mail sync (`outlook_start_delay_sec`) and executes under the scheduled trigger (`Розклад HH:MM`) without duplicating an `outlook_start` check.
- **60-Minute Sleep Catch-Up for Scheduled Slots (`src/core.py`):**
  - Added `find_due_schedule_slot()` so scheduled checks missed while the PC was asleep still run within 60 minutes of waking up, while automatically skipping slots already satisfied by a later run (`last_run_ts >= slot_dt`).

---

## [0.7.8] — 2026-12-14

### Fixed
- **Zero-Overflow Layout & Auto-Hiding Scrollbars (`src/ui.py`):**
  - Expanded default window sizes to `780×680` for `SetupWizardWindow` and `960×715` for `SettingsWindow` (safely clamped to screen bounds) and tightened Step 3 spacing so every wizard step (including the Step 3 privacy callout) and all 5 Settings tabs fit cleanly without scrolling.
  - Removed fixed `uniform` column squeezing on the Setup Wizard stepper so longer localized labels (e.g. `Ключ і модель`) never clip.
  - Updated `_ScrollablePage` to automatically hide its vertical scrollbar whenever content fits inside the viewport, displaying it only when expanded sections or many mailboxes overflow.

---

## [0.7.7] — 2026-12-14

### Improved
- **Beginner-Friendly Setup Wizard (`src/ui.py`, `src/ui_i18n.py`):**
  - Split AI configuration into two dedicated, jargon-free steps: Step 2 (4 clickable provider cards with plain-language badges and privacy notes) and Step 3 (linear 1–2–3 flow: prominent "Get API Key ↗" button, key input + Paste/Show, "Test connection & load models", and model picker right below).
  - Added a clear amber privacy callout on cloud providers noting that free-tier models may train AI on submitted text while Paid APIs and Local Ollama do not.
  - Simplified Step 1 (clean native language names), Step 4 (calm closed-Outlook guidance, fixed `AI Digest` folder), Step 5 (friendly schedule presets and clear Registry Editor confirmation note for 1-click Outlook links), and Step 6 (single non-contradictory next-step option + localized `wiz_no_digest_yet`).
- **Simplified Control Center Across All 5 Tabs (`src/ui.py`, `src/ui_i18n.py`):**
  - Made Home summary tiles clickable to jump straight to Provider / Outlook / Schedule, added a quick setup banner when AI is not connected yet, and localized Outlook open-folder dialogs.
  - Added provider tagline and amber free-tier privacy callout on the Provider tab.
  - Promoted "Enable 1-click email opening" above advanced settings and introduced clean collapsible sections (`_make_collapsible_card`) for advanced Outlook filters and Schedule timers.
  - Separated Language (with clean native names) and optional AI Sorting Rules into distinct cards on the Criteria tab and added `_safe_ui()` guards for background callbacks.

---

## [0.7.6] — 2026-12-13

### Security & Reliability
- **Process-Verified Window Closing (`src/core.py`):** Hardened `close_other_app_windows()` to verify the owning process executable via `OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION)` + `QueryFullProcessImageNameW`, closing only `AIMailChecker.exe` (or `python.exe`/`pythonw.exe` in dev mode) and never browsers, Explorer, or editors whose titles contain `AI Mail Checker`.
- **Strict `.sha256` Asset Selection & Filename Parsing (`src/updater.py`):** Preferred exact `<asset_name>.sha256` release assets and added `_parse_sha256_for_asset()` supporting GNU (`hash  filename`) and BSD (`SHA256 (filename) = hash`) formats with strict fail-closed matching against `AIMailChecker.exe`.
- **Subject Redaction Before Cloud AI (`src/ai.py`):** Applied `redact_sensitive_text()` to email subjects in addition to bodies before cloud AI calls (masking OTP codes, cards, and IBANs while keeping authoritative subjects in the local Outlook digest).
- **Safe DPAPI Failure Preservation & Single-Move Corrupt Quarantine (`src/core.py`):** Preserved undecrypted `dpapi:...` blobs across `save_config()` when DPAPI fails transiently (keeping in-memory `api_key` empty), and quarantined corrupt JSON files via `os.replace()` instead of repeatedly copying `.corrupt.*` backups on every tray poll.

### Improved
- **Priority-Aware Cross-Chunk Thread Superseding (`src/ai.py`):** Prevented unhandled lower-priority (`fyi`) follow-ups in a later chunk from burying unresolved `urgent`/`invoices`/`important` threads, while still allowing genuinely handled (`replied`/`forwarded`/paid) follow-ups to resolve and demote the thread.
- **Weekend-Safe Incremental Lookback Window (`src/ai.py`):** Extended incremental (`ignore_seen=False`) checks via `_effective_lookback_hours()` to `max(lookback_hours, now - last_run_ts)` capped at 96 hours so Monday morning checks never miss weekend emails, while preserving exact `lookback_hours` for "Check all in period".
- **Digest Coverage-Gap Indicator (`src/ai.py`, `src/outlook.py`, `src/i18n.py`):** Added a subtle 10-language footer warning shown only when `unaccounted_count > 0` emails were neither classified nor counted in `skipped_count`.

---

## [0.7.5] — 2026-12-13

### Fixed
- **Authoritative Office Policies Trusted Protocols & Standalone UAC `.reg` Fallback (`src/core.py`, `src/ui.py`):**
  - Updated `is_aimail_protocol_trusted()` to check only `Software\Policies\Microsoft\Office\{16,15,14}.0\Common\Security\Trusted Protocols\All Applications\aimail:` (`HKCU`/`HKLM`), eliminating false-positive "Active" status when Windows blocked non-elevated writes to `Policies` and only the ignored non-Policies Office key existed.
  - Updated `apply_trust_aimail_protocol()` to automatically generate a UTF-16 `trust_aimail_protocol.reg` in `%TEMP%` and open Registry Editor (UAC) whenever direct writes to `HKCU\Software\Policies\...` are blocked — works reliably from standalone `AIMailChecker.exe` without requiring an external `.reg` file.
  - Scheduled delayed status-badge refreshes (`2s`/`5s`) in `SettingsWindow` after UAC confirmation.

---

## [0.7.4] — 2026-12-13

### Fixed
- **Ctrl+V Double-Paste on Latin Keyboard Layouts (`src/ui.py`):** Fixed `_install_clipboard_bindings()` so Tk's built-in class-level `<<Paste>>`/`<<Copy>>`/`<<Cut>>`/`<<SelectAll>>` handles Latin layouts once without being pasted a second time by `bind_all("<Control-KeyPress>")`, while preserving full `Ctrl+C/V/X/A` support on Cyrillic/non-Latin layouts. Unified `SettingsWindow` and `SetupWizardWindow` on the same shared clipboard helper.
- **Installer Progress Localization (`src/core.py`):** Matched `install_per_user()` progress step messages to the installer's detected OS/saved language (Ukrainian on `uk`, English on other locales).

---

## [0.7.3] — 2026-12-13

### Added
- **6-Step First-Run Setup Wizard (`src/ui.py`, `src/core.py`, `main.py`, `src/ui_i18n.py`):**
  - Added a Windows 11 Fluent `SetupWizardWindow` with live 10-language switching (`uk`, `en`, `pl`, `de`, `es`, `fr`, `it`, `pt`, `tr`, `ru`), 6-step visual progress stepper, and layout-independent clipboard helpers:
    1. Language selection & local-first privacy overview
    2. AI Provider selection (Gemini / OpenAI / Claude / Local Ollama), API key creation/paste, connection check & optional Skip
    3. Dynamic model selection with All / Free / Paid tier filter
    4. Classic Outlook mailbox selection, digest scope (`combined` vs `per_mailbox`), and target folder
    5. One-click Outlook links fix (`trust_aimail_protocol`), daily check schedule, lookback window & Windows autostart
    6. Setup summary & optional immediate first mail check directly inside the wizard
  - Automatically launches after fresh per-user installation via `InstallerWindow` while never interrupting existing upgraded users (`needs_first_run_wizard()`).
  - Added `--wizard` CLI flag in `main.py`, a "Setup wizard" quick button in `SettingsWindow` sidebar footer, and background tray suppression while initial setup is incomplete.

### Fixed
- **Clean & Reliable Per-User Uninstaller (`src/core.py`):**
  - Closed open log file handles (`logging.shutdown()`) and displayed the final completion dialog **before** spawning the silent UTF-16 `.vbs` folder-cleanup helper (with 30 retries), preventing the modal dialog from locking `%LOCALAPPDATA%\AIMailChecker` until `.vbs` timed out.
  - Added `close_other_app_windows()` (`WM_CLOSE`) during install and uninstall so open Settings or Setup Wizard windows release file locks cleanly.
  - Added automatic UAC `.reg` cleanup fallback during interactive uninstall whenever `HKCU\Software\Policies\Microsoft\Office\...\Trusted Protocols\...\aimail:` remains protected by Windows.

---

## [0.7.2] — 2026-12-13

### Fixed
- **Reliable Invoice Classification & Rescue (`src/outlook.py`, `src/ai.py`, `src/core.py`):**
  - Expanded `INVOICE_RESCUE_RE` to cover Ukrainian/Russian/English billing inflections (`рахунк*`, `розрахунк*`, `рахунок+акт`, `акт виконаних/наданих`, `фактур*`, `до сплати`) across subject, sender name, and attachment names.
  - Strengthened `JSON_SCHEMA_INSTRUCTIONS` and `DEFAULT_PROMPT` so unpaid/unhandled invoices (including PDF-only bills without an amount in the email body) are never demoted to `fyi`.
  - Added deterministic invoice rescue in `_enrich_with_links()` to promote unhandled, non-paid, non-duplicate invoice items accidentally placed in `fyi` back into `invoices`, while keeping forwarded/paid/duplicate notices in `fyi`.

---

## [0.7.1] — 2026-12-13

### Fixed
- **Chronological AI Input Ordering (`src/ai.py`):** Sorted emails chronologically (oldest → newest) before sending them to the AI so models accurately follow event timelines, follow-ups, and invoice → payment resolutions, while keeping digest sections sorted newest-first for reading.
- **Newer-Chunk Thread Superseding (`src/ai.py`):** When >20-email chunks overlap on a `ConversationID`, the later (newer) chunk's item cleanly supersedes the older chunk's entry so the latest status and `aimail://` link are preserved.

---

## [0.7.0] — 2026-12-13

Major security, reliability, and privacy hardening release.

### Security
- **Eliminated Gemini API Key Leakage (`src/ai.py`):** Moved all Gemini REST requests from `?key=` query parameters to the `x-goog-api-key` header and added `_sanitize_secrets()` scrubbing across logs, UI error dialogs, and `state.json` history.
- **Windows DPAPI Secret Encryption (`src/core.py`):** Cloud provider API keys in `config.json` are now automatically encrypted per Windows user via Win32 `CryptProtectData` (`dpapi:...`) with seamless legacy plaintext migration.
- **Fail-Closed Self-Updater (`src/updater.py`):** Enforced mandatory SHA-256 checksum verification, exact asset byte-size verification, 150 MB upper cap, and strict HTTPS GitHub host whitelisting (`github.com`, `*.githubusercontent.com`).
- **Strict `aimail://` Token Validation (`main.py`):** Enforced `aimail` scheme and `^[0-9a-f]{12}$` regex validation before looking up local Outlook links.
- **Prompt Injection Defense & Sensitive Data Redaction (`src/ai.py`, `src/core.py`):** Wrapped email inputs in sanitized `<email>` boundaries with explicit untrusted-data instructions, enforced authoritative Outlook `sender`/`subject` in digests, and redacted Luhn-checked card numbers, IBANs, explicit passwords/PINs, and OTP codes before cloud AI calls.

### Fixed & Improved
- **Rollback-Safe `.exe` Swap (`src/updater.py`, `src/core.py`):** Updater now moves `AIMailChecker.exe → .old` before moving `.new → .exe`, rolling back automatically on error and cleaning up stale `.old` files on next startup.
- **Atomic Config & State Storage (`src/core.py`):** Writes `config.json` and `state.json` via `.tmp` + `fsync` + `os.replace`, backing up any corrupt JSON to `*.corrupt.<timestamp>` instead of silently wiping settings.
- **Accurate Cross-Chunk Deduplication (`src/outlook.py`, `src/ai.py`):** Stores `ConversationID` on `EmailMessage` and deduplicates >20-email chunks by `ConversationID` (or `(subject, sender)`), preventing silent loss of distinct invoices sharing a subject.
- **Per-Mailbox Partial Failure State Preservation (`src/ai.py`):** Persists `state.json` (links and `seen_ids`) immediately after each delivered mailbox and retains in-memory state in `except`.
- **Resilient AI Client (`src/ai.py`):** Guarded `_match_email` against empty/short subjects, hardened `_extract_json` + added 1 JSON retry, bumped Claude `max_tokens` to 8192, honored `Retry-After` on HTTP 429, omitted `temperature` for OpenAI reasoning models (`o1`/`o3`/`o4`/`gpt-5`), validated OpenAI hosts via `urlparse`, increased local Ollama timeout to 120s (10-email batches), and switched Win32 mutex checks to `WinDLL(..., use_last_error=True)`.
- **SemVer Pre-Release & Rate Limit Handling (`src/updater.py`):** Fixed `is_newer_version` so pre-releases (`1.0.0-rc1`) sort before final `1.0.0`, and added clear HTTP 403 GitHub rate-limit handling.
- **Installer, Uninstaller & CLI Polish (`main.py`, `src/ui.py`, `src/core.py`, `src/ui_i18n.py`):** Added opt-in Trusted Protocols checkbox in Installer Wizard, optional `config.json` preservation prompt during interactive uninstall, subtle privacy notice on the AI Provider tab, `sys.stdout is not None` guard for `pythonw`, localized link errors, and strict CLI flag validation (`--all`/`--offline-preview` require `--check-now`).
- **Automated Tests & CI (`tests/`, `.github/workflows/ci.yml`):** Added comprehensive unit tests and GitHub Actions CI (`ruff` + `pytest`), pinned dependency ranges in `requirements.txt`, and migrated changelog to `CHANGELOG.md`.

---

## [0.6.9] — 2026-12-13

### Changed
- **Dynamic Gemini Model Fallback (`src/ai.py`):** Removed hardcoded model version lists; extracts replacement models automatically from Google HTTP 404 notices and falls back across rolling aliases (`gemini-flash-lite-latest`, `gemini-flash-latest`).
- **Uniform Navigation Rail Labels (`src/ui_i18n.py`):** Standardized all 5 sidebar items across all 10 languages to clean single-word labels.

---

## [0.6.8] — 2026-12-13

### Changed
- Merged **Test AI Connection** and **Refresh list** into one **Test connection & load models** button across all 10 UI languages and widened the Model dropdown (`src/ui.py`, `src/ui_i18n.py`).

---

## [0.6.7] — 2026-12-13

### Added & Fixed
- Full 10-language live desktop UI localization (`src/ui_i18n.py`, `src/ui.py`) for `SettingsWindow`, `InstallerWindow`, right-click menus, and dynamic `TrayMonitor` menus.
- Reordered AI Provider tab (`Provider + Get API` → `API Key + Test` → `Model`) and hid `Base URL` for cloud providers.
- Fixed `remove_trust_aimail_protocol()` on Windows policy-restricted registry keys via UAC `.reg` fallback and wrapped card subtitles (`src/core.py`, `src/ui.py`).

---

## [0.6.6] — 2026-12-13

### Fixed
- Stripped PyInstaller 6 `_PYI_*` bootloader variables in `clean_subprocess_env()` and `.vbs` update helper to prevent `Failed to load Python DLL ...\_MEI...\python312.dll` after restart (`src/core.py`, `src/updater.py`).

---

## [0.6.5] — 2026-12-13

### Fixed
- Bundled `win32timezone` explicitly for frozen `.exe` Outlook COM datetime reading (`src/outlook.py`, `.github/workflows/release.yml`, `build_exe.bat`).
- Fixed layout-independent `Ctrl+C/V/X/A` in Tkinter + added right-click clipboard menu and Paste button (`src/ui.py`).
- Improved empty-window status messages (`src/ai.py`).

---

## [0.6.4] — 2026-12-13

### Fixed
- Replaced `cmd.exe` helpers with native `wscript.exe` (UTF-16 `.vbs`) for zero console/Terminal flash and clean `%TEMP%\_MEI*` release (`src/updater.py`, `src/core.py`, `src/ui.py`).

---

## [0.6.3] — 2026-12-13

### Added & Fixed
- Auto-selected default Classic Outlook mailbox as `target_store` during install and first Settings load (`src/core.py`, `src/ui.py`).

---

## [0.6.2] — 2026-12-13

### Added
- Direct **Get API** button next to the AI Provider selector opening the official API key portal (`src/ui.py`).

---

## [0.6.1] — 2026-12-13

### Added
- Guided Windows 11 Fluent Installer Wizard (`InstallerWindow`) with live progress bar and Windows Installed Apps metadata (`InstallDate`, `QuietUninstallString`).
- 10-language localized HTML digest (`src/i18n.py`, `src/outlook.py`), English default prompt, and clickable author GitHub link.

---

## [0.6.0] — 2026-12-13

### Added
- Built-in GitHub Releases self-updater (`src/updater.py`) + automated `.github/workflows/release.yml` Windows build pipeline.
- Windows 11 Fluent Desktop UI, 5 live tray indicators, Outlook-start toast notifications, and compact Classic Outlook HTML digest.
