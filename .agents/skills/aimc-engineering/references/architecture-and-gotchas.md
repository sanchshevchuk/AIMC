# AIMC — Architecture & Hard-Won Gotchas Reference

## 1. Windows, PyInstaller 6 & Subprocess Gotchas

- **PyInstaller 6 `_PYI_*` Env Leak:** PyInstaller 6.x sets `_PYI_APPLICATION_HOME_DIR`, `_PYI_ARCHIVE_FILE`, `_PYI_PARENT_PROCESS_LEVEL`, `_PYI_SPLASH_IPC`, and `_MEIPASS2`. If inherited by a child `AIMailChecker.exe` after restart/update, it fails with `Failed to load Python DLL ...\_MEI...\python312.dll`. Always spawn child processes with `clean_subprocess_env()` (`src/core.py`) AND explicitly remove those vars inside the `.vbs` swap helper (`src/updater.py`).
- **Zero Console Flash & `_MEI` Cleanup:** Never use `cmd.exe` + `timeout` for update/uninstall helpers (opens Windows Terminal on Windows 11). Always launch native GUI `wscript.exe //B //Nologo <script.vbs>` (encoded UTF-16 for Unicode paths), and exit the old `.exe` immediately without a blocking `messagebox` so PyInstaller cleanly deletes `%TEMP%\_MEI*`.
- **PyInstaller Hidden Import for Outlook COM:** `pywintypes.datetime` dynamically imports `win32timezone` from C; PyInstaller misses it unless `import win32timezone` is explicit in `src/outlook.py` AND `--hidden-import "win32timezone"` is passed to PyInstaller. Never swallow `ImportError`/`ModuleNotFoundError` inside `fetch_recent_emails()`.
- **Win32 Mutexes & RDP Isolation:** Prefix mutexes/events with `Local\` (`Local\AIMailCheckerTrayMutex`, `Local\AIMailCheckerRunMutex`, `Local\AIMailCheckerStopEvent`) so multi-user Windows Server / RDS sessions stay isolated. Always use `try_acquire_mutex()` (`ctypes.WinDLL("kernel32", use_last_error=True)`) with explicit `argtypes`/`restype`.
- **Policy Registry Deletion (`WinError 5`):** `HKCU\Software\Policies\Microsoft\Office\...` denies `KEY_ALL_ACCESS` and non-elevated `DeleteKey`. Open with `winreg.KEY_READ` when enumerating and fall back to opening a UTF-16 `[-HKEY_CURRENT_USER\...]` `.reg` file via `os.startfile()` for UAC elevation when removing policy keys.

## 2. Tkinter / Windows 11 GUI Gotchas

- **DPI Scaling & Footer Clipping:** Call `SetProcessDpiAwareness(1)` before `tk.Tk()`, scale pixel sizes with `self._s(px)`, and always pack the bottom footer bar **first** with `side="bottom"` so action buttons are never clipped at 125–150% DPI.
- **Taskbar Icon Feather Bug:** Set `iconbitmap`, 4-size `iconphoto` (16/32/48/64), and explicit Win32 `WM_SETICON` (`ICON_SMALL`/`ICON_BIG`) **before** `update_idletasks()` / window realization so Windows never caches the default Tk feather icon.
- **Layout-Independent Clipboard:** Tkinter ignores `Ctrl+V/C/X/A` when Ukrainian/Russian keyboard layout is active. Keep the global `<Control-KeyPress>` handler matching Win32 virtual keycodes (`86/67/88/65`), returning `"break"`, plus the localized right-click menu and direct Paste button next to the API key field.
- **Live 10-Language Switching:** `_on_language_changed()` collects current unsaved form state, persists `prompt.language` to `config.json`, cancels `_poll_after_id`, rebuilds widgets while preserving loaded stores/models/update banner and rebuilding `_ctx_menu`. `TrayMonitor` uses dynamic `MenuItem` callables (`lambda _i: self._t(...)`) so tray labels update on next right-click without restart.
- **Sidebar Aesthetic Preference:** Keep the 5 left navigation items uniform single-word labels with **no icons**, **no parentheses**, and **no mixed punctuation** (`Головна · Провайдер · Outlook · Розклад · Критерії` / `Home · Provider · Outlook · Schedule · Criteria`).

## 3. Classic Outlook & AI Classification Gotchas

- **Word HTML Engine:** Classic Outlook renders HTML via Microsoft Word — use nested `<table>` layouts, inline styles + `bgcolor`, zero CSS `flex`/`grid`, and `_esc()` (`html.escape`) on every dynamic field.
- **Section Order & Card Style:** `Urgent & Deadlines → Needs Attention → Invoices & Payments → FYI`. Single concise paragraph per card (no `КОНТЕКСТ:`/`ДІЯ:` clutter, no `Відкрити →` column, no `Без відповіді` badge — only show human-readable reply/forward turnaround badges like `Переслано того ж дня`).
- **Reply/Forward Awareness:** Cross-checks `Sent Items` via `ConversationID` and forwarded attachment filenames across stores; `msg.replied` / `msg.forwarded` items are deterministically demoted to `fyi`.
- **Unpaid PDF Invoice Rescue:** Automated Ukrainian billing emails (e.g., `Доставка рахунків Укртелеком`, `docs@tvin.com.ua` `Рахунок+Акт`) often omit amounts in the body (amount is inside PDF). `INVOICE_RESCUE_RE` checks subject, sender name, and attachment names across Ukrainian/Russian/English inflections, and `_enrich_with_links()` promotes unhandled, non-paid, non-duplicate invoices mistakenly placed in `fyi` back to `invoices`.
- **Chronological AI Input:** `fetch_recent_emails()` reads newest-first so `max_emails_per_store` captures the latest mail, then `_analyze_and_enrich()` sorts **oldest → newest** before chunking and sending to AI (so LLMs track timelines accurately), supersedes older chunk entries on matching `ConversationID`, and sorts final digest sections **newest-first**.
- **AI Provider Compatibility:**
  - Cloud batch size `20`, timeout `60s`; Local Ollama (`localhost`/`127.0.0.1`) batch size `10`, timeout `120s`, redaction skipped on localhost.
  - OpenAI reasoning models (`o1`, `o3`, `o4`, `gpt-5`) reject `temperature=0.0` — omit `temperature` for them; validate `openai.com` host via `urlparse`.
  - Claude uses `max_tokens=8192` to avoid truncating 20-email JSON responses.
  - Honor `Retry-After` on HTTP 429; retry once on malformed JSON.

## 4. Environment & Sandbox Notes (Windows)

- Local `.venv` uses Python 3.15+ (PyInstaller is built in GitHub Actions on `windows-latest` with Python 3.12).
- Installed per-user app resides at `%LOCALAPPDATA%\AIMailChecker\` (auto-updates replace only `AIMailChecker.exe`, leaving `config.json`, `state.json`, and `logs/` untouched).
- In GitHub Actions CI (`ci.yml`), run `ruff check --select E,F,W --ignore E501 main.py src tests` and `python -m pytest -v` (always `python -m pytest` so repo root is on `sys.path`).
