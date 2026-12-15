# AIMC — AI Mail Checker

![Release](https://img.shields.io/github/v/release/sanchshevchuk/AIMC?style=flat-square&color=0F2942)

![Platform](https://img.shields.io/badge/platform-Windows%2010%2F11%20%7C%20Server%20RDS-0F2942?style=flat-square)
![Outlook](https://img.shields.io/badge/Outlook-Classic%202010--365-0284C7?style=flat-square)
![Python](https://img.shields.io/badge/python-3.10%2B-3776AB?style=flat-square)
![License](https://img.shields.io/badge/license-MIT-0F766E?style=flat-square)

A lightweight local AI assistant for **Classic Outlook on Windows** that automatically analyzes incoming mail across all connected mailboxes and delivers a clean, compact HTML digest directly into your local **`AI Digest`** folder inside Outlook.

---

## Key Features

- **Direct Classic Outlook Integration (COM/MAPI):** No mail passwords, no IMAP/SMTP credentials, and no cloud add-ins. Reads all active stores in your Outlook profile (Exchange, IMAP, POP3, local PST).
- **Compact Executive HTML Digest:**
  - **Urgent & Deadlines** — critical requests, deadlines, overdue items;
  - **Needs Attention** — actionable work emails awaiting reply or decision;
  - **Invoices & Payments** — unpaid bills and renewals with a structured `Amount | Due` strip and attachment chips;
  - **FYI** — compact 2-column summary table of informational and already-handled threads.
- **Reply & Forward Awareness:** Cross-checks incoming mail against **`Sent Items`** (via `ConversationID` and forwarded attachments across mailboxes), accounts for `To` vs `CC`, moves handled items into FYI, and displays human-readable turnaround badges (`replied same day`, `replied in N days`).
- **One-Click Jump to Original (`aimail://`):** Clicking any email subject opens the original message directly inside Classic Outlook.
- **Multi-Provider AI Support:**
  - **Google Gemini API** (automatic retry & model fallback on `503/429`, Free tier / Pro filter);
  - **OpenAI (ChatGPT API)**;
  - **Anthropic Claude API**;
  - **OpenAI-compatible / Local Ollama** (for 100% offline, private analysis).
- **Windows 11 Fluent Desktop UI, Setup Wizard & Animated System Tray:**
  - Guided 6-step **First-Run Setup Wizard** (10 languages, AI provider cards, 1-click key/model test, Outlook mailboxes, schedule & 1-click links fix);
  - Instant in-process Control Center (`~0.3s` from tray) with left navigation rail, clickable summary tiles, collapsible advanced filters, live run history, emerald sidebar update button, and built-in **Feedback / Bug Report** dialog (pre-filled Outlook draft + sanitized diagnostics);
  - Automatic checks on Outlook launch and on a daily schedule (with optional silent minimized Outlook launch, 60-min post-sleep catch-up, and 2-min Windows boot grace);
  - Quiet background tray notifications (triggers are shown directly in each digest subject: `On Startup` / `Schedule HH:MM` / `Manual`);
  - **7 Animated Tray Icon Indicators:**

| State | Meaning |
| :--- | :--- |
| Dimmed icon + grey dot | Classic Outlook is closed (standby) |
| Crisp full-color icon | Outlook active, all digests read |
| Rotating blue arc | Scheduled check waiting for Outlook sync |
| Rotating amber spinner | Mail check and AI analysis in progress |
| Breathing green dot | New unread digest available in `AI Digest` |
| Pulsing red `!` | Unread digest contains urgent items |
| Pulsing red `×` | Error occurred during check (see logs) |

- **Built-in Self-Updater (GitHub Releases):**
  - Automatically checks [GitHub Releases](https://github.com/sanchshevchuk/AIMC/releases) once every 24 hours (or on demand from the tray / sidebar).
  - Enforces HTTPS GitHub host whitelisting, fail-closed **SHA-256 checksum** + exact size verification, and rollback-safe `.exe` swapping (`dst → dst.old → src → dst`) — **never overwriting `config.json`, `state.json`, or logs**.

---

## Compatibility

- **Supported:** All **Classic Outlook** desktop editions for Windows — **Outlook 2010, 2013, 2016, 2019, 2021, 2024, and Microsoft 365 Classic** (32-bit and 64-bit), including multi-user **Windows Server / RDS**.
- **Not supported:** "New Outlook for Windows" (`olk.exe`), as Microsoft does not expose COM/MAPI automation in it.

---

## Quick Start

### Option 1. Portable Windows Executable (Recommended for End Users)

No Python installation or administrator rights required:

1. Download **`AIMailChecker.exe`** from the latest [GitHub Release](https://github.com/sanchshevchuk/AIMC/releases/latest).
2. **Double-click `AIMailChecker.exe`** (or run `AIMailChecker.exe --install`) to open the guided Windows 11 Installer Wizard (installs into `%LOCALAPPDATA%\AIMailChecker` with live progress, Start Menu shortcuts, Windows autostart, `aimail://` Trusted Protocols, and Windows Apps & Features registration — no admin rights needed).

Future updates can be installed in **one click** directly inside the app without losing any settings.

### Option 2. Run from Source (Developers)

Requirements: **Windows 10/11 or Windows Server**, **Python 3.10+**, **Classic Outlook**.

```powershell
git clone https://github.com/sanchshevchuk/AIMC.git
cd AIMC
python -m venv .venv
.\.venv\Scripts\pip install -r requirements.txt
.\.venv\Scripts\python main.py --wizard
```

Optional: run `.\.venv\Scripts\python main.py --install` to also register Start Menu shortcuts and Windows Apps & Features, or `.\.venv\Scripts\pythonw run_tray.pyw` to launch the tray monitor manually.

To build a standalone `.exe` locally:

```powershell
.\build_exe.bat
```

---

## Daily Usage

- **System Tray Icon** (or Start Menu shortcut **AI Mail Checker**) — starts automatically with Windows. Click the tray icon to open the Control Center instantly, or right-click to check mail, open `AI Digest`, send feedback, or view logs.
- **Uninstall** — remove cleanly anytime via Windows **Apps & Features** or `AIMailChecker.exe --uninstall` (**your Outlook emails and `AI Digest` folder are never deleted**).

> **Note on Outlook security prompts for `aimail://`:**  
> Enable **1-click email opening** in the Setup Wizard or in the **Outlook** tab (`HKCU\Software\Policies\Microsoft\Office\...\Trusted Protocols`) and restart Classic Outlook once.

---

## CLI Arguments

```powershell
main.py                                        # Run in Windows system tray
main.py --settings                             # Open Settings & Control Center UI
main.py --wizard                               # Open 6-step First-Run Setup Wizard
main.py --feedback                             # Open Feedback / Bug Report dialog
main.py --check-now                            # Check new (unseen) emails
main.py --check-now --all                      # Check all emails within lookback window
main.py --check-now --all --offline-preview    # Generate preview digest without AI API
main.py --check-update                         # Check GitHub Releases for a newer version
main.py --install [--quiet]                    # Per-user install (no admin rights)
main.py --uninstall [--quiet]                  # Per-user uninstall
main.py --list-stores                          # List connected Outlook mailboxes
main.py --test-ai                              # Test AI provider connectivity
main.py --open "aimail://open/<token>"         # Open a local Outlook email by 12-hex token
main.py --register-protocol                    # Re-register aimail:// protocol handler
main.py --verbose                              # Enable verbose debug logging
```

---

## Configuration & Privacy

- Configuration template: [config.example.json](config.example.json). Your local `config.json`, `state.json`, and `logs/` are excluded via `.gitignore`.
- **Windows DPAPI Secret Protection:** Cloud API keys stored in `config.json` are automatically encrypted with Windows DPAPI (`dpapi:...`, current Windows user only) and written atomically via temp file + `os.replace`.
- **Zero Key Leakage in Logs:** Gemini API keys are sent strictly in the `x-goog-api-key` HTTP header (never in query URLs), and any error/log output is scrubbed of keys and tokens.
- **Automatic Sensitive Data Redaction:** Before sending excerpts to cloud AI providers, AIMC automatically redacts Luhn-verified payment card numbers, IBANs, explicit passwords/PINs, and OTP verification codes.
- AIMC **never stores mail passwords** and **never sends outbound emails** — digests are saved locally as `IPM.Post` items inside your Outlook `AI Digest` folder.
- Only cleaned excerpts of selected incoming emails (up to 1,400 characters each) are sent to your chosen AI provider. Note that free-tier cloud APIs may use data according to provider terms; for 100% local offline processing, select **OpenAI-compatible / Local Ollama** (`http://localhost:11434/v1`).

---

## Project Structure

```text
AIMC/
├── main.py                      # Entry point & CLI
├── run_tray.pyw                 # Windowless tray launcher (pythonw)
├── src/
│   ├── __init__.py              # App metadata, version & GitHub repo config
│   ├── core.py                  # Config/state, DPAPI, diagnostics, registry & installer
│   ├── outlook.py               # Classic Outlook COM/MAPI client & HTML digest builder
│   ├── ai.py                    # Multi-provider AI client & chunked check orchestrator
│   ├── i18n.py                  # 10-language digest localization & pluralization
│   ├── ui_i18n.py               # 10-language desktop UI localization
│   ├── updater.py               # Fail-closed GitHub Releases self-updater with rollback
│   └── ui.py                    # Windows 11 Fluent GUI, setup wizard, feedback & animated tray
├── tests/                       # Automated unit test suite (41 tests, pytest / unittest)
├── assets/                      # App icons, uninstaller icon, and base tray icon
├── .github/workflows/
│   ├── ci.yml                   # Automated ruff lint & pytest CI workflow
│   └── release.yml              # Automated Windows .exe build & GitHub Release workflow
├── config.example.json          # Sample configuration template
├── requirements.txt             # Pinned Python dependencies
├── build_exe.bat                # Local PyInstaller .exe build script
├── CHANGELOG.md                 # Release changelog (Keep a Changelog)
└── LICENSE                      # MIT License
```

---

## Author & License

**Oleksandr Shevchuk**  
Release notes: [CHANGELOG.md](CHANGELOG.md)  
Licensed under the [MIT License](LICENSE).
