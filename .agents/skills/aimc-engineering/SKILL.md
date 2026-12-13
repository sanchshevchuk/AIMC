---
name: aimc-engineering
description: >-
  Engineering runbook, architecture map, security invariants, Windows/PyInstaller
  gotchas, and GitHub Release workflow for AIMC (AI Mail Checker). Use whenever
  modifying Python modules in src/ or main.py, fixing Outlook COM/MAPI or AI
  provider issues, working on the self-updater or installer, updating 10-language
  localization, running tests, or preparing a GitHub Release.
---

# AIMC (AI Mail Checker) — Engineering Skill

Use this skill for all code, bugfix, security, localization, testing, and release work in **AIMC** (`https://github.com/sanchshevchuk/AIMC`).
For visual/UI/HTML digest styling, also read `.agents/skills/ai-mail-checker-design/SKILL.md`.
For prior project decisions and conversation history, read `SESSION_LOG.md` (gitignored local handoff file at workspace root).

## 1. Repository & Runtime Layout

- **Entry point & CLI:** `main.py`, `run_tray.pyw`
- **Core & Windows OS:** `src/core.py` (atomic JSON config/state, DPAPI encryption, privacy redaction, Win32 mutexes, `aimail://` registry, per-user installer/uninstaller)
- **Outlook COM & Digest HTML:** `src/outlook.py` (MAPI store/inbox/sent reading, `ConversationID`, Word-engine HTML builder)
- **AI Providers & Orchestrator:** `src/ai.py` (Gemini, OpenAI, Claude, Local Ollama; chronological batching, invoice rescue, link enrichment)
- **10-Language Localization:** `src/i18n.py` (digest + tray regex) and `src/ui_i18n.py` (desktop UI, installer, tray menu — 10 languages: `uk`, `en`, `pl`, `de`, `es`, `fr`, `it`, `pt`, `tr`, `ru`)
- **Self-Updater:** `src/updater.py` (fail-closed GitHub Releases SHA-256 + rollback UTF-16 `.vbs` swap)
- **Desktop GUI & Tray:** `src/ui.py` (`SettingsWindow`, `InstallerWindow`, `TrayMonitor`)
- **Automated Tests & CI:** `tests/` (`test_core.py`, `test_ai.py`, `test_updater.py`, `test_i18n_and_cli.py`), `.github/workflows/ci.yml`, `.github/workflows/release.yml`

## 2. Hard Rules & User Preferences

1. **Git Approval:** NEVER run `git commit` or `git push` without explicit user approval.
2. **Languages:** Communicate with the user concisely in **Ukrainian**; keep repository docs (`README.md`, `CHANGELOG.md`), code comments, and default AI prompts in **English**.
3. **Zero New Heavy Dependencies:** Keep runtime dependencies strictly `pywin32`, `pystray`, `pillow`, `requests` + Python stdlib (`tkinter`/`ttk`, `ctypes`).
4. **No Hardcoded Model Version Blacklists:** Let provider `/models` APIs remain the source of truth; use dynamic fallback (e.g., extracting suggested replacement models from HTTP 404 responses and rolling aliases).
5. **Privacy Hygiene:** Never commit `config.json`, `state.json`, `logs/`, `SESSION_LOG.md`, `*.corrupt.*`, or personal email addresses/API keys.

## 3. Non-Negotiable Technical Invariants

Before editing code, read [architecture-and-gotchas.md](./references/architecture-and-gotchas.md) for the exact Windows, PyInstaller 6, Classic Outlook COM, DPAPI, and updater constraints. Never regress:

- **Gemini Auth:** Always pass `headers={"x-goog-api-key": api_key}` (NEVER `?key=` query params) and run `_sanitize_secrets()` on error messages.
- **DPAPI & Atomic I/O:** Cloud keys persist encrypted (`dpapi:...`) via `_atomic_write_json`; corrupt JSON backs up to `*.corrupt.<timestamp>`.
- **Chronological AI Input / Newest-First Digest:** Feed chunks to AI oldest → newest (newer chunk supersedes older `ConversationID` across chunks), then sort each digest section newest-first.
- **Invoice Protection:** Keep `INVOICE_RESCUE_RE` covering Ukrainian/Russian/English billing inflections and keep deterministic FYI → Invoices rescue for unhandled, non-paid, non-duplicate bills.
- **Fail-Closed Rollback Updater:** Require valid `.sha256` from HTTPS GitHub hosts, verify exact byte size + 150 MB cap, swap `dst → dst.old → src → dst` with rollback via `wscript.exe` (UTF-16 `.vbs`), and strip all `_PYI_*` / `_MEI*` env vars.
- **Frozen `.exe` Outlook COM:** Keep explicit `import win32timezone` in `src/outlook.py` and `--hidden-import "win32timezone"` in `.github/workflows/release.yml` & `build_exe.bat`.
- **10-Language Parity:** Every new key in `src/ui_i18n.py` or `src/i18n.py` MUST be added to all 10 locales; `URGENT_SUBJ_RE` must match every locale's `subj_urgent`.

## 4. Verification Procedure

Run before reporting any change complete:

```powershell
.\.venv\Scripts\python.exe -m py_compile main.py src\__init__.py src\core.py src\outlook.py src\ai.py src\i18n.py src\ui_i18n.py src\updater.py src\ui.py
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
```

When touching `src/outlook.py` HTML templates, also run:
```powershell
.\.venv\Scripts\python.exe .agents\skills\ai-mail-checker-design\scripts\preview_digest.py
```

## 5. GitHub Release Procedure (Only After Explicit User Approval)

1. Bump `__version__` in `src/__init__.py` and add a new Keep-a-Changelog section at the top of `CHANGELOG.md`.
2. Re-run `py_compile` and `unittest discover -s tests -v`; check `git status -s` to verify zero private files are staged.
3. Commit, create annotated/lightweight tag `vX.Y.Z`, and push `origin main vX.Y.Z`.
4. Watch **both** GitHub Actions workflows with `gh run list` and `gh run watch <id> --exit-status`:
   - `CI (Lint & Tests)` (`ruff check --select E,F,W --ignore E501 main.py src tests` + `python -m pytest -v`)
   - `Build & Publish Release` (PyInstaller `--onefile --windowed` `AIMailChecker.exe` + `.sha256` published to GitHub Releases)
