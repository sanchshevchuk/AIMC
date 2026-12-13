# AIMC (AI Mail Checker) — Changelog

**Author:** Oleksandr Shevchuk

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
