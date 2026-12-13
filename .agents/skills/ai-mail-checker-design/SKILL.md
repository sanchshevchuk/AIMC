---
name: ai-mail-checker-design
description: >-
  Design system and visual engineering skill for AI Mail Checker. Use whenever
  redesigning, styling, or modifying the Classic Outlook HTML digest email
  template (src/outlook.py), the Windows desktop Tkinter GUI (src/ui.py),
  tray indicators, or visual assets. Enforces brand cohesion with assets/logo.png,
  Classic Outlook Word-engine HTML compatibility, Windows 11 Fluent aesthetics,
  and anti-slop craftsmanship.
---

# AI Mail Checker — Design System Skill

Use this skill for all UI/UX and email template design work in `AI_mail_checker`.
It combines executive information design with strict engineering constraints for
**Classic Outlook (Word HTML engine)** and **Windows 11 Tkinter/ttk**.

## 1. Brand Identity & Color Tokens

Derived directly from `assets/logo.png` (deep ocean navy + bright cyan sparkle)
and tuned for high-legibility light-mode office environments (WCAG AA+):

| Role | Token | Hex | Usage |
| :--- | :--- | :--- | :--- |
| Brand Navy | `BRAND_NAVY` | `#0F2942` | Digest banner, primary buttons, strong anchors |
| Brand Navy Hover | `BRAND_NAVY_HOVER` | `#173B5E` | Primary button hover, mailbox header bar |
| Brand Accent | `BRAND_ACCENT` | `#0284C7` | Active nav indicator, links, focus ring, top bar |
| Brand Sky | `BRAND_SKY` | `#38BDF8` | Top hairline accent on dark navy surfaces |
| Canvas | `BG_CANVAS` | `#F1F5F9` | Outer window and email canvas |
| Sidebar / Soft Surface | `BG_SUBTLE` | `#EBF0F6` | Left navigation rail, table headers |
| Card Surface | `BG_CARD` | `#FFFFFF` | Elevated content cards, inputs, KPI strip |
| Border Default | `BORDER` | `#D8E1EC` | Card outlines, input borders |
| Border Subtle | `BORDER_LIGHT` | `#E8EEF5` | Row dividers, internal card separators |
| Ink Primary | `INK_PRIMARY` | `#0F172A` | Titles, subjects, KPI figures |
| Ink Body | `INK_BODY` | `#334155` | Body copy, descriptions, table values |
| Ink Muted | `INK_MUTED` | `#64748B` | Metadata, timestamps, secondary hints |

### Semantic Status Palette

| Category / State | Accent | Soft Fill | Label Ink |
| :--- | :--- | :--- | :--- |
| Urgent / Error | `#DC2626` | `#FEF2F2` | `#991B1B` |
| Important / Warning | `#D97706` | `#FFFBEB` | `#92400E` |
| Invoices / Finance | `#0369A1` | `#F0F7FF` | `#0C4A6E` |
| FYI / OK / Replied | `#0F766E` | `#F0FDF9` | `#115E59` |
| Forwarded / Neutral | `#475569` | `#F1F5F9` | `#334155` |

## 2. Core Design Principles (Anti-Slop Craft)

1. **2-Second Scannability:** A busy executive should understand urgent items,
   invoices, and required actions in two seconds. Put numbers, status badges,
   and `ДІЯ` callouts in predictable visual anchors.
2. **Typography Hierarchy over Decoration:** Use `Segoe UI` with intentional
   size/weight contrast (18–22px bold anchors, 14–15px bold subjects, 13px body,
   11px uppercase tracked metadata). Never rely on generic emojis or heavy dark
   boxes for structure.
3. **Subordinate Chrome, Prominent Content:** Navigation rails, section dividers,
   and table headers must never overpower the actual emails or primary actions.
4. **Zero Broken Dependencies:** Keep the desktop app 100% compatible with stdlib
   `tkinter`/`ttk` + `Pillow` so `install.bat` and `build_exe.bat` stay lightweight.
5. **Cross-Surface Continuity:** The Windows desktop app (`src/ui.py`) and the
   Outlook HTML digest (`src/outlook.py`) must share the same navy/cyan brand
   accent, semantic colors, and calm structured rhythm.

## 3. Detailed Surface Guides

Read the relevant reference before editing that surface:

- **Outlook HTML Digest (`src/outlook.py`):** Read [outlook-email-design.md](./references/outlook-email-design.md)
  before modifying any HTML markup, table layout, or CSS.
- **Windows Desktop GUI (`src/ui.py`):** Read [windows-tkinter-design.md](./references/windows-tkinter-design.md)
  before modifying window layout, `ttk.Style`, cards, or navigation.

## 4. Verification Workflow

After editing email or UI code:

1. Generate an offline HTML digest preview (both multi-mailbox and single-mailbox):
   ```powershell
   .\.venv\Scripts\python.exe .agents\skills\ai-mail-checker-design\scripts\preview_digest.py
   ```
2. Check Python syntax and imports:
   ```powershell
   .\.venv\Scripts\python.exe -m py_compile src\outlook.py src\ui.py src\ai.py src\core.py main.py
   ```
3. Verify digest subject regex compatibility (`_URGENT_SUBJ_RE` and `DIGEST_SUBJECT_PREFIXES` in `src/outlook.py`) so system tray unread/urgent badges keep working.
4. Smoke-test Tkinter window construction (`SettingsWindow`) headlessly or interactively to verify zero widget/style/DPI exceptions.
