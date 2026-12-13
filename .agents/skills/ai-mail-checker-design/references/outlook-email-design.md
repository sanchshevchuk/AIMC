# Classic Outlook HTML Digest Engineering Guide

`AI Mail Checker` creates local `IPM.Post` items rendered by **Classic Outlook (2010–365)**,
which uses the **Microsoft Word HTML rendering engine**. Modern CSS frequently fails
or degrades badly unless built with email-grade table engineering.

## Hard Constraints (Microsoft Word Engine)

- **Layout:** Tables (`<table>`, `<tr>`, `<td>`) only. Never use `display:flex`,
  `display:grid`, `position:absolute`, or CSS `gap`.
- **Width & Reading Pane Safety:** Outlook's side reading pane is often 520–720px
  wide. Use fluid `width="100%"` with `style="max-width:820px;margin:0 auto;table-layout:fixed;border-collapse:collapse;"`
  so wide screens stay readable while narrow reading panes never get horizontal scrollbars.
- **No Unreliable CSS:** Do not rely on `border-radius`, `box-shadow`, `linear-gradient`,
  or CSS custom properties (`var(--...)`) for structure. Use crisp `1px solid` borders,
  subtle surface contrast (`#F1F5F9` canvas vs `#FFFFFF` cards), and `3px–4px` left/top
  accent cells (`<td>`) for visual depth.
- **Backgrounds:** Always specify BOTH the HTML `bgcolor="..."` attribute and inline
  `background-color:...;` on every colored `<td>`.
- **Typography:** Repeat `font-family:Segoe UI, Calibri, Arial, sans-serif;` on `<td>`,
  `<span>`, and `<a>` elements because Outlook resets font inheritance inside nested tables.
- **Spacers:** Use explicit spacer tables (`<td height="12" style="height:12px;font-size:1px;line-height:12px;">&nbsp;</td>`)
  instead of `margin-top`/`margin-bottom` between block tables.
- **Link Color Override:** Outlook turns `<a>` and auto-detected `mailto:` addresses
  into bright default blue with underline. Always wrap link text with:
  `<a href="..." style="color:HEX;text-decoration:none;"><font color="HEX"><span style="color:HEX;text-decoration:none;">...</span></font></a>`.
- **Safe Glyphs Only:** Avoid modern color emoji (Outlook 2010–2016 renders many as
  boxes). Use Segoe UI-safe typographic glyphs: `•`, `·`, `▸`, `→`, `—`, `▪`.

## Digest Visual Architecture

1. **Top Brand Accent Rule:** 3px `#38BDF8` sky-blue bar directly above the `#0F2942`
   deep-navy header banner.
2. **Hero Header Banner:**
   - Uppercase eyebrow (`AI MAIL CHECKER · DAILY BRIEFING`) in `#7DD3FC` (`10px`, tracked).
   - Main title `AI Digest` (`20px` bold `#FFFFFF`) + optional single-mailbox subtitle.
   - Clean metadata strip (`timestamp · lookback window · mailboxes/scanned · provider`).
3. **Executive Telemetry (KPI) Strip:**
   - 4 equal cells (`Термінові`, `Важливі`, `Рахунки`, `Переглянуто`) directly under the
     banner on `#FFFFFF` with subtle tinted cell highlight when `urgent > 0` (`#FEF2F2`)
     or `invoices > 0` (`#F0F7FF`), bold `22px` numbers, `10px` uppercase labels, and
     a compact sub-caption (`відсіяно N`) under scanned count.
4. **Executive Summary Callout:**
   - `#F0F7FF` tinted card with `4px` `#0284C7` left accent, uppercase `ГОЛОВНЕ ЗА ПЕРІОД`
     eyebrow, and comfortable `13px / 1.6` body text.
5. **Mailbox Group Divider (multi-mailbox mode):**
   - Clean `#173B5E` slate-navy single-line header bar with a `3px` `#38BDF8` left accent
     and mailbox address on the left (no cluttered colored counter badges on the right;
     show muted `Важливих не виявлено` text only when the mailbox has zero items).
6. **Section Order (Mandatory):**
   1. `Терміново та дедлайни` (`#DC2626`)
   2. `Потребують уваги` (`#D97706`)
   3. `Рахунки та оплати` (`#0369A1`) — compact invoice cards with 1-line financial strip
   4. `До відома` (`#0F766E`) — compact structured table
7. **Compact Card Anatomy (Urgent / Important / Invoices):**
   - `1px solid #D8E1EC` frame + `3px` semantic left accent strip, tight `9px 12px` padding, `6px` gap between cards.
   - Row 1: full-width clickable Subject (`13.5px` bold `#0F2942`, opens via `aimail://`; no redundant `Відкрити →` button).
   - Row 2: single-line metadata strip (`Sender · timestamp` + reply/forward status badge ONLY when replied/forwarded, formatted as `Відповідь того ж дня` / `Відповідь через N дн.` — never show a `Без відповіді` badge) separated by hairline `#E8EEF5`.
   - For **Invoices**: single-line 2-column financial strip (`#F0F7FF` surface, `#CBE1F5` border) showing `СУМА:` and `ДО:`.
   - Single concise recap paragraph (`12.5px`, `line-height:1.45`, `#334155`) combining essence, deadline, and needed action — no separate `КОНТЕКСТ` or boxed `ДІЯ` callout clutter.
   - Optional compact `ФАЙЛИ:` row when attachments exist.
8. **FYI Table:**
   - 2-column layout (`Відправник` 30% + `Тема та суть` 70%; clickable subject, no `Лист` / `Відкрити →` column).
   - Clean uppercase headers on `#F4F7FA`, compact `6px 9px` padding, subtle zebra rows, and non-wrapping status tag on its own line below the timestamp when replied/forwarded.

## Subject Compatibility Rule

Keep `subject` starting with `DIGEST_SUBJECT_PREFIX` (`[AI Digest]`) and containing
`Термінових: <N>` so `_URGENT_SUBJ_RE` and system tray urgent indicators continue to work.
