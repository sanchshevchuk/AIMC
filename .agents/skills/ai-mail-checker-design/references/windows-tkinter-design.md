# Windows 11 Desktop Tkinter/ttk Design Guide

`src/ui.py` uses Python stdlib `tkinter`/`ttk` + `Pillow` (zero extra third-party GUI
frameworks so `install.bat` and PyInstaller `build_exe.bat` stay fast and reliable).

## Core Visual Upgrades for Native-Grade Tkinter on Windows 11

1. **DPI Awareness First:**
   Call `ctypes.windll.shcore.SetProcessDpiAwareness(1)` (fallback `user32.SetProcessDPIAware()`)
   before creating `tk.Tk()` so `Segoe UI` text and `Pillow` icons stay razor-sharp on
   125% / 150% / 200% displays.
2. **Custom `clam` Theme Foundation:**
   Never leave default Windows `vista`/`winnative` styling uncustomized — it causes gray
   boxes and inconsistent padding. Switch to `style.theme_use("clam")` and style every
   `ttk` control (`TFrame`, `TLabel`, `TEntry`, `TCombobox`, `TCheckbutton`, `TRadiobutton`,
   `Treeview`, `TScrollbar`, `TProgressbar`) explicitly against the brand token palette.
3. **Fluent Left Navigation Rail (Replacing `ttk.Notebook`):**
   - Left sidebar (`width=205`, `bg="#EBF0F6"`, `1px` right divider `#D8E1EC`).
   - Brand lockup at top: `assets/logo.png` (36×36 LANCZOS) + `AI Mail Checker` title +
     subtle subtitle `Classic Outlook`.
   - 5 navigation items with crisp hover highlight (`#E2E8F0`), white active card
     background (`#FFFFFF`), and a `3px` `#0284C7` left active indicator pill.
   - Footer metadata at bottom-left (`v{__version__} · {AUTHOR_NAME}`).
4. **Bordered Card Pattern (Replacing `ttk.LabelFrame`):**
   Build elevated cards using a 1px border frame (`bg="#D8E1EC"`, `padx=1, pady=1`)
   wrapping an inner `tk.Frame(bg="#FFFFFF", padx=16, pady=14)`. Put a clean bold
   section title (`Segoe UI 10 bold`, `#0F172A`) inside the card top instead of
   old-school etched borders.
5. **Custom Flat Hover Buttons:**
   - **Primary (`bg="#0F2942"`, hover `#173B5E`, fg `#FFFFFF`):** Main CTA (`Перевірити останні (нові)`, `Зберегти налаштування`).
   - **Secondary (`bg="#FFFFFF"`, border `#CBD5E1`, hover `#F1F5F9`, fg `#0F172A`):** Secondary action (`Перевірити всі за період`, `Закрити`).
   - **Subtle / Utility (`bg="#F8FAFC"`, border `#DCE4EE`, hover `#EBF0F6`, fg `#1E293B`):** Quick actions (`Відкрити AI Digest`, `Тест без ШІ`, `Відкрити логи`).
   - Always support disabled state (`#94A3B8` fg, muted bg) cleanly.
6. **Structured Configuration Tiles on Home Page:**
   Replace raw multi-line config text with 3 scannable summary tiles (`ШІ-модель`,
   `Скриньки та вікно`, `Авто-розклад`) side by side inside a white card.
7. **Modern Run History `Treeview`:**
   - `rowheight=28`, borderless inside a bordered card.
   - Light `#F4F7FA` header with `#475569` `Segoe UI 9 bold` text.
   - Semantic row tags (`ok` `#0F766E`, `empty` `#64748B`, `error` `#DC2626`) plus subtle
     zebra backgrounds (`#FFFFFF` / `#FAFBFD`) and `#E0F2FE` selection highlight.
8. **Persistent Bottom Bar:**
   Clean `#FFFFFF` footer bar separated by a `1px` `#D8E1EC` top rule with status dot +
   status message + sleek `#0284C7` indeterminate progress bar on the left, and
   `Зберегти налаштування` + `Закрити` on the right.
9. **Scrollable Settings Pages:**
   Long tabs (like `Outlook і Скриньки` with many stores) should handle overflow gracefully
   without clipping controls at `780x560` minimum size.
