import copy
import ctypes
import datetime
import json
import logging
import math
import os
import queue
import subprocess
import sys
import threading
import time
import tkinter as tk
from tkinter import messagebox, scrolledtext, ttk
from typing import Any, Callable, Dict, List, Optional, Tuple
import webbrowser

import pystray
from PIL import Image, ImageDraw, ImageEnhance, ImageTk

from . import APP_NAME, AUTHOR_NAME, FEEDBACK_EMAIL, GITHUB_REPO, __version__
from .ai import (
    fetch_available_models,
    format_model_option,
    parse_model_id,
    run_check,
    test_connection,
)
from .core import (
    DEFAULT_PROMPT,
    STATE_LOCK,
    STOP_EVENT_NAME,
    apply_trust_aimail_protocol,
    boot_grace_remaining_seconds,
    build_diagnostic_report,
    clean_subprocess_env,
    find_due_schedule_slot,
    get_app_dir,
    get_asset_path,
    get_config_path,
    get_log_dir,
    get_per_user_install_dir,
    install_per_user,
    is_aimail_protocol_trusted,
    load_config,
    load_state,
    needs_first_run_wizard,
    register_url_protocol,
    release_handle,
    remove_trust_aimail_protocol,
    save_config,
    save_state,
    set_windows_autostart,
    sync_installed_version_meta,
    try_acquire_mutex,
)
from .i18n import LANG_CODE_TO_LABEL, LANGUAGE_CHOICES, normalize_lang_code
from .ui_i18n import detect_windows_lang, tr
from .outlook import (
    create_feedback_draft,
    get_unread_digest_status,
    is_outlook_running,
    launch_outlook_minimized,
    list_stores,
    open_digest_folder_in_outlook,
)
from .updater import UpdateInfo, check_for_updates, download_and_launch_update

logger = logging.getLogger(__name__)

PROVIDER_LABELS = [
    ("gemini", "Gemini (Google AI Studio)"),
    ("openai", "OpenAI (ChatGPT API)"),
    ("claude", "Claude (Anthropic API)"),
    ("openai_compatible", "OpenAI-compatible / Local Ollama"),
]
LABEL_TO_KEY = {lbl: key for key, lbl in PROVIDER_LABELS}
KEY_TO_LABEL = {key: lbl for key, lbl in PROVIDER_LABELS}

MODEL_HINTS = {
    "gemini": "e.g. gemini-3.5-flash-lite, gemini-3.5-flash, gemini-3.1-flash-lite",
    "openai": "e.g. gpt-4.1-mini, gpt-4o-mini, gpt-5-mini",
    "claude": "e.g. claude-haiku-4-5, claude-sonnet-4-6",
    "openai_compatible": "e.g. qwen2.5:7b, llama3.1:8b (Ollama: http://localhost:11434/v1)",
}

PROVIDER_API_URLS = {
    "gemini": "https://aistudio.google.com/apikey",
    "openai": "https://platform.openai.com/api-keys",
    "claude": "https://console.anthropic.com/settings/keys",
    "openai_compatible": "https://ollama.com/download",
}

# ---------------------------------------------------------------------------
# Design Tokens (Shared with Outlook Digest & assets/logo.png)
# ---------------------------------------------------------------------------

UI_FONT = "Segoe UI"
BG_CANVAS = "#F1F5F9"
BG_SIDEBAR = "#EBF0F6"
BG_SIDEBAR_HOVER = "#E0E8F2"
BG_CARD = "#FFFFFF"
BG_SUBTLE = "#F8FAFC"
BORDER = "#D8E1EC"
BORDER_INPUT = "#CBD5E1"

BRAND_NAVY = "#0F2942"
BRAND_NAVY_HOVER = "#173B5E"
BRAND_NAVY_ACTIVE = "#0A1D30"
BRAND_ACCENT = "#0284C7"

INK_PRIMARY = "#0F172A"
INK_BODY = "#334155"
INK_MUTED = "#64748B"

SEM_OK = "#0F766E"
SEM_OK_BG = "#F0FDF9"
SEM_ERR = "#DC2626"
SEM_ERR_BG = "#FEF2F2"
SEM_INFO = "#0369A1"

MAIN_WINDOW_TITLE = f"{APP_NAME} v{__version__}"


def _enable_dpi_awareness() -> None:
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
        return
    except Exception:
        pass
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass


def _focus_existing_window() -> bool:
    try:
        hwnd = ctypes.windll.user32.FindWindowW(None, MAIN_WINDOW_TITLE)
        if hwnd:
            ctypes.windll.user32.ShowWindow(hwnd, 9)  # SW_RESTORE
            ctypes.windll.user32.SetForegroundWindow(hwnd)
            return True
    except Exception:
        pass
    return False


def _spawn_app_process(extra_args: Optional[List[str]] = None, base_dir: Optional[Any] = None) -> None:
    """Spawn another instance of AIMC (tray / --settings / --wizard) with a clean PyInstaller-free env."""
    work_dir = base_dir if base_dir is not None else get_app_dir()
    args = list(extra_args or [])
    clean_env = clean_subprocess_env()
    if getattr(sys, "frozen", False):
        target_exe = os.path.join(str(work_dir), "AIMailChecker.exe")
        if not os.path.exists(target_exe):
            target_exe = sys.executable
        cmd = [target_exe, *args]
    else:
        pythonw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
        exe = pythonw if os.path.exists(pythonw) else sys.executable
        script = "main.py" if args else "run_tray.pyw"
        cmd = [exe, os.path.join(str(work_dir), script), *args]
    subprocess.Popen(cmd, cwd=str(work_dir), env=clean_env, close_fds=True)


_WIN32_ICON_CACHE: Dict[str, Tuple[int, int]] = {}


def _open_log_folder() -> None:
    try:
        log_dir = get_log_dir()
        log_dir.mkdir(parents=True, exist_ok=True)
        os.startfile(str(log_dir))
    except OSError as exc:
        logger.warning("Failed to open log directory: %s", exc)


def _apply_win32_hwnd_icon(root: tk.Misc, ico_path: Any) -> None:
    """Explicitly set Win32 WM_SETICON (small & big) on the top-level HWND using cached HICONs."""
    try:
        user32 = ctypes.WinDLL("user32", use_last_error=True)
        user32.GetParent.argtypes = [ctypes.c_void_p]
        user32.GetParent.restype = ctypes.c_void_p
        user32.LoadImageW.argtypes = [
            ctypes.c_void_p,
            ctypes.c_wchar_p,
            ctypes.c_uint,
            ctypes.c_int,
            ctypes.c_int,
            ctypes.c_uint,
        ]
        user32.LoadImageW.restype = ctypes.c_void_p
        user32.SendMessageW.argtypes = [ctypes.c_void_p, ctypes.c_uint, ctypes.c_size_t, ctypes.c_void_p]
        user32.SendMessageW.restype = ctypes.c_ssize_t

        wid = root.winfo_id()
        hwnd = user32.GetParent(wid) or wid
        if not hwnd:
            return
        key = str(ico_path)
        cached = _WIN32_ICON_CACHE.get(key)
        if cached is None:
            h_big = int(user32.LoadImageW(None, key, 1, 48, 48, 0x0010) or 0)
            h_small = int(user32.LoadImageW(None, key, 1, 16, 16, 0x0010) or 0)
            if h_big or h_small:
                _WIN32_ICON_CACHE[key] = (h_big, h_small)
        else:
            h_big, h_small = cached
        if h_big:
            user32.SendMessageW(hwnd, 0x0080, 1, h_big)
        if h_small:
            user32.SendMessageW(hwnd, 0x0080, 0, h_small)
    except Exception:
        pass


def _install_clipboard_bindings(
    root: tk.Misc,
    tr_fn: Callable[[str], str],
) -> Tuple[tk.Menu, Callable[[], None]]:
    """Enable layout-independent Ctrl+C/V/X/A + localized right-click menu on Entry/Text widgets."""
    ctx_menu = tk.Menu(root, tearoff=0)
    state: Dict[str, Optional[tk.Misc]] = {"widget": None}

    def _is_editable(widget: tk.Misc) -> bool:
        try:
            return str(widget.cget("state")) not in ("disabled", "readonly")
        except Exception:
            return True

    def _paste_into(widget: tk.Misc) -> None:
        if not _is_editable(widget):
            return
        try:
            text = root.clipboard_get()
        except tk.TclError:
            return
        if isinstance(widget, (tk.Entry, ttk.Entry)):
            clean = str(text).replace("\r", "").replace("\n", "").strip()
            try:
                if widget.selection_present():
                    widget.delete("sel.first", "sel.last")
            except tk.TclError:
                pass
            widget.insert("insert", clean)
        elif isinstance(widget, tk.Text):
            try:
                widget.delete("sel.first", "sel.last")
            except tk.TclError:
                pass
            widget.insert("insert", str(text))

    def _select_all(widget: tk.Misc) -> None:
        if isinstance(widget, (tk.Entry, ttk.Entry)):
            widget.selection_range(0, "end")
            widget.icursor("end")
        elif isinstance(widget, tk.Text):
            widget.tag_add("sel", "1.0", "end-1c")
            widget.mark_set("insert", "end-1c")

    def _ctx_action(action: str) -> None:
        w = state["widget"]
        if w is None or not w.winfo_exists():
            return
        if action == "paste":
            _paste_into(w)
        elif action == "copy":
            w.event_generate("<<Copy>>")
        elif action == "cut" and _is_editable(w):
            w.event_generate("<<Cut>>")
        elif action == "select_all":
            _select_all(w)

    def _rebuild_menu() -> None:
        if not ctx_menu.winfo_exists():
            return
        ctx_menu.delete(0, "end")
        ctx_menu.add_command(label=tr_fn("ctx_cut"), command=lambda: _ctx_action("cut"))
        ctx_menu.add_command(label=tr_fn("ctx_copy"), command=lambda: _ctx_action("copy"))
        ctx_menu.add_command(label=tr_fn("ctx_paste"), command=lambda: _ctx_action("paste"))
        ctx_menu.add_separator()
        ctx_menu.add_command(label=tr_fn("ctx_select_all"), command=lambda: _ctx_action("select_all"))

    def _on_ctrl_key(event: Any) -> Optional[str]:
        if not root.winfo_exists():
            return None
        widget = event.widget
        if not isinstance(widget, (tk.Entry, ttk.Entry, tk.Text)):
            return None
        if event.state & 0x00020000:
            return None
        # On Latin keyboard layouts (EN/DE/PL/FR/ES/IT/PT/TR), Tk's class-level
        # <<Paste>> / <<Copy>> / <<Cut>> / <<SelectAll>> already ran before toplevel bindings.
        # Skipping here prevents double-pasting on Ctrl+V while keeping Cyrillic layouts working.
        keysym = (getattr(event, "keysym", "") or "").lower()
        if keysym in ("v", "c", "x", "a") and not (event.state & 0x0001):
            return None
        code = getattr(event, "keycode", 0)
        if code == 86:  # V
            _paste_into(widget)
            return "break"
        if code == 67:  # C
            widget.event_generate("<<Copy>>")
            return "break"
        if code == 88:  # X
            if _is_editable(widget):
                widget.event_generate("<<Cut>>")
            return "break"
        if code == 65:  # A
            _select_all(widget)
            return "break"
        return None

    def _on_context_menu(event: Any) -> None:
        if not root.winfo_exists() or not ctx_menu.winfo_exists():
            return
        widget = event.widget
        if not isinstance(widget, (tk.Entry, ttk.Entry, tk.Text)):
            return
        state["widget"] = widget
        try:
            widget.focus_set()
        except Exception:
            pass
        editable = _is_editable(widget)
        ctx_menu.entryconfigure(0, state="normal" if editable else "disabled")
        ctx_menu.entryconfigure(2, state="normal" if editable else "disabled")
        try:
            ctx_menu.tk_popup(event.x_root, event.y_root)
        finally:
            ctx_menu.grab_release()

    _rebuild_menu()
    # Bind on the toplevel window itself (not bind_all) so destroyed Toplevels never leak
    # dangling handlers onto TrayMonitor's shared Tk host interpreter.
    root.bind("<Control-KeyPress>", _on_ctrl_key, add="+")
    root.bind("<Button-3>", _on_context_menu, add="+")
    return ctx_menu, _rebuild_menu


# ---------------------------------------------------------------------------
# Reusable Fluent-Inspired Tkinter Widgets
# ---------------------------------------------------------------------------

class _FlatButton(tk.Frame):
    """Crisp 1px-bordered flat button with hover and disabled states."""

    _THEMES = {
        "primary": {
            "bg": BRAND_NAVY,
            "hover": BRAND_NAVY_HOVER,
            "active": BRAND_NAVY_ACTIVE,
            "fg": "#FFFFFF",
            "border": BRAND_NAVY,
            "disabled_bg": "#94A3B8",
            "disabled_fg": "#F8FAFC",
            "disabled_border": "#94A3B8",
            "bold": True,
        },
        "secondary": {
            "bg": BG_CARD,
            "hover": "#F1F5F9",
            "active": "#E2E8F0",
            "fg": INK_PRIMARY,
            "border": BORDER_INPUT,
            "disabled_bg": "#F1F5F9",
            "disabled_fg": "#94A3B8",
            "disabled_border": BORDER,
            "bold": False,
        },
        "subtle": {
            "bg": BG_SUBTLE,
            "hover": "#EBF0F6",
            "active": "#DCE5F0",
            "fg": INK_BODY,
            "border": BORDER,
            "disabled_bg": "#F8FAFC",
            "disabled_fg": "#94A3B8",
            "disabled_border": BORDER,
            "bold": False,
        },
        "update": {
            "bg": "#059669",
            "hover": "#047857",
            "active": "#065F46",
            "fg": "#FFFFFF",
            "border": "#047857",
            "disabled_bg": "#6EE7B7",
            "disabled_fg": "#FFFFFF",
            "disabled_border": "#34D399",
            "bold": True,
        },
    }

    def __init__(
        self,
        parent: tk.Misc,
        text: str,
        command: Callable[[], None],
        variant: str = "secondary",
        padx: int = 14,
        pady: int = 7,
        font_size: int = 9,
        bold: Optional[bool] = None,
    ) -> None:
        self._palette = self._THEMES.get(variant, self._THEMES["secondary"])
        self._font_size = font_size
        self._bold_override = bold
        self._enabled = True
        super().__init__(parent, bg=self._palette["border"], padx=1, pady=1, bd=0, highlightthickness=0)

        is_bold = self._palette["bold"] if bold is None else bold
        weight = "bold" if is_bold else "normal"
        self._btn = tk.Button(
            self,
            text=text,
            command=command,
            font=(UI_FONT, font_size, weight),
            bg=self._palette["bg"],
            fg=self._palette["fg"],
            activebackground=self._palette["active"],
            activeforeground=self._palette["fg"],
            disabledforeground=self._palette["disabled_fg"],
            relief="flat",
            bd=0,
            highlightthickness=0,
            padx=padx,
            pady=pady,
            cursor="hand2",
        )
        self._btn.pack(fill="both", expand=True)
        self._btn.bind("<Enter>", self._on_enter)
        self._btn.bind("<Leave>", self._on_leave)

    def _on_enter(self, _event: Any = None) -> None:
        if self._enabled:
            self._btn.configure(bg=self._palette["hover"])

    def _on_leave(self, _event: Any = None) -> None:
        if self._enabled:
            self._btn.configure(bg=self._palette["bg"])

    def set_state(self, state: str) -> None:
        self._enabled = state != "disabled"
        if self._enabled:
            super().configure(bg=self._palette["border"])
            self._btn.configure(state="normal", bg=self._palette["bg"], cursor="hand2")
        else:
            super().configure(bg=self._palette["disabled_border"])
            self._btn.configure(state="disabled", bg=self._palette["disabled_bg"], cursor="arrow")

    def set_variant(self, variant: str, text: Optional[str] = None) -> None:
        self._palette = self._THEMES.get(variant, self._THEMES["secondary"])
        is_bold = self._palette["bold"] if self._bold_override is None else self._bold_override
        weight = "bold" if is_bold else "normal"
        btn_kw: Dict[str, Any] = {
            "font": (UI_FONT, self._font_size, weight),
            "fg": self._palette["fg"],
            "activebackground": self._palette["active"],
            "activeforeground": self._palette["fg"],
            "disabledforeground": self._palette["disabled_fg"],
        }
        if text is not None:
            btn_kw["text"] = text
        self._btn.configure(**btn_kw)
        self.set_state("normal" if self._enabled else "disabled")

    def configure(self, cnf: Optional[Dict[str, Any]] = None, **kw: Any) -> Any:
        state = kw.pop("state", None)
        if state is not None:
            self.set_state(str(state))
        if "text" in kw:
            self._btn.configure(text=kw.pop("text"))
        if cnf or kw:
            return super().configure(cnf, **kw)
        return None

    config = configure


def _make_card(
    parent: tk.Misc,
    title: str = "",
    subtitle: str = "",
    pad: Tuple[int, int] = (13, 10),
    header_right: Optional[Callable[[tk.Frame], None]] = None,
) -> Tuple[tk.Frame, tk.Frame]:
    outer = tk.Frame(parent, bg=BORDER, padx=1, pady=1, bd=0, highlightthickness=0)
    inner = tk.Frame(outer, bg=BG_CARD, padx=pad[0], pady=pad[1], bd=0, highlightthickness=0)
    inner.pack(fill="both", expand=True)

    if title or subtitle or header_right:
        hdr = tk.Frame(inner, bg=BG_CARD)
        hdr.pack(fill="x", pady=(0, 7))
        left = tk.Frame(hdr, bg=BG_CARD)
        left.pack(side="left", fill="x", expand=True)
        if title:
            tk.Label(
                left,
                text=title,
                font=(UI_FONT, 10, "bold"),
                bg=BG_CARD,
                fg=INK_PRIMARY,
                anchor="w",
            ).pack(anchor="w")
        if subtitle:
            tk.Label(
                left,
                text=subtitle,
                font=(UI_FONT, 8),
                bg=BG_CARD,
                fg=INK_MUTED,
                anchor="w",
                justify="left",
                wraplength=540,
            ).pack(anchor="w", pady=(1, 0))
        if header_right is not None:
            right = tk.Frame(hdr, bg=BG_CARD)
            right.pack(side="right")
            header_right(right)

    body = tk.Frame(inner, bg=BG_CARD)
    body.pack(fill="both", expand=True)
    return outer, body


def _lang_code_to_native(code: str) -> str:
    label = LANG_CODE_TO_LABEL.get(normalize_lang_code(code), LANGUAGE_CHOICES[0][1])
    return label.split("—", 1)[-1].strip() if "—" in label else label


_NATIVE_TO_LANG_CODE: Dict[str, str] = {
    (lbl.split("—", 1)[-1].strip() if "—" in lbl else lbl): code for code, lbl in LANGUAGE_CHOICES
}
_NATIVE_LANG_LABELS: List[str] = [
    (lbl.split("—", 1)[-1].strip() if "—" in lbl else lbl) for _, lbl in LANGUAGE_CHOICES
]


def _resolve_lang_from_ui(val: str) -> str:
    s = (val or "").strip()
    if s in _NATIVE_TO_LANG_CODE:
        return _NATIVE_TO_LANG_CODE[s]
    return normalize_lang_code(s)


def _make_collapsible_card(
    parent: tk.Misc,
    title: str,
    pad: Tuple[int, int] = (15, 11),
    expanded: bool = False,
) -> Tuple[tk.Frame, tk.Frame]:
    """Bordered card with a clickable header that hides advanced controls until needed."""
    outer = tk.Frame(parent, bg=BORDER, padx=1, pady=1, bd=0, highlightthickness=0)
    inner = tk.Frame(outer, bg=BG_CARD, bd=0, highlightthickness=0)
    inner.pack(fill="both", expand=True)

    state = {"open": bool(expanded)}

    hdr = tk.Frame(inner, bg=BG_CARD, padx=pad[0], pady=9, cursor="hand2")
    hdr.pack(fill="x")
    lbl_var = tk.StringVar(value=("▾  " if state["open"] else "▸  ") + title)
    lbl = tk.Label(
        hdr,
        textvariable=lbl_var,
        font=(UI_FONT, 9, "bold"),
        bg=BG_CARD,
        fg=INK_BODY,
        anchor="w",
        cursor="hand2",
    )
    lbl.pack(fill="x")

    sep = tk.Frame(inner, bg="#EDF2F7", height=1)
    body = tk.Frame(inner, bg=BG_CARD, padx=pad[0], pady=pad[1])
    if state["open"]:
        sep.pack(fill="x")
        body.pack(fill="both", expand=True)

    def _toggle(_e: Any = None) -> None:
        state["open"] = not state["open"]
        lbl_var.set(("▾  " if state["open"] else "▸  ") + title)
        if state["open"]:
            sep.pack(fill="x")
            body.pack(fill="both", expand=True)
        else:
            body.pack_forget()
            sep.pack_forget()

    def _enter(_e: Any = None) -> None:
        hdr.configure(bg=BG_SUBTLE)
        lbl.configure(bg=BG_SUBTLE, fg=BRAND_NAVY)

    def _leave(_e: Any = None) -> None:
        hdr.configure(bg=BG_CARD)
        lbl.configure(bg=BG_CARD, fg=INK_BODY)

    for w in (hdr, lbl):
        w.bind("<Button-1>", _toggle)
        w.bind("<Enter>", _enter)
        w.bind("<Leave>", _leave)

    return outer, body


def _make_page_header(parent: tk.Misc, title: str, subtitle: str) -> tk.Frame:
    hdr = tk.Frame(parent, bg=BG_CANVAS)
    tk.Label(
        hdr,
        text=title,
        font=(UI_FONT, 13, "bold"),
        bg=BG_CANVAS,
        fg=INK_PRIMARY,
        anchor="w",
    ).pack(anchor="w")
    tk.Label(
        hdr,
        text=subtitle,
        font=(UI_FONT, 8),
        bg=BG_CANVAS,
        fg=INK_MUTED,
        anchor="w",
    ).pack(anchor="w", pady=(1, 0))
    return hdr


class _ScrollablePage(tk.Frame):
    """Vertical scroll container that shows its scrollbar only when content actually overflows."""

    def __init__(self, parent: tk.Misc, bg: str = BG_CANVAS) -> None:
        super().__init__(parent, bg=bg, bd=0, highlightthickness=0)
        self.canvas = tk.Canvas(self, bg=bg, bd=0, highlightthickness=0)
        self.vsb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.content = tk.Frame(self.canvas, bg=bg, padx=16, pady=12)

        self._win_id = self.canvas.create_window((0, 0), window=self.content, anchor="nw")
        self.canvas.configure(yscrollcommand=self.vsb.set)
        self._vsb_visible = False

        self.canvas.pack(side="left", fill="both", expand=True)

        self.content.bind("<Configure>", self._on_content_configure)
        self.canvas.bind("<Configure>", self._on_canvas_configure)
        self.canvas.bind("<Enter>", self._bind_wheel)
        self.canvas.bind("<Leave>", self._unbind_wheel)

    def _sync_scrollbar(self) -> None:
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        ch = self.canvas.winfo_height()
        if ch <= 1:
            return
        needs = self.content.winfo_reqheight() > ch + 2
        if needs and not self._vsb_visible:
            self.vsb.pack(side="right", fill="y")
            self._vsb_visible = True
        elif not needs and self._vsb_visible:
            self.vsb.pack_forget()
            self.canvas.yview_moveto(0.0)
            self._vsb_visible = False

    def _on_content_configure(self, _event: Any = None) -> None:
        self._sync_scrollbar()

    def _on_canvas_configure(self, event: Any) -> None:
        self.canvas.itemconfigure(self._win_id, width=event.width)
        self._sync_scrollbar()

    def _on_mousewheel(self, event: Any) -> None:
        try:
            if not self.canvas.winfo_exists() or not self.content.winfo_exists():
                return
            if self.content.winfo_reqheight() > self.canvas.winfo_height():
                self.canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
        except tk.TclError:
            pass

    def _bind_wheel(self, _event: Any = None) -> None:
        try:
            if self.canvas.winfo_exists():
                self.canvas.bind_all("<MouseWheel>", self._on_mousewheel)
        except tk.TclError:
            pass

    def _unbind_wheel(self, _event: Any = None) -> None:
        try:
            self.canvas.unbind_all("<MouseWheel>")
        except tk.TclError:
            pass


# ---------------------------------------------------------------------------
# Settings & Control Center GUI
# ---------------------------------------------------------------------------

class SettingsWindow:
    def __init__(
        self,
        master: Optional[tk.Misc] = None,
        on_close: Optional[Callable[[], None]] = None,
        on_app_exit: Optional[Callable[[], None]] = None,
    ) -> None:
        self._standalone = master is None
        self._on_close_cb = on_close
        self._on_app_exit_cb = on_app_exit
        if self._standalone:
            _enable_dpi_awareness()
            try:
                ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("AIMailChecker.App")
            except Exception:
                pass

        self.cfg: Dict[str, Any] = load_config()
        self.root: tk.Misc = tk.Tk() if self._standalone else tk.Toplevel(master)
        self.root.title(MAIN_WINDOW_TITLE)
        self.root.configure(bg=BG_CANVAS)

        # Set window & taskbar icons BEFORE any update_idletasks() so Windows never caches the default Tk feather
        self._icon_photos: List[ImageTk.PhotoImage] = []
        self._sidebar_logo: Optional[ImageTk.PhotoImage] = None
        ico_path = get_asset_path("app.ico")
        if ico_path.exists():
            try:
                if self._standalone:
                    self.root.iconbitmap(default=str(ico_path))
                else:
                    self.root.iconbitmap(str(ico_path))
            except Exception:
                pass
        logo_path = get_asset_path("logo.png")
        if logo_path.exists():
            try:
                logo_im = Image.open(logo_path).convert("RGBA")
                self._icon_photos = [
                    ImageTk.PhotoImage(logo_im.resize((sz, sz), Image.Resampling.LANCZOS))
                    for sz in (16, 32, 48, 64)
                ]
                self.root.iconphoto(self._standalone, *self._icon_photos)
                self._sidebar_logo = ImageTk.PhotoImage(logo_im.resize((36, 36), Image.Resampling.LANCZOS))
            except Exception:
                pass

        self._dpi_scale = self._detect_dpi_scale()
        self._set_initial_geometry(self._s(960), self._s(715))
        self.root.minsize(self._s(860), self._s(620))
        if ico_path.exists():
            self._apply_win32_taskbar_icon(ico_path)
        self.root.protocol("WM_DELETE_WINDOW", self.close)

        self.store_vars: Dict[str, tk.BooleanVar] = {}
        self._cached_stores: List[Dict[str, Any]] = []
        self._stores_loaded: bool = False
        self._loaded_models: List[Dict[str, str]] = []
        self._models_req_id: int = 0
        self._test_req_id: int = 0
        self._current_provider = self.cfg.get("provider", "gemini")
        self._lang = normalize_lang_code(self.cfg.get("prompt", {}).get("language", "uk"))
        self._nav_items: Dict[str, Tuple[tk.Frame, tk.Frame, tk.Label]] = {}
        self._pages: Dict[str, tk.Frame] = {}
        self._active_page: str = ""
        self._available_update: Optional[UpdateInfo] = None
        self._poll_after_id: Optional[str] = None
        self._trust_after_ids: List[str] = []
        self._closed: bool = False

        self._configure_styles()
        self._build_ui()
        self._install_clipboard_helpers()
        try:
            register_url_protocol()
            sync_installed_version_meta()
        except Exception:
            pass
        self._load_stores_async()

        cur_pcfg = self.cfg.get("providers", {}).get(self._current_provider, {})
        if cur_pcfg.get("api_key") or self._current_provider == "openai_compatible":
            self._load_models_async()
        if self.cfg.get("updates", {}).get("auto_check", True):
            self._check_updates_async(silent=True)

    def _t(self, key: str, **kw: Any) -> str:
        return tr(self._lang, key, **kw)

    def _safe_ui(self, fn: Callable[[], None]) -> None:
        if self._closed:
            return

        def _run() -> None:
            if self._closed:
                return
            try:
                if not self.root.winfo_exists():
                    return
            except Exception:
                return
            fn()

        try:
            self.root.after(0, _run)
        except Exception:
            pass

    def _cancel_pending_timers(self) -> None:
        if self._poll_after_id:
            try:
                self.root.after_cancel(self._poll_after_id)
            except Exception:
                pass
            self._poll_after_id = None
        for aid in self._trust_after_ids:
            try:
                self.root.after_cancel(aid)
            except Exception:
                pass
        self._trust_after_ids.clear()

    def _unbind_scroll_wheels(self) -> None:
        for page in self._pages.values():
            if isinstance(page, _ScrollablePage):
                page._unbind_wheel()

    def _on_language_changed(self, _event: Any = None) -> None:
        new_lang = _resolve_lang_from_ui(self.lang_var.get())
        if new_lang == self._lang:
            return
        try:
            self.cfg = self._collect_config()
        except Exception:
            pass
        self._lang = new_lang
        self.cfg.setdefault("prompt", {})["language"] = new_lang
        # Persist chosen UI & digest language immediately so closing without "Save" still keeps it
        try:
            disk_cfg = load_config()
            disk_cfg.setdefault("prompt", {})["language"] = new_lang
            save_config(disk_cfg)
        except Exception:
            pass

        prev_page = self._active_page or "prompt"
        saved_models = list(self._loaded_models)
        saved_stores = list(self._cached_stores)
        stores_were_loaded = self._stores_loaded
        saved_update = self._available_update

        self._cancel_pending_timers()
        self._unbind_scroll_wheels()

        for child in list(self.root.winfo_children()):
            if child is not getattr(self, "_ctx_menu", None):
                child.destroy()

        self._nav_items = {}
        self._pages = {}
        self._active_page = ""
        self._build_ui()
        self._rebuild_ctx_menu()
        if stores_were_loaded or saved_stores:
            self._populate_stores(saved_stores, None)
        if saved_models:
            self._loaded_models = saved_models
            self._apply_model_filter()
            free_cnt = sum(1 for m in saved_models if m.get("tier") == "free")
            paid_cnt = sum(1 for m in saved_models if m.get("tier") == "paid")
            self.model_hint_var.set(
                self._t("models_loaded", total=len(saved_models), free=free_cnt, paid=paid_cnt)
            )
        if saved_update is not None and saved_update.has_update:
            self._show_update_banner(saved_update)
        self._select_page(prev_page)
        self._refresh_home_summary()

    def _apply_win32_taskbar_icon(self, ico_path: Any) -> None:
        """Explicitly set Win32 WM_SETICON (small & big) on the top-level HWND."""
        _apply_win32_hwnd_icon(self.root, ico_path)

    def _detect_dpi_scale(self) -> float:
        try:
            scale = float(self.root.winfo_fpixels("1i")) / 96.0
            return max(1.0, min(2.5, scale))
        except Exception:
            return 1.0

    def _s(self, px: int) -> int:
        return int(round(px * self._dpi_scale))

    def _set_initial_geometry(self, width: int, height: int) -> None:
        self.root.update_idletasks()
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        w = min(width, max(720, sw - 60))
        h = min(height, max(500, sh - 80))
        x = max(16, (sw - w) // 2)
        y = max(16, (sh - h) // 2)
        self.root.geometry(f"{w}x{h}+{x}+{y}")

    def _configure_styles(self) -> None:
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except Exception:
            pass

        style.configure(
            "TEntry",
            font=(UI_FONT, 9),
            fieldbackground=BG_CARD,
            foreground=INK_PRIMARY,
            bordercolor=BORDER_INPUT,
            lightcolor=BORDER_INPUT,
            darkcolor=BORDER_INPUT,
            insertcolor=INK_PRIMARY,
            padding=(8, 5),
        )
        style.map(
            "TEntry",
            bordercolor=[("focus", BRAND_ACCENT)],
            lightcolor=[("focus", BRAND_ACCENT)],
            darkcolor=[("focus", BRAND_ACCENT)],
        )

        style.configure(
            "TCombobox",
            font=(UI_FONT, 9),
            fieldbackground=BG_CARD,
            background=BG_SUBTLE,
            foreground=INK_PRIMARY,
            arrowcolor=INK_BODY,
            bordercolor=BORDER_INPUT,
            lightcolor=BORDER_INPUT,
            darkcolor=BORDER_INPUT,
            padding=(8, 5),
        )
        style.map(
            "TCombobox",
            fieldbackground=[("readonly", BG_CARD)],
            foreground=[("readonly", INK_PRIMARY)],
            bordercolor=[("focus", BRAND_ACCENT)],
            lightcolor=[("focus", BRAND_ACCENT)],
            darkcolor=[("focus", BRAND_ACCENT)],
        )
        self.root.option_add("*TCombobox*Listbox.font", (UI_FONT, 9))
        self.root.option_add("*TCombobox*Listbox.background", BG_CARD)
        self.root.option_add("*TCombobox*Listbox.foreground", INK_PRIMARY)
        self.root.option_add("*TCombobox*Listbox.selectBackground", "#E0F2FE")
        self.root.option_add("*TCombobox*Listbox.selectForeground", BRAND_NAVY)

        for widget_cls in ("Card.TCheckbutton", "Card.TRadiobutton"):
            style.configure(
                widget_cls,
                font=(UI_FONT, 9),
                background=BG_CARD,
                foreground=INK_PRIMARY,
                indicatorbackground=BG_CARD,
                indicatorforeground=BRAND_NAVY,
                focuscolor=BG_CARD,
                padding=(2, 3),
            )
            style.map(
                widget_cls,
                background=[("active", BG_CARD)],
                indicatorbackground=[("selected", BRAND_NAVY), ("active", "#E0F2FE")],
                indicatorforeground=[("selected", "#FFFFFF")],
            )

        style.configure(
            "Modern.Treeview",
            font=(UI_FONT, 9),
            background=BG_CARD,
            fieldbackground=BG_CARD,
            foreground=INK_BODY,
            borderwidth=0,
            relief="flat",
            rowheight=self._s(25),
        )
        style.map(
            "Modern.Treeview",
            background=[("selected", "#E0F2FE")],
            foreground=[("selected", BRAND_NAVY)],
        )
        style.configure(
            "Modern.Treeview.Heading",
            font=(UI_FONT, 9, "bold"),
            background="#F4F7FA",
            foreground="#475569",
            bordercolor=BORDER,
            borderwidth=0,
            relief="flat",
            padding=(10, 7),
        )
        style.map(
            "Modern.Treeview.Heading",
            background=[("active", "#EBF0F6")],
        )

        style.configure(
            "Modern.Horizontal.TProgressbar",
            troughcolor="#E2E8F0",
            background=BRAND_ACCENT,
            bordercolor="#E2E8F0",
            lightcolor=BRAND_ACCENT,
            darkcolor=BRAND_ACCENT,
            thickness=6,
        )
        style.configure(
            "Vertical.TScrollbar",
            troughcolor=BG_CANVAS,
            background="#CBD5E1",
            bordercolor=BG_CANVAS,
            arrowcolor=INK_MUTED,
            gripcount=0,
        )
        style.map("Vertical.TScrollbar", background=[("active", "#94A3B8")])

    def _build_ui(self) -> None:
        # Persistent bottom footer bar (packed first with side="bottom" so it is never clipped)
        footer = tk.Frame(self.root, bg=BG_CARD, padx=14, pady=9)
        footer.pack(side="bottom", fill="x")
        tk.Frame(self.root, bg=BORDER, height=1).pack(side="bottom", fill="x")

        status_group = tk.Frame(footer, bg=BG_CARD)
        status_group.pack(side="left", fill="x", expand=True)

        self._status_dot = tk.Label(status_group, text="●", font=(UI_FONT, 9), bg=BG_CARD, fg=SEM_OK)
        self._status_dot.pack(side="left", padx=(0, 6))

        self.status_var = tk.StringVar(value=self._t("status_ready"))
        tk.Label(
            status_group,
            textvariable=self.status_var,
            font=(UI_FONT, 9),
            bg=BG_CARD,
            fg=INK_BODY,
            anchor="w",
        ).pack(side="left")

        self.progress = ttk.Progressbar(
            status_group,
            mode="indeterminate",
            length=120,
            style="Modern.Horizontal.TProgressbar",
        )

        btn_group = tk.Frame(footer, bg=BG_CARD)
        btn_group.pack(side="right")

        _FlatButton(
            btn_group,
            text=self._t("btn_save"),
            command=self._save_all,
            variant="primary",
            padx=16,
            pady=6,
        ).pack(side="left", padx=(0, 8))
        _FlatButton(
            btn_group,
            text=self._t("btn_close"),
            command=self.close,
            variant="secondary",
            padx=14,
            pady=6,
        ).pack(side="left")

        # Main split container: left Fluent nav rail + right content stage
        main_shell = tk.Frame(self.root, bg=BG_CANVAS)
        main_shell.pack(side="top", fill="both", expand=True)

        # Left navigation rail
        sidebar = tk.Frame(main_shell, bg=BG_SIDEBAR, width=self._s(198))
        sidebar.pack(side="left", fill="y")
        sidebar.pack_propagate(False)

        # Brand lockup
        brand = tk.Frame(sidebar, bg=BG_SIDEBAR, padx=13, pady=12)
        brand.pack(fill="x")
        if self._sidebar_logo is not None:
            tk.Label(brand, image=self._sidebar_logo, bg=BG_SIDEBAR).pack(side="left", padx=(0, 10))
        brand_txt = tk.Frame(brand, bg=BG_SIDEBAR)
        brand_txt.pack(side="left", fill="x", expand=True)
        tk.Label(
            brand_txt,
            text=APP_NAME,
            font=(UI_FONT, 11, "bold"),
            bg=BG_SIDEBAR,
            fg=BRAND_NAVY,
            anchor="w",
        ).pack(anchor="w")
        tk.Label(
            brand_txt,
            text="Classic Outlook",
            font=(UI_FONT, 8),
            bg=BG_SIDEBAR,
            fg=INK_MUTED,
            anchor="w",
        ).pack(anchor="w")

        tk.Frame(sidebar, bg=BORDER, height=1).pack(fill="x", padx=14, pady=(0, 10))

        # Navigation items
        nav_container = tk.Frame(sidebar, bg=BG_SIDEBAR, padx=10)
        nav_container.pack(fill="x")

        nav_defs = [
            ("home", self._t("nav_home")),
            ("ai", self._t("nav_ai")),
            ("outlook", self._t("nav_outlook")),
            ("schedule", self._t("nav_schedule")),
            ("prompt", self._t("nav_prompt")),
        ]
        for key, label in nav_defs:
            self._add_nav_item(nav_container, key, label)

        # Sidebar bottom meta
        sb_footer = tk.Frame(sidebar, bg=BG_SIDEBAR, padx=14, pady=12)
        sb_footer.pack(side="bottom", fill="x")
        tk.Frame(sb_footer, bg=BORDER, height=1).pack(fill="x", pady=(0, 8))
        self.btn_setup_wizard = _FlatButton(
            sb_footer,
            text=self._t("btn_setup_wizard"),
            command=self._launch_setup_wizard,
            variant="subtle",
            padx=8,
            pady=4,
            font_size=8,
        )
        self.btn_setup_wizard.pack(fill="x", pady=(0, 5))
        self.btn_check_update = _FlatButton(
            sb_footer,
            text=self._t("btn_check_updates"),
            command=self._on_sidebar_update_clicked,
            variant="subtle",
            padx=8,
            pady=5,
            font_size=8,
        )
        self.btn_check_update.pack(fill="x", pady=(0, 5))
        self.update_notes_lbl = tk.Label(
            sb_footer,
            text=f"{self._t('btn_whats_new')} ↗",
            font=(UI_FONT, 8),
            bg=BG_SIDEBAR,
            fg=BRAND_ACCENT,
            anchor="center",
            cursor="hand2",
        )
        self.update_notes_lbl.bind("<Button-1>", lambda _e: self._open_release_notes())
        self.update_notes_lbl.bind(
            "<Enter>", lambda _e: self.update_notes_lbl.configure(font=(UI_FONT, 8, "underline"))
        )
        self.update_notes_lbl.bind(
            "<Leave>", lambda _e: self.update_notes_lbl.configure(font=(UI_FONT, 8))
        )
        self.btn_feedback = _FlatButton(
            sb_footer,
            text=self._t("btn_feedback"),
            command=self._open_feedback_dialog,
            variant="subtle",
            padx=8,
            pady=4,
            font_size=8,
        )
        self.btn_feedback.pack(fill="x", pady=(0, 8))
        tk.Label(
            sb_footer,
            text=self._t("version_lbl", v=__version__),
            font=(UI_FONT, 8, "bold"),
            bg=BG_SIDEBAR,
            fg=INK_BODY,
            anchor="w",
        ).pack(anchor="w")
        author_lbl = tk.Label(
            sb_footer,
            text=AUTHOR_NAME,
            font=(UI_FONT, 8),
            bg=BG_SIDEBAR,
            fg=INK_MUTED,
            anchor="w",
            cursor="hand2",
        )
        author_lbl.pack(anchor="w", pady=(1, 0))
        author_lbl.bind("<Button-1>", lambda _e: webbrowser.open(f"https://github.com/{GITHUB_REPO}"))
        author_lbl.bind("<Enter>", lambda _e: author_lbl.configure(fg=BRAND_ACCENT, font=(UI_FONT, 8, "underline")))
        author_lbl.bind("<Leave>", lambda _e: author_lbl.configure(fg=INK_MUTED, font=(UI_FONT, 8)))

        # Crisp 1px vertical divider
        tk.Frame(main_shell, bg=BORDER, width=1).pack(side="left", fill="y")

        # Content stage
        self.content_stage = tk.Frame(main_shell, bg=BG_CANVAS)
        self.content_stage.pack(side="left", fill="both", expand=True)

        self._pages["home"] = tk.Frame(self.content_stage, bg=BG_CANVAS, padx=16, pady=12)
        self._pages["ai"] = _ScrollablePage(self.content_stage, bg=BG_CANVAS)
        self._pages["outlook"] = _ScrollablePage(self.content_stage, bg=BG_CANVAS)
        self._pages["schedule"] = _ScrollablePage(self.content_stage, bg=BG_CANVAS)
        self._pages["prompt"] = tk.Frame(self.content_stage, bg=BG_CANVAS, padx=16, pady=12)

        self._build_home_tab(self._pages["home"])
        self._build_ai_tab(self._pages["ai"].content)
        self._build_outlook_tab(self._pages["outlook"].content)
        self._build_schedule_tab(self._pages["schedule"].content)
        self._build_prompt_tab(self._pages["prompt"])

        self._select_page("home")
        self._refresh_home_summary()

    def _add_nav_item(self, parent: tk.Frame, key: str, label: str) -> None:
        row = tk.Frame(parent, bg=BG_SIDEBAR, cursor="hand2")
        row.pack(fill="x", pady=2)

        indicator = tk.Frame(row, bg=BG_SIDEBAR, width=3)
        indicator.pack(side="left", fill="y", pady=4)

        lbl = tk.Label(
            row,
            text=label,
            font=(UI_FONT, 9),
            bg=BG_SIDEBAR,
            fg=INK_BODY,
            anchor="w",
            padx=10,
            pady=7,
            cursor="hand2",
        )
        lbl.pack(side="left", fill="x", expand=True)

        def _click(_e: Any = None) -> None:
            self._select_page(key)

        def _enter(_e: Any = None) -> None:
            if self._active_page != key:
                row.configure(bg=BG_SIDEBAR_HOVER)
                indicator.configure(bg=BG_SIDEBAR_HOVER)
                lbl.configure(bg=BG_SIDEBAR_HOVER, fg=INK_PRIMARY)

        def _leave(_e: Any = None) -> None:
            if self._active_page != key:
                row.configure(bg=BG_SIDEBAR)
                indicator.configure(bg=BG_SIDEBAR)
                lbl.configure(bg=BG_SIDEBAR, fg=INK_BODY)

        for widget in (row, indicator, lbl):
            widget.bind("<Button-1>", _click)
            widget.bind("<Enter>", _enter)
            widget.bind("<Leave>", _leave)

        self._nav_items[key] = (row, indicator, lbl)

    def _select_page(self, key: str) -> None:
        if key == self._active_page:
            return
        for page_key, page_frame in self._pages.items():
            page_frame.pack_forget()
            row, ind, lbl = self._nav_items[page_key]
            if page_key == key:
                row.configure(bg=BG_CARD)
                ind.configure(bg=BRAND_ACCENT)
                lbl.configure(bg=BG_CARD, fg=BRAND_NAVY, font=(UI_FONT, 9, "bold"))
            else:
                row.configure(bg=BG_SIDEBAR)
                ind.configure(bg=BG_SIDEBAR)
                lbl.configure(bg=BG_SIDEBAR, fg=INK_BODY, font=(UI_FONT, 9, "normal"))

        self._active_page = key
        self._pages[key].pack(fill="both", expand=True)

    def _set_status(self, text: str, kind: str = "ok") -> None:
        dot_color = {"ok": SEM_OK, "busy": BRAND_ACCENT, "error": SEM_ERR}.get(kind, INK_MUTED)
        self._status_dot.configure(fg=dot_color)
        self.status_var.set(text)

    # -----------------------------------------------------------------------
    # Page 1: Home / Dashboard
    # -----------------------------------------------------------------------

    def _build_home_tab(self, f: tk.Frame) -> None:
        _make_page_header(
            f,
            self._t("home_title"),
            self._t("home_sub"),
        ).pack(fill="x", pady=(0, 10))

        # Hidden setup prompt banner (shown only when AI is not configured yet)
        self.setup_banner = tk.Frame(f, bg=BRAND_ACCENT, padx=1, pady=1)
        sb_inner = tk.Frame(self.setup_banner, bg="#F0F9FF", padx=12, pady=9)
        sb_inner.pack(fill="both", expand=True)
        sb_left = tk.Frame(sb_inner, bg="#F0F9FF")
        sb_left.pack(side="left", fill="x", expand=True)
        tk.Label(
            sb_left,
            text=self._t("home_setup_title"),
            font=(UI_FONT, 9, "bold"),
            bg="#F0F9FF",
            fg=BRAND_NAVY,
            anchor="w",
        ).pack(anchor="w")
        tk.Label(
            sb_left,
            text=self._t("home_setup_sub"),
            font=(UI_FONT, 8),
            bg="#F0F9FF",
            fg=INK_BODY,
            anchor="w",
        ).pack(anchor="w")
        sb_right = tk.Frame(sb_inner, bg="#F0F9FF")
        sb_right.pack(side="right", padx=(10, 0))
        _FlatButton(
            sb_right,
            text=self._t("btn_setup_wizard"),
            command=self._launch_setup_wizard,
            variant="primary",
            padx=12,
            pady=5,
            font_size=8,
        ).pack(side="left", padx=(0, 6))
        _FlatButton(
            sb_right,
            text=self._t("nav_ai"),
            command=lambda: self._select_page("ai"),
            variant="secondary",
            padx=10,
            pady=5,
            font_size=8,
        ).pack(side="left")

        # Action card
        act_card, act_body = _make_card(f, title=self._t("home_check_card"), pad=(13, 10))
        self._home_act_card = act_card
        act_card.pack(fill="x", pady=(0, 9))

        primary_grid = tk.Frame(act_body, bg=BG_CARD)
        primary_grid.pack(fill="x")
        primary_grid.columnconfigure(0, weight=1, uniform="act")
        primary_grid.columnconfigure(1, weight=1, uniform="act")

        self.btn_run_new = _FlatButton(
            primary_grid,
            text=self._t("btn_check_new"),
            command=lambda: self._run_now_async(offline_preview=False, ignore_seen=False),
            variant="primary",
            padx=14,
            pady=8,
            font_size=9,
        )
        self.btn_run_new.grid(row=0, column=0, sticky="ew", padx=(0, 6))

        self.btn_run_all = _FlatButton(
            primary_grid,
            text=self._t("btn_check_all"),
            command=lambda: self._run_now_async(offline_preview=False, ignore_seen=True),
            variant="secondary",
            padx=14,
            pady=8,
            font_size=9,
            bold=True,
        )
        self.btn_run_all.grid(row=0, column=1, sticky="ew", padx=(6, 0))

        tk.Label(
            primary_grid,
            text=self._t("hint_check_new"),
            font=(UI_FONT, 8),
            bg=BG_CARD,
            fg=INK_MUTED,
            anchor="w",
            wraplength=self._s(260),
            justify="left",
        ).grid(row=1, column=0, sticky="w", pady=(3, 0), padx=(2, 6))
        tk.Label(
            primary_grid,
            text=self._t("hint_check_all"),
            font=(UI_FONT, 8),
            bg=BG_CARD,
            fg=INK_MUTED,
            anchor="w",
            wraplength=self._s(260),
            justify="left",
        ).grid(row=1, column=1, sticky="w", pady=(3, 0), padx=(8, 0))

        tk.Frame(act_body, bg="#EDF2F7", height=1).pack(fill="x", pady=(9, 8))

        quick_row = tk.Frame(act_body, bg=BG_CARD)
        quick_row.pack(fill="x")

        self.btn_open_digest = _FlatButton(
            quick_row,
            text=self._t("btn_open_digest"),
            command=self._open_digest_async,
            variant="secondary",
            padx=11,
            pady=4,
            bold=True,
        )
        self.btn_open_digest.pack(side="left")

        _FlatButton(
            quick_row,
            text=self._t("btn_open_logs"),
            command=_open_log_folder,
            variant="subtle",
            padx=10,
            pady=4,
            font_size=8,
        ).pack(side="right")

        self.btn_preview = _FlatButton(
            quick_row,
            text=self._t("btn_preview"),
            command=lambda: self._run_now_async(offline_preview=True, ignore_seen=True),
            variant="subtle",
            padx=10,
            pady=4,
            font_size=8,
        )
        self.btn_preview.pack(side="right", padx=(0, 6))

        # 3-tile clickable configuration summary strip (clicking a tile jumps directly to that tab)
        tiles_row = tk.Frame(f, bg=BG_CANVAS)
        tiles_row.pack(fill="x", pady=(0, 9))
        tiles_row.columnconfigure(0, weight=1, uniform="tile")
        tiles_row.columnconfigure(1, weight=1, uniform="tile")
        tiles_row.columnconfigure(2, weight=1, uniform="tile")

        self.tile_ai_var = tk.StringVar()
        self.tile_ai_sub_var = tk.StringVar()
        self.tile_ol_var = tk.StringVar()
        self.tile_ol_sub_var = tk.StringVar()
        self.tile_sc_var = tk.StringVar()
        self.tile_sc_sub_var = tk.StringVar()

        for col_idx, (eyebrow, main_var, sub_var, pad_r, target_page) in enumerate(
            [
                (self._t("tile_ai"), self.tile_ai_var, self.tile_ai_sub_var, (0, 5), "ai"),
                (self._t("tile_ol"), self.tile_ol_var, self.tile_ol_sub_var, (3, 3), "outlook"),
                (self._t("tile_sc"), self.tile_sc_var, self.tile_sc_sub_var, (5, 0), "schedule"),
            ]
        ):
            t_outer, t_body = _make_card(tiles_row, pad=(10, 8))
            t_outer.grid(row=0, column=col_idx, sticky="nsew", padx=pad_r)
            t_outer.configure(cursor="hand2")
            t_body.configure(cursor="hand2")
            l_eye = tk.Label(
                t_body,
                text=eyebrow,
                font=(UI_FONT, 7, "bold"),
                bg=BG_CARD,
                fg=INK_MUTED,
                anchor="w",
                cursor="hand2",
            )
            l_eye.pack(anchor="w")
            l_main = tk.Label(
                t_body,
                textvariable=main_var,
                font=(UI_FONT, 9, "bold"),
                bg=BG_CARD,
                fg=INK_PRIMARY,
                anchor="w",
                wraplength=self._s(190),
                justify="left",
                cursor="hand2",
            )
            l_main.pack(anchor="w", pady=(2, 0))
            l_sub = tk.Label(
                t_body,
                textvariable=sub_var,
                font=(UI_FONT, 8),
                bg=BG_CARD,
                fg=INK_MUTED,
                anchor="w",
                wraplength=self._s(190),
                justify="left",
                cursor="hand2",
            )
            l_sub.pack(anchor="w", pady=(1, 0))

            for w in (t_outer, t_body, l_eye, l_main, l_sub):
                w.bind("<Button-1>", lambda _e, pg=target_page: self._select_page(pg))
                w.bind("<Enter>", lambda _e, box=t_outer: box.configure(bg=BRAND_ACCENT))
                w.bind("<Leave>", lambda _e, box=t_outer: box.configure(bg=BORDER))

        # Run history card
        hist_card, hist_body = _make_card(
            f,
            title=self._t("hist_title"),
            subtitle=self._t("hist_sub"),
            pad=(12, 10),
        )
        hist_card.pack(fill="both", expand=True)
        hist_body.columnconfigure(0, weight=1)
        hist_body.rowconfigure(0, weight=1)

        cols = ("time", "trigger", "status", "message")
        self.history_tree = ttk.Treeview(
            hist_body,
            columns=cols,
            show="headings",
            height=6,
            selectmode="browse",
            style="Modern.Treeview",
        )
        self.history_tree.heading("time", text=self._t("col_time"), anchor="w")
        self.history_tree.heading("trigger", text=self._t("col_mode"), anchor="w")
        self.history_tree.heading("status", text=self._t("col_status"), anchor="center")
        self.history_tree.heading("message", text=self._t("col_result"), anchor="w")
        self.history_tree.column("time", width=self._s(88), minwidth=self._s(78), stretch=False, anchor="w")
        self.history_tree.column("trigger", width=self._s(108), minwidth=self._s(88), stretch=False, anchor="w")
        self.history_tree.column("status", width=self._s(82), minwidth=self._s(70), stretch=False, anchor="center")
        self.history_tree.column("message", width=self._s(340), minwidth=self._s(180), stretch=True, anchor="w")

        self.history_tree.tag_configure("ok_even", foreground=SEM_OK, background=BG_CARD)
        self.history_tree.tag_configure("ok_odd", foreground=SEM_OK, background="#FAFBFD")
        self.history_tree.tag_configure("empty_even", foreground=INK_MUTED, background=BG_CARD)
        self.history_tree.tag_configure("empty_odd", foreground=INK_MUTED, background="#FAFBFD")
        self.history_tree.tag_configure("error_even", foreground=SEM_ERR, background=SEM_ERR_BG)
        self.history_tree.tag_configure("error_odd", foreground=SEM_ERR, background=SEM_ERR_BG)

        vsb = ttk.Scrollbar(hist_body, orient="vertical", command=self.history_tree.yview)
        self.history_tree.configure(yscrollcommand=vsb.set)
        self.history_tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")

        self.history_tree.bind("<Double-1>", self._show_history_details)
        self._history_items: List[Dict[str, Any]] = []
        self._schedule_history_poll()

    def _schedule_history_poll(self) -> None:
        try:
            if self.root.winfo_exists():
                self._poll_after_id = self.root.after(8000, self._poll_history_tick)
        except Exception:
            pass

    def _poll_history_tick(self) -> None:
        try:
            if not self.root.winfo_exists():
                return
            self._refresh_history_table()
        except Exception:
            pass
        self._schedule_history_poll()

    def _refresh_history_table(self) -> None:
        st = load_state()
        history = [h for h in (st.get("history") or []) if isinstance(h, dict)]
        if not history and st.get("last_status"):
            raw_last = str(st.get("last_status") or "")
            st_kind = "error" if raw_last.lower().startswith("помилка") else ("ok" if raw_last.startswith("OK") else "empty")
            history = [
                {
                    "time": str(st.get("last_run_str") or "")[:16],
                    "trigger": "Остання",
                    "status": st_kind,
                    "message": raw_last,
                    "details": raw_last,
                }
            ]

        self._history_items = history
        for iid in self.history_tree.get_children():
            self.history_tree.delete(iid)

        status_labels = {"ok": self._t("st_ok"), "empty": self._t("st_empty"), "error": self._t("st_error")}
        for idx, item in enumerate(history):
            st_code = str(item.get("status") or "empty")
            kind = st_code if st_code in ("ok", "empty", "error") else "empty"
            parity = "even" if idx % 2 == 0 else "odd"
            self.history_tree.insert(
                "",
                "end",
                iid=str(idx),
                values=(
                    str(item.get("time") or ""),
                    str(item.get("trigger") or ""),
                    status_labels.get(kind, kind),
                    str(item.get("message") or ""),
                ),
                tags=(f"{kind}_{parity}",),
            )

    def _show_history_details(self, _event: Any = None) -> None:
        sel = self.history_tree.selection()
        if not sel:
            return
        try:
            item = self._history_items[int(sel[0])]
        except (ValueError, IndexError):
            return
        title = f"{item.get('time', '')} — {item.get('trigger', '')}"
        body = str(item.get("details") or item.get("message") or "")
        is_err = item.get("status") == "error"
        (messagebox.showerror if is_err else messagebox.showinfo)(title, body)

    def _refresh_home_summary(self) -> None:
        cfg = self.cfg
        prov = cfg.get("provider", "gemini")
        model = parse_model_id(cfg.get("providers", {}).get(prov, {}).get("model", ""))
        ol = cfg.get("outlook", {})
        stores = ol.get("selected_stores") or []
        stores_txt = self._t("tile_selected_n", n=len(stores)) if stores else self._t("tile_all_stores")
        hours = ol.get("lookback_hours", 24)
        folder = ol.get("digest_folder_name", "AI Digest")
        sc = cfg.get("schedule", {})
        times = ", ".join(sc.get("times") or []) or self._t("tile_disabled")
        on_start = self._t("tile_on_start") if sc.get("check_on_outlook_start", True) else self._t("tile_manual_only")

        self.tile_ai_var.set(model or self._t("tile_not_selected"))
        self.tile_ai_sub_var.set(self._t("tile_provider", p=prov))
        self.tile_ol_var.set(stores_txt)
        self.tile_ol_sub_var.set(self._t("tile_hours_folder", h=hours, f=folder))
        self.tile_sc_var.set(times)
        self.tile_sc_sub_var.set(on_start)

        # Show helpful setup banner on Home when no AI provider key is configured yet
        has_key = prov == "openai_compatible" or bool(str(cfg.get("providers", {}).get(prov, {}).get("api_key") or "").strip())
        if not has_key:
            if not self.setup_banner.winfo_ismapped():
                self.setup_banner.pack(fill="x", pady=(0, 9), before=self._home_act_card)
        elif self.setup_banner.winfo_ismapped():
            self.setup_banner.pack_forget()
        self._refresh_history_table()

    def _open_digest_async(self) -> None:
        ol = self.cfg.get("outlook", {})

        def worker() -> None:
            try:
                opened = open_digest_folder_in_outlook(
                    digest_folder_name=ol.get("digest_folder_name", "AI Digest"),
                    target_store_name=ol.get("target_store", ""),
                    digest_scope=ol.get("digest_scope", "combined"),
                    selected_stores=ol.get("selected_stores") or None,
                )
                if not opened:
                    self._safe_ui(lambda: messagebox.showinfo(APP_NAME, self._t("wiz_no_digest_yet")))
            except Exception as exc:
                self._safe_ui(lambda e=str(exc): messagebox.showerror(APP_NAME, self._t("err_open_outlook", err=e)))

        threading.Thread(target=worker, daemon=True).start()

    # -----------------------------------------------------------------------
    # Page 2: AI Provider
    # -----------------------------------------------------------------------

    def _build_ai_tab(self, f: tk.Frame) -> None:
        _make_page_header(
            f,
            self._t("ai_title"),
            self._t("ai_sub"),
        ).pack(fill="x", pady=(0, 12))

        # Card 1: Provider, API Key & Connection Check
        c1, b1 = _make_card(f, title=self._t("ai_card_conn"), pad=(16, 13))
        c1.pack(fill="x", pady=(0, 12))
        b1.columnconfigure(1, weight=1)
        b1.columnconfigure(2, weight=0)

        tk.Label(b1, text=self._t("ai_lbl_provider"), font=(UI_FONT, 9), bg=BG_CARD, fg=INK_BODY).grid(
            row=0, column=0, sticky="w", pady=6
        )
        self.provider_var = tk.StringVar(
            value=KEY_TO_LABEL.get(self._current_provider, PROVIDER_LABELS[0][1])
        )
        combo = ttk.Combobox(
            b1,
            textvariable=self.provider_var,
            values=[lbl for _, lbl in PROVIDER_LABELS],
            state="readonly",
        )
        combo.grid(row=0, column=1, sticky="ew", pady=6, padx=(12, 0))
        combo.bind("<<ComboboxSelected>>", self._on_provider_changed)

        self.btn_get_api = _FlatButton(
            b1,
            text=self._t("btn_get_api"),
            command=self._open_provider_api_page,
            variant="secondary",
            padx=12,
            pady=5,
            bold=True,
        )
        self.btn_get_api.grid(row=0, column=2, sticky="ew", pady=6, padx=(8, 0))

        self.prov_tagline_var = tk.StringVar()
        self.prov_tagline_lbl = tk.Label(
            b1,
            textvariable=self.prov_tagline_var,
            font=(UI_FONT, 8),
            bg=BG_CARD,
            fg=INK_MUTED,
            anchor="w",
            justify="left",
            wraplength=self._s(460),
        )
        self.prov_tagline_lbl.grid(row=1, column=1, columnspan=2, sticky="w", padx=(12, 0), pady=(0, 4))

        tk.Label(b1, text=self._t("ai_lbl_key"), font=(UI_FONT, 9), bg=BG_CARD, fg=INK_BODY).grid(
            row=2, column=0, sticky="w", pady=6
        )
        key_frame = tk.Frame(b1, bg=BG_CARD)
        key_frame.grid(row=2, column=1, columnspan=2, sticky="ew", pady=6, padx=(12, 0))
        key_frame.columnconfigure(0, weight=1)

        self.api_key_var = tk.StringVar()
        self.api_key_entry = ttk.Entry(key_frame, textvariable=self.api_key_var, show="*")
        self.api_key_entry.grid(row=0, column=0, sticky="ew")

        _FlatButton(
            key_frame,
            text=self._t("btn_paste"),
            command=self._paste_api_key,
            variant="subtle",
            padx=10,
            pady=4,
            font_size=8,
        ).grid(row=0, column=1, padx=(6, 0))

        self.show_key_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            key_frame,
            text=self._t("chk_show"),
            variable=self.show_key_var,
            command=lambda: self.api_key_entry.configure(show="" if self.show_key_var.get() else "*"),
            style="Card.TCheckbutton",
        ).grid(row=0, column=2, padx=(8, 0))

        # Base URL row (only shown for OpenAI-compatible / local Ollama)
        self.base_url_lbl = tk.Label(b1, text="Base URL", font=(UI_FONT, 9), bg=BG_CARD, fg=INK_BODY)
        self.base_url_var = tk.StringVar()
        self.base_url_entry = ttk.Entry(b1, textvariable=self.base_url_var)

        test_frame = tk.Frame(b1, bg=BG_CARD)
        test_frame.grid(row=4, column=1, columnspan=2, sticky="w", padx=(12, 0), pady=(8, 2))
        self.btn_test_ai = _FlatButton(
            test_frame,
            text=self._t("btn_test_ai"),
            command=self._test_ai_async,
            variant="secondary",
            padx=14,
            pady=5,
            bold=True,
        )
        self.btn_test_ai.pack(side="left")

        self.ai_test_lbl = tk.Label(
            b1,
            text="",
            font=(UI_FONT, 9),
            bg=BG_CARD,
            fg=SEM_INFO,
            wraplength=self._s(460),
            justify="left",
            anchor="w",
        )
        self.ai_test_lbl.grid(row=5, column=1, columnspan=2, sticky="w", padx=(12, 0), pady=(4, 0))

        # Card 2: Model selection + clear free-tier privacy notice
        c2, b2 = _make_card(f, title=self._t("ai_card_model"), pad=(16, 13))
        c2.pack(fill="x")
        b2.columnconfigure(1, weight=1)

        tk.Label(b2, text=self._t("ai_lbl_model"), font=(UI_FONT, 9), bg=BG_CARD, fg=INK_BODY).grid(
            row=0, column=0, sticky="w", pady=6
        )
        self.model_var = tk.StringVar()
        self.model_combo = ttk.Combobox(b2, textvariable=self.model_var)
        self.model_combo.grid(row=0, column=1, sticky="ew", pady=6, padx=(12, 0))
        self.model_combo.bind("<<ComboboxSelected>>", self._on_model_selected)

        tier_row = tk.Frame(b2, bg=BG_CARD)
        tier_row.grid(row=1, column=1, sticky="w", padx=(12, 0), pady=(2, 2))
        tk.Label(tier_row, text=self._t("ai_filter"), font=(UI_FONT, 8), bg=BG_CARD, fg=INK_MUTED).pack(
            side="left", padx=(0, 8)
        )
        self.model_tier_var = tk.StringVar(value="all")
        for val, lbl in (
            ("all", self._t("filter_all")),
            ("free", self._t("filter_free")),
            ("paid", self._t("filter_paid")),
        ):
            ttk.Radiobutton(
                tier_row,
                text=lbl,
                variable=self.model_tier_var,
                value=val,
                command=self._apply_model_filter,
                style="Card.TRadiobutton",
            ).pack(side="left", padx=(0, 12))

        self.model_hint_var = tk.StringVar()
        tk.Label(
            b2,
            textvariable=self.model_hint_var,
            font=(UI_FONT, 8),
            bg=BG_CARD,
            fg=INK_MUTED,
            wraplength=self._s(460),
            justify="left",
            anchor="w",
        ).grid(row=2, column=1, sticky="w", padx=(12, 0), pady=(2, 0))

        # Prominent amber privacy callout for cloud providers (hidden for 100% offline Ollama)
        self.ai_train_warn_box = tk.Frame(b2, bg="#FDE68A", padx=1, pady=1)
        warn_inner = tk.Frame(self.ai_train_warn_box, bg="#FFFBEB")
        warn_inner.pack(fill="both", expand=True)
        tk.Frame(warn_inner, bg="#D97706", width=3).pack(side="left", fill="y")
        tk.Label(
            warn_inner,
            text=self._t("wiz_free_train_warn"),
            font=(UI_FONT, 8),
            bg="#FFFBEB",
            fg="#92400E",
            anchor="w",
            justify="left",
            wraplength=self._s(560),
            padx=10,
            pady=7,
        ).pack(side="left", fill="x", expand=True)

        self._load_provider_fields(self._current_provider)

    def _paste_api_key(self) -> None:
        try:
            raw = self.root.clipboard_get()
        except tk.TclError:
            return
        cleaned = "".join(str(raw).split())
        if cleaned:
            self.api_key_var.set(cleaned)
            self.api_key_entry.focus_set()
            self.api_key_entry.icursor("end")

    def _install_clipboard_helpers(self) -> None:
        """Enable Ctrl+C/V/X/A regardless of keyboard layout (UK/EN/RU/etc.) + right-click menu."""
        self._ctx_menu, self._rebuild_ctx_menu = _install_clipboard_bindings(self.root, lambda k: self._t(k))

    def _open_provider_api_page(self) -> None:
        url = PROVIDER_API_URLS.get(self._current_provider, PROVIDER_API_URLS["gemini"])
        webbrowser.open(url)

    def _on_model_selected(self, _event: Any = None) -> None:
        clean_id = parse_model_id(self.model_var.get())
        if clean_id:
            self.model_var.set(clean_id)

    def _apply_model_filter(self) -> None:
        tier = self.model_tier_var.get()
        filtered = self._loaded_models if tier == "all" else [m for m in self._loaded_models if m.get("tier") == tier]
        self.model_combo["values"] = [format_model_option(m) for m in filtered]

    def _load_models_async(self) -> None:
        try:
            cfg = self._collect_config()
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))
            return
        self._models_req_id += 1
        req_id = self._models_req_id
        req_provider = cfg.get("provider", "gemini")
        self.model_hint_var.set(self._t("models_loading"))

        def worker() -> None:
            try:
                models = fetch_available_models(cfg)
                self._safe_ui(lambda: self._on_models_loaded(models, None, req_id=req_id, req_provider=req_provider))
            except Exception as exc:
                self._safe_ui(
                    lambda err=str(exc): self._on_models_loaded([], err, req_id=req_id, req_provider=req_provider)
                )

        threading.Thread(target=worker, daemon=True).start()

    def _on_models_loaded(
        self,
        models: List[Dict[str, str]],
        err: Any,
        req_id: Optional[int] = None,
        req_provider: Optional[str] = None,
    ) -> None:
        if req_provider is not None and req_provider != self._current_provider:
            return
        if req_id is not None and req_id != self._models_req_id:
            return
        if err:
            self.model_hint_var.set(self._t("models_failed", err=err))
            return
        self._loaded_models = models
        self._apply_model_filter()
        free_cnt = sum(1 for m in models if m.get("tier") == "free")
        paid_cnt = sum(1 for m in models if m.get("tier") == "paid")
        self.model_hint_var.set(
            self._t("models_loaded", total=len(models), free=free_cnt, paid=paid_cnt)
        )

    def _save_provider_fields_to_mem(self, pkey: str) -> None:
        p = self.cfg.setdefault("providers", {}).setdefault(pkey, {})
        p["model"] = parse_model_id(self.model_var.get())
        p["api_key"] = self.api_key_var.get().strip()
        p["base_url"] = self.base_url_var.get().strip()

    def _load_provider_fields(self, pkey: str) -> None:
        p = self.cfg.get("providers", {}).get(pkey, {})
        self.model_var.set(parse_model_id(p.get("model", "")))
        self.api_key_var.set(p.get("api_key", ""))
        self.base_url_var.set(p.get("base_url", ""))
        detail_map = {
            "gemini": "wiz_prov_gemini_badge",
            "openai": "wiz_prov_openai_badge",
            "claude": "wiz_prov_claude_badge",
            "openai_compatible": "wiz_prov_ollama_badge",
        }
        self.prov_tagline_var.set(self._t(detail_map.get(pkey, "wiz_prov_gemini_badge")))
        self.prov_tagline_lbl.configure(fg=SEM_OK if pkey == "gemini" else INK_MUTED)
        if pkey == "openai_compatible":
            self.base_url_lbl.grid(row=3, column=0, sticky="w", pady=6)
            self.base_url_entry.grid(row=3, column=1, columnspan=2, sticky="ew", pady=6, padx=(12, 0))
            self.ai_train_warn_box.grid_forget()
        else:
            self.base_url_lbl.grid_forget()
            self.base_url_entry.grid_forget()
            self.ai_train_warn_box.grid(row=3, column=0, columnspan=2, sticky="ew", pady=(10, 0))
        self._loaded_models = []
        self.model_combo["values"] = []
        self.model_tier_var.set("all")
        self.model_hint_var.set(self._t("wiz_p3_model_default_tip"))
        self.ai_test_lbl.configure(text="")

    def _on_provider_changed(self, _event: Any = None) -> None:
        self._save_provider_fields_to_mem(self._current_provider)
        new_key = LABEL_TO_KEY.get(self.provider_var.get(), "gemini")
        self._current_provider = new_key
        self.cfg["provider"] = new_key
        self._models_req_id += 1
        self._test_req_id += 1
        self.btn_test_ai.configure(state="normal")
        self._load_provider_fields(new_key)

    # -----------------------------------------------------------------------
    # Page 3: Outlook & Mailboxes
    # -----------------------------------------------------------------------

    def _build_outlook_tab(self, f: tk.Frame) -> None:
        ol_cfg = self.cfg.get("outlook", {})

        _make_page_header(
            f,
            self._t("ol_title"),
            self._t("ol_sub"),
        ).pack(fill="x", pady=(0, 14))

        # Card 1: Mailboxes
        c1, self.stores_frame = _make_card(
            f,
            title=self._t("ol_card_stores"),
            subtitle=self._t("ol_card_stores_sub"),
            pad=(16, 12),
            header_right=lambda r: _FlatButton(
                r,
                text=self._t("btn_refresh_stores"),
                command=self._load_stores_async,
                variant="subtle",
                padx=10,
                pady=4,
            ).pack(),
        )
        c1.pack(fill="x", pady=(0, 12))
        tk.Label(
            self.stores_frame,
            text=self._t("ol_loading_stores"),
            font=(UI_FONT, 9),
            bg=BG_CARD,
            fg=INK_MUTED,
        ).pack(anchor="w")

        # Card 2: Digest Destination & Scope
        c2, b2 = _make_card(f, title=self._t("ol_card_fmt"), pad=(16, 14))
        c2.pack(fill="x", pady=(0, 12))
        b2.columnconfigure(1, weight=1)

        tk.Label(b2, text=self._t("ol_lbl_fmt"), font=(UI_FONT, 9), bg=BG_CARD, fg=INK_BODY).grid(
            row=0, column=0, sticky="w", pady=5
        )
        self.scope_var = tk.StringVar(value=ol_cfg.get("digest_scope", "combined"))
        scope_frame = tk.Frame(b2, bg=BG_CARD)
        scope_frame.grid(row=0, column=1, sticky="w", pady=5, padx=(12, 0))
        ttk.Radiobutton(
            scope_frame,
            text=self._t("ol_scope_combined"),
            variable=self.scope_var,
            value="combined",
            style="Card.TRadiobutton",
        ).pack(side="left", padx=(0, 14))
        ttk.Radiobutton(
            scope_frame,
            text=self._t("ol_scope_per"),
            variable=self.scope_var,
            value="per_mailbox",
            style="Card.TRadiobutton",
        ).pack(side="left")

        tk.Label(b2, text=self._t("ol_lbl_dest"), font=(UI_FONT, 9), bg=BG_CARD, fg=INK_BODY).grid(
            row=1, column=0, sticky="w", pady=6
        )
        dest_frame = tk.Frame(b2, bg=BG_CARD)
        dest_frame.grid(row=1, column=1, sticky="ew", pady=6, padx=(12, 0))
        dest_frame.columnconfigure(0, weight=1)
        self.target_store_var = tk.StringVar(value=ol_cfg.get("target_store", ""))
        self.target_store_combo = ttk.Combobox(dest_frame, textvariable=self.target_store_var)
        self.target_store_combo.grid(row=0, column=0, sticky="ew", padx=(0, 8))
        self.digest_folder_var = tk.StringVar(value=ol_cfg.get("digest_folder_name", "AI Digest"))
        ttk.Entry(dest_frame, textvariable=self.digest_folder_var, width=18).grid(row=0, column=1)

        # Card 3: One-click email opening (Outlook Trusted Protocols — placed prominently above advanced filters)
        c4, b4 = _make_card(
            f,
            title=self._t("wiz_s5_card_trust"),
            subtitle=self._t("wiz_s5_trust_simple"),
            pad=(16, 12),
        )
        c4.pack(fill="x", pady=(0, 12))

        trust_row = tk.Frame(b4, bg=BG_CARD)
        trust_row.pack(fill="x")
        _FlatButton(
            trust_row,
            text=self._t("btn_trust_enable_simple"),
            command=self._apply_trust_protocol,
            variant="secondary",
            padx=12,
            pady=5,
            bold=True,
        ).pack(side="left")
        _FlatButton(
            trust_row,
            text=self._t("btn_trust_remove"),
            command=self._remove_trust_protocol,
            variant="subtle",
            padx=12,
            pady=5,
        ).pack(side="left", padx=(8, 0))
        self.trust_status_lbl = tk.Label(
            trust_row,
            text="",
            font=(UI_FONT, 8, "bold"),
            padx=10,
            pady=4,
        )
        self.trust_status_lbl.pack(side="right")
        self._refresh_trust_status()

        # Card 4: Collapsible Advanced Filters (collapsed by default to keep UI clean)
        c3, b3 = _make_collapsible_card(f, title=self._t("ol_adv_toggle"), pad=(16, 12), expanded=False)
        c3.pack(fill="x")
        b3.columnconfigure(1, weight=1)

        lim_frame = tk.Frame(b3, bg=BG_CARD)
        lim_frame.grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 8))
        tk.Label(lim_frame, text=self._t("ol_lbl_hours"), font=(UI_FONT, 9), bg=BG_CARD, fg=INK_BODY).pack(side="left")
        self.lookback_var = tk.StringVar(value=str(ol_cfg.get("lookback_hours", 24)))
        ttk.Entry(lim_frame, textvariable=self.lookback_var, width=7).pack(side="left", padx=(8, 20))
        tk.Label(lim_frame, text=self._t("ol_lbl_max"), font=(UI_FONT, 9), bg=BG_CARD, fg=INK_BODY).pack(
            side="left"
        )
        self.max_emails_var = tk.StringVar(value=str(ol_cfg.get("max_emails_per_store", 50)))
        ttk.Entry(lim_frame, textvariable=self.max_emails_var, width=7).pack(side="left", padx=(8, 0))

        self.only_unread_var = tk.BooleanVar(value=bool(ol_cfg.get("only_unread", False)))
        self.reinclude_unread_var = tk.BooleanVar(value=bool(ol_cfg.get("reinclude_unread", True)))
        self.skip_replied_var = tk.BooleanVar(value=bool(ol_cfg.get("skip_replied", False)))
        self.skip_bulk_var = tk.BooleanVar(value=bool(ol_cfg.get("skip_bulk", True)))

        chk_frame = tk.Frame(b3, bg=BG_CARD)
        chk_frame.grid(row=1, column=0, columnspan=2, sticky="w", pady=(0, 6))
        ttk.Checkbutton(
            chk_frame, text=self._t("chk_unread"), variable=self.only_unread_var, style="Card.TCheckbutton"
        ).pack(side="left", padx=(0, 16))
        ttk.Checkbutton(
            chk_frame, text=self._t("chk_skip_replied"), variable=self.skip_replied_var, style="Card.TCheckbutton"
        ).pack(side="left", padx=(0, 16))
        ttk.Checkbutton(
            chk_frame, text=self._t("chk_skip_bulk"), variable=self.skip_bulk_var, style="Card.TCheckbutton"
        ).pack(side="left")

        ttk.Checkbutton(
            b3,
            text=self._t("chk_reinclude_unread"),
            variable=self.reinclude_unread_var,
            style="Card.TCheckbutton",
        ).grid(row=2, column=0, columnspan=2, sticky="w", pady=(0, 8))

        tk.Label(b3, text=self._t("ol_lbl_exclude"), font=(UI_FONT, 9), bg=BG_CARD, fg=INK_BODY).grid(
            row=3, column=0, sticky="w", pady=4
        )
        self.exclude_senders_var = tk.StringVar(value=", ".join(ol_cfg.get("exclude_senders", [])))
        ttk.Entry(b3, textvariable=self.exclude_senders_var).grid(row=3, column=1, sticky="ew", pady=4, padx=(12, 0))

    def _refresh_trust_status(self) -> None:
        if self._closed:
            return
        try:
            if not self.root.winfo_exists() or not self.trust_status_lbl.winfo_exists():
                return
        except Exception:
            return
        if is_aimail_protocol_trusted():
            self.trust_status_lbl.configure(text=self._t("trust_on"), bg=SEM_OK_BG, fg=SEM_OK)
        else:
            self.trust_status_lbl.configure(text=self._t("trust_off"), bg="#F1F5F9", fg=INK_MUTED)

    def _schedule_trust_refresh(self, delay_ms: int) -> None:
        if self._closed:
            return
        try:
            aid = self.root.after(delay_ms, self._refresh_trust_status)
            self._trust_after_ids.append(aid)
        except Exception:
            pass

    def _apply_trust_protocol(self) -> None:
        ok, msg = apply_trust_aimail_protocol()
        self._refresh_trust_status()
        (messagebox.showinfo if ok else messagebox.showerror)(APP_NAME, msg)
        self._refresh_trust_status()
        self._schedule_trust_refresh(2000)
        self._schedule_trust_refresh(5000)

    def _remove_trust_protocol(self) -> None:
        ok, msg = remove_trust_aimail_protocol()
        self._refresh_trust_status()
        (messagebox.showinfo if ok else messagebox.showerror)(APP_NAME, msg)
        self._refresh_trust_status()
        self._schedule_trust_refresh(2000)

    # -----------------------------------------------------------------------
    # Page 4: Schedule & Autostart
    # -----------------------------------------------------------------------

    def _build_schedule_tab(self, f: tk.Frame) -> None:
        sc = self.cfg.get("schedule", {})

        _make_page_header(
            f,
            self._t("sc_title"),
            self._t("sc_sub"),
        ).pack(fill="x", pady=(0, 14))

        c1, b1 = _make_card(f, title=self._t("sc_card_auto"), pad=(16, 14))
        c1.pack(fill="x", pady=(0, 12))
        b1.columnconfigure(1, weight=1)

        self.on_start_var = tk.BooleanVar(value=bool(sc.get("check_on_outlook_start", True)))
        ttk.Checkbutton(
            b1,
            text=self._t("chk_on_start"),
            variable=self.on_start_var,
            style="Card.TCheckbutton",
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 10))

        tk.Label(b1, text=self._t("wiz_s5_sched_lbl"), font=(UI_FONT, 9), bg=BG_CARD, fg=INK_BODY).grid(
            row=1, column=0, sticky="w", pady=6
        )
        self.times_var = tk.StringVar(value=", ".join(sc.get("times", ["09:00", "17:00"])))
        ttk.Combobox(
            b1,
            textvariable=self.times_var,
            values=["09:00, 17:00", "09:00, 13:00, 17:00", "09:00", ""],
        ).grid(row=1, column=1, sticky="ew", pady=6, padx=(12, 0))

        self.launch_outlook_var = tk.BooleanVar(value=bool(sc.get("launch_outlook_on_schedule", True)))
        ttk.Checkbutton(
            b1,
            text=self._t("chk_launch_outlook"),
            variable=self.launch_outlook_var,
            style="Card.TCheckbutton",
        ).grid(row=2, column=0, columnspan=2, sticky="w", pady=(8, 0))
        tk.Label(
            b1,
            text=self._t("sc_launch_outlook_hint"),
            font=(UI_FONT, 8),
            bg=BG_CARD,
            fg=INK_MUTED,
            anchor="w",
            wraplength=self._s(540),
            justify="left",
        ).grid(row=3, column=0, columnspan=2, sticky="w", pady=(2, 0), padx=(22, 0))

        c2, b2 = _make_card(f, title=self._t("sc_card_win"), pad=(16, 14))
        c2.pack(fill="x", pady=(0, 12))

        self.autostart_var = tk.BooleanVar(value=bool(sc.get("autostart_windows", True)))
        ttk.Checkbutton(
            b2,
            text=self._t("chk_autostart"),
            variable=self.autostart_var,
            style="Card.TCheckbutton",
        ).pack(anchor="w")
        tk.Label(
            b2,
            text=self._t("wiz_s5_autostart_simple"),
            font=(UI_FONT, 8),
            bg=BG_CARD,
            fg=INK_MUTED,
            anchor="w",
            wraplength=self._s(520),
            justify="left",
        ).pack(anchor="w", pady=(3, 10), padx=(22, 0))

        upd_cfg = self.cfg.get("updates", {})
        self.auto_update_var = tk.BooleanVar(value=bool(upd_cfg.get("auto_check", True)))
        ttk.Checkbutton(
            b2,
            text=self._t("chk_auto_upd"),
            variable=self.auto_update_var,
            style="Card.TCheckbutton",
        ).pack(anchor="w")
        tk.Label(
            b2,
            text=self._t("sc_upd_hint"),
            font=(UI_FONT, 8),
            bg=BG_CARD,
            fg=INK_MUTED,
            anchor="w",
            wraplength=self._s(520),
            justify="left",
        ).pack(anchor="w", pady=(3, 0), padx=(22, 0))

        # Collapsible advanced timing knobs (hidden by default)
        c3, b3 = _make_collapsible_card(f, title=self._t("sc_adv_toggle"), pad=(16, 12), expanded=False)
        c3.pack(fill="x")
        b3.columnconfigure(1, weight=1)

        tk.Label(b3, text=self._t("sc_lbl_delay"), font=(UI_FONT, 9), bg=BG_CARD, fg=INK_BODY).grid(
            row=0, column=0, sticky="w", pady=5
        )
        self.delay_var = tk.StringVar(value=str(sc.get("outlook_start_delay_sec", 45)))
        ttk.Entry(b3, textvariable=self.delay_var, width=10).grid(row=0, column=1, sticky="w", pady=5, padx=(12, 0))

        tk.Label(b3, text=self._t("sc_lbl_interval"), font=(UI_FONT, 9), bg=BG_CARD, fg=INK_BODY).grid(
            row=1, column=0, sticky="w", pady=5
        )
        self.min_interval_var = tk.StringVar(value=str(sc.get("min_interval_minutes", 30)))
        ttk.Entry(b3, textvariable=self.min_interval_var, width=10).grid(
            row=1, column=1, sticky="w", pady=5, padx=(12, 0)
        )

    # -----------------------------------------------------------------------
    # Page 5: Prompt & Criteria
    # -----------------------------------------------------------------------

    def _build_prompt_tab(self, f: tk.Frame) -> None:
        pr = self.cfg.get("prompt", {})

        _make_page_header(
            f,
            self._t("pr_title"),
            self._t("pr_sub"),
        ).pack(fill="x", pady=(0, 12))

        # Card 1: Clean dedicated Language card
        c_lang, b_lang = _make_card(f, title=self._t("pr_card_lang"), pad=(16, 11))
        c_lang.pack(fill="x", pady=(0, 11))
        lang_row = tk.Frame(b_lang, bg=BG_CARD)
        lang_row.pack(fill="x")
        tk.Label(lang_row, text=self._t("pr_lbl_lang"), font=(UI_FONT, 9), bg=BG_CARD, fg=INK_BODY).pack(side="left")
        cur_lang = normalize_lang_code(pr.get("language", self._lang))
        self.lang_var = tk.StringVar(value=_lang_code_to_native(cur_lang))
        lang_combo = ttk.Combobox(
            lang_row,
            textvariable=self.lang_var,
            values=_NATIVE_LANG_LABELS,
            state="readonly",
            width=22,
        )
        lang_combo.pack(side="left", padx=(10, 0))
        lang_combo.bind("<<ComboboxSelected>>", self._on_language_changed)

        # Card 2: Optional AI sorting rules
        c1, b1 = _make_card(
            f,
            title=self._t("pr_card_rules"),
            subtitle=self._t("pr_rules_hint"),
            pad=(16, 12),
            header_right=lambda r: _FlatButton(
                r,
                text=self._t("btn_reset_prompt"),
                command=self._reset_prompt,
                variant="subtle",
                padx=11,
                pady=4,
                font_size=8,
            ).pack(),
        )
        c1.pack(fill="both", expand=True)
        b1.columnconfigure(0, weight=1)
        b1.rowconfigure(0, weight=1)

        txt_border = tk.Frame(b1, bg=BORDER_INPUT, padx=1, pady=1)
        txt_border.grid(row=0, column=0, sticky="nsew")
        self.prompt_text = scrolledtext.ScrolledText(
            txt_border,
            wrap="word",
            height=12,
            font=(UI_FONT, 9),
            bg=BG_CARD,
            fg=INK_PRIMARY,
            insertbackground=INK_PRIMARY,
            relief="flat",
            bd=0,
            padx=10,
            pady=8,
            selectbackground="#E0F2FE",
            selectforeground=BRAND_NAVY,
        )
        self.prompt_text.pack(fill="both", expand=True)
        self.prompt_text.insert("1.0", pr.get("custom_instructions", DEFAULT_PROMPT))

    def _reset_prompt(self) -> None:
        self.prompt_text.delete("1.0", "end")
        self.prompt_text.insert("1.0", DEFAULT_PROMPT)

    # -----------------------------------------------------------------------
    # Async Store Loading, Save & Check Execution
    # -----------------------------------------------------------------------

    def _load_stores_async(self) -> None:
        def worker() -> None:
            try:
                stores = list_stores()
                self._safe_ui(lambda: self._populate_stores(stores, None))
            except Exception as exc:
                logger.debug("SettingsWindow list_stores() failed: %s", exc)
                self._safe_ui(lambda err=str(exc): self._populate_stores([], err))

        threading.Thread(target=worker, daemon=True).start()

    def _populate_stores(self, stores: List[Dict[str, Any]], err: Any) -> None:
        self._stores_loaded = True
        for child in self.stores_frame.winfo_children():
            child.destroy()
        self.store_vars.clear()

        if err or not stores:
            info_box = tk.Frame(self.stores_frame, bg="#BAE6FD", padx=1, pady=1)
            info_box.pack(fill="x")
            tk.Label(
                info_box,
                text=self._t("wiz_s4_closed_friendly"),
                font=(UI_FONT, 8),
                bg="#F0F9FF",
                fg="#0C4A6E",
                wraplength=self._s(560),
                justify="left",
                anchor="w",
                padx=10,
                pady=8,
            ).pack(fill="x")
            return
        self._cached_stores = list(stores)

        saved = set(self.cfg.get("outlook", {}).get("selected_stores", []))
        names: List[str] = []
        for s in stores:
            name = s["display_name"]
            names.append(name)
            var = tk.BooleanVar(value=(name in saved) if saved else True)
            self.store_vars[name] = var
            suffix = self._t("ol_inbox_cnt", n=s["inbox_count"]) if s["has_inbox"] else self._t("ol_no_inbox")
            if s["is_default"]:
                suffix += self._t("ol_default_tag")
            ttk.Checkbutton(
                self.stores_frame,
                text=f"{name}{suffix}",
                variable=var,
                style="Card.TCheckbutton",
            ).pack(anchor="w", pady=1)
        self.target_store_combo["values"] = names
        if not self.target_store_var.get().strip() and stores:
            default_name = next((s["display_name"] for s in stores if s.get("is_default") and s.get("has_inbox")), "")
            if not default_name:
                default_name = next((s["display_name"] for s in stores if s.get("is_default")), "")
            if not default_name:
                default_name = next((s["display_name"] for s in stores if s.get("has_inbox")), "")
            if not default_name:
                default_name = names[0]
            self.target_store_var.set(default_name)
            self.cfg.setdefault("outlook", {})["target_store"] = default_name

    def _collect_config(self) -> Dict[str, Any]:
        cfg = copy.deepcopy(self.cfg)
        self._save_provider_fields_to_mem(self._current_provider)
        cfg["provider"] = self._current_provider
        cfg["providers"] = copy.deepcopy(self.cfg["providers"])

        ol = cfg.setdefault("outlook", {})
        if self.store_vars:
            ol["selected_stores"] = [n for n, v in self.store_vars.items() if v.get()]
        ol["digest_scope"] = self.scope_var.get()
        ol["target_store"] = self.target_store_var.get().strip()
        ol["digest_folder_name"] = self.digest_folder_var.get().strip() or "AI Digest"
        ol["lookback_hours"] = max(1, int(self.lookback_var.get().strip() or "24"))
        ol["max_emails_per_store"] = max(1, int(self.max_emails_var.get().strip() or "50"))
        ol["only_unread"] = bool(self.only_unread_var.get())
        ol["reinclude_unread"] = bool(self.reinclude_unread_var.get())
        ol["skip_replied"] = bool(self.skip_replied_var.get())
        ol["skip_bulk"] = bool(self.skip_bulk_var.get())
        ol["exclude_senders"] = [x.strip() for x in self.exclude_senders_var.get().split(",") if x.strip()]

        sc = cfg.setdefault("schedule", {})
        sc["check_on_outlook_start"] = bool(self.on_start_var.get())
        sc["launch_outlook_on_schedule"] = bool(self.launch_outlook_var.get())
        sc["outlook_start_delay_sec"] = max(5, int(self.delay_var.get().strip() or "45"))
        sc["times"] = [x.strip() for x in self.times_var.get().split(",") if x.strip()]
        sc["min_interval_minutes"] = max(1, int(self.min_interval_var.get().strip() or "30"))
        sc["autostart_windows"] = bool(self.autostart_var.get())

        pr = cfg.setdefault("prompt", {})
        pr["language"] = _resolve_lang_from_ui(self.lang_var.get())
        pr["custom_instructions"] = self.prompt_text.get("1.0", "end").strip()

        upd = cfg.setdefault("updates", {})
        upd["auto_check"] = bool(self.auto_update_var.get())
        return cfg

    def _save_all(self) -> None:
        try:
            cfg = self._collect_config()
            prov = str(cfg.get("provider") or "gemini")
            pkey = str(cfg.get("providers", {}).get(prov, {}).get("api_key") or "").strip()
            if pkey or prov == "openai_compatible":
                cfg["setup_completed"] = True
            save_config(cfg)
            self.cfg = cfg
            try:
                set_windows_autostart(cfg["schedule"]["autostart_windows"])
            except Exception as reg_exc:
                messagebox.showwarning(APP_NAME, f"Налаштування збережено, але автозапуск не оновлено: {reg_exc}")
            self._set_status(self._t("status_saved"), kind="ok")
            self._refresh_home_summary()
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def _launch_setup_wizard(self) -> None:
        try:
            _spawn_app_process(["--wizard"])
            self.close()
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def _open_feedback_dialog(self) -> None:
        try:
            FeedbackDialog(parent=self.root, lang=self._lang)
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def _test_ai_async(self) -> None:
        try:
            cfg = self._collect_config()
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))
            return
        self._test_req_id += 1
        req_id = self._test_req_id
        self._models_req_id += 1
        models_req_id = self._models_req_id
        req_provider = cfg.get("provider", "gemini")
        self.btn_test_ai.configure(state="disabled")
        self.ai_test_lbl.configure(text=self._t("ai_testing"), fg=INK_BODY)
        self.model_hint_var.set(self._t("models_loading"))

        def worker() -> None:
            models: List[Dict[str, str]] = []
            models_err: Optional[str] = None
            auto_model: str = ""
            try:
                models = fetch_available_models(cfg)
            except Exception as exc:
                models_err = str(exc)

            prov = cfg.get("provider", "gemini")
            pcfg = cfg.setdefault("providers", {}).setdefault(prov, {})
            if models and not parse_model_id(pcfg.get("model", "")):
                auto_model = parse_model_id(models[0].get("id", ""))
                if auto_model:
                    pcfg["model"] = auto_model

            ok, msg = test_connection(cfg)
            color = SEM_OK if ok else SEM_ERR

            def _done() -> None:
                if req_id != self._test_req_id or req_provider != self._current_provider:
                    return
                self.btn_test_ai.configure(state="normal")
                self._on_models_loaded(models, models_err, req_id=models_req_id, req_provider=req_provider)
                if auto_model and not self.model_var.get().strip():
                    self.model_var.set(auto_model)
                self.ai_test_lbl.configure(text=msg, fg=color)

            self._safe_ui(_done)

        threading.Thread(target=worker, daemon=True).start()

    def _set_run_buttons_state(self, state: str) -> None:
        for btn in (self.btn_run_new, self.btn_run_all, self.btn_preview):
            btn.configure(state=state)

    def _run_now_async(self, offline_preview: bool = False, ignore_seen: bool = True) -> None:
        try:
            cfg = self._collect_config()
            save_config(cfg)
            self.cfg = cfg
            self._refresh_home_summary()
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))
            return

        if offline_preview:
            mode_txt = "тестовий збір без ШІ"
        elif ignore_seen:
            mode_txt = "перевірка всіх листів за період"
        else:
            mode_txt = "перевірка нових листів"
        self._set_status(f"Виконується {mode_txt}...", kind="busy")
        self._set_run_buttons_state("disabled")
        self.progress.pack(side="left", padx=(12, 0))
        self.progress.start(12)

        def _finish(status_msg: str, popup_msg: str, is_error: bool) -> None:
            self.progress.stop()
            self.progress.pack_forget()
            single = " ".join(status_msg.split())
            self._set_status(single[:88] + "..." if len(single) > 88 else single, kind="error" if is_error else "ok")
            self._set_run_buttons_state("normal")
            self._refresh_home_summary()
            (messagebox.showerror if is_error else messagebox.showinfo)(APP_NAME, popup_msg)

        def worker() -> None:
            trig = "Тест без ШІ" if offline_preview else ("Усі за період" if ignore_seen else "Нові листи")
            try:
                res = run_check(
                    config=cfg,
                    ignore_seen=ignore_seen,
                    offline_preview=offline_preview,
                    skip_if_empty=True,
                    trigger=trig,
                )
                msg = res.get("message", "Готово!")
                self._safe_ui(lambda: _finish(msg, msg, False))
            except Exception as exc:
                err_msg = f"Помилка: {exc}"
                self._safe_ui(lambda: _finish(err_msg, err_msg, True))

        threading.Thread(target=worker, daemon=True).start()

    def _on_sidebar_update_clicked(self) -> None:
        if self._available_update is not None and self._available_update.has_update:
            self._install_update_async()
        else:
            self._check_updates_async(silent=False)

    def _open_release_notes(self) -> None:
        if self._available_update and self._available_update.release_url:
            webbrowser.open(self._available_update.release_url)

    def _show_update_banner(self, info: UpdateInfo) -> None:
        self._available_update = info
        self.btn_check_update.set_variant("update", text=self._t("btn_upd_to", v=info.latest_version))
        if not self.update_notes_lbl.winfo_ismapped():
            self.update_notes_lbl.pack(fill="x", pady=(0, 6), before=self.btn_feedback)

    def _check_updates_async(self, silent: bool = False) -> None:
        if not silent:
            self.btn_check_update.configure(state="disabled")
            self._set_status(self._t("upd_checking"), kind="busy")

        def worker() -> None:
            try:
                info = check_for_updates()
                self._safe_ui(lambda: self._on_updates_checked(info, None, silent))
            except Exception as exc:
                self._safe_ui(lambda err=str(exc): self._on_updates_checked(None, err, silent))

        threading.Thread(target=worker, daemon=True).start()

    def _on_updates_checked(self, info: Optional[UpdateInfo], err: Optional[str], silent: bool) -> None:
        if not silent:
            self.btn_check_update.configure(state="normal")
        if err:
            if not silent:
                self._set_status(self._t("upd_err"), kind="error")
                messagebox.showerror(APP_NAME, self._t("upd_err_box", err=err))
            return
        if info is None:
            return
        if info.has_update:
            self._show_update_banner(info)
            if not silent:
                self._set_status(self._t("upd_found_status", v=info.latest_version), kind="ok")
        elif not silent:
            self._set_status(self._t("upd_latest_status", v=__version__), kind="ok")
            messagebox.showinfo(APP_NAME, self._t("upd_latest_box", app=APP_NAME, v=__version__))

    def _install_update_async(self) -> None:
        info = self._available_update
        if not info:
            return
        self.btn_check_update.configure(state="disabled", text="0%")
        self._set_status(self._t("upd_downloading", v=info.latest_version), kind="busy")
        self.progress.pack(side="left", padx=(12, 0))
        self.progress.start(12)

        def on_progress(done: int, total: int) -> None:
            if total > 0:
                pct = min(100, int(done * 100 / total))
                self._safe_ui(lambda p=pct: self.btn_check_update.configure(text=f"{p}%"))

        def worker() -> None:
            try:
                will_restart, msg = download_and_launch_update(info, progress_cb=on_progress, reopen_settings=True)
                self._safe_ui(lambda: self._on_update_installed(will_restart, msg, None))
            except Exception as exc:
                self._safe_ui(lambda err=str(exc): self._on_update_installed(False, "", err))

        threading.Thread(target=worker, daemon=True).start()

    def _on_update_installed(self, will_restart: bool, msg: str, err: Optional[str]) -> None:
        self.progress.stop()
        self.progress.pack_forget()
        upd_lbl = (
            self._t("btn_upd_to", v=self._available_update.latest_version)
            if self._available_update and self._available_update.has_update
            else self._t("btn_check_updates")
        )
        if err:
            self.btn_check_update.configure(state="normal", text=upd_lbl)
            self._set_status(self._t("upd_fail_status"), kind="error")
            messagebox.showerror(APP_NAME, self._t("upd_fail_box", err=err))
            return
        if will_restart:
            self._set_status(self._t("upd_restarting"), kind="ok")
            # Exit immediately without a blocking messagebox so PyInstaller cleans up %TEMP%\_MEI cleanly
            def _finish_exit() -> None:
                self.close()
                if self._on_app_exit_cb is not None:
                    self._on_app_exit_cb()

            self.root.after(150, _finish_exit)
        else:
            self.btn_check_update.configure(state="normal", text=upd_lbl)
            self._set_status(self._t("status_ready"), kind="ok")
            messagebox.showinfo(APP_NAME, msg)

    def bring_to_front(self) -> None:
        try:
            if not self.root.winfo_exists():
                return
            self.root.deiconify()
            self.root.lift()
            self.root.focus_force()
            hwnd = ctypes.windll.user32.GetParent(self.root.winfo_id()) or self.root.winfo_id()
            if hwnd:
                ctypes.windll.user32.ShowWindow(hwnd, 9)  # SW_RESTORE
                ctypes.windll.user32.SetForegroundWindow(hwnd)
        except Exception:
            pass

    def close(self) -> None:
        self._closed = True
        self._cancel_pending_timers()
        self._unbind_scroll_wheels()
        try:
            if self.root.winfo_exists():
                self.root.destroy()
        except Exception:
            pass
        if self._on_close_cb is not None:
            cb = self._on_close_cb
            self._on_close_cb = None
            try:
                cb()
            except Exception:
                pass

    def run(self) -> None:
        if self._standalone:
            self.root.mainloop()


def open_settings_window() -> None:
    if _focus_existing_window():
        return
    SettingsWindow().run()


# ---------------------------------------------------------------------------
# Fluent Per-User Installer Wizard
# ---------------------------------------------------------------------------

class InstallerWindow:
    """Interactive Windows 11 Fluent installer wizard with info, options & progress bar."""

    def __init__(self) -> None:
        _enable_dpi_awareness()
        try:
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("AIMailChecker.Installer")
        except Exception:
            pass

        self.is_frozen = bool(getattr(sys, "frozen", False))
        self.install_dir = get_per_user_install_dir() if self.is_frozen else get_app_dir()
        self.already_installed = (
            (self.install_dir / "AIMailChecker.exe").exists()
            if self.is_frozen
            else (self.install_dir / "config.json").exists()
        )
        self._is_first_setup = self._check_is_first_setup()
        self.installed_ok = False
        self.installed_path: Optional[Any] = None
        self._installing = False
        self._closed = False
        self._lang = self._detect_installer_lang()

        self.root = tk.Tk()
        win_title = (
            self._t("inst_title_upd", app=APP_NAME)
            if self.already_installed
            else self._t("inst_title_new", app=APP_NAME)
        )
        self.root.title(f"{win_title} v{__version__}")
        self.root.configure(bg=BG_CANVAS)

        self._icon_photos: List[ImageTk.PhotoImage] = []
        self._banner_logo: Optional[ImageTk.PhotoImage] = None
        ico_path = get_asset_path("app.ico")
        if ico_path.exists():
            try:
                self.root.iconbitmap(default=str(ico_path))
            except Exception:
                pass
        logo_path = get_asset_path("logo.png")
        if logo_path.exists():
            try:
                logo_im = Image.open(logo_path).convert("RGBA")
                self._icon_photos = [
                    ImageTk.PhotoImage(logo_im.resize((sz, sz), Image.Resampling.LANCZOS))
                    for sz in (16, 32, 48, 64)
                ]
                self.root.iconphoto(True, *self._icon_photos)
                self._banner_logo = ImageTk.PhotoImage(logo_im.resize((42, 42), Image.Resampling.LANCZOS))
            except Exception:
                pass

        try:
            self._dpi_scale = max(1.0, min(2.5, float(self.root.winfo_fpixels("1i")) / 96.0))
        except Exception:
            self._dpi_scale = 1.0

        w, h = self._s(580), self._s(515)
        self.root.update_idletasks()
        sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        x = max(16, (sw - w) // 2)
        y = max(16, (sh - h) // 2)
        self.root.geometry(f"{w}x{h}+{x}+{y}")
        self.root.minsize(self._s(520), self._s(440))
        self.root.resizable(False, False)

        if ico_path.exists():
            _apply_win32_hwnd_icon(self.root, ico_path)

        self.root.protocol("WM_DELETE_WINDOW", self._on_window_close)
        self._configure_styles()
        self._build_ui()

    def _on_window_close(self) -> None:
        if self._installing:
            return
        self._closed = True
        try:
            if self.root.winfo_exists():
                self.root.destroy()
        except Exception:
            pass

    def _safe_ui(self, fn: Callable[[], None]) -> None:
        if self._closed:
            return

        def _run() -> None:
            if self._closed:
                return
            try:
                if not self.root.winfo_exists():
                    return
            except Exception:
                return
            fn()

        try:
            self.root.after(0, _run)
        except Exception:
            pass

    def _check_is_first_setup(self) -> bool:
        if not self.already_installed:
            return True
        cfg_file = self.install_dir / "config.json"
        if not cfg_file.exists():
            return True
        try:
            data = json.loads(cfg_file.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return needs_first_run_wizard(data)
        except Exception:
            pass
        return False

    def _detect_installer_lang(self) -> str:
        cfg_file = self.install_dir / "config.json"
        if cfg_file.exists():
            try:
                data = json.loads(cfg_file.read_text(encoding="utf-8"))
                lang = data.get("prompt", {}).get("language")
                if lang:
                    return normalize_lang_code(str(lang))
            except Exception:
                pass
        return detect_windows_lang()

    def _t(self, key: str, **kw: Any) -> str:
        return tr(self._lang, key, **kw)

    def _s(self, px: int) -> int:
        return int(round(px * self._dpi_scale))

    def _safe_ui(self, fn: Callable[[], None]) -> None:
        try:
            if self.root.winfo_exists():
                self.root.after(0, fn)
        except Exception:
            pass

    def _configure_styles(self) -> None:
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure(
            "Card.TCheckbutton",
            font=(UI_FONT, 9),
            background=BG_CARD,
            foreground=INK_PRIMARY,
            indicatorbackground=BG_CARD,
            indicatorforeground=BRAND_NAVY,
            focuscolor=BG_CARD,
            padding=(2, 3),
        )
        style.map(
            "Card.TCheckbutton",
            background=[("active", BG_CARD)],
            indicatorbackground=[("selected", BRAND_NAVY), ("active", "#E0F2FE")],
            indicatorforeground=[("selected", "#FFFFFF")],
        )
        style.configure(
            "Installer.Horizontal.TProgressbar",
            troughcolor="#E2E8F0",
            background=BRAND_ACCENT,
            bordercolor="#E2E8F0",
            lightcolor=BRAND_ACCENT,
            darkcolor=BRAND_ACCENT,
            thickness=self._s(10),
        )

    def _build_ui(self) -> None:
        # Bottom footer packed first so buttons are never clipped
        footer = tk.Frame(self.root, bg=BG_CARD, padx=18, pady=11)
        footer.pack(side="bottom", fill="x")
        tk.Frame(self.root, bg=BORDER, height=1).pack(side="bottom", fill="x")

        tk.Label(
            footer,
            text=self._t("inst_footer", v=__version__),
            font=(UI_FONT, 8),
            bg=BG_CARD,
            fg=INK_MUTED,
        ).pack(side="left")

        self.btn_bar = tk.Frame(footer, bg=BG_CARD)
        self.btn_bar.pack(side="right")

        action_label = self._t("inst_btn_update") if self.already_installed else self._t("inst_btn_install")
        self.btn_install = _FlatButton(
            self.btn_bar,
            text=action_label,
            command=self._start_install,
            variant="primary",
            padx=18,
            pady=6,
        )
        self.btn_install.pack(side="left", padx=(0, 8))

        self.btn_cancel = _FlatButton(
            self.btn_bar,
            text=self._t("inst_btn_cancel"),
            command=self.root.destroy,
            variant="secondary",
            padx=14,
            pady=6,
        )
        self.btn_cancel.pack(side="left")

        # Top brand header
        tk.Frame(self.root, bg="#38BDF8", height=3).pack(fill="x")
        banner = tk.Frame(self.root, bg=BRAND_NAVY, padx=20, pady=15)
        banner.pack(fill="x")
        if self._banner_logo is not None:
            tk.Label(banner, image=self._banner_logo, bg=BRAND_NAVY).pack(side="left", padx=(0, 14))
        b_txt = tk.Frame(banner, bg=BRAND_NAVY)
        b_txt.pack(side="left", fill="x", expand=True)
        title_txt = (
            self._t("inst_title_upd", app=APP_NAME)
            if self.already_installed
            else self._t("inst_title_new", app=APP_NAME)
        )
        tk.Label(
            b_txt,
            text=title_txt,
            font=(UI_FONT, 14, "bold"),
            bg=BRAND_NAVY,
            fg="#FFFFFF",
            anchor="w",
        ).pack(anchor="w")
        tk.Label(
            b_txt,
            text=self._t("inst_sub", v=__version__),
            font=(UI_FONT, 9),
            bg=BRAND_NAVY,
            fg="#CBD5E1",
            anchor="w",
        ).pack(anchor="w", pady=(2, 0))

        # Body area
        body = tk.Frame(self.root, bg=BG_CANVAS, padx=18, pady=14)
        body.pack(fill="both", expand=True)

        # Card 1: Installation details
        info_card, info_body = _make_card(body, title=self._t("inst_card_info"), pad=(14, 11))
        info_card.pack(fill="x", pady=(0, 10))
        info_body.columnconfigure(1, weight=1)

        rows = [
            (self._t("inst_k_dir"), str(self.install_dir)),
            (self._t("inst_k_comp"), self._t("inst_v_comp")),
            (self._t("inst_k_uninst"), self._t("inst_v_uninst")),
            (self._t("inst_k_data"), self._t("inst_v_data")),
        ]
        for r_idx, (k_txt, v_txt) in enumerate(rows):
            tk.Label(
                info_body,
                text=k_txt,
                font=(UI_FONT, 8, "bold"),
                bg=BG_CARD,
                fg=INK_MUTED,
                anchor="nw",
            ).grid(row=r_idx, column=0, sticky="nw", pady=2, padx=(0, 10))
            tk.Label(
                info_body,
                text=v_txt,
                font=(UI_FONT, 8),
                bg=BG_CARD,
                fg=INK_PRIMARY,
                anchor="w",
                justify="left",
                wraplength=self._s(415),
            ).grid(row=r_idx, column=1, sticky="w", pady=2)

        # Card 2: Options
        self.opts_card, opts_body = _make_card(body, title=self._t("inst_card_opts"), pad=(14, 10))
        self.opts_card.pack(fill="x", pady=(0, 10))

        self.autostart_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            opts_body,
            text=self._t("chk_autostart"),
            variable=self.autostart_var,
            style="Card.TCheckbutton",
        ).pack(anchor="w")

        self.open_wizard_var = tk.BooleanVar(value=self._is_first_setup)
        self.open_settings_var = tk.BooleanVar(value=False)
        self.trust_protocol_var = tk.BooleanVar(value=True)

        if self._is_first_setup:
            ttk.Checkbutton(
                opts_body,
                text=self._t("inst_chk_wizard"),
                variable=self.open_wizard_var,
                style="Card.TCheckbutton",
            ).pack(anchor="w", pady=(3, 0))
        else:
            ttk.Checkbutton(
                opts_body,
                text=self._t("inst_chk_settings"),
                variable=self.open_settings_var,
                style="Card.TCheckbutton",
            ).pack(anchor="w", pady=(3, 0))
            ttk.Checkbutton(
                opts_body,
                text=self._t("inst_chk_trust"),
                variable=self.trust_protocol_var,
                style="Card.TCheckbutton",
            ).pack(anchor="w", pady=(3, 0))

        # Card 3: Progress card (hidden until Install clicked)
        self.prog_card, prog_body = _make_card(body, title=self._t("inst_card_prog"), pad=(14, 11))
        prog_top = tk.Frame(prog_body, bg=BG_CARD)
        prog_top.pack(fill="x", pady=(0, 6))
        self.step_var = tk.StringVar(value=self._t("inst_prep"))
        self.step_lbl = tk.Label(
            prog_top,
            textvariable=self.step_var,
            font=(UI_FONT, 9),
            bg=BG_CARD,
            fg=INK_BODY,
            anchor="w",
        )
        self.step_lbl.pack(side="left", fill="x", expand=True)
        self.pct_var = tk.StringVar(value="0%")
        tk.Label(
            prog_top,
            textvariable=self.pct_var,
            font=(UI_FONT, 9, "bold"),
            bg=BG_CARD,
            fg=BRAND_NAVY,
        ).pack(side="right")

        self.progress = ttk.Progressbar(
            prog_body,
            mode="determinate",
            maximum=100,
            value=0,
            style="Installer.Horizontal.TProgressbar",
        )
        self.progress.pack(fill="x")

        self.done_hint_var = tk.StringVar(value="")
        self.done_hint_lbl = tk.Label(
            prog_body,
            textvariable=self.done_hint_var,
            font=(UI_FONT, 8),
            bg=BG_CARD,
            fg=SEM_OK,
            anchor="w",
            justify="left",
            wraplength=self._s(500),
        )
        self.done_hint_lbl.pack(anchor="w", pady=(8, 0))

    def _update_progress(self, pct: int, text: str) -> None:
        self.progress["value"] = max(0, min(100, pct))
        self.pct_var.set(f"{pct}%")
        self.step_var.set(text)

    def _start_install(self) -> None:
        self._installing = True
        self.btn_install.configure(state="disabled", text="...")
        self.btn_cancel.configure(state="disabled")
        self.step_lbl.configure(fg=INK_BODY, font=(UI_FONT, 9))
        self.done_hint_lbl.configure(fg=SEM_OK)
        self.done_hint_var.set("")
        self.opts_card.pack_forget()
        self.prog_card.pack(fill="x", pady=(0, 10))
        self._update_progress(5, self._t("inst_prep"))

        enable_autostart = bool(self.autostart_var.get())
        will_run_wizard = self._is_first_setup and bool(self.open_wizard_var.get())
        # When Setup Wizard runs next, Step 5 handles Office Trusted Protocols so the user is not asked twice
        include_trust = False if will_run_wizard else bool(self.trust_protocol_var.get())
        chosen_lang = self._lang

        def on_progress(pct: int, msg: str) -> None:
            self._safe_ui(lambda p=pct, m=msg: self._update_progress(p, m))

        def worker() -> None:
            try:
                inst_dir = install_per_user(
                    enable_autostart=enable_autostart,
                    quiet=True,
                    progress_cb=on_progress,
                    include_trust=include_trust,
                    language=chosen_lang,
                )
                self._safe_ui(lambda d=inst_dir: self._on_finished(d, None))
            except Exception as exc:
                self._safe_ui(lambda err=str(exc): self._on_finished(None, err))

        threading.Thread(target=worker, daemon=True).start()

    def _on_finished(self, inst_dir: Optional[Any], err: Optional[str]) -> None:
        self._installing = False
        if err:
            self.step_lbl.configure(fg=SEM_ERR)
            self.step_var.set(self._t("st_error"))
            self.done_hint_lbl.configure(fg=SEM_ERR)
            self.done_hint_var.set(err)
            self.btn_install.configure(state="normal", text=self._t("inst_btn_install"))
            self.btn_cancel.configure(state="normal", text=self._t("btn_close"))
            return

        self.installed_ok = True
        self.installed_path = inst_dir
        self._update_progress(100, self._t("inst_done_msg", app=APP_NAME, v=__version__))
        self.step_lbl.configure(fg=SEM_OK, font=(UI_FONT, 9, "bold"))
        extra_hint = ""
        if self._is_first_setup and self.open_wizard_var.get():
            extra_hint = self._t("inst_done_hint_wiz")
        elif self.open_settings_var.get():
            extra_hint = self._t("inst_done_hint_cfg")
        self.done_hint_var.set(self._t("inst_done_hint") + extra_hint)

        self.btn_cancel.pack_forget()
        self.btn_install.pack_forget()
        _FlatButton(
            self.btn_bar,
            text=self._t("inst_btn_done"),
            command=self._finish_and_launch,
            variant="primary",
            padx=22,
            pady=6,
        ).pack(side="left")

    def _finish_and_launch(self) -> None:
        inst_dir = self.installed_path or self.install_dir
        open_wizard = self._is_first_setup and bool(self.open_wizard_var.get())
        open_settings = (not self._is_first_setup) and bool(self.open_settings_var.get())
        try:
            if open_wizard:
                # Launch only the Setup Wizard first; it starts the background tray cleanly on finish/close
                _spawn_app_process(["--wizard"], base_dir=inst_dir)
            else:
                _spawn_app_process([], base_dir=inst_dir)
                if open_settings:
                    _spawn_app_process(["--settings"], base_dir=inst_dir)
        except Exception as exc:
            logger.warning("Post-install launch failed: %s", exc)
        self.root.destroy()

    def run(self) -> bool:
        self.root.mainloop()
        return self.installed_ok


def run_installer_wizard() -> bool:
    return InstallerWindow().run()


# ---------------------------------------------------------------------------
# Fluent First-Run Setup Wizard (6 Steps, 10-Language Live Switching)
# ---------------------------------------------------------------------------

class SetupWizardWindow:
    """Guided 6-step initial setup wizard in Windows 11 Fluent style."""

    TOTAL_STEPS = 6
    _STEP_KEYS = (
        "wiz_step_lang",
        "wiz_step_ai",
        "wiz_step_key_model",
        "wiz_step_outlook",
        "wiz_step_schedule",
        "wiz_step_finish",
    )
    _PROVIDER_CARD_META = {
        "gemini": ("wiz_prov_gemini_badge", "wiz_prov_gemini_detail", SEM_OK, SEM_OK_BG),
        "openai": ("wiz_prov_openai_badge", "wiz_prov_openai_detail", SEM_INFO, "#F0F7FF"),
        "claude": ("wiz_prov_claude_badge", "wiz_prov_claude_detail", SEM_INFO, "#F0F7FF"),
        "openai_compatible": ("wiz_prov_ollama_badge", "wiz_prov_ollama_detail", INK_BODY, "#F1F5F9"),
    }

    def __init__(self) -> None:
        _enable_dpi_awareness()
        try:
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("AIMailChecker.App")
        except Exception:
            pass

        self.cfg: Dict[str, Any] = load_config()
        if get_config_path().exists():
            self._lang = normalize_lang_code(self.cfg.get("prompt", {}).get("language") or detect_windows_lang())
        else:
            self._lang = detect_windows_lang()
            self.cfg.setdefault("prompt", {})["language"] = self._lang

        # Persistent wizard state across step transitions and live language rebuilds
        self._step: int = 0
        self._provider: str = str(self.cfg.get("provider") or "gemini")
        if self._provider not in KEY_TO_LABEL:
            self._provider = "gemini"
        self._ai_skipped: bool = False
        self._show_key: bool = False
        self._test_msg: str = ""
        self._test_kind: str = "info"  # "ok" | "err" | "info"
        self._testing_ai: bool = False

        self._loaded_models: List[Dict[str, str]] = []
        self._models_fetched_sig: Tuple[str, str, str] = ("", "", "")
        self._models_loading: bool = False
        self._models_err: str = ""
        self._model_tier: str = "all"

        ol_cfg = self.cfg.get("outlook", {})
        self._cached_stores: List[Dict[str, Any]] = []
        self._stores_loading: bool = True
        self._stores_err: str = ""
        saved_stores = ol_cfg.get("selected_stores") or []
        self._selected_stores: Optional[List[str]] = list(saved_stores) if saved_stores else None
        self._digest_scope: str = str(ol_cfg.get("digest_scope") or "combined")
        self._target_store: str = str(ol_cfg.get("target_store") or "")
        self._digest_folder: str = str(ol_cfg.get("digest_folder_name") or "AI Digest")
        self._lookback_str: str = str(ol_cfg.get("lookback_hours", 24))

        sc_cfg = self.cfg.get("schedule", {})
        self._on_start: bool = bool(sc_cfg.get("check_on_outlook_start", True))
        self._launch_outlook_on_schedule: bool = bool(sc_cfg.get("launch_outlook_on_schedule", True))
        self._times_str: str = ", ".join(sc_cfg.get("times") or ["09:00", "17:00"])
        self._autostart: bool = bool(sc_cfg.get("autostart_windows", True))
        self._already_trusted: bool = is_aimail_protocol_trusted()
        self._trust_protocol: bool = True

        self._run_first_check: bool = True
        self._open_settings_after: bool = False
        self._check_running: bool = False
        self._check_completed: bool = False
        self._check_ok: bool = False
        self._check_result_msg: str = ""
        self._applied_trust: bool = False
        self._tray_started: bool = False

        # Step-local widget references (reset on each step render)
        self._store_vars: Dict[str, tk.BooleanVar] = {}
        self._stores_list_frame: Optional[tk.Frame] = None
        self._stage: Optional[_ScrollablePage] = None

        self.root = tk.Tk()
        self.root.title(self._t("wiz_win_title", app=APP_NAME))
        self.root.configure(bg=BG_CANVAS)

        # Icons set BEFORE update_idletasks() to avoid Windows default Tk feather icon
        self._icon_photos: List[ImageTk.PhotoImage] = []
        self._banner_logo: Optional[ImageTk.PhotoImage] = None
        ico_path = get_asset_path("app.ico")
        if ico_path.exists():
            try:
                self.root.iconbitmap(default=str(ico_path))
            except Exception:
                pass
        logo_path = get_asset_path("logo.png")
        if logo_path.exists():
            try:
                logo_im = Image.open(logo_path).convert("RGBA")
                self._icon_photos = [
                    ImageTk.PhotoImage(logo_im.resize((sz, sz), Image.Resampling.LANCZOS))
                    for sz in (16, 32, 48, 64)
                ]
                self.root.iconphoto(True, *self._icon_photos)
                self._banner_logo = ImageTk.PhotoImage(logo_im.resize((34, 34), Image.Resampling.LANCZOS))
            except Exception:
                pass

        try:
            self._dpi_scale = max(1.0, min(2.5, float(self.root.winfo_fpixels("1i")) / 96.0))
        except Exception:
            self._dpi_scale = 1.0

        self.root.update_idletasks()
        sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        w = min(self._s(780), max(680, sw - 60))
        h = min(self._s(680), max(560, sh - 80))
        x = max(16, (sw - w) // 2)
        y = max(16, (sh - h) // 2)
        self.root.geometry(f"{w}x{h}+{x}+{y}")
        self.root.minsize(self._s(700), self._s(580))

        if ico_path.exists():
            _apply_win32_hwnd_icon(self.root, ico_path)

        self.root.protocol("WM_DELETE_WINDOW", self._on_window_close)
        self._configure_styles()
        self._ctx_menu, self._rebuild_ctx_menu = _install_clipboard_bindings(self.root, lambda k: self._t(k))
        self._build_chrome()
        self._render_step()

        # Preload Outlook mailboxes in the background so Step 4 is instant
        self._load_stores_async()

    def _t(self, key: str, **kw: Any) -> str:
        return tr(self._lang, key, **kw)

    def _s(self, px: int) -> int:
        return int(round(px * self._dpi_scale))

    def _safe_ui(self, fn: Callable[[], None]) -> None:
        def _run() -> None:
            try:
                if not self.root.winfo_exists():
                    return
            except Exception:
                return
            fn()

        try:
            self.root.after(0, _run)
        except Exception:
            pass

    def _configure_styles(self) -> None:
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure(
            "TEntry",
            font=(UI_FONT, 9),
            fieldbackground=BG_CARD,
            foreground=INK_PRIMARY,
            bordercolor=BORDER_INPUT,
            lightcolor=BORDER_INPUT,
            darkcolor=BORDER_INPUT,
            insertcolor=INK_PRIMARY,
            padding=(8, 5),
        )
        style.map(
            "TEntry",
            bordercolor=[("focus", BRAND_ACCENT)],
            lightcolor=[("focus", BRAND_ACCENT)],
            darkcolor=[("focus", BRAND_ACCENT)],
        )
        style.configure(
            "TCombobox",
            font=(UI_FONT, 9),
            fieldbackground=BG_CARD,
            background=BG_SUBTLE,
            foreground=INK_PRIMARY,
            arrowcolor=INK_BODY,
            bordercolor=BORDER_INPUT,
            lightcolor=BORDER_INPUT,
            darkcolor=BORDER_INPUT,
            padding=(8, 5),
        )
        style.map(
            "TCombobox",
            fieldbackground=[("readonly", BG_CARD)],
            foreground=[("readonly", INK_PRIMARY)],
            bordercolor=[("focus", BRAND_ACCENT)],
            lightcolor=[("focus", BRAND_ACCENT)],
            darkcolor=[("focus", BRAND_ACCENT)],
        )
        self.root.option_add("*TCombobox*Listbox.font", (UI_FONT, 9))
        self.root.option_add("*TCombobox*Listbox.background", BG_CARD)
        self.root.option_add("*TCombobox*Listbox.foreground", INK_PRIMARY)
        self.root.option_add("*TCombobox*Listbox.selectBackground", "#E0F2FE")
        self.root.option_add("*TCombobox*Listbox.selectForeground", BRAND_NAVY)

        for widget_cls in ("Card.TCheckbutton", "Card.TRadiobutton"):
            style.configure(
                widget_cls,
                font=(UI_FONT, 9),
                background=BG_CARD,
                foreground=INK_PRIMARY,
                indicatorbackground=BG_CARD,
                indicatorforeground=BRAND_NAVY,
                focuscolor=BG_CARD,
                padding=(2, 3),
            )
            style.map(
                widget_cls,
                background=[("active", BG_CARD)],
                indicatorbackground=[("selected", BRAND_NAVY), ("active", "#E0F2FE")],
                indicatorforeground=[("selected", "#FFFFFF")],
            )
        style.configure(
            "Modern.Horizontal.TProgressbar",
            troughcolor="#E2E8F0",
            background=BRAND_ACCENT,
            bordercolor="#E2E8F0",
            lightcolor=BRAND_ACCENT,
            darkcolor=BRAND_ACCENT,
            thickness=7,
        )
        style.configure(
            "Vertical.TScrollbar",
            troughcolor=BG_CANVAS,
            background="#CBD5E1",
            bordercolor=BG_CANVAS,
            arrowcolor=INK_MUTED,
            gripcount=0,
        )
        style.map("Vertical.TScrollbar", background=[("active", "#94A3B8")])

    def _build_chrome(self) -> None:
        self.root.title(self._t("wiz_win_title", app=APP_NAME))

        # Bottom footer packed FIRST so navigation buttons are never clipped at 125-150% DPI
        self._footer = tk.Frame(self.root, bg=BG_CARD, padx=18, pady=11)
        self._footer.pack(side="bottom", fill="x")
        tk.Frame(self.root, bg=BORDER, height=1).pack(side="bottom", fill="x")

        self._footer_left = tk.Frame(self._footer, bg=BG_CARD)
        self._footer_left.pack(side="left")
        self._footer_right = tk.Frame(self._footer, bg=BG_CARD)
        self._footer_right.pack(side="right")

        # Top brand header
        tk.Frame(self.root, bg="#38BDF8", height=3).pack(fill="x")
        banner = tk.Frame(self.root, bg=BRAND_NAVY, padx=20, pady=9)
        banner.pack(fill="x")
        if self._banner_logo is not None:
            tk.Label(banner, image=self._banner_logo, bg=BRAND_NAVY).pack(side="left", padx=(0, 13))
        b_txt = tk.Frame(banner, bg=BRAND_NAVY)
        b_txt.pack(side="left", fill="x", expand=True)
        tk.Label(
            b_txt,
            text=APP_NAME,
            font=(UI_FONT, 13, "bold"),
            bg=BRAND_NAVY,
            fg="#FFFFFF",
            anchor="w",
        ).pack(anchor="w")
        self._banner_sub_var = tk.StringVar()
        tk.Label(
            b_txt,
            textvariable=self._banner_sub_var,
            font=(UI_FONT, 8),
            bg=BRAND_NAVY,
            fg="#CBD5E1",
            anchor="w",
        ).pack(anchor="w", pady=(1, 0))

        # 6-step progress stepper strip
        self._stepper_frame = tk.Frame(self.root, bg=BG_CARD, padx=12)
        self._stepper_frame.pack(fill="x")
        tk.Frame(self.root, bg=BORDER, height=1).pack(fill="x")

        # Scrollable main step container
        self._stage = _ScrollablePage(self.root, bg=BG_CANVAS)
        self._stage.pack(fill="both", expand=True)

    def _rebuild_all_chrome(self) -> None:
        if self._stage is not None:
            self._stage._unbind_wheel()
        for child in list(self.root.winfo_children()):
            if child is not self._ctx_menu:
                child.destroy()
        self._rebuild_ctx_menu()
        self._build_chrome()
        self._render_step()

    def _render_stepper(self) -> None:
        for child in self._stepper_frame.winfo_children():
            child.destroy()

        self._banner_sub_var.set(
            self._t("wiz_banner_sub", cur=self._step + 1, total=self.TOTAL_STEPS)
        )

        for idx, step_key in enumerate(self._STEP_KEYS):
            # Auto-size columns (no uniform squeezing) so longer labels like "Ключ і модель" never clip
            self._stepper_frame.columnconfigure(idx, weight=1)
            is_done = idx < self._step
            is_cur = idx == self._step
            can_click = is_done and not self._check_running and not self._check_completed

            cell = tk.Frame(self._stepper_frame, bg=BG_CARD, cursor="hand2" if can_click else "")
            cell.grid(row=0, column=idx, sticky="nsew")

            inner = tk.Frame(cell, bg=BG_CARD, pady=7, padx=6)
            inner.pack(fill="x")

            badge_bg = SEM_OK if is_done else (BRAND_ACCENT if is_cur else "#E2E8F0")
            badge_fg = "#FFFFFF" if (is_done or is_cur) else INK_MUTED
            badge_txt = "✓" if is_done else str(idx + 1)

            row = tk.Frame(inner, bg=BG_CARD)
            row.pack(anchor="center")

            badge = tk.Label(
                row,
                text=badge_txt,
                font=(UI_FONT, 8, "bold"),
                bg=badge_bg,
                fg=badge_fg,
                width=2,
                padx=2,
                pady=1,
            )
            badge.pack(side="left", padx=(0, 5))

            lbl = tk.Label(
                row,
                text=self._t(step_key),
                font=(UI_FONT, 8, "bold" if is_cur else "normal"),
                bg=BG_CARD,
                fg=BRAND_NAVY if is_cur else (INK_BODY if is_done else INK_MUTED),
            )
            lbl.pack(side="left")

            underline = tk.Frame(cell, bg=BRAND_ACCENT if is_cur else BG_CARD, height=2)
            underline.pack(fill="x", side="bottom")

            if can_click:
                for w in (cell, inner, row, badge, lbl):
                    w.bind("<Button-1>", lambda _e, target=idx: self._jump_to_step(target))

    def _render_footer(self) -> None:
        for child in self._footer_left.winfo_children():
            child.destroy()
        for child in self._footer_right.winfo_children():
            child.destroy()

        if self._check_completed:
            if self._check_ok:
                _FlatButton(
                    self._footer_left,
                    text=self._t("btn_open_digest"),
                    command=self._open_digest_async,
                    variant="subtle",
                    padx=12,
                    pady=6,
                ).pack(side="left")
            _FlatButton(
                self._footer_right,
                text=self._t("wiz_btn_open_settings"),
                command=self._close_and_open_settings,
                variant="secondary",
                padx=14,
                pady=6,
            ).pack(side="left", padx=(0, 8))
            _FlatButton(
                self._footer_right,
                text=self._t("inst_btn_done"),
                command=self._close_cleanly,
                variant="primary",
                padx=20,
                pady=6,
            ).pack(side="left")
            return

        if self._step in (1, 2):
            self.btn_skip_ai = _FlatButton(
                self._footer_left,
                text=self._t("wiz_btn_skip_ai"),
                command=self._on_skip_ai,
                variant="subtle",
                padx=12,
                pady=6,
            )
            self.btn_skip_ai.pack(side="left")
        else:
            tk.Label(
                self._footer_left,
                text=f"{self._step + 1} / {self.TOTAL_STEPS}",
                font=(UI_FONT, 8),
                bg=BG_CARD,
                fg=INK_MUTED,
            ).pack(side="left")

        if self._step > 0:
            self.btn_back = _FlatButton(
                self._footer_right,
                text=self._t("wiz_btn_back"),
                command=self._on_back,
                variant="secondary",
                padx=14,
                pady=6,
            )
            self.btn_back.pack(side="left", padx=(0, 8))
            if self._check_running:
                self.btn_back.configure(state="disabled")

        is_last = self._step == self.TOTAL_STEPS - 1
        self.btn_next = _FlatButton(
            self._footer_right,
            text=self._t("wiz_btn_finish") if is_last else self._t("wiz_btn_next"),
            command=self._on_finish if is_last else self._on_next,
            variant="primary",
            padx=20,
            pady=6,
        )
        self.btn_next.pack(side="left")
        if self._check_running:
            self.btn_next.configure(state="disabled")

    def _render_step(self) -> None:
        if self._stage is None:
            return
        self._render_stepper()
        self._render_footer()

        body = self._stage.content
        for child in body.winfo_children():
            child.destroy()
        self._stage.canvas.yview_moveto(0.0)

        builders = (
            self._build_step_language,
            self._build_step_provider,
            self._build_step_key_and_model,
            self._build_step_outlook,
            self._build_step_schedule,
            self._build_step_finish,
        )
        builders[self._step](body)

    # -----------------------------------------------------------------------
    # Step 1: Language & Privacy
    # -----------------------------------------------------------------------

    def _build_step_language(self, f: tk.Frame) -> None:
        _make_page_header(
            f,
            self._t("wiz_s1_title", app=APP_NAME),
            self._t("wiz_s1_sub"),
        ).pack(fill="x", pady=(0, 12))

        c1, b1 = _make_card(f, title=self._t("wiz_s1_card_lang"), pad=(16, 12))
        c1.pack(fill="x", pady=(0, 12))
        b1.columnconfigure(0, weight=1, uniform="langcol")
        b1.columnconfigure(1, weight=1, uniform="langcol")

        self._wiz_lang_var = tk.StringVar(value=self._lang)
        for idx, (code, label) in enumerate(LANGUAGE_CHOICES):
            row = idx // 2
            col = idx % 2
            clean_label = label.split("—", 1)[-1].strip() if "—" in label else label
            ttk.Radiobutton(
                b1,
                text=clean_label,
                variable=self._wiz_lang_var,
                value=code,
                command=lambda c=code: self._on_lang_selected(c),
                style="Card.TRadiobutton",
            ).grid(row=row, column=col, sticky="w", padx=(0, 12), pady=4)

        c2, b2 = _make_card(f, title=self._t("wiz_s1_privacy_title"), pad=(16, 11))
        c2.pack(fill="x")
        tk.Label(
            b2,
            text=self._t("wiz_s1_privacy_body"),
            font=(UI_FONT, 8),
            bg=BG_CARD,
            fg=INK_BODY,
            anchor="w",
            justify="left",
            wraplength=self._s(600),
        ).pack(fill="x")

    def _on_lang_selected(self, code: str) -> None:
        norm = normalize_lang_code(code)
        if norm == self._lang:
            return
        self._lang = norm
        self.cfg.setdefault("prompt", {})["language"] = norm
        self._rebuild_all_chrome()

    # -----------------------------------------------------------------------
    # Step 2: Choose AI Provider (Simple 1-Choice Cards)
    # -----------------------------------------------------------------------

    def _build_step_provider(self, f: tk.Frame) -> None:
        _make_page_header(
            f,
            self._t("wiz_p2_title"),
            self._t("wiz_p2_sub"),
        ).pack(fill="x", pady=(0, 12))

        self._wiz_prov_var = tk.StringVar(value=self._provider)

        for pkey, plabel in PROVIDER_LABELS:
            is_sel = pkey == self._provider
            badge_key, detail_key, badge_fg, badge_bg = self._PROVIDER_CARD_META[pkey]

            outer = tk.Frame(
                f,
                bg=BRAND_ACCENT if is_sel else BORDER,
                padx=2 if is_sel else 1,
                pady=2 if is_sel else 1,
                cursor="hand2",
            )
            outer.pack(fill="x", pady=(0, 8))

            row_shell = tk.Frame(outer, bg=BG_CARD, cursor="hand2")
            row_shell.pack(fill="both", expand=True)

            if is_sel:
                tk.Frame(row_shell, bg=BRAND_ACCENT, width=4).pack(side="left", fill="y")

            inner = tk.Frame(row_shell, bg=BG_CARD, padx=13, pady=9, cursor="hand2")
            inner.pack(side="left", fill="both", expand=True)

            top = tk.Frame(inner, bg=BG_CARD, cursor="hand2")
            top.pack(fill="x")

            rb = ttk.Radiobutton(
                top,
                text=plabel,
                variable=self._wiz_prov_var,
                value=pkey,
                command=lambda k=pkey: self._select_wiz_provider(k),
                style="Card.TRadiobutton",
            )
            rb.pack(side="left")

            badge_lbl = tk.Label(
                top,
                text=self._t(badge_key),
                font=(UI_FONT, 8, "bold"),
                bg=badge_bg,
                fg=badge_fg,
                padx=8,
                pady=2,
                cursor="hand2",
            )
            badge_lbl.pack(side="right")

            detail_lbl = tk.Label(
                inner,
                text=self._t(detail_key),
                font=(UI_FONT, 8),
                bg=BG_CARD,
                fg=INK_BODY,
                anchor="w",
                justify="left",
                wraplength=self._s(580),
                cursor="hand2",
            )
            detail_lbl.pack(anchor="w", pady=(3, 0), padx=(22, 0))

            for w in (outer, row_shell, inner, top, badge_lbl, detail_lbl):
                w.bind("<Button-1>", lambda _e, k=pkey: self._select_wiz_provider(k))

    def _select_wiz_provider(self, new_prov: str) -> None:
        if new_prov == self._provider:
            return
        self._provider = new_prov
        self.cfg["provider"] = new_prov
        self._provider_gen = getattr(self, "_provider_gen", 0) + 1
        self._testing_ai = False
        self._models_loading = False
        self._test_msg = ""
        self._test_kind = "info"
        self._loaded_models = []
        self._models_fetched_sig = ("", "", "")
        self._models_err = ""
        self._model_tier = "all"
        self._render_step()

    def _on_wiz_provider_changed(self) -> None:
        if hasattr(self, "_wiz_prov_var"):
            self._select_wiz_provider(self._wiz_prov_var.get())

    # -----------------------------------------------------------------------
    # Step 3: Get API Key, Test Connection & Pick Model (Linear 1-2-3 Flow)
    # -----------------------------------------------------------------------

    def _build_step_key_and_model(self, f: tk.Frame) -> None:
        prov_label = KEY_TO_LABEL.get(self._provider, self._provider)
        is_ollama = self._provider == "openai_compatible"
        pcfg = self.cfg.setdefault("providers", {}).setdefault(self._provider, {})

        _make_page_header(
            f,
            self._t("wiz_p3_title", provider=prov_label),
            self._t("wiz_p3_sub"),
        ).pack(fill="x", pady=(0, 8))

        # Card 1: Step 1 (Get API) -> Step 2 (Paste key / Base URL) -> Step 3 (Test & load models)
        c1, b1 = _make_card(f, title=self._t("wiz_s2_card_key"), pad=(14, 9))
        c1.pack(fill="x", pady=(0, 8))
        b1.columnconfigure(0, weight=1)

        # Sub-step 1: Open provider page
        s1_row = tk.Frame(b1, bg=BG_CARD)
        s1_row.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        tk.Label(
            s1_row,
            text=self._t("wiz_p3_step1_ollama" if is_ollama else "wiz_p3_step1"),
            font=(UI_FONT, 9, "bold"),
            bg=BG_CARD,
            fg=INK_PRIMARY,
            anchor="w",
            justify="left",
            wraplength=self._s(500),
        ).pack(side="left", fill="x", expand=True)
        _FlatButton(
            s1_row,
            text=self._t("wiz_p3_btn_ollama" if is_ollama else "wiz_p3_btn_get_api"),
            command=lambda: webbrowser.open(PROVIDER_API_URLS.get(self._provider, PROVIDER_API_URLS["gemini"])),
            variant="secondary",
            padx=12,
            pady=4,
            font_size=8,
            bold=True,
        ).pack(side="right", padx=(10, 0))

        # Sub-step 2: Paste API key (or Base URL for Ollama)
        tk.Label(
            b1,
            text=self._t("wiz_p3_step2_ollama" if is_ollama else "wiz_p3_step2"),
            font=(UI_FONT, 9, "bold"),
            bg=BG_CARD,
            fg=INK_PRIMARY,
            anchor="w",
        ).grid(row=1, column=0, sticky="w", pady=(1, 3))

        self._wiz_key_var = tk.StringVar(value=str(pcfg.get("api_key") or ("ollama" if is_ollama else "")))
        self._wiz_url_var = tk.StringVar(value=str(pcfg.get("base_url") or "http://localhost:11434/v1"))
        self._wiz_show_var = tk.BooleanVar(value=self._show_key)

        input_row = tk.Frame(b1, bg=BG_CARD)
        input_row.grid(row=2, column=0, sticky="ew", pady=(0, 6))
        input_row.columnconfigure(0, weight=1)

        if is_ollama:
            ttk.Entry(input_row, textvariable=self._wiz_url_var).grid(row=0, column=0, sticky="ew")
        else:
            self._wiz_key_entry = ttk.Entry(
                input_row,
                textvariable=self._wiz_key_var,
                show="" if self._show_key else "*",
            )
            self._wiz_key_entry.grid(row=0, column=0, sticky="ew")
            _FlatButton(
                input_row,
                text=self._t("btn_paste"),
                command=self._paste_wiz_api_key,
                variant="subtle",
                padx=11,
                pady=4,
                font_size=8,
            ).grid(row=0, column=1, padx=(6, 0))
            ttk.Checkbutton(
                input_row,
                text=self._t("chk_show"),
                variable=self._wiz_show_var,
                command=self._toggle_wiz_show_key,
                style="Card.TCheckbutton",
            ).grid(row=0, column=2, padx=(8, 0))

        # Sub-step 3: Test connection & load models
        s3_row = tk.Frame(b1, bg=BG_CARD)
        s3_row.grid(row=3, column=0, sticky="ew", pady=(1, 1))
        tk.Label(
            s3_row,
            text=self._t("wiz_p3_step3"),
            font=(UI_FONT, 9, "bold"),
            bg=BG_CARD,
            fg=INK_PRIMARY,
            anchor="w",
        ).pack(side="left", padx=(0, 10))
        self._wiz_btn_test = _FlatButton(
            s3_row,
            text=self._t("btn_test_ai"),
            command=self._test_wiz_ai_async,
            variant="secondary",
            padx=12,
            pady=4,
            font_size=8,
            bold=True,
        )
        self._wiz_btn_test.pack(side="right")
        if self._testing_ai:
            self._wiz_btn_test.configure(state="disabled")

        msg_color = SEM_OK if self._test_kind == "ok" else (SEM_ERR if self._test_kind == "err" else SEM_INFO)
        self._wiz_test_lbl = tk.Label(
            b1,
            text=self._test_msg,
            font=(UI_FONT, 8, "bold" if self._test_kind == "ok" else "normal"),
            bg=BG_CARD,
            fg=msg_color,
            wraplength=self._s(660),
            justify="left",
            anchor="w",
        )
        self._wiz_test_lbl.grid(row=4, column=0, sticky="w", pady=(3, 0))

        # Card 2: Model selection right below + Free-tier training warning
        c2, b2 = _make_card(
            f,
            title=self._t("ai_card_model"),
            pad=(14, 9),
            header_right=lambda r: _FlatButton(
                r,
                text=self._t("btn_refresh_models"),
                command=lambda: self._load_wiz_models_async(force=True),
                variant="subtle",
                padx=9,
                pady=3,
                font_size=8,
            ).pack(),
        )
        c2.pack(fill="x")
        b2.columnconfigure(1, weight=1)

        tk.Label(b2, text=self._t("ai_lbl_model"), font=(UI_FONT, 9), bg=BG_CARD, fg=INK_BODY).grid(
            row=0, column=0, sticky="w", pady=3
        )
        self._wiz_model_var = tk.StringVar(value=parse_model_id(pcfg.get("model", "")))
        self._wiz_model_combo = ttk.Combobox(b2, textvariable=self._wiz_model_var)
        self._wiz_model_combo.grid(row=0, column=1, sticky="ew", pady=3, padx=(10, 0))
        self._wiz_model_combo.bind("<<ComboboxSelected>>", self._on_wiz_model_selected)

        tier_row = tk.Frame(b2, bg=BG_CARD)
        tier_row.grid(row=1, column=1, sticky="w", padx=(10, 0), pady=(1, 1))
        tk.Label(tier_row, text=self._t("ai_filter"), font=(UI_FONT, 8), bg=BG_CARD, fg=INK_MUTED).pack(
            side="left", padx=(0, 8)
        )
        self._wiz_tier_var = tk.StringVar(value=self._model_tier)
        for val, lbl in (
            ("all", self._t("filter_all")),
            ("free", self._t("filter_free")),
            ("paid", self._t("filter_paid")),
        ):
            ttk.Radiobutton(
                tier_row,
                text=lbl,
                variable=self._wiz_tier_var,
                value=val,
                command=self._apply_wiz_model_filter,
                style="Card.TRadiobutton",
            ).pack(side="left", padx=(0, 12))

        self._wiz_model_hint_var = tk.StringVar(value=self._t("wiz_p3_model_default_tip"))
        tk.Label(
            b2,
            textvariable=self._wiz_model_hint_var,
            font=(UI_FONT, 8),
            bg=BG_CARD,
            fg=INK_MUTED,
            wraplength=self._s(580),
            justify="left",
            anchor="w",
        ).grid(row=2, column=1, sticky="w", padx=(10, 0), pady=(1, 0))

        # Prominent amber privacy warning: free-tier models may train on user data
        if not is_ollama:
            warn_box = tk.Frame(b2, bg="#FDE68A", padx=1, pady=1)
            warn_box.grid(row=3, column=0, columnspan=2, sticky="ew", pady=(7, 0))
            warn_inner = tk.Frame(warn_box, bg="#FFFBEB")
            warn_inner.pack(fill="both", expand=True)
            tk.Frame(warn_inner, bg="#D97706", width=3).pack(side="left", fill="y")
            tk.Label(
                warn_inner,
                text=self._t("wiz_free_train_warn"),
                font=(UI_FONT, 8),
                bg="#FFFBEB",
                fg="#92400E",
                anchor="w",
                justify="left",
                wraplength=self._s(660),
                padx=9,
                pady=6,
            ).pack(side="left", fill="x", expand=True)

        self._refresh_step_model_widgets()
        if (is_ollama or str(pcfg.get("api_key") or "").strip()) and self._models_fetched_sig != self._current_provider_sig() and not self._models_loading:
            self._load_wiz_models_async(force=False)

    def _toggle_wiz_show_key(self) -> None:
        self._show_key = bool(self._wiz_show_var.get())
        if hasattr(self, "_wiz_key_entry") and self._wiz_key_entry.winfo_exists():
            self._wiz_key_entry.configure(show="" if self._show_key else "*")

    def _paste_wiz_api_key(self) -> None:
        try:
            raw = self.root.clipboard_get()
        except tk.TclError:
            return
        cleaned = "".join(str(raw).split())
        if cleaned:
            self._wiz_key_var.set(cleaned)
            if hasattr(self, "_wiz_key_entry") and self._wiz_key_entry.winfo_exists():
                self._wiz_key_entry.focus_set()
                self._wiz_key_entry.icursor("end")

    def _current_provider_sig(self) -> Tuple[str, str, str]:
        pcfg = self.cfg.get("providers", {}).get(self._provider, {})
        return (
            self._provider,
            str(pcfg.get("api_key") or "").strip(),
            str(pcfg.get("base_url") or "").strip(),
        )

    def _test_wiz_ai_async(self) -> None:
        self._snapshot_step_key_model()
        cfg = copy.deepcopy(self.cfg)
        sig = self._current_provider_sig()
        req_gen = getattr(self, "_provider_gen", 0)
        self._testing_ai = True
        self._test_msg = self._t("ai_testing")
        self._test_kind = "info"
        if hasattr(self, "_wiz_btn_test") and self._wiz_btn_test.winfo_exists():
            self._wiz_btn_test.configure(state="disabled")
        if hasattr(self, "_wiz_test_lbl") and self._wiz_test_lbl.winfo_exists():
            self._wiz_test_lbl.configure(text=self._test_msg, fg=INK_BODY)

        def worker() -> None:
            models: List[Dict[str, str]] = []
            models_err = ""
            auto_model = ""
            try:
                models = fetch_available_models(cfg)
            except Exception as exc:
                models_err = str(exc)

            pcfg = cfg.setdefault("providers", {}).setdefault(sig[0], {})
            if models and not parse_model_id(pcfg.get("model", "")):
                auto_model = parse_model_id(models[0].get("id", ""))
                if auto_model:
                    pcfg["model"] = auto_model

            ok, msg = test_connection(cfg)

            def _done() -> None:
                if not self.root.winfo_exists():
                    return
                if req_gen != getattr(self, "_provider_gen", 0):
                    return
                self._testing_ai = False
                if self._step == 2 and hasattr(self, "_wiz_btn_test") and self._wiz_btn_test.winfo_exists():
                    self._wiz_btn_test.configure(state="normal")
                if sig == self._current_provider_sig():
                    self._loaded_models = models
                    self._models_err = models_err
                    if models or not models_err:
                        self._models_fetched_sig = sig
                    if auto_model and not parse_model_id(
                        self.cfg.setdefault("providers", {}).setdefault(self._provider, {}).get("model", "")
                    ):
                        self.cfg["providers"][self._provider]["model"] = auto_model
                    self._test_msg = msg
                    self._test_kind = "ok" if ok else "err"
                    if self._step == 2:
                        if hasattr(self, "_wiz_test_lbl") and self._wiz_test_lbl.winfo_exists():
                            self._wiz_test_lbl.configure(
                                text=msg,
                                fg=SEM_OK if ok else SEM_ERR,
                                font=(UI_FONT, 8, "bold" if ok else "normal"),
                            )
                        self._refresh_step_model_widgets()

            self._safe_ui(_done)

        threading.Thread(target=worker, daemon=True).start()

    def _on_wiz_model_selected(self, _event: Any = None) -> None:
        clean_id = parse_model_id(self._wiz_model_var.get())
        if clean_id:
            self._wiz_model_var.set(clean_id)

    def _apply_wiz_model_filter(self) -> None:
        self._model_tier = self._wiz_tier_var.get()
        filtered = (
            self._loaded_models
            if self._model_tier == "all"
            else [m for m in self._loaded_models if m.get("tier") == self._model_tier]
        )
        if hasattr(self, "_wiz_model_combo") and self._wiz_model_combo.winfo_exists():
            self._wiz_model_combo["values"] = [format_model_option(m) for m in filtered]

    def _refresh_step_model_widgets(self) -> None:
        if self._step != 2 or not hasattr(self, "_wiz_model_combo") or not self._wiz_model_combo.winfo_exists():
            return
        self._apply_wiz_model_filter()
        if self._models_loading:
            self._wiz_model_hint_var.set(self._t("models_loading"))
        elif self._models_err:
            self._wiz_model_hint_var.set(self._t("models_failed", err=self._models_err))
        elif self._loaded_models:
            free_cnt = sum(1 for m in self._loaded_models if m.get("tier") == "free")
            paid_cnt = sum(1 for m in self._loaded_models if m.get("tier") == "paid")
            self._wiz_model_hint_var.set(
                self._t("models_loaded", total=len(self._loaded_models), free=free_cnt, paid=paid_cnt)
            )
            if not self._wiz_model_var.get().strip():
                first_id = parse_model_id(self._loaded_models[0].get("id", ""))
                if first_id:
                    self._wiz_model_var.set(first_id)
        else:
            self._wiz_model_hint_var.set(self._t("wiz_p3_model_default_tip"))

    def _load_wiz_models_async(self, force: bool = False) -> None:
        self._snapshot_step_key_model()
        sig = self._current_provider_sig()
        req_gen = getattr(self, "_provider_gen", 0)
        if not force and sig == self._models_fetched_sig and self._loaded_models:
            return
        if sig[0] != "openai_compatible" and not sig[1]:
            return
        cfg = copy.deepcopy(self.cfg)
        self._models_loading = True
        self._models_err = ""
        self._refresh_step_model_widgets()

        def worker() -> None:
            try:
                models = fetch_available_models(cfg)
                err = ""
            except Exception as exc:
                models = []
                err = str(exc)

            def _done() -> None:
                if not self.root.winfo_exists():
                    return
                if req_gen != getattr(self, "_provider_gen", 0):
                    return
                self._models_loading = False
                if sig == self._current_provider_sig():
                    self._loaded_models = models
                    self._models_err = err
                    if not err:
                        self._models_fetched_sig = sig
                self._refresh_step_model_widgets()

            self._safe_ui(_done)

        threading.Thread(target=worker, daemon=True).start()

    # -----------------------------------------------------------------------
    # Step 4: Outlook & Mailboxes
    # -----------------------------------------------------------------------

    def _build_step_outlook(self, f: tk.Frame) -> None:
        _make_page_header(
            f,
            self._t("wiz_s4_title"),
            self._t("wiz_s4_sub"),
        ).pack(fill="x", pady=(0, 12))

        c1, stores_body = _make_card(
            f,
            title=self._t("ol_card_stores"),
            subtitle=self._t("ol_card_stores_sub"),
            pad=(15, 11),
            header_right=lambda r: _FlatButton(
                r,
                text=self._t("btn_refresh_stores"),
                command=self._load_stores_async,
                variant="subtle",
                padx=10,
                pady=4,
                font_size=8,
            ).pack(),
        )
        c1.pack(fill="x", pady=(0, 12))
        self._stores_list_frame = stores_body

        # Card 2: Format & destination (simplified: folder stays clean "AI Digest")
        c2, b2 = _make_card(f, title=self._t("ol_card_fmt"), pad=(15, 12))
        c2.pack(fill="x")
        b2.columnconfigure(1, weight=1)

        self._wiz_scope_var = tk.StringVar(value=self._digest_scope)
        ttk.Radiobutton(
            b2,
            text=self._t("ol_scope_combined"),
            variable=self._wiz_scope_var,
            value="combined",
            style="Card.TRadiobutton",
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 3))
        ttk.Radiobutton(
            b2,
            text=self._t("ol_scope_per"),
            variable=self._wiz_scope_var,
            value="per_mailbox",
            style="Card.TRadiobutton",
        ).grid(row=1, column=0, columnspan=2, sticky="w", pady=(0, 8))

        tk.Label(b2, text=self._t("wiz_s4_dest_hint"), font=(UI_FONT, 9), bg=BG_CARD, fg=INK_BODY).grid(
            row=2, column=0, sticky="w", pady=4
        )
        self._wiz_target_var = tk.StringVar(value=self._target_store)
        self._wiz_target_combo = ttk.Combobox(b2, textvariable=self._wiz_target_var)
        self._wiz_target_combo.grid(row=2, column=1, sticky="ew", pady=4, padx=(10, 0))

        self._populate_wiz_stores_ui()

    def _load_stores_async(self) -> None:
        self._stores_loading = True
        self._stores_err = ""
        if self._step == 3:
            self._populate_wiz_stores_ui()

        def worker() -> None:
            try:
                stores = list_stores()
                err = ""
            except Exception as exc:
                logger.debug("Wizard list_stores() failed: %s", exc)
                stores = []
                err = str(exc)

            def _done() -> None:
                if not self.root.winfo_exists():
                    return
                self._stores_loading = False
                self._stores_err = err
                self._cached_stores = list(stores)
                if stores and not self._target_store.strip():
                    chosen = next((s["display_name"] for s in stores if s.get("is_default") and s.get("has_inbox")), "")
                    if not chosen:
                        chosen = next((s["display_name"] for s in stores if s.get("is_default")), "")
                    if not chosen:
                        chosen = next((s["display_name"] for s in stores if s.get("has_inbox")), "")
                    if not chosen:
                        chosen = str(stores[0].get("display_name") or "")
                    self._target_store = chosen
                if self._step == 3:
                    self._populate_wiz_stores_ui()

            self._safe_ui(_done)

        threading.Thread(target=worker, daemon=True).start()

    def _populate_wiz_stores_ui(self) -> None:
        frame = self._stores_list_frame
        if frame is None or not frame.winfo_exists():
            return
        for child in frame.winfo_children():
            child.destroy()
        self._store_vars.clear()

        if self._stores_loading:
            tk.Label(frame, text=self._t("ol_loading_stores"), font=(UI_FONT, 9), bg=BG_CARD, fg=INK_MUTED).pack(
                anchor="w"
            )
            return

        if self._stores_err or not self._cached_stores:
            info_box = tk.Frame(frame, bg="#BAE6FD", padx=1, pady=1)
            info_box.pack(fill="x")
            tk.Label(
                info_box,
                text=self._t("wiz_s4_closed_friendly"),
                font=(UI_FONT, 8),
                bg="#F0F9FF",
                fg="#0C4A6E",
                wraplength=self._s(570),
                justify="left",
                anchor="w",
                padx=10,
                pady=8,
            ).pack(fill="x")
            return

        selected_set = set(self._selected_stores) if self._selected_stores is not None else None
        names: List[str] = []
        for s in self._cached_stores:
            name = s["display_name"]
            names.append(name)
            checked = (name in selected_set) if selected_set is not None else bool(s.get("has_inbox", True))
            var = tk.BooleanVar(value=checked)
            self._store_vars[name] = var
            suffix = self._t("ol_inbox_cnt", n=s["inbox_count"]) if s["has_inbox"] else self._t("ol_no_inbox")
            if s.get("is_default"):
                suffix += self._t("ol_default_tag")
            ttk.Checkbutton(
                frame,
                text=f"{name}{suffix}",
                variable=var,
                style="Card.TCheckbutton",
            ).pack(anchor="w", pady=1)

        if hasattr(self, "_wiz_target_combo") and self._wiz_target_combo.winfo_exists():
            self._wiz_target_combo["values"] = names
            if not self._wiz_target_var.get().strip() and self._target_store:
                self._wiz_target_var.set(self._target_store)

    # -----------------------------------------------------------------------
    # Step 5: Clickable Links & Schedule (Simplified)
    # -----------------------------------------------------------------------

    def _build_step_schedule(self, f: tk.Frame) -> None:
        _make_page_header(
            f,
            self._t("wiz_s5_title"),
            self._t("wiz_s5_sub"),
        ).pack(fill="x", pady=(0, 12))

        # Card 1: Trusted aimail:// protocol fix
        self._already_trusted = is_aimail_protocol_trusted()
        c1, b1 = _make_card(
            f,
            title=self._t("wiz_s5_card_trust"),
            pad=(15, 11),
            header_right=(
                lambda r: tk.Label(
                    r,
                    text=self._t("trust_on"),
                    font=(UI_FONT, 8, "bold"),
                    bg=SEM_OK_BG,
                    fg=SEM_OK,
                    padx=9,
                    pady=2,
                ).pack()
            )
            if self._already_trusted
            else None,
        )
        c1.pack(fill="x", pady=(0, 12))

        self._wiz_trust_var = tk.BooleanVar(value=self._trust_protocol)
        ttk.Checkbutton(
            b1,
            text=self._t("wiz_s5_chk_trust"),
            variable=self._wiz_trust_var,
            style="Card.TCheckbutton",
        ).pack(anchor="w")
        tk.Label(
            b1,
            text=self._t("wiz_s5_trust_simple"),
            font=(UI_FONT, 8),
            bg=BG_CARD,
            fg=INK_MUTED,
            anchor="w",
            justify="left",
            wraplength=self._s(580),
        ).pack(anchor="w", pady=(3, 0), padx=(22, 0))

        # Card 2: Schedule & Autostart (friendly presets, no raw lookback jargon)
        c2, b2 = _make_card(f, title=self._t("wiz_s5_card_sched"), pad=(15, 12))
        c2.pack(fill="x")
        b2.columnconfigure(1, weight=1)

        self._wiz_on_start_var = tk.BooleanVar(value=self._on_start)
        ttk.Checkbutton(
            b2,
            text=self._t("chk_on_start"),
            variable=self._wiz_on_start_var,
            style="Card.TCheckbutton",
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 8))

        tk.Label(b2, text=self._t("wiz_s5_sched_lbl"), font=(UI_FONT, 9), bg=BG_CARD, fg=INK_BODY).grid(
            row=1, column=0, sticky="w", pady=5
        )
        self._wiz_times_var = tk.StringVar(value=self._times_str)
        ttk.Combobox(
            b2,
            textvariable=self._wiz_times_var,
            values=["09:00, 17:00", "09:00, 13:00, 17:00", "09:00", ""],
        ).grid(row=1, column=1, sticky="ew", pady=5, padx=(12, 0))

        self._wiz_launch_ol_var = tk.BooleanVar(value=self._launch_outlook_on_schedule)
        ttk.Checkbutton(
            b2,
            text=self._t("chk_launch_outlook"),
            variable=self._wiz_launch_ol_var,
            style="Card.TCheckbutton",
        ).grid(row=2, column=0, columnspan=2, sticky="w", pady=(6, 0))

        tk.Frame(b2, bg="#EDF2F7", height=1).grid(row=3, column=0, columnspan=2, sticky="ew", pady=(10, 8))

        self._wiz_autostart_var = tk.BooleanVar(value=self._autostart)
        ttk.Checkbutton(
            b2,
            text=self._t("chk_autostart"),
            variable=self._wiz_autostart_var,
            style="Card.TCheckbutton",
        ).grid(row=4, column=0, columnspan=2, sticky="w")
        tk.Label(
            b2,
            text=self._t("wiz_s5_autostart_simple"),
            font=(UI_FONT, 8),
            bg=BG_CARD,
            fg=INK_MUTED,
            anchor="w",
            justify="left",
            wraplength=self._s(560),
        ).grid(row=5, column=0, columnspan=2, sticky="w", pady=(2, 0), padx=(22, 0))

    # -----------------------------------------------------------------------
    # Step 6: Summary & First Check
    # -----------------------------------------------------------------------

    def _has_ai_configured(self) -> bool:
        if self._ai_skipped:
            return False
        if self._provider == "openai_compatible":
            return True
        pcfg = self.cfg.get("providers", {}).get(self._provider, {})
        return bool(str(pcfg.get("api_key") or "").strip())

    def _build_step_finish(self, f: tk.Frame) -> None:
        _make_page_header(
            f,
            self._t("wiz_s6_title"),
            self._t("wiz_s6_sub"),
        ).pack(fill="x", pady=(0, 12))

        # Card 1: Setup Summary
        c1, b1 = _make_card(f, title=self._t("wiz_s6_card_summary"), pad=(15, 11))
        c1.pack(fill="x", pady=(0, 12))
        b1.columnconfigure(1, weight=1)

        has_ai = self._has_ai_configured()
        pcfg = self.cfg.get("providers", {}).get(self._provider, {})
        model_id = parse_model_id(pcfg.get("model", "")) or self._t("tile_not_selected")
        ai_summary = (
            f"{KEY_TO_LABEL.get(self._provider, self._provider)} · {model_id}"
            if has_ai
            else self._t("wiz_sum_ai_skipped")
        )

        stores_part = (
            self._t("tile_selected_n", n=len(self._selected_stores))
            if self._selected_stores
            else self._t("tile_all_stores")
        )
        ol_summary = f"{stores_part} → «{self._digest_folder or 'AI Digest'}»"

        times_txt = self._times_str.strip() or self._t("tile_disabled")
        sched_prefix = self._t("tile_on_start") if self._on_start else self._t("tile_manual_only")
        sched_summary = f"{sched_prefix} · {times_txt}"

        if self._trust_protocol:
            trust_summary = self._t("trust_on") if self._already_trusted else self._t("wiz_val_trust_will")
        else:
            trust_summary = self._t("wiz_val_off")

        lang_raw = LANG_CODE_TO_LABEL.get(self._lang, self._lang)
        lang_display = lang_raw.split("—", 1)[-1].strip() if "—" in lang_raw else lang_raw

        rows = [
            (self._t("wiz_sum_lang"), lang_display),
            (self._t("wiz_sum_ai"), ai_summary),
            (self._t("wiz_sum_outlook"), ol_summary),
            (self._t("wiz_sum_schedule"), sched_summary),
            (self._t("wiz_sum_trust"), trust_summary),
            (self._t("wiz_sum_autostart"), self._t("wiz_val_on") if self._autostart else self._t("wiz_val_off")),
        ]
        for r_idx, (k_txt, v_txt) in enumerate(rows):
            tk.Label(
                b1,
                text=k_txt,
                font=(UI_FONT, 8, "bold"),
                bg=BG_CARD,
                fg=INK_MUTED,
                anchor="nw",
            ).grid(row=r_idx, column=0, sticky="nw", pady=3, padx=(0, 12))
            tk.Label(
                b1,
                text=v_txt,
                font=(UI_FONT, 9),
                bg=BG_CARD,
                fg=INK_PRIMARY,
                anchor="w",
                justify="left",
                wraplength=self._s(450),
            ).grid(row=r_idx, column=1, sticky="w", pady=3)

        # Card 2: Single clear next action OR First Check Progress / Result
        if self._check_running or self._check_completed:
            c2, b2 = _make_card(f, title=self._t("home_check_card"), pad=(15, 12))
            c2.pack(fill="x")
            if self._check_running:
                tk.Label(
                    b2,
                    text=self._t("wiz_first_check_running"),
                    font=(UI_FONT, 9, "bold"),
                    bg=BG_CARD,
                    fg=BRAND_NAVY,
                    anchor="w",
                ).pack(anchor="w", pady=(0, 8))
                pb = ttk.Progressbar(b2, mode="indeterminate", style="Modern.Horizontal.TProgressbar")
                pb.pack(fill="x")
                pb.start(12)
            else:
                hdr_txt = self._t("wiz_first_check_done" if self._check_ok else "wiz_first_check_err")
                tk.Label(
                    b2,
                    text=hdr_txt,
                    font=(UI_FONT, 9, "bold"),
                    bg=BG_CARD,
                    fg=SEM_OK if self._check_ok else SEM_ERR,
                    anchor="w",
                ).pack(anchor="w", pady=(0, 4))
                tk.Label(
                    b2,
                    text=self._check_result_msg,
                    font=(UI_FONT, 9),
                    bg=BG_CARD,
                    fg=INK_BODY,
                    anchor="w",
                    justify="left",
                    wraplength=self._s(590),
                ).pack(anchor="w")
                if self._applied_trust:
                    tk.Label(
                        b2,
                        text=self._t("wiz_restart_ol_note"),
                        font=(UI_FONT, 8),
                        bg=BG_CARD,
                        fg=SEM_INFO,
                        anchor="w",
                        justify="left",
                        wraplength=self._s(590),
                    ).pack(anchor="w", pady=(8, 0))
        else:
            c2, b2 = _make_card(f, title=self._t("wiz_s6_card_next"), pad=(15, 11))
            c2.pack(fill="x")
            if has_ai:
                self._open_settings_after = False
                self._wiz_first_check_var = tk.BooleanVar(value=self._run_first_check)
                ttk.Checkbutton(
                    b2,
                    text=self._t("wiz_chk_first_check"),
                    variable=self._wiz_first_check_var,
                    style="Card.TCheckbutton",
                ).pack(anchor="w")
            else:
                self._run_first_check = False
                self._open_settings_after = True
                self._wiz_open_settings_var = tk.BooleanVar(value=True)
                ttk.Checkbutton(
                    b2,
                    text=self._t("wiz_chk_open_settings"),
                    variable=self._wiz_open_settings_var,
                    style="Card.TCheckbutton",
                ).pack(anchor="w")
            tk.Label(
                b2,
                text=self._t("wiz_s6_tray_note"),
                font=(UI_FONT, 8),
                bg=BG_CARD,
                fg=INK_MUTED,
                anchor="w",
                justify="left",
                wraplength=self._s(580),
            ).pack(anchor="w", pady=(5, 0), padx=(22, 0))

    # -----------------------------------------------------------------------
    # State Snapshotting & Navigation
    # -----------------------------------------------------------------------

    def _snapshot_step_key_model(self) -> None:
        pcfg = self.cfg.setdefault("providers", {}).setdefault(self._provider, {})
        if hasattr(self, "_wiz_key_var"):
            pcfg["api_key"] = self._wiz_key_var.get().strip()
        if self._provider == "openai_compatible" and hasattr(self, "_wiz_url_var"):
            url = self._wiz_url_var.get().strip()
            if url:
                pcfg["base_url"] = url
        if hasattr(self, "_wiz_model_var"):
            cleaned = parse_model_id(self._wiz_model_var.get())
            if cleaned:
                pcfg["model"] = cleaned
        if hasattr(self, "_wiz_tier_var"):
            self._model_tier = self._wiz_tier_var.get()

    def _snapshot_current_step(self) -> None:
        if self._step == 0:
            self.cfg.setdefault("prompt", {})["language"] = self._lang
        elif self._step == 1:
            self.cfg["provider"] = self._provider
        elif self._step == 2:
            self._snapshot_step_key_model()
            self.cfg["provider"] = self._provider
        elif self._step == 3:
            if self._store_vars:
                self._selected_stores = [n for n, v in self._store_vars.items() if v.get()]
            if hasattr(self, "_wiz_scope_var"):
                self._digest_scope = self._wiz_scope_var.get()
            if hasattr(self, "_wiz_target_var"):
                self._target_store = self._wiz_target_var.get().strip()
        elif self._step == 4:
            if hasattr(self, "_wiz_trust_var"):
                self._trust_protocol = bool(self._wiz_trust_var.get())
            if hasattr(self, "_wiz_on_start_var"):
                self._on_start = bool(self._wiz_on_start_var.get())
            if hasattr(self, "_wiz_launch_ol_var"):
                self._launch_outlook_on_schedule = bool(self._wiz_launch_ol_var.get())
            if hasattr(self, "_wiz_times_var"):
                self._times_str = self._wiz_times_var.get().strip()
            if hasattr(self, "_wiz_autostart_var"):
                self._autostart = bool(self._wiz_autostart_var.get())
        elif self._step == 5 and not self._check_running and not self._check_completed:
            if hasattr(self, "_wiz_first_check_var") and self._has_ai_configured():
                self._run_first_check = bool(self._wiz_first_check_var.get())
            if hasattr(self, "_wiz_open_settings_var") and not self._has_ai_configured():
                self._open_settings_after = bool(self._wiz_open_settings_var.get())

    def _jump_to_step(self, target: int) -> None:
        if self._check_running or self._check_completed:
            return
        self._snapshot_current_step()
        self._step = max(0, min(self.TOTAL_STEPS - 1, target))
        self._render_step()

    def _on_back(self) -> None:
        if self._check_running or self._step <= 0:
            return
        self._snapshot_current_step()
        if self._step == 3 and self._ai_skipped:
            self._step = 1
        else:
            self._step -= 1
        self._render_step()

    def _on_skip_ai(self) -> None:
        if self._check_running:
            return
        self._snapshot_current_step()
        self._ai_skipped = True
        self._step = 3
        self._render_step()

    def _on_next(self) -> None:
        if self._check_running:
            return
        self._snapshot_current_step()
        if self._step == 2:
            pcfg = self.cfg.get("providers", {}).get(self._provider, {})
            if self._provider != "openai_compatible" and not str(pcfg.get("api_key") or "").strip():
                self._test_msg = self._t("wiz_s2_key_missing")
                self._test_kind = "err"
                if hasattr(self, "_wiz_test_lbl") and self._wiz_test_lbl.winfo_exists():
                    self._wiz_test_lbl.configure(text=self._test_msg, fg=SEM_ERR)
                return
            self._ai_skipped = False
            self._run_first_check = True
        if self._step < self.TOTAL_STEPS - 1:
            self._step += 1
            self._render_step()

    def _build_final_config(self) -> Dict[str, Any]:
        cfg = copy.deepcopy(self.cfg)
        cfg["setup_completed"] = True
        cfg["provider"] = self._provider
        cfg.setdefault("prompt", {})["language"] = self._lang

        ol = cfg.setdefault("outlook", {})
        if self._selected_stores is not None:
            ol["selected_stores"] = list(self._selected_stores)
        ol["digest_scope"] = self._digest_scope or "combined"
        ol["target_store"] = self._target_store.strip()
        ol["digest_folder_name"] = self._digest_folder.strip() or "AI Digest"
        try:
            ol["lookback_hours"] = max(1, int(self._lookback_str or "24"))
        except ValueError:
            ol["lookback_hours"] = 24

        sc = cfg.setdefault("schedule", {})
        sc["check_on_outlook_start"] = bool(self._on_start)
        sc["launch_outlook_on_schedule"] = bool(self._launch_outlook_on_schedule)
        sc["times"] = [x.strip() for x in self._times_str.split(",") if x.strip()]
        sc["autostart_windows"] = bool(self._autostart)
        return cfg

    def _ensure_tray_running(self) -> None:
        if self._tray_started:
            return
        self._tray_started = True
        try:
            _spawn_app_process([])
        except Exception as exc:
            logger.warning("Failed to start background tray after wizard: %s", exc)

    def _on_finish(self) -> None:
        if self._check_running:
            return
        self._snapshot_current_step()
        cfg = self._build_final_config()
        try:
            save_config(cfg)
            self.cfg = cfg
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))
            return

        try:
            set_windows_autostart(cfg["schedule"]["autostart_windows"])
        except Exception as exc:
            logger.warning("Wizard autostart update failed: %s", exc)

        try:
            register_url_protocol(include_trust=False)
            sync_installed_version_meta()
        except Exception as exc:
            logger.warning("Wizard protocol registration failed: %s", exc)

        if self._trust_protocol and not self._already_trusted:
            try:
                ok_trust, _ = apply_trust_aimail_protocol()
                self._applied_trust = bool(ok_trust)
            except Exception as exc:
                logger.warning("Wizard trust_aimail_protocol failed: %s", exc)

        self._ensure_tray_running()

        if self._run_first_check and self._has_ai_configured():
            self._check_running = True
            self._render_step()

            def worker() -> None:
                try:
                    res = run_check(
                        config=cfg,
                        ignore_seen=False,
                        offline_preview=False,
                        skip_if_empty=False,
                        trigger="Setup Wizard",
                    )
                    ok = bool(res.get("ok", True))
                    msg = str(res.get("message") or "OK")
                except Exception as exc:
                    ok = False
                    msg = str(exc)

                def _done() -> None:
                    if not self.root.winfo_exists():
                        return
                    self._check_running = False
                    self._check_completed = True
                    self._check_ok = ok
                    self._check_result_msg = msg
                    self._render_step()

                self._safe_ui(_done)

            threading.Thread(target=worker, daemon=True).start()
            return

        if self._open_settings_after:
            self._close_and_open_settings()
        else:
            if self._applied_trust:
                messagebox.showinfo(APP_NAME, self._t("wiz_restart_ol_note"))
            self._close_cleanly()

    def _open_digest_async(self) -> None:
        ol = self.cfg.get("outlook", {})

        def worker() -> None:
            try:
                opened = open_digest_folder_in_outlook(
                    digest_folder_name=ol.get("digest_folder_name", "AI Digest"),
                    target_store_name=ol.get("target_store", ""),
                    digest_scope=ol.get("digest_scope", "combined"),
                    selected_stores=ol.get("selected_stores") or None,
                )
                if not opened:
                    self._safe_ui(
                        lambda: messagebox.showinfo(APP_NAME, self._t("wiz_no_digest_yet"))
                    )
            except Exception as exc:
                self._safe_ui(lambda e=str(exc): messagebox.showerror(APP_NAME, e))

        threading.Thread(target=worker, daemon=True).start()

    def _close_and_open_settings(self) -> None:
        try:
            _spawn_app_process(["--settings"])
        except Exception as exc:
            logger.warning("Failed to open settings after wizard: %s", exc)
        self._close_cleanly()

    def _close_cleanly(self) -> None:
        if self._stage is not None:
            self._stage._unbind_wheel()
        self.root.destroy()

    def _on_window_close(self) -> None:
        if self._check_running:
            return
        self._ensure_tray_running()
        self._close_cleanly()

    def run(self) -> None:
        self.root.mainloop()


def open_setup_wizard() -> None:
    handle = try_acquire_mutex("Local\\AIMailCheckerWizardMutex")
    if handle is None:
        return
    try:
        SetupWizardWindow().run()
    finally:
        release_handle(handle)


# ---------------------------------------------------------------------------
# Feedback / Bug Report Dialog (Outlook Draft + Sanitized Diagnostics)
# ---------------------------------------------------------------------------

class FeedbackDialog:
    """Clean Windows 11 Fluent dialog that opens a pre-filled Outlook feedback draft with sanitized logs."""

    def __init__(
        self,
        parent: Optional[tk.Misc] = None,
        lang: Optional[str] = None,
        modal: bool = True,
        on_close: Optional[Callable[[], None]] = None,
    ) -> None:
        self._standalone = parent is None
        self._modal = bool(modal) and not self._standalone
        self._on_close_cb = on_close
        if lang:
            self._lang = normalize_lang_code(lang)
        else:
            try:
                self._lang = normalize_lang_code(load_config().get("prompt", {}).get("language") or "uk")
            except Exception:
                self._lang = "uk"
        self._sending = False

        if self._standalone:
            _enable_dpi_awareness()
            self.win: tk.Misc = tk.Tk()
        else:
            self.win = tk.Toplevel(parent)
            if self._modal:
                self.win.transient(parent)

        self.win.title(self._t("fb_win_title", app=APP_NAME))
        self.win.configure(bg=BG_CANVAS)

        self._icon_photos: List[ImageTk.PhotoImage] = []
        self._banner_logo: Optional[ImageTk.PhotoImage] = None
        ico_path = get_asset_path("app.ico")
        if ico_path.exists():
            try:
                if self._standalone:
                    self.win.iconbitmap(default=str(ico_path))
                else:
                    self.win.iconbitmap(str(ico_path))
            except Exception:
                pass
        logo_path = get_asset_path("logo.png")
        if logo_path.exists():
            try:
                logo_im = Image.open(logo_path).convert("RGBA")
                self._icon_photos = [
                    ImageTk.PhotoImage(logo_im.resize((sz, sz), Image.Resampling.LANCZOS))
                    for sz in (16, 32, 48, 64)
                ]
                self.win.iconphoto(self._standalone, *self._icon_photos)
                self._banner_logo = ImageTk.PhotoImage(logo_im.resize((28, 28), Image.Resampling.LANCZOS))
            except Exception:
                pass

        try:
            self._dpi_scale = max(1.0, min(2.5, float(self.win.winfo_fpixels("1i")) / 96.0))
        except Exception:
            self._dpi_scale = 1.0

        if self._standalone or not self._modal:
            style = ttk.Style(self.win)
            try:
                style.theme_use("clam")
            except Exception:
                pass
            for widget_cls in ("Card.TCheckbutton", "Card.TRadiobutton"):
                style.configure(
                    widget_cls,
                    font=(UI_FONT, 9),
                    background=BG_CARD,
                    foreground=INK_PRIMARY,
                    indicatorbackground=BG_CARD,
                    indicatorforeground=BRAND_NAVY,
                    focuscolor=BG_CARD,
                    padding=(2, 3),
                )
                style.map(
                    widget_cls,
                    background=[("active", BG_CARD)],
                    indicatorbackground=[("selected", BRAND_NAVY), ("active", "#E0F2FE")],
                    indicatorforeground=[("selected", "#FFFFFF")],
                )

        _install_clipboard_bindings(self.win, lambda k: self._t(k))
        self._build_ui()

        self.win.update_idletasks()
        sw, sh = self.win.winfo_screenwidth(), self.win.winfo_screenheight()
        w = min(self._s(540), max(460, sw - 60))
        h = min(self._s(470), max(400, sh - 80))
        if self._modal and parent is not None and parent.winfo_exists():
            px = parent.winfo_rootx() + max(0, (parent.winfo_width() - w) // 2)
            py = parent.winfo_rooty() + max(0, (parent.winfo_height() - h) // 2)
            x = max(16, min(sw - w - 16, px))
            y = max(16, min(sh - h - 16, py))
        else:
            x = max(16, (sw - w) // 2)
            y = max(16, (sh - h) // 2)
        self.win.geometry(f"{w}x{h}+{x}+{y}")
        self.win.minsize(self._s(480), self._s(420))
        self.win.protocol("WM_DELETE_WINDOW", self._on_close)

        if ico_path.exists():
            _apply_win32_hwnd_icon(self.win, ico_path)

        if self._modal:
            try:
                self.win.grab_set()
            except Exception:
                pass
        self.msg_text.focus_set()

    def _t(self, key: str, **kw: Any) -> str:
        return tr(self._lang, key, **kw)

    def _s(self, px: int) -> int:
        return int(round(px * self._dpi_scale))

    def _safe_ui(self, fn: Callable[[], None]) -> None:
        def _run() -> None:
            try:
                if not self.win.winfo_exists():
                    return
            except Exception:
                return
            fn()

        try:
            self.win.after(0, _run)
        except Exception:
            pass

    def _build_ui(self) -> None:
        # Brand Navy top banner
        hdr = tk.Frame(self.win, bg=BRAND_NAVY, padx=18, pady=12)
        hdr.pack(fill="x")
        if self._banner_logo is not None:
            tk.Label(hdr, image=self._banner_logo, bg=BRAND_NAVY).pack(side="left", padx=(0, 10))
        hdr_txt = tk.Frame(hdr, bg=BRAND_NAVY)
        hdr_txt.pack(side="left", fill="x", expand=True)
        tk.Label(
            hdr_txt,
            text=self._t("fb_title"),
            font=(UI_FONT, 12, "bold"),
            bg=BRAND_NAVY,
            fg="#FFFFFF",
            anchor="w",
        ).pack(anchor="w")
        tk.Label(
            hdr_txt,
            text=self._t("fb_sub", email=FEEDBACK_EMAIL),
            font=(UI_FONT, 8),
            bg=BRAND_NAVY,
            fg="#CBD5E1",
            anchor="w",
        ).pack(anchor="w", pady=(1, 0))
        tk.Frame(self.win, bg=BRAND_ACCENT, height=2).pack(fill="x")

        # Main card
        body_wrap = tk.Frame(self.win, bg=BG_CANVAS, padx=16, pady=14)
        body_wrap.pack(fill="both", expand=True)

        card, inner = _make_card(body_wrap, pad=(15, 13))
        card.pack(fill="both", expand=True)

        # Kind selector
        self.kind_var = tk.StringVar(value="bug")
        kind_row = tk.Frame(inner, bg=BG_CARD)
        kind_row.pack(fill="x", pady=(0, 10))
        ttk.Radiobutton(
            kind_row,
            text=self._t("fb_kind_bug"),
            variable=self.kind_var,
            value="bug",
            style="Card.TRadiobutton",
        ).pack(side="left", padx=(0, 18))
        ttk.Radiobutton(
            kind_row,
            text=self._t("fb_kind_idea"),
            variable=self.kind_var,
            value="idea",
            style="Card.TRadiobutton",
        ).pack(side="left")

        tk.Label(
            inner,
            text=self._t("fb_msg_lbl"),
            font=(UI_FONT, 9, "bold"),
            bg=BG_CARD,
            fg=INK_PRIMARY,
            anchor="w",
        ).pack(fill="x", pady=(0, 5))

        txt_border = tk.Frame(inner, bg=BORDER_INPUT, padx=1, pady=1)
        txt_border.pack(fill="both", expand=True, pady=(0, 10))
        self.msg_text = scrolledtext.ScrolledText(
            txt_border,
            wrap="word",
            height=6,
            font=(UI_FONT, 9),
            bg=BG_CARD,
            fg=INK_PRIMARY,
            insertbackground=INK_PRIMARY,
            relief="flat",
            bd=0,
            padx=9,
            pady=7,
            selectbackground="#E0F2FE",
            selectforeground=BRAND_NAVY,
        )
        self.msg_text.pack(fill="both", expand=True)

        self.diag_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            inner,
            text=self._t("fb_chk_diag"),
            variable=self.diag_var,
            style="Card.TCheckbutton",
        ).pack(anchor="w")
        tk.Label(
            inner,
            text=self._t("fb_screenshot_tip"),
            font=(UI_FONT, 8),
            bg=BG_CARD,
            fg=INK_MUTED,
            anchor="w",
            justify="left",
            wraplength=self._s(455),
        ).pack(anchor="w", pady=(3, 0), padx=(22, 0))

        # Footer action bar
        tk.Frame(self.win, bg=BORDER, height=1).pack(fill="x")
        footer = tk.Frame(self.win, bg=BG_CARD, padx=16, pady=10)
        footer.pack(fill="x")

        self.status_lbl = tk.Label(
            footer,
            text="",
            font=(UI_FONT, 8),
            bg=BG_CARD,
            fg=INK_MUTED,
            anchor="w",
        )
        self.status_lbl.pack(side="left", fill="x", expand=True, padx=(0, 8))

        self.btn_send = _FlatButton(
            footer,
            text=self._t("fb_btn_send"),
            command=self._on_send,
            variant="primary",
            padx=14,
            pady=6,
            font_size=9,
        )
        self.btn_send.pack(side="right")

        _FlatButton(
            footer,
            text=self._t("btn_close"),
            command=self._on_close,
            variant="subtle",
            padx=12,
            pady=6,
            font_size=9,
        ).pack(side="right", padx=(0, 8))

    def bring_to_front(self) -> None:
        try:
            if not self.win.winfo_exists():
                return
            self.win.deiconify()
            self.win.lift()
            self.win.focus_force()
            hwnd = ctypes.windll.user32.GetParent(self.win.winfo_id()) or self.win.winfo_id()
            if hwnd:
                ctypes.windll.user32.ShowWindow(hwnd, 9)
                ctypes.windll.user32.SetForegroundWindow(hwnd)
        except Exception:
            pass

    def _on_close(self) -> None:
        if not self._sending:
            try:
                if self.win.winfo_exists():
                    self.win.destroy()
            except Exception:
                pass
            if self._on_close_cb is not None:
                cb = self._on_close_cb
                self._on_close_cb = None
                try:
                    cb()
                except Exception:
                    pass

    def _on_send(self) -> None:
        if self._sending:
            return
        user_msg = self.msg_text.get("1.0", "end").strip()
        if not user_msg:
            self.status_lbl.configure(text=self._t("fb_err_empty"), fg=SEM_ERR)
            self.msg_text.focus_set()
            return

        include_diag = bool(self.diag_var.get())
        kind = self.kind_var.get()
        kind_tag = "Bug" if kind == "bug" else "Idea"
        subject = f"[{APP_NAME} v{__version__}] {kind_tag}"
        body = f"{user_msg}\n\n---\n{self._t('fb_mail_footer', v=__version__)}\n"

        self._sending = True
        self.btn_send.configure(state="disabled")
        self.status_lbl.configure(text=self._t("fb_opening_outlook"), fg=INK_BODY)

        def worker() -> None:
            try:
                diag = build_diagnostic_report(include_logs=True) if include_diag else ""
                create_feedback_draft(
                    to_email=FEEDBACK_EMAIL,
                    subject=subject,
                    body=body,
                    attachment_text=diag,
                    attachment_name="aimc_diagnostics.txt",
                )
                self._safe_ui(self._on_draft_opened)
            except Exception as exc:
                logger.warning("Failed to open Outlook feedback draft: %s", exc)
                self._safe_ui(lambda e=str(exc): self._on_draft_failed(e, user_msg, include_diag))

        threading.Thread(target=worker, daemon=True).start()

    def _on_draft_opened(self) -> None:
        self._sending = False
        self._on_close()

    def _on_draft_failed(self, err: str, user_msg: str, include_diag: bool) -> None:
        self._sending = False
        self.btn_send.configure(state="normal")
        self.status_lbl.configure(text=self._t("fb_err_outlook_short"), fg=SEM_ERR)
        try:
            full_txt = f"To: {FEEDBACK_EMAIL}\n\n{user_msg}"
            if include_diag:
                full_txt += "\n\n" + build_diagnostic_report(include_logs=True)
            self.win.clipboard_clear()
            self.win.clipboard_append(full_txt)
        except Exception:
            pass
        messagebox.showerror(APP_NAME, self._t("fb_err_outlook", email=FEEDBACK_EMAIL, err=err))

    def run(self) -> None:
        if self._standalone:
            self.win.mainloop()


def open_feedback_window() -> None:
    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("AIMailChecker.App")
    except Exception:
        pass
    FeedbackDialog(parent=None).run()


# ---------------------------------------------------------------------------
# Windows System Tray Monitor
# ---------------------------------------------------------------------------

_TRAY_ANIM_CACHE: Dict[str, Tuple[List[Image.Image], float]] = {}


def _load_tray_base_256() -> Image.Image:
    png_path = get_asset_path("tray_idle.png")
    if png_path.exists():
        try:
            return Image.open(png_path).convert("RGBA").resize((256, 256), Image.Resampling.LANCZOS)
        except Exception:
            pass
    img = Image.new("RGBA", (256, 256), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle((16, 16, 240, 240), radius=48, fill=BRAND_NAVY)
    draw.rectangle((56, 80, 200, 184), fill="#FFFFFF")
    draw.line([(56, 80), (128, 140), (200, 80)], fill=BRAND_NAVY, width=12)
    return img


def _render_tray_frame(base_256: Image.Image, drawer: Callable[[ImageDraw.ImageDraw], None]) -> Image.Image:
    canvas = base_256.copy()
    drawer(ImageDraw.Draw(canvas))
    return canvas.resize((64, 64), Image.Resampling.LANCZOS)


def _draw_badge_base(
    draw: ImageDraw.ImageDraw,
    fill: str,
    radius: int = 52,
    ring_color: str = "#FFFFFF",
    ring_width: int = 11,
    cx: int = 186,
    cy: int = 70,
) -> None:
    r_out = radius + ring_width
    draw.ellipse((cx - r_out, cy - r_out, cx + r_out, cy + r_out), fill=ring_color)
    draw.ellipse((cx - radius, cy - radius, cx + radius, cy + radius), fill=fill)


def _get_tray_animation(state: str = "idle") -> Tuple[List[Image.Image], float]:
    """Return cached (frames, interval_sec) for a tray state. interval_sec == 0.0 means static."""
    cached = _TRAY_ANIM_CACHE.get(state)
    if cached is not None:
        return cached

    base = _load_tray_base_256()
    frames: List[Image.Image] = []
    interval = 0.0
    cx, cy = 186, 70

    if state == "waiting":
        # Desaturated calm icon + slate hollow indicator so closed Outlook is recognizable at a glance
        dim = ImageEnhance.Color(base).enhance(0.28)
        dim = ImageEnhance.Brightness(dim).enhance(0.84)

        def _draw_wait(d: ImageDraw.ImageDraw) -> None:
            _draw_badge_base(d, fill="#64748B", radius=42, ring_color="#F8FAFC", ring_width=10, cx=190, cy=66)
            d.ellipse((190 - 18, 66 - 18, 190 + 18, 66 + 18), fill="#E2E8F0")

        frames = [_render_tray_frame(dim, _draw_wait)]
        interval = 0.0

    elif state == "pending":
        # Rotating sky-blue countdown sweep (6 frames) — waiting for Outlook sync before check
        for idx in range(6):
            start = (idx * 60 - 90) % 360

            def _draw_pend(d: ImageDraw.ImageDraw, s: int = start) -> None:
                _draw_badge_base(d, fill="#0284C7", radius=52, ring_color="#FFFFFF", ring_width=11, cx=cx, cy=cy)
                d.pieslice((cx - 34, cy - 34, cx + 34, cy + 34), start=s, end=s + 135, fill="#E0F2FE")
                d.ellipse((cx - 12, cy - 12, cx + 12, cy + 12), fill="#0284C7")

            frames.append(_render_tray_frame(base, _draw_pend))
        interval = 0.55

    elif state == "busy":
        # Smooth rotating amber spinner (6 frames) — actively checking mail / running AI
        for idx in range(6):
            start = (idx * 60 - 90) % 360

            def _draw_busy(d: ImageDraw.ImageDraw, s: int = start) -> None:
                _draw_badge_base(d, fill="#F59E0B", radius=54, ring_color="#FFFFFF", ring_width=11, cx=cx, cy=cy)
                d.arc((cx - 32, cy - 32, cx + 32, cy + 32), start=s, end=s + 225, fill="#FFFFFF", width=15)

            frames.append(_render_tray_frame(base, _draw_busy))
        interval = 0.28

    elif state == "unread":
        # Gentle breathing emerald indicator (2 frames, calm cadence)
        def _draw_u0(d: ImageDraw.ImageDraw) -> None:
            _draw_badge_base(d, fill="#10B981", radius=48, ring_color="#FFFFFF", ring_width=11, cx=cx, cy=cy)

        def _draw_u1(d: ImageDraw.ImageDraw) -> None:
            _draw_badge_base(d, fill="#059669", radius=54, ring_color="#A7F3D0", ring_width=12, cx=cx, cy=cy)

        frames = [_render_tray_frame(base, _draw_u0), _render_tray_frame(base, _draw_u1)]
        interval = 1.40

    elif state == "urgent":
        # Unmistakable red '!' heartbeat pulse (2 frames)
        def _draw_urg(d: ImageDraw.ImageDraw, pulse: bool) -> None:
            _draw_badge_base(
                d,
                fill="#DC2626" if pulse else "#EF4444",
                radius=55 if pulse else 49,
                ring_color="#FECACA" if pulse else "#FFFFFF",
                ring_width=12 if pulse else 11,
                cx=cx,
                cy=cy,
            )
            d.rounded_rectangle((cx - 9, cy - 34, cx + 9, cy + 5), radius=7, fill="#FFFFFF")
            d.ellipse((cx - 10, cy + 14, cx + 10, cy + 34), fill="#FFFFFF")

        frames = [
            _render_tray_frame(base, lambda d: _draw_urg(d, False)),
            _render_tray_frame(base, lambda d: _draw_urg(d, True)),
        ]
        interval = 0.65

    elif state == "error":
        # Pulsing red 'X' badge (2 frames)
        def _draw_err(d: ImageDraw.ImageDraw, pulse: bool) -> None:
            _draw_badge_base(
                d,
                fill="#B91C1C" if pulse else "#DC2626",
                radius=55 if pulse else 49,
                ring_color="#FECACA" if pulse else "#FFFFFF",
                ring_width=12 if pulse else 11,
                cx=cx,
                cy=cy,
            )
            d.line([(cx - 22, cy - 22), (cx + 22, cy + 22)], fill="#FFFFFF", width=15)
            d.line([(cx + 22, cy - 22), (cx - 22, cy + 22)], fill="#FFFFFF", width=15)

        frames = [
            _render_tray_frame(base, lambda d: _draw_err(d, False)),
            _render_tray_frame(base, lambda d: _draw_err(d, True)),
        ]
        interval = 0.90

    else:
        # "idle" — crisp full-color brand icon (static)
        png_path = get_asset_path("tray_idle.png")
        if png_path.exists():
            try:
                frames = [Image.open(png_path).convert("RGBA")]
            except Exception:
                frames = [base.resize((64, 64), Image.Resampling.LANCZOS)]
        else:
            frames = [base.resize((64, 64), Image.Resampling.LANCZOS)]
        interval = 0.0

    result = (frames, interval)
    _TRAY_ANIM_CACHE[state] = result
    return result


def _load_tray_icon(state: str = "idle") -> Image.Image:
    frames, _ = _get_tray_animation(state)
    return frames[0]


class TrayMonitor:
    def __init__(self, just_updated: bool = False) -> None:
        self._stop_event = threading.Event()
        self._check_lock = threading.Lock()
        self._outlook_was_running = is_outlook_running()
        self._session_checked_once = False
        self._initial_running_checked = False
        self._just_updated = just_updated
        self._icon: Optional[pystray.Icon] = None
        self._stop_win_event: int = 0
        self._state_lock = threading.Lock()
        self._anim_event = threading.Event()
        self._current_state: str = ""
        self._last_unread_poll: float = 0.0
        self._last_update_poll: float = 0.0
        self._ui_queue: "queue.Queue[str]" = queue.Queue()
        self._ui_host_active: bool = False
        self._tk_host: Optional[tk.Tk] = None
        self._settings_win: Optional[SettingsWindow] = None
        self._feedback_win: Optional[FeedbackDialog] = None
        self._host_icon_photos: List[ImageTk.PhotoImage] = []

    def _t(self, key: str, **kw: Any) -> str:
        try:
            lang = load_config().get("prompt", {}).get("language", "uk")
        except Exception:
            lang = "uk"
        return tr(lang, key, **kw)

    def _set_state(self, state: str, tooltip: str) -> None:
        if self._icon is None:
            return
        changed = False
        with self._state_lock:
            if state != self._current_state:
                self._current_state = state
                changed = True
        if changed:
            frames, _ = _get_tray_animation(state)
            try:
                self._icon.icon = frames[0]
            except Exception as exc:
                logger.debug("Tray icon update skipped: %s", exc)
            self._anim_event.set()
        try:
            self._icon.title = tooltip[:120]
        except Exception:
            pass

    def _animator_loop(self) -> None:
        """Advance animated tray icon frames with zero CPU usage during static states."""
        active_state = ""
        frame_idx = 0
        while not self._stop_event.is_set():
            self._anim_event.clear()
            if self._stop_event.is_set():
                break
            with self._state_lock:
                state = self._current_state
            frames, interval = _get_tray_animation(state)
            if state != active_state:
                active_state = state
                frame_idx = 0

            if len(frames) <= 1 or interval <= 0.0:
                self._anim_event.wait()
                continue

            if self._anim_event.wait(timeout=interval) or self._stop_event.is_set():
                continue

            with self._state_lock:
                if self._current_state != active_state:
                    continue
            frame_idx = (frame_idx + 1) % len(frames)
            if self._icon is not None:
                try:
                    self._icon.icon = frames[frame_idx]
                except Exception as exc:
                    logger.debug("Tray animation frame skipped: %s", exc)

    def _notify(self, title: str, message: str) -> None:
        if self._icon is not None:
            try:
                self._icon.notify(message[:240], title)
            except Exception as exc:
                logger.debug("Tray notification failed: %s", exc)

    def _refresh_unread_indicator(self, from_check: bool = False) -> None:
        if not is_outlook_running():
            with self._state_lock:
                if self._current_state in ("busy", "pending", "error"):
                    return
            self._set_state("waiting", f"{APP_NAME} — очікує Outlook")
            return
        try:
            ol = load_config().get("outlook", {})
            unread, has_urgent = get_unread_digest_status(
                digest_folder_name=ol.get("digest_folder_name", "AI Digest"),
                target_store_name=ol.get("target_store", ""),
                digest_scope=ol.get("digest_scope", "combined"),
                selected_stores=ol.get("selected_stores") or None,
            )
            if not from_check:
                with self._state_lock:
                    if self._check_lock.locked() or self._current_state in ("busy", "pending", "error"):
                        return
            if unread > 0 and has_urgent:
                self._set_state("urgent", f"{APP_NAME} — ТЕРМІНОВИЙ дайджест! (непрочитано: {unread})")
            elif unread > 0:
                self._set_state("unread", f"{APP_NAME} — є новий дайджест (непрочитано: {unread})")
            else:
                self._set_state("idle", f"{APP_NAME} — все прочитано")
        except Exception as exc:
            logger.debug("Unread digest poll skipped: %s", exc)

    def _open_digest_in_outlook(self, _icon: pystray.Icon, _item: pystray.MenuItem) -> None:
        def worker() -> None:
            try:
                ol = load_config().get("outlook", {})
                opened = open_digest_folder_in_outlook(
                    digest_folder_name=ol.get("digest_folder_name", "AI Digest"),
                    target_store_name=ol.get("target_store", ""),
                    digest_scope=ol.get("digest_scope", "combined"),
                    selected_stores=ol.get("selected_stores") or None,
                )
                if not opened:
                    self._notify(APP_NAME, "Папку AI Digest ще не створено. Спочатку запустіть перевірку пошти.")
            except Exception as exc:
                self._notify(APP_NAME, f"Не вдалося відкрити Outlook: {exc}")

        threading.Thread(target=worker, daemon=True).start()

    def trigger_check(
        self,
        reason: str = "manual",
        ignore_seen: bool = False,
        offline_preview: bool = False,
        skip_if_empty: bool = True,
    ) -> None:
        reason_map = {
            "manual_new": "Трей: нові",
            "manual_all": "Трей: усі",
            "outlook_start": "Старт Outlook",
        }
        trig_label = (
            f"Розклад {reason.split('_', 1)[1]}"
            if reason.startswith("schedule_")
            else reason_map.get(reason, "Трей")
        )

        def worker() -> None:
            if not self._check_lock.acquire(blocking=False):
                return
            try:
                self._set_state("busy", f"{APP_NAME} — перевірка пошти...")
                if reason.startswith("manual"):
                    self._notify(APP_NAME, f"{trig_label}: перевірка пошти розпочата...")
                res = run_check(
                    ignore_seen=ignore_seen,
                    offline_preview=offline_preview,
                    skip_if_empty=skip_if_empty,
                    trigger=trig_label,
                )
                self._session_checked_once = True
                msg = res.get("message", "Готово")
                if not res.get("ok", True):
                    self._set_state("error", f"{APP_NAME} — помилка: {msg}")
                else:
                    self._refresh_unread_indicator(from_check=True)
                if res.get("delivered"):
                    self._notify(APP_NAME, msg)
                elif not res.get("busy") and (reason.startswith("manual") or not res.get("ok", True)):
                    self._notify(APP_NAME, f"{trig_label}: {msg}")
            except Exception as exc:
                logger.exception("Check failed (%s): %s", reason, exc)
                self._set_state("error", f"{APP_NAME} — помилка")
                self._notify(APP_NAME, f"Помилка перевірки: {exc}")
            finally:
                self._check_lock.release()

        threading.Thread(target=worker, daemon=True).start()

    def _open_settings(self, _icon: pystray.Icon, _item: pystray.MenuItem) -> None:
        if self._ui_host_active:
            self._ui_queue.put("open_settings")
            return
        if _focus_existing_window():
            return
        if getattr(sys, "frozen", False):
            cmd = [sys.executable, "--settings"]
        else:
            pythonw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
            exe = pythonw if os.path.exists(pythonw) else sys.executable
            cmd = [exe, str(get_app_dir() / "main.py"), "--settings"]
        subprocess.Popen(cmd, cwd=str(get_app_dir()), env=clean_subprocess_env(), close_fds=True)

    def _open_logs(self, _icon: pystray.Icon, _item: pystray.MenuItem) -> None:
        _open_log_folder()

    def _open_feedback(self, _icon: pystray.Icon, _item: pystray.MenuItem) -> None:
        if self._ui_host_active:
            self._ui_queue.put("open_feedback")
            return
        try:
            _spawn_app_process(["--feedback"])
        except Exception as exc:
            self._notify(APP_NAME, f"Не вдалося відкрити форму зворотного зв'язку: {exc}")

    def _manual_check_update(self, _icon: pystray.Icon, _item: pystray.MenuItem) -> None:
        def worker() -> None:
            try:
                info = check_for_updates()
                if info.has_update:
                    self._notify(
                        APP_NAME,
                        f"Доступне оновлення v{info.latest_version}! Відкриваю вікно для оновлення в 1 клік.",
                    )
                    self._open_settings(_icon, _item)
                else:
                    self._notify(APP_NAME, f"У вас актуальна версія v{__version__}.")
            except Exception as exc:
                self._notify(APP_NAME, f"Не вдалося перевірити оновлення: {exc}")

        threading.Thread(target=worker, daemon=True).start()

    def _maybe_check_updates_bg(self, cfg: Dict[str, Any]) -> None:
        upd_cfg = cfg.get("updates") or {}
        if not upd_cfg.get("auto_check", True):
            return
        now = time.time()
        if (now - self._last_update_poll) < 1800:  # Throttle in-memory polls to every 30 min
            return
        self._last_update_poll = now
        interval_sec = max(1, int(upd_cfg.get("check_interval_hours", 24))) * 3600
        state = load_state()
        last_ts = float(state.get("last_update_check_ts", 0.0) or 0.0)
        if (now - last_ts) < interval_sec:
            return

        def worker() -> None:
            try:
                info = check_for_updates()
                notify_ver = ""
                with STATE_LOCK:
                    st = load_state()
                    st["last_update_check_ts"] = time.time()
                    if info.has_update and st.get("notified_update_version") != info.latest_version:
                        st["notified_update_version"] = info.latest_version
                        notify_ver = info.latest_version
                    save_state(st)
                if notify_ver:
                    self._notify(
                        APP_NAME,
                        f"Доступне оновлення v{notify_ver} — відкрийте програму, щоб оновитись у 1 клік.",
                    )
            except Exception as exc:
                logger.debug("Background update check skipped: %s", exc)

        threading.Thread(target=worker, daemon=True).start()

    def _request_shutdown(self) -> None:
        self._stop_event.set()
        self._anim_event.set()
        self._ui_queue.put("quit")
        if self._icon is not None:
            try:
                self._icon.stop()
            except Exception:
                pass

    def _quit(self, icon: pystray.Icon, _item: pystray.MenuItem) -> None:
        self._stop_event.set()
        self._anim_event.set()
        self._ui_queue.put("quit")
        icon.stop()

    def _handle_ui_command(self, cmd: str) -> bool:
        """Execute a UI command on the main Tk thread. Returns False when the host loop should exit."""
        if cmd == "quit":
            if self._feedback_win is not None:
                try:
                    self._feedback_win._sending = False
                    self._feedback_win._on_close()
                except Exception:
                    pass
                self._feedback_win = None
            if self._settings_win is not None:
                try:
                    self._settings_win.close()
                except Exception:
                    pass
                self._settings_win = None
            if self._tk_host is not None:
                try:
                    self._tk_host.quit()
                except Exception:
                    pass
            return False

        if cmd == "open_settings":
            if self._settings_win is not None:
                try:
                    if self._settings_win.root.winfo_exists():
                        self._settings_win.bring_to_front()
                        return True
                except Exception:
                    pass
                self._settings_win = None
            if _focus_existing_window():
                return True
            if self._tk_host is not None:
                try:
                    self._settings_win = SettingsWindow(
                        master=self._tk_host,
                        on_close=lambda: setattr(self, "_settings_win", None),
                        on_app_exit=self._request_shutdown,
                    )
                    self._settings_win.bring_to_front()
                except Exception as exc:
                    logger.exception("Failed to open in-process SettingsWindow: %s", exc)
                    self._settings_win = None
            return True

        if cmd == "open_feedback":
            if self._feedback_win is not None:
                try:
                    if self._feedback_win.win.winfo_exists():
                        self._feedback_win.bring_to_front()
                        return True
                except Exception:
                    pass
                self._feedback_win = None
            if self._tk_host is not None:
                try:
                    self._feedback_win = FeedbackDialog(
                        parent=self._tk_host,
                        modal=False,
                        on_close=lambda: setattr(self, "_feedback_win", None),
                    )
                    self._feedback_win.bring_to_front()
                except Exception as exc:
                    logger.exception("Failed to open in-process FeedbackDialog: %s", exc)
                    self._feedback_win = None
            return True

        return True

    def _min_interval_ok(self, sc: dict) -> bool:
        min_mins = int(sc.get("min_interval_minutes", 30))
        last_ts = float(load_state().get("last_run_ts", 0.0) or 0.0)
        return (time.time() - last_ts) >= min_mins * 60

    def _check_schedule_slots(self, sc: dict, running_now: bool) -> Optional[str]:
        """Evaluate scheduled times (with 60-min sleep catch-up).

        When Outlook is running, triggers the check immediately and returns None.
        When Outlook is closed and ``launch_outlook_on_schedule`` is enabled, silently launches
        Outlook minimized and returns the due slot string so the loop waits for sync before checking.
        """
        times = sc.get("times") or []
        if not times:
            return None
        now = datetime.datetime.now()
        today = now.strftime("%Y-%m-%d")
        yesterday = (now - datetime.timedelta(days=1)).strftime("%Y-%m-%d")
        now_mins = now.hour * 60 + now.minute

        with STATE_LOCK:
            state = load_state()
            slots = state.get("last_scheduled_slots") or {}
            last_run_ts = float(state.get("last_run_ts", 0.0) or 0.0)
            due_slot, consumed = find_due_schedule_slot(
                times,
                now,
                slots,
                last_run_ts=last_run_ts,
                catchup_minutes=60,
            )
            if not due_slot:
                return None

            if not running_now and not sc.get("launch_outlook_on_schedule", True):
                return None

            # Wait until Windows has been up for at least 2 minutes so AV/WSC & network finish initializing
            if boot_grace_remaining_seconds(120.0) > 0:
                return None

            for s in consumed:
                slot_date = today
                try:
                    hh, mm = s.split(":", 1)
                    if int(hh) * 60 + int(mm) > now_mins:
                        slot_date = yesterday
                except Exception:
                    pass
                slots[s] = slot_date
            state["last_scheduled_slots"] = slots
            save_state(state)

        if not self._min_interval_ok(sc):
            logger.info("Scheduled check %s skipped due to min_interval_minutes", due_slot)
            return None

        if running_now:
            self.trigger_check(f"schedule_{due_slot}", ignore_seen=False, skip_if_empty=True)
            return None

        logger.info("Scheduled check %s: Outlook is closed; silently launching Outlook minimized", due_slot)
        if launch_outlook_minimized():
            self._set_state("pending", f"{APP_NAME} — {self._t('tray_sched_launching', slot=due_slot)}")
            return due_slot

        logger.warning("Scheduled check %s: failed to launch Outlook automatically", due_slot)
        self._notify(APP_NAME, self._t("tray_sched_launch_failed", slot=due_slot))
        return None

    def _background_loop(self) -> None:
        pending_start_at: Optional[float] = None
        pending_bypass_interval = False
        pending_reason: str = "outlook_start"
        pending_launch_slot: Optional[str] = None
        pending_launch_deadline: Optional[float] = None
        while not self._stop_event.is_set():
            if self._stop_win_event and ctypes.windll.kernel32.WaitForSingleObject(self._stop_win_event, 0) == 0:
                self._request_shutdown()
                break
            try:
                cfg = load_config()
                sc = cfg.get("schedule", {})
                self._maybe_check_updates_bg(cfg)
                running_now = is_outlook_running()

                # Stay quiet while initial setup wizard has not been completed yet
                if needs_first_run_wizard(cfg):
                    self._outlook_was_running = running_now
                    pending_start_at = None
                    pending_bypass_interval = False
                    pending_launch_slot = None
                    pending_launch_deadline = None
                    self._stop_event.wait(5.0)
                    continue

                # Edge case: Outlook was already running at the exact moment AIMC launched
                if not self._initial_running_checked:
                    self._initial_running_checked = True
                    if running_now and self._outlook_was_running and sc.get("check_on_outlook_start", True):
                        if self._min_interval_ok(sc):
                            base_delay = max(5, int(sc.get("outlook_start_delay_sec", 45)))
                            delay = max(base_delay, int(math.ceil(boot_grace_remaining_seconds(120.0))))
                            pending_start_at = time.time() + delay
                            pending_bypass_interval = False
                            pending_reason = "outlook_start"
                            logger.info("Outlook already running at tray startup; scheduling check in %ds", delay)
                            self._set_state("pending", f"{APP_NAME} — перевірка через {delay} сек...")

                # Complete silent-launch handoff once OUTLOOK.EXE appears
                if pending_launch_slot is not None:
                    if running_now:
                        base_delay = max(5, int(sc.get("outlook_start_delay_sec", 45)))
                        delay = max(base_delay, int(math.ceil(boot_grace_remaining_seconds(120.0))))
                        pending_start_at = time.time() + delay
                        pending_bypass_interval = True
                        pending_reason = f"schedule_{pending_launch_slot}"
                        logger.info(
                            "Scheduled %s: Outlook started; waiting %ds for mail sync before check",
                            pending_launch_slot,
                            delay,
                        )
                        self._set_state("pending", f"{APP_NAME} — {self._t('tray_sched_waiting_sync', slot=pending_launch_slot, sec=delay)}")
                        pending_launch_slot = None
                        pending_launch_deadline = None
                    elif pending_launch_deadline is not None and time.time() >= pending_launch_deadline:
                        logger.warning("Scheduled %s: Outlook did not appear within 90s", pending_launch_slot)
                        self._notify(APP_NAME, self._t("tray_sched_launch_failed", slot=pending_launch_slot))
                        pending_launch_slot = None
                        pending_launch_deadline = None
                        self._set_state("waiting", f"{APP_NAME} — очікує Outlook")
                elif running_now and not self._outlook_was_running:
                    if sc.get("check_on_outlook_start", True):
                        can_run = (not self._session_checked_once) or self._min_interval_ok(sc)
                        if can_run:
                            base_delay = max(5, int(sc.get("outlook_start_delay_sec", 45)))
                            delay = max(base_delay, int(math.ceil(boot_grace_remaining_seconds(120.0))))
                            pending_start_at = time.time() + delay
                            pending_bypass_interval = not self._session_checked_once
                            pending_reason = "outlook_start"
                            logger.info("Outlook started; scheduling check in %ds", delay)
                            self._set_state("pending", f"{APP_NAME} — Outlook запущено, перевірка через {delay} сек...")
                        else:
                            min_mins = int(sc.get("min_interval_minutes", 30))
                            logger.info("Outlook started; check skipped due to min_interval_minutes=%d", min_mins)
                elif not running_now:
                    pending_start_at = None
                    pending_bypass_interval = False
                    pending_reason = "outlook_start"
                self._outlook_was_running = running_now

                if pending_start_at is not None and time.time() >= pending_start_at:
                    bypass = pending_bypass_interval
                    reason = pending_reason or "outlook_start"
                    pending_start_at = None
                    pending_bypass_interval = False
                    pending_reason = "outlook_start"
                    if running_now and (bypass or self._min_interval_ok(sc)):
                        self.trigger_check(reason, ignore_seen=False, skip_if_empty=True)

                if pending_start_at is None and pending_launch_slot is None and not self._check_lock.locked():
                    launched_slot = self._check_schedule_slots(sc, running_now)
                    if launched_slot is not None:
                        pending_launch_slot = launched_slot
                        pending_launch_deadline = time.time() + 90.0

                if running_now:
                    # Refresh unread/urgent badge every 25s when idle (after Windows boot grace)
                    if (
                        not self._check_lock.locked()
                        and pending_start_at is None
                        and self._current_state != "error"
                        and boot_grace_remaining_seconds(120.0) <= 0
                        and (time.time() - self._last_unread_poll) >= 25.0
                    ):
                        self._last_unread_poll = time.time()
                        self._refresh_unread_indicator()
                elif pending_launch_slot is None:
                    if self._current_state not in ("waiting", "busy", "error"):
                        self._set_state("waiting", f"{APP_NAME} — очікує Outlook")
            except Exception as exc:
                logger.warning("Watcher loop error: %s", exc)
            self._stop_event.wait(5.0)

    def run(self) -> None:
        _enable_dpi_awareness()
        try:
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("AIMailChecker.App")
        except Exception:
            pass
        handle = try_acquire_mutex("Local\\AIMailCheckerTrayMutex")
        if handle is None:
            return
        self._stop_win_event = ctypes.windll.kernel32.CreateEventW(None, True, False, STOP_EVENT_NAME)
        try:
            register_url_protocol()
        except Exception:
            pass

        # Persistent hidden Tk root on the main thread so Control Center & Feedback open in ~0.1s
        # without spawning a new PyInstaller --onefile subprocess.
        host = tk.Tk()
        host.withdraw()
        host.title("AIMailCheckerTrayHost")
        ico_path = get_asset_path("app.ico")
        if ico_path.exists():
            try:
                host.iconbitmap(default=str(ico_path))
            except Exception:
                pass
        logo_path = get_asset_path("logo.png")
        if logo_path.exists():
            try:
                logo_im = Image.open(logo_path).convert("RGBA")
                self._host_icon_photos = [
                    ImageTk.PhotoImage(logo_im.resize((sz, sz), Image.Resampling.LANCZOS))
                    for sz in (16, 32, 48, 64)
                ]
                host.iconphoto(True, *self._host_icon_photos)
            except Exception:
                pass
        self._tk_host = host
        self._ui_host_active = True

        menu = pystray.Menu(
            pystray.MenuItem(lambda _i: self._t("tray_open", app=APP_NAME), self._open_settings, default=True),
            pystray.MenuItem(lambda _i: self._t("tray_digest"), self._open_digest_in_outlook),
            pystray.Menu.SEPARATOR,
            pystray.MenuItem(lambda _i: self._t("tray_new"), lambda i, it: self.trigger_check("manual_new")),
            pystray.MenuItem(
                lambda _i: self._t("tray_all"), lambda i, it: self.trigger_check("manual_all", ignore_seen=True)
            ),
            pystray.Menu.SEPARATOR,
            pystray.MenuItem(lambda _i: self._t("tray_update"), self._manual_check_update),
            pystray.MenuItem(lambda _i: self._t("tray_feedback"), self._open_feedback),
            pystray.MenuItem(lambda _i: self._t("tray_logs"), self._open_logs),
            pystray.Menu.SEPARATOR,
            pystray.MenuItem(lambda _i: self._t("tray_exit"), self._quit),
        )
        init_state = "idle" if is_outlook_running() else "waiting"
        init_tip = f"{APP_NAME} — Outlook активний" if init_state == "idle" else f"{APP_NAME} — очікує Outlook"
        self._icon = pystray.Icon("ai_mail_checker", _load_tray_icon(init_state), init_tip, menu)
        self._current_state = init_state

        def _on_ready(icon: pystray.Icon) -> None:
            icon.visible = True
            try:
                sync_installed_version_meta()
            except Exception as exc:
                logger.warning("Failed to sync installed version metadata on tray startup: %s", exc)
            if self._just_updated:
                self._notify(APP_NAME, f"Успішно оновлено до v{__version__}! Усі налаштування збережено.")
            threading.Thread(target=self._animator_loop, daemon=True).start()
            threading.Thread(target=self._background_loop, daemon=True).start()

        def _pump_ui_queue() -> None:
            keep_going = True
            while True:
                try:
                    cmd = self._ui_queue.get_nowait()
                except queue.Empty:
                    break
                if not self._handle_ui_command(cmd):
                    keep_going = False
                    break
            if keep_going and self._stop_event.is_set():
                keep_going = self._handle_ui_command("quit")
            if keep_going:
                try:
                    if host.winfo_exists():
                        host.after(50, _pump_ui_queue)
                except Exception:
                    pass

        try:
            self._icon.run_detached(setup=_on_ready)
            host.after(50, _pump_ui_queue)
            host.mainloop()
        finally:
            self._ui_host_active = False
            self._stop_event.set()
            self._anim_event.set()
            if self._icon is not None:
                try:
                    self._icon.stop()
                except Exception:
                    pass
            try:
                if host.winfo_exists():
                    host.destroy()
            except Exception:
                pass
            self._tk_host = None
            if self._stop_win_event:
                release_handle(self._stop_win_event)
                self._stop_win_event = 0
            release_handle(handle)
