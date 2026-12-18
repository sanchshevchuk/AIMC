import contextlib
import ctypes
from ctypes import wintypes
import datetime
import html
import logging
import os
import re
import subprocess
import tempfile
import winreg
from collections import OrderedDict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

import pythoncom
import win32com.client
import win32timezone  # noqa: F401 — required by pywin32 COM datetime in PyInstaller builds

from .i18n import URGENT_SUBJ_RE, format_days, format_digest_trigger, get_digest_locale, normalize_lang_code

logger = logging.getLogger(__name__)

OL_FOLDER_SENT = 5
OL_FOLDER_INBOX = 6
OL_MAIL_ITEM_CLASS = 43

PR_TRANSPORT_MESSAGE_HEADERS = "http://schemas.microsoft.com/mapi/proptag/0x007D001F"
PR_ICON_INDEX = "http://schemas.microsoft.com/mapi/proptag/0x10800003"
PR_LAST_VERB_EXECUTED = "http://schemas.microsoft.com/mapi/proptag/0x10810003"
PR_LAST_VERB_EXEC_TIME = "http://schemas.microsoft.com/mapi/proptag/0x10820040"
PR_SENDER_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F"
PR_SENT_REPRESENTING_SMTP = "http://schemas.microsoft.com/mapi/proptag/0x5D02001F"

DIGEST_SUBJECT_PREFIX = "[AI Digest]"
DIGEST_SUBJECT_PREFIXES = ("[AI Digest]", "[AI Дайджест]")

REPLY_SEP_RE = re.compile(
    "|".join(
        [
            r"\nFrom:\s.+\nSent:\s",
            r"\nОт:\s.+\nОтправлено:\s",
            r"\nВід:\s.+\nНадіслано:\s",
            r"\n-{3,}\s*Original Message\s*-{3,}",
            r"\n-{3,}\s*Исходное сообщение\s*-{3,}",
            r"\n_{10,}",
            r"\nOn .+ wrote:\s*\n",
        ]
    ),
    re.IGNORECASE,
)
INLINE_IMAGE_RE = re.compile(r"^image\d+\.(png|jpg|jpeg|gif)$", re.IGNORECASE)
INVOICE_RESCUE_RE = re.compile(
    r"(рахунк|рахунок|розрахунк|счет|счёт|invoice|інвойс|инвойс|оплат|до\s+сплати|"
    r"заборгован|задолжен|billing|акт\s*(?:вр|виконаних|наданих|\+)|рахунок[\s\-+]*акт|"
    r"рах\.\s*№?|сч\.\s*№?|фактур|пролонгац)",
    re.IGNORECASE,
)
EMAIL_RE = re.compile(r"([A-Za-z0-9._%+-]+)@([A-Za-z0-9.-]+\.[A-Za-z]{2,})")

FONT = "Segoe UI, Calibri, Arial, sans-serif"
C_BRAND_NAVY = "#0F2942"
C_BRAND_NAVY_ALT = "#173B5E"
C_BRAND_ACCENT = "#0284C7"
C_BRAND_SKY = "#38BDF8"
C_HEADER_BG = C_BRAND_NAVY
C_MAILBOX_BG = C_BRAND_NAVY_ALT
C_CANVAS = "#F1F5F9"
C_SUBTLE_BG = "#F8FAFC"
C_CARD_BG = "#FFFFFF"
C_CARD_BORDER = "#D8E1EC"
C_DIVIDER = "#E8EEF5"
C_INK = "#0F172A"
C_TEXT = "#334155"
C_MUTED = "#64748B"

C_URGENT = "#DC2626"
C_URGENT_BG = "#FEF2F2"
C_URGENT_INK = "#991B1B"

C_IMPORTANT = "#D97706"
C_IMPORTANT_BG = "#FFFBEB"
C_IMPORTANT_INK = "#92400E"

C_INVOICE = "#0369A1"
C_INVOICE_BG = "#F0F7FF"
C_INVOICE_INK = "#0C4A6E"

C_FYI = "#0F766E"
C_FYI_BG = "#F0FDF9"
C_FYI_INK = "#115E59"


@dataclass
class EmailMessage:
    entry_id: str
    store_id: str
    store_name: str
    folder_name: str
    sender_name: str
    sender_email: str
    subject: str
    received_time: datetime.datetime
    received_str: str
    to_line: str
    cc_line: str
    unread: bool
    importance: int
    flagged: bool
    replied: bool
    forwarded: bool
    is_bulk: bool
    attachments: List[str] = field(default_factory=list)
    body_snippet: str = ""
    reply_time_str: str = ""
    reply_snippet: str = ""
    conversation_id: str = ""
    was_seen: bool = False


# ---------------------------------------------------------------------------
# Outlook COM / MAPI Client
# ---------------------------------------------------------------------------

@contextlib.contextmanager
def com_session():
    pythoncom.CoInitialize()
    try:
        ol = win32com.client.Dispatch("Outlook.Application")
        yield ol, ol.GetNamespace("MAPI")
    finally:
        pythoncom.CoUninitialize()


class _PROCESSENTRY32W(ctypes.Structure):
    _fields_ = [
        ("dwSize", wintypes.DWORD),
        ("cntUsage", wintypes.DWORD),
        ("th32ProcessID", wintypes.DWORD),
        ("th32DefaultHeapID", ctypes.POINTER(ctypes.c_ulong)),
        ("th32ModuleID", wintypes.DWORD),
        ("cntThreads", wintypes.DWORD),
        ("th32ParentProcessID", wintypes.DWORD),
        ("pcPriClassBase", ctypes.c_long),
        ("dwFlags", wintypes.DWORD),
        ("szExeFile", wintypes.WCHAR * 260),
    ]


def _get_toolhelp_kernel32():
    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    k32.ProcessIdToSessionId.argtypes = [wintypes.DWORD, ctypes.POINTER(wintypes.DWORD)]
    k32.ProcessIdToSessionId.restype = wintypes.BOOL
    k32.CreateToolhelp32Snapshot.argtypes = [wintypes.DWORD, wintypes.DWORD]
    k32.CreateToolhelp32Snapshot.restype = wintypes.HANDLE
    k32.Process32FirstW.argtypes = [wintypes.HANDLE, ctypes.POINTER(_PROCESSENTRY32W)]
    k32.Process32FirstW.restype = wintypes.BOOL
    k32.Process32NextW.argtypes = [wintypes.HANDLE, ctypes.POINTER(_PROCESSENTRY32W)]
    k32.Process32NextW.restype = wintypes.BOOL
    k32.CloseHandle.argtypes = [wintypes.HANDLE]
    k32.CloseHandle.restype = wintypes.BOOL
    return k32


def get_current_session_id() -> Optional[int]:
    try:
        sid = wintypes.DWORD(0)
        k32 = _get_toolhelp_kernel32()
        if k32.ProcessIdToSessionId(os.getpid(), ctypes.byref(sid)):
            return int(sid.value)
    except Exception:
        pass
    return None


def is_outlook_running() -> bool:
    """Native Win32 Toolhelp check for OUTLOOK.EXE in the current RDP session (zero subprocess spawns)."""
    kernel32 = _get_toolhelp_kernel32()
    my_sid = get_current_session_id()
    snap = kernel32.CreateToolhelp32Snapshot(0x00000002, 0)  # TH32CS_SNAPPROCESS
    invalid_handle = ctypes.c_void_p(-1).value
    if not snap or snap in (-1, invalid_handle):
        return False
    try:
        entry = _PROCESSENTRY32W()
        entry.dwSize = ctypes.sizeof(_PROCESSENTRY32W)
        ok = kernel32.Process32FirstW(snap, ctypes.byref(entry))
        while ok:
            if entry.szExeFile.upper() == "OUTLOOK.EXE":
                if my_sid is None:
                    return True
                proc_sid = wintypes.DWORD(0)
                if kernel32.ProcessIdToSessionId(entry.th32ProcessID, ctypes.byref(proc_sid)) and int(proc_sid.value) == my_sid:
                    return True
            ok = kernel32.Process32NextW(snap, ctypes.byref(entry))
        return False
    finally:
        kernel32.CloseHandle(snap)


def find_outlook_exe() -> Optional[str]:
    """Locate Classic Microsoft Outlook (OUTLOOK.EXE) via Windows App Paths registry or standard Office paths."""
    app_paths_key = r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE"
    wow_flags = (0, getattr(winreg, "KEY_WOW64_64KEY", 0), getattr(winreg, "KEY_WOW64_32KEY", 0))
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        for flag in wow_flags:
            try:
                with winreg.OpenKey(hive, app_paths_key, 0, winreg.KEY_READ | flag) as key:
                    for val_name in ("", "Path"):
                        try:
                            raw, _ = winreg.QueryValueEx(key, val_name)
                        except OSError:
                            continue
                        candidate = str(raw or "").strip().strip('"')
                        if not candidate:
                            continue
                        p = Path(candidate)
                        if p.is_dir():
                            p = p / "OUTLOOK.EXE"
                        if p.is_file():
                            return str(p)
            except OSError:
                continue

    prog_dirs = [
        os.environ.get("ProgramFiles", r"C:\Program Files"),
        os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"),
    ]
    rel_paths = (
        r"Microsoft Office\root\Office16\OUTLOOK.EXE",
        r"Microsoft Office\Office16\OUTLOOK.EXE",
        r"Microsoft Office\root\Office15\OUTLOOK.EXE",
        r"Microsoft Office\Office15\OUTLOOK.EXE",
        r"Microsoft Office\Office14\OUTLOOK.EXE",
    )
    for base in prog_dirs:
        if not base:
            continue
        for rel in rel_paths:
            p = Path(base) / rel
            if p.is_file():
                return str(p)
    return None


def launch_outlook_minimized() -> bool:
    """Silently launch Classic Outlook minimized without stealing window focus (SW_SHOWMINNOACTIVE)."""
    if is_outlook_running():
        return True

    sw_showminnoactive = 7
    exe = find_outlook_exe()
    if exe:
        try:
            from .core import clean_subprocess_env

            si = subprocess.STARTUPINFO()
            si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            si.wShowWindow = sw_showminnoactive
            subprocess.Popen(
                [exe, "/recycle"],
                startupinfo=si,
                env=clean_subprocess_env(),
                stdin=subprocess.DEVNULL,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                close_fds=True,
            )
            logger.info("Silently launched Classic Outlook minimized: %s", exe)
            return True
        except Exception as exc:
            logger.warning("Failed to launch Outlook via Popen (%s): %s", exe, exc)

    try:
        res = int(ctypes.windll.shell32.ShellExecuteW(None, "open", "outlook.exe", "/recycle", None, sw_showminnoactive))
        if res > 32:
            logger.info("Silently launched Classic Outlook minimized via ShellExecuteW")
            return True
        logger.warning("ShellExecuteW(outlook.exe) returned code %d", res)
    except Exception as exc:
        logger.warning("ShellExecuteW(outlook.exe) failed: %s", exc)
    return False


def _com_local_dt(dt_val: Any) -> Optional[datetime.datetime]:
    return dt_val.replace(tzinfo=None) if isinstance(dt_val, datetime.datetime) else None


def _utc_to_local_dt(dt_val: Any) -> Optional[datetime.datetime]:
    if not isinstance(dt_val, datetime.datetime):
        return None
    if dt_val.tzinfo is not None:
        return dt_val.astimezone().replace(tzinfo=None)
    return dt_val.replace(tzinfo=datetime.timezone.utc).astimezone().replace(tzinfo=None)


def _safe_prop(item: Any, prop_tag: str, default: Any = None) -> Any:
    try:
        return item.PropertyAccessor.GetProperty(prop_tag)
    except Exception:
        return default


def _get_sender_email(item: Any) -> str:
    for tag in (PR_SENDER_SMTP_ADDRESS, PR_SENT_REPRESENTING_SMTP):
        val = _safe_prop(item, tag)
        if val and "@" in str(val):
            return str(val).strip()
    raw_addr = ""
    try:
        raw_addr = str(item.SenderEmailAddress or "").strip()
    except Exception:
        pass
    if "@" in raw_addr:
        return raw_addr
    try:
        ex_user = item.Sender.GetExchangeUser()
        if ex_user is not None and ex_user.PrimarySmtpAddress:
            return str(ex_user.PrimarySmtpAddress).strip()
    except Exception:
        pass
    return raw_addr


def _clean_body(body: str, max_chars: int = 1400) -> str:
    if not body:
        return ""
    text = body.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"<mailto:[^>]+>", "", text)
    text = re.sub(r"\[cid:[^\]]+\]", "", text)
    match = REPLY_SEP_RE.search(text)
    if match and match.start() > 40:
        text = text[: match.start()]
    cleaned_lines: List[str] = []
    blank_run = 0
    for line in (ln.strip() for ln in text.splitlines()):
        if not line:
            blank_run += 1
            if blank_run <= 1:
                cleaned_lines.append("")
        else:
            blank_run = 0
            cleaned_lines.append(line)
    text = "\n".join(cleaned_lines).strip()
    return (text[:max_chars].rstrip() + "…") if len(text) > max_chars else text


def _find_folder(store: Any, default_id: int, names: Tuple[str, ...]) -> Optional[Any]:
    try:
        return store.GetDefaultFolder(default_id)
    except Exception:
        pass
    try:
        root = store.GetRootFolder()
        for i in range(1, root.Folders.Count + 1):
            f = root.Folders.Item(i)
            if str(f.Name).strip().lower() in names:
                return f
    except Exception:
        pass
    return None


def _build_sent_index(
    store: Any, cutoff: datetime.datetime, max_scan: int = 250
) -> Tuple[Dict[str, Tuple[datetime.datetime, str]], Dict[str, Tuple[datetime.datetime, str, str]]]:
    """
    Scan store's Sent Items within lookback window and return:
      - by_conv: ConversationID -> (sent_dt, body_snippet)
      - by_attach: attachment_filename.lower() -> (sent_dt, subject, body_snippet)
    Matching by attachment catches invoices forwarded in a different thread/subject.
    """
    by_conv: Dict[str, Tuple[datetime.datetime, str]] = {}
    by_attach: Dict[str, Tuple[datetime.datetime, str, str]] = {}
    sent_folder = _find_folder(
        store, OL_FOLDER_SENT, ("sent items", "sent", "отправленные", "надіслані")
    )
    if sent_folder is None:
        return by_conv, by_attach
    try:
        s_items = sent_folder.Items
        s_items.Sort("[SentOn]", True)
    except Exception:
        return by_conv, by_attach

    sit = s_items.GetFirst()
    scanned = 0
    while sit is not None and scanned < max_scan:
        try:
            if getattr(sit, "Class", None) == OL_MAIL_ITEM_CLASS:
                sent_dt = _com_local_dt(getattr(sit, "SentOn", None))
                if sent_dt is not None:
                    if sent_dt < cutoff:
                        break
                    scanned += 1
                    cid = str(getattr(sit, "ConversationID", "") or "")
                    body_txt = None
                    if cid and cid not in by_conv:
                        body_txt = _clean_body(str(getattr(sit, "Body", "") or ""), max_chars=350)
                        by_conv[cid] = (sent_dt, body_txt)
                    try:
                        att_cnt = int(sit.Attachments.Count)
                        if att_cnt > 0:
                            s_subj = str(getattr(sit, "Subject", "") or "").strip()
                            for a_idx in range(1, min(att_cnt, 8) + 1):
                                fname = str(sit.Attachments.Item(a_idx).FileName or "").strip()
                                low_fn = fname.lower()
                                if fname and not INLINE_IMAGE_RE.match(fname) and low_fn not in by_attach:
                                    if body_txt is None:
                                        body_txt = _clean_body(str(getattr(sit, "Body", "") or ""), max_chars=350)
                                    by_attach[low_fn] = (sent_dt, s_subj, body_txt)
                    except Exception:
                        pass
        except Exception:
            pass
        sit = s_items.GetNext()
    return by_conv, by_attach


def list_stores() -> List[Dict[str, Any]]:
    stores_info: List[Dict[str, Any]] = []
    with com_session() as (_, ns):
        default_id = ""
        try:
            default_id = str(ns.DefaultStore.StoreID)
        except Exception:
            pass
        for i in range(1, ns.Stores.Count + 1):
            store = ns.Stores.Item(i)
            inbox = _find_folder(store, OL_FOLDER_INBOX, ("inbox", "входящие", "вхідні"))
            inbox_count = 0
            if inbox is not None:
                try:
                    inbox_count = int(inbox.Items.Count)
                except Exception:
                    pass
            stores_info.append(
                {
                    "display_name": str(store.DisplayName),
                    "store_id": str(store.StoreID),
                    "is_default": str(store.StoreID) == default_id,
                    "has_inbox": inbox is not None,
                    "inbox_count": inbox_count,
                }
            )
    return stores_info


def fetch_recent_emails(
    selected_stores: Optional[List[str]] = None,
    lookback_hours: int = 24,
    max_emails_per_store: int = 50,
    only_unread: bool = False,
    skip_replied: bool = False,
    skip_bulk: bool = True,
    exclude_senders: Optional[List[str]] = None,
    seen_ids: Optional[Set[str]] = None,
    reinclude_unread: bool = False,
) -> Tuple[List[EmailMessage], Dict[str, Any]]:
    cutoff = datetime.datetime.now() - datetime.timedelta(hours=max(1, int(lookback_hours)))
    exclude_lower = [s.strip().lower() for s in (exclude_senders or []) if s.strip()]
    seen_ids = seen_ids or set()

    collected: List[EmailMessage] = []
    stats: Dict[str, Any] = {
        "stores_checked": 0,
        "store_names": [],
        "scanned_in_window": 0,
        "skipped_seen": 0,
        "skipped_bulk": 0,
        "skipped_replied": 0,
        "skipped_sender": 0,
        "re_included_unread": 0,
        "new_unseen": 0,
        "collected": 0,
    }

    with com_session() as (_, ns):
        global_sent_attachments: Dict[str, Tuple[datetime.datetime, str, str]] = {}
        checked_stores: List[Tuple[str, Any]] = []
        indexed_store_ids: Set[str] = set()
        for idx in range(1, ns.Stores.Count + 1):
            store = ns.Stores.Item(idx)
            store_name = str(store.DisplayName)
            store_id = str(store.StoreID)
            if selected_stores and store_name not in selected_stores:
                continue

            inbox = _find_folder(store, OL_FOLDER_INBOX, ("inbox", "входящие", "вхідні"))
            if inbox is None:
                continue

            checked_stores.append((store_id, store))
            stats["stores_checked"] += 1
            stats["store_names"].append(store_name)
            sent_by_conv: Optional[Dict[str, Tuple[datetime.datetime, str]]] = None
            store_collected = 0
            try:
                items = inbox.Items
                items.Sort("[ReceivedTime]", True)
            except Exception as exc:
                logger.warning("Failed to sort Inbox for '%s': %s", store_name, exc)
                continue

            item = items.GetFirst()
            while item is not None:
                try:
                    if getattr(item, "Class", None) != OL_MAIL_ITEM_CLASS:
                        item = items.GetNext()
                        continue

                    recv_dt = _com_local_dt(getattr(item, "ReceivedTime", None))
                    if recv_dt is None:
                        item = items.GetNext()
                        continue
                    if recv_dt < cutoff:
                        break

                    stats["scanned_in_window"] += 1
                    subject = str(getattr(item, "Subject", "") or "").strip()
                    subj_low = subject.lower()
                    if any(subject.startswith(p) for p in DIGEST_SUBJECT_PREFIXES):
                        item = items.GetNext()
                        continue
                    if (
                        "тестове повідомлення microsoft outlook" in subj_low
                        or "тестовое сообщение microsoft outlook" in subj_low
                        or "microsoft outlook test message" in subj_low
                    ):
                        stats["skipped_bulk"] += 1
                        item = items.GetNext()
                        continue

                    entry_id = str(getattr(item, "EntryID", "") or "")
                    unread = bool(getattr(item, "UnRead", False))
                    is_seen = bool(entry_id and entry_id in seen_ids)
                    if is_seen and not (reinclude_unread and unread):
                        stats["skipped_seen"] += 1
                        item = items.GetNext()
                        continue

                    if only_unread and not unread:
                        item = items.GetNext()
                        continue

                    last_verb = _safe_prop(item, PR_LAST_VERB_EXECUTED, 0)
                    icon_idx = _safe_prop(item, PR_ICON_INDEX, 0)
                    replied = (last_verb in (102, 103)) or (icon_idx == 261)
                    forwarded = (last_verb == 104) or (icon_idx == 262)

                    reply_time_str = ""
                    reply_snippet = ""
                    conv_id = str(getattr(item, "ConversationID", "") or "")
                    if sent_by_conv is None:
                        sent_by_conv, store_atts = _build_sent_index(store, cutoff)
                        indexed_store_ids.add(store_id)
                        for fn_k, fn_v in store_atts.items():
                            if fn_k not in global_sent_attachments or fn_v[0] > global_sent_attachments[fn_k][0]:
                                global_sent_attachments[fn_k] = fn_v
                    if conv_id and conv_id in sent_by_conv:
                        sent_dt, s_snip = sent_by_conv[conv_id]
                        if sent_dt >= recv_dt:
                            if not forwarded:
                                replied = True
                            reply_time_str = sent_dt.strftime("%d.%m.%Y %H:%M")
                            reply_snippet = s_snip

                    if (replied or forwarded) and not reply_time_str:
                        verb_dt = _utc_to_local_dt(_safe_prop(item, PR_LAST_VERB_EXEC_TIME, None))
                        if verb_dt is not None:
                            reply_time_str = verb_dt.strftime("%d.%m.%Y %H:%M")

                    if (skip_replied or is_seen) and (replied or forwarded):
                        if is_seen:
                            stats["skipped_seen"] += 1
                        else:
                            stats["skipped_replied"] += 1
                        item = items.GetNext()
                        continue

                    attachments: List[str] = []
                    try:
                        for a_idx in range(1, min(int(item.Attachments.Count), 10) + 1):
                            fname = str(item.Attachments.Item(a_idx).FileName or "").strip()
                            if fname and not INLINE_IMAGE_RE.match(fname):
                                attachments.append(fname)
                    except Exception:
                        pass

                    sender_name = str(getattr(item, "SenderName", "") or "").strip()
                    sender_email = _get_sender_email(item)
                    looks_like_invoice = bool(
                        INVOICE_RESCUE_RE.search(subject)
                        or INVOICE_RESCUE_RE.search(sender_name)
                        or any(INVOICE_RESCUE_RE.search(a) for a in attachments)
                    )
                    sender_check = f"{sender_name} {sender_email}".lower()
                    if not looks_like_invoice and any(pat in sender_check for pat in exclude_lower):
                        stats["skipped_sender"] += 1
                        item = items.GetNext()
                        continue

                    is_bulk = False
                    if skip_bulk and not looks_like_invoice:
                        headers_low = str(_safe_prop(item, PR_TRANSPORT_MESSAGE_HEADERS, "") or "").lower()
                        is_bulk = (
                            "list-unsubscribe:" in headers_low
                            or "precedence: bulk" in headers_low
                            or "precedence: list" in headers_low
                            or "auto-submitted: auto-generated" in headers_low
                        )
                        if is_bulk:
                            stats["skipped_bulk"] += 1
                            item = items.GetNext()
                            continue

                    collected.append(
                        EmailMessage(
                            entry_id=entry_id,
                            store_id=store_id,
                            store_name=store_name,
                            folder_name=str(inbox.Name),
                            sender_name=sender_name or sender_email or "(Невідомий)",
                            sender_email=sender_email,
                            subject=subject or "(Без теми)",
                            received_time=recv_dt,
                            received_str=recv_dt.strftime("%d.%m.%Y %H:%M"),
                            to_line=" ".join(str(getattr(item, "To", "") or "").split())[:180],
                            cc_line=" ".join(str(getattr(item, "CC", "") or "").split())[:180],
                            unread=unread,
                            importance=int(getattr(item, "Importance", 1) or 1),
                            flagged=int(getattr(item, "FlagStatus", 0) or 0) == 2,
                            replied=replied,
                            forwarded=forwarded,
                            is_bulk=is_bulk,
                            attachments=attachments,
                            body_snippet=_clean_body(str(getattr(item, "Body", "") or "")),
                            reply_time_str=reply_time_str,
                            reply_snippet=reply_snippet,
                            conversation_id=conv_id,
                            was_seen=is_seen,
                        )
                    )
                    store_collected += 1
                    if store_collected >= max_emails_per_store:
                        break
                except (ImportError, ModuleNotFoundError):
                    raise
                except Exception as exc:
                    logger.warning("Skipping item due to read error: %s", exc)

                item = items.GetNext()

        # Index Sent Items of any checked store skipped lazily (e.g. had no new unseen Inbox mail)
        # whenever collected items have attachments that might have been forwarded from that store.
        if any(not m.replied and not m.forwarded and m.attachments for m in collected):
            for sid, st in checked_stores:
                if sid not in indexed_store_ids:
                    _, store_atts = _build_sent_index(st, cutoff)
                    indexed_store_ids.add(sid)
                    for fn_k, fn_v in store_atts.items():
                        if fn_k not in global_sent_attachments or fn_v[0] > global_sent_attachments[fn_k][0]:
                            global_sent_attachments[fn_k] = fn_v

    # Cross-store attachment check: if an incoming invoice/file was forwarded later from ANY mailbox, mark it Forwarded
    if global_sent_attachments:
        filtered_collected: List[EmailMessage] = []
        for msg in collected:
            if not msg.replied and not msg.forwarded and msg.attachments:
                for fname in msg.attachments:
                    hit = global_sent_attachments.get(fname.lower())
                    if hit and hit[0] >= msg.received_time:
                        msg.forwarded = True
                        msg.reply_time_str = hit[0].strftime("%d.%m.%Y %H:%M")
                        msg.reply_snippet = f"Переслано файл '{fname}' у листі '{hit[1]}': {hit[2]}"
                        break
            if msg.was_seen and (msg.replied or msg.forwarded):
                stats["skipped_seen"] += 1
                continue
            if skip_replied and (msg.replied or msg.forwarded):
                stats["skipped_replied"] += 1
                continue
            filtered_collected.append(msg)
        collected = filtered_collected

    collected.sort(key=lambda m: m.received_time, reverse=True)
    stats["collected"] = len(collected)
    stats["re_included_unread"] = sum(1 for m in collected if m.was_seen)
    stats["new_unseen"] = len(collected) - stats["re_included_unread"]
    return collected, stats


def _get_or_create_folder(parent_folder: Any, folder_name: str) -> Any:
    for i in range(1, parent_folder.Folders.Count + 1):
        sub = parent_folder.Folders.Item(i)
        if str(sub.Name).strip().lower() == folder_name.strip().lower():
            return sub
    return parent_folder.Folders.Add(folder_name)


def save_digest_to_outlook(
    subject: str,
    html_body: str,
    target_store_name: str = "",
    digest_folder_name: str = "AI Digest",
) -> str:
    with com_session() as (_, ns):
        target_store = None
        if target_store_name:
            for i in range(1, ns.Stores.Count + 1):
                s = ns.Stores.Item(i)
                if str(s.DisplayName) == target_store_name:
                    target_store = s
                    break
        if target_store is None:
            target_store = ns.DefaultStore

        folder_name = (digest_folder_name or "AI Digest").strip()
        try:
            folder = _get_or_create_folder(target_store.GetRootFolder(), folder_name)
        except Exception:
            inbox = _find_folder(target_store, OL_FOLDER_INBOX, ("inbox", "входящие", "вхідні"))
            if inbox is None:
                raise RuntimeError(
                    f"Не вдалося створити папку '{folder_name}' у скриньці '{target_store.DisplayName}'."
                )
            folder = _get_or_create_folder(inbox, folder_name)

        post = folder.Items.Add("IPM.Post")
        try:
            post.InternetCodepage = 65001  # Force UTF-8 for Ukrainian/Unicode over IMAP/Exchange
        except Exception:
            pass
        post.Subject = subject
        post.HTMLBody = html_body
        post.Save()
        entry_id = str(post.EntryID)
        post.Post()

        try:
            posted_item = None
            target_sid = str(getattr(target_store, "StoreID", "") or "")
            if target_sid:
                try:
                    posted_item = ns.GetItemFromID(entry_id, target_sid)
                except Exception:
                    posted_item = None
            if posted_item is None:
                posted_item = ns.GetItemFromID(entry_id)
            posted_item.UnRead = True
            posted_item.Save()
        except Exception:
            pass

        return f"Папка '{target_store.DisplayName} -> {folder.Name}'"


def create_feedback_draft(
    to_email: str,
    subject: str,
    body: str,
    attachment_text: str = "",
    attachment_name: str = "aimc_diagnostics.txt",
) -> None:
    """Open a pre-filled feedback/bug-report draft in Classic Outlook (optionally attaching sanitized diagnostics)."""
    tmp_path: Optional[Path] = None
    try:
        if attachment_text:
            safe_name = re.sub(r"[^A-Za-z0-9._\-]", "_", attachment_name or "aimc_diagnostics.txt")
            tmp_path = Path(tempfile.gettempdir()) / f"aimc_{os.getpid()}_{safe_name}"
            tmp_path.write_text(attachment_text, encoding="utf-8")

        with com_session() as (ol, _):
            mail = ol.CreateItem(0)  # olMailItem
            mail.To = (to_email or "").strip()
            mail.Subject = subject
            mail.Body = body
            if tmp_path is not None and tmp_path.exists():
                mail.Attachments.Add(str(tmp_path), 1, 1, attachment_name or "aimc_diagnostics.txt")
            mail.Display(False)
    finally:
        if tmp_path is not None:
            try:
                tmp_path.unlink(missing_ok=True)
            except OSError:
                pass


def open_email_in_outlook(entry_id: str, store_id: str = "") -> None:
    with com_session() as (_, ns):
        item = None
        if store_id:
            try:
                item = ns.GetItemFromID(entry_id, store_id)
            except Exception:
                item = None
        if item is None:
            item = ns.GetItemFromID(entry_id)
        item.Display(False)


def _find_digest_folder_in_store(store: Any, folder_name: str) -> Optional[Any]:
    target = (folder_name or "AI Digest").strip().lower()
    for parent_getter in (
        lambda: store.GetRootFolder(),
        lambda: _find_folder(store, OL_FOLDER_INBOX, ("inbox", "входящие", "вхідні")),
    ):
        try:
            parent = parent_getter()
            if parent is None:
                continue
            for i in range(1, parent.Folders.Count + 1):
                sub = parent.Folders.Item(i)
                if str(sub.Name).strip().lower() == target:
                    return sub
        except Exception:
            pass
    return None


def _target_stores_for_digest(
    ns: Any, target_store_name: str, digest_scope: str, selected_stores: Optional[List[str]]
) -> List[Any]:
    stores: List[Any] = []
    if digest_scope == "per_mailbox":
        for i in range(1, ns.Stores.Count + 1):
            s = ns.Stores.Item(i)
            if not selected_stores or str(s.DisplayName) in selected_stores:
                stores.append(s)
        return stores

    if target_store_name:
        for i in range(1, ns.Stores.Count + 1):
            s = ns.Stores.Item(i)
            if str(s.DisplayName) == target_store_name:
                return [s]
    try:
        return [ns.DefaultStore]
    except Exception:
        return []


_URGENT_SUBJ_RE = URGENT_SUBJ_RE


def get_unread_digest_status(
    digest_folder_name: str = "AI Digest",
    target_store_name: str = "",
    digest_scope: str = "combined",
    selected_stores: Optional[List[str]] = None,
) -> Tuple[int, bool]:
    """
    Lightweight check of AI Digest folder(s) for unread digests.
    Returns (unread_count, has_urgent).
    """
    total_unread = 0
    has_urgent = False
    with com_session() as (_, ns):
        for store in _target_stores_for_digest(ns, target_store_name, digest_scope, selected_stores):
            folder = _find_digest_folder_in_store(store, digest_folder_name)
            if folder is None:
                continue
            try:
                cnt = int(folder.UnReadItemCount)
            except Exception:
                cnt = 0
            if cnt <= 0:
                continue
            total_unread += cnt
            if not has_urgent:
                try:
                    unread_items = folder.Items.Restrict("[UnRead] = True")
                    try:
                        unread_items.Sort("[ReceivedTime]", True)
                    except Exception:
                        try:
                            unread_items.Sort("[CreationTime]", True)
                        except Exception:
                            pass
                    it = unread_items.GetFirst()
                    checked = 0
                    while it is not None and checked < 15:
                        subj = str(getattr(it, "Subject", "") or "")
                        if _URGENT_SUBJ_RE.search(subj):
                            has_urgent = True
                            break
                        checked += 1
                        it = unread_items.GetNext()
                except Exception:
                    pass
    return total_unread, has_urgent


def open_digest_folder_in_outlook(
    digest_folder_name: str = "AI Digest",
    target_store_name: str = "",
    digest_scope: str = "combined",
    selected_stores: Optional[List[str]] = None,
) -> bool:
    """Bring Classic Outlook to foreground and switch directly to the AI Digest folder."""
    with com_session() as (ol, ns):
        candidates = _target_stores_for_digest(ns, target_store_name, digest_scope, selected_stores)
        chosen_folder = None
        for store in candidates:
            folder = _find_digest_folder_in_store(store, digest_folder_name)
            if folder is None:
                continue
            if chosen_folder is None:
                chosen_folder = folder
            try:
                if int(folder.UnReadItemCount) > 0:
                    chosen_folder = folder
                    break
            except Exception:
                pass
        if chosen_folder is None:
            return False
        explorer = ol.ActiveExplorer()
        if explorer is not None:
            explorer.CurrentFolder = chosen_folder
            explorer.Activate()
        else:
            chosen_folder.Display()
        return True


# ---------------------------------------------------------------------------
# Outlook-Compatible HTML Digest Builder
# ---------------------------------------------------------------------------

def _esc(val: Any) -> str:
    return html.escape(str(val or "").strip())


DUE_PREFIX_RE = re.compile(
    r"^(?:оплатити\s+до|оплатить\s+до|термін\s+оплати|срок\s+оплаты|due\s+date|due\s+by|pay\s+by|due|до|fällig\s+am|fällig|termin\s+płatności|termin|vence|échéance|scadenza|vencimento|son\s+tarih)\s*[:\-–—]?\s*",
    re.IGNORECASE,
)


def _clean_due_date(raw: Any) -> str:
    text = str(raw or "").strip()
    while text:
        cleaned = DUE_PREFIX_RE.sub("", text).strip()
        if cleaned == text:
            break
        text = cleaned
    if text.lower() in (
        "не вказано", "не указано", "not specified", "nie podano", "nicht angegeben",
        "no indicado", "non précisé", "non indicato", "não informado", "belirtilmedi",
        "n/a", "none", "-", "—", "",
    ):
        return ""
    return text


def _spacer(px: int = 12) -> str:
    return (
        f'<table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;">'
        f'<tr><td height="{px}" style="height:{px}px;font-size:1px;line-height:{px}px;">&nbsp;</td></tr>'
        f'</table>'
    )


def _style_emails(val: Any, color: str) -> str:
    escaped = _esc(val)

    def _wrap(match: re.Match[str]) -> str:
        addr = match.group(0)
        return (
            f'<a href="mailto:{addr}" style="font-family:{FONT};color:{color};text-decoration:none;">'
            f'<font color="{color}"><span style="font-family:{FONT};color:{color};text-decoration:none;">'
            f'{addr}</span></font></a>'
        )

    return EMAIL_RE.sub(_wrap, escaped)


def _tag(text: str, bg: str, fg: str, bold: bool = False, border: str = "") -> str:
    weight = "font-weight:bold;" if bold else ""
    bdr = f"border:1px solid {border};" if border else ""
    return (
        f'<span style="font-family:{FONT};background-color:{bg};color:{fg};{bdr}'
        f'padding:1px 6px;font-size:10px;{weight}white-space:nowrap;mso-padding-alt:1px 6px;">{text}</span>'
    )


_DATE_IN_TEXT_RE = re.compile(r"(\d{2}\.\d{2}\.\d{4})(?:\s+(\d{2}:\d{2}))?")


def _parse_dmy(text: str) -> Optional[datetime.date]:
    m = _DATE_IN_TEXT_RE.search(str(text or ""))
    if not m:
        return None
    try:
        return datetime.datetime.strptime(m.group(1), "%d.%m.%Y").date()
    except ValueError:
        return None


def _safe_aimail_url(raw: Any) -> str:
    url = str(raw or "").strip()
    return url if url.startswith("aimail://open/") else ""


def _reply_badge(status: str, received: str = "", lang: str = "uk") -> str:
    low = (status or "").lower()
    if not low or "без" in low or bool(re.search(r"\bno\b", low)):
        return ""
    is_fwd = "пересл" in low or "forward" in low
    is_rep = "є відп" in low or "есть отв" in low or "відповід" in low or "repl" in low
    if not (is_fwd or is_rep):
        return ""

    loc = get_digest_locale(lang)
    reply_date = _parse_dmy(status)
    recv_date = _parse_dmy(received)
    if reply_date is not None and recv_date is not None:
        delta = (reply_date - recv_date).days
        if delta <= 0:
            label = loc["forwarded_same_day"] if is_fwd else loc["replied_same_day"]
        else:
            days_str = format_days(lang, delta)
            tmpl = loc["forwarded_in_days"] if is_fwd else loc["replied_in_days"]
            label = tmpl.format(days=days_str)
    else:
        label = loc["forwarded_short"] if is_fwd else loc["replied_short"]

    if is_fwd:
        return _tag(label, "#F1F5F9", "#334155", bold=False, border="#CBD5E1")
    return _tag(label, C_FYI_BG, C_FYI_INK, bold=False, border="#A7F3D0")


def _section_header(title: str, count: int, accent: str, soft_bg: str, ink: str) -> str:
    return (
        _spacer(10)
        + f"""
        <table width="100%" cellpadding="0" cellspacing="0" border="0" style="table-layout:fixed;border-collapse:collapse;border-bottom:1px solid {C_CARD_BORDER};">
          <tr>
            <td width="3" bgcolor="{accent}" style="background-color:{accent};font-size:1px;line-height:1px;">&nbsp;</td>
            <td style="padding:3px 0 4px 8px;font-family:{FONT};word-wrap:break-word;">
              <span style="font-family:{FONT};font-size:12px;font-weight:bold;color:{C_INK};letter-spacing:0.4px;text-transform:uppercase;">{title}</span>
              &nbsp;{_tag(str(count), soft_bg, ink, bold=True)}
            </td>
          </tr>
        </table>
        """
        + _spacer(6)
    )


def _mailbox_block_header(
    mailbox_name: str,
    urgent_cnt: int,
    invoice_cnt: int,
    important_cnt: int,
    fyi_cnt: int,
    scanned_cnt: Optional[int] = None,
    lang: str = "uk",
) -> str:
    loc = get_digest_locale(lang)
    has_items = any((urgent_cnt, invoice_cnt, important_cnt, fyi_cnt))
    right_cell = ""
    if not has_items:
        empty_txt = (
            loc["empty_mailbox_scanned"].format(n=scanned_cnt)
            if scanned_cnt is not None
            else loc["empty_mailbox"]
        )
        right_cell = (
            f'<td width="48%" align="right" valign="middle" '
            f'style="font-family:{FONT};font-size:11px;color:#CBD5E1;word-wrap:break-word;">{empty_txt}</td>'
        )
    return (
        _spacer(12)
        + f"""
        <table width="100%" cellpadding="0" cellspacing="0" border="0" style="table-layout:fixed;border-collapse:collapse;">
          <tr>
            <td width="3" bgcolor="{C_BRAND_SKY}" style="background-color:{C_BRAND_SKY};font-size:1px;line-height:1px;">&nbsp;</td>
            <td bgcolor="{C_MAILBOX_BG}" style="background-color:{C_MAILBOX_BG};padding:6px 12px;font-family:{FONT};word-wrap:break-word;">
              <table width="100%" cellpadding="0" cellspacing="0" border="0" style="table-layout:fixed;border-collapse:collapse;">
                <tr>
                  <td align="left" valign="middle" style="font-family:{FONT};font-size:13px;font-weight:bold;color:#FFFFFF;word-wrap:break-word;">
                    {_style_emails(mailbox_name, "#FFFFFF")}
                  </td>
                  {right_cell}
                </tr>
              </table>
            </td>
          </tr>
        </table>
        """
    )


def _kpi_cell(
    label: str,
    value: str,
    color: str,
    sublabel: str = "",
    bg: str = "#FFFFFF",
    is_last: bool = False,
) -> str:
    border_r = "" if is_last else f"border-right:1px solid {C_DIVIDER};"
    sub_inline = (
        f' <span style="font-family:{FONT};font-size:10px;font-weight:normal;color:{C_MUTED};text-transform:none;letter-spacing:0;">({sublabel})</span>'
        if sublabel
        else ""
    )
    return f"""
    <td width="25%" align="center" valign="middle" bgcolor="{bg}" style="background-color:{bg};padding:7px 4px;{border_r}font-family:{FONT};word-wrap:break-word;">
      <table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;">
        <tr><td align="center" style="font-family:{FONT};font-size:18px;font-weight:bold;color:{color};line-height:1.1;">{value}</td></tr>
        <tr><td align="center" style="font-family:{FONT};font-size:10px;font-weight:bold;color:{C_MUTED};letter-spacing:0.4px;text-transform:uppercase;padding-top:2px;">{label}{sub_inline}</td></tr>
      </table>
    </td>
    """


def _render_cards(
    items: List[Dict[str, Any]],
    accent_color: str,
    is_invoice: bool = False,
    lang: str = "uk",
) -> str:
    if not items:
        return ""
    loc = get_digest_locale(lang)
    blocks: List[str] = []
    for idx, item in enumerate(items):
        sender = _style_emails(item.get("sender", ""), C_TEXT)
        subject = _esc(item.get("subject") or loc["no_subject"])
        received_raw = str(item.get("received") or "")
        received = _esc(received_raw)
        recap = _esc(item.get("summary") or item.get("action") or item.get("reason") or "")
        open_url = _safe_aimail_url(item.get("open_url"))
        badge = _reply_badge(str(item.get("reply_status") or ""), received_raw, lang=lang)

        subject_html = (
            f'<a href="{_esc(open_url)}" style="font-family:{FONT};font-size:13.5px;font-weight:bold;color:{C_BRAND_NAVY};text-decoration:none;">'
            f'<font color="{C_BRAND_NAVY}"><span style="font-family:{FONT};color:{C_BRAND_NAVY};text-decoration:none;">{subject}</span></font></a>'
            if open_url
            else f'<span style="font-family:{FONT};font-size:13.5px;font-weight:bold;color:{C_INK};">{subject}</span>'
        )

        badge_sep = f"&nbsp;&nbsp;{badge}" if badge else ""
        inner_rows = [
            f'<tr><td style="padding-bottom:3px;font-family:{FONT};font-size:13.5px;font-weight:bold;color:{C_BRAND_NAVY};line-height:1.3;word-wrap:break-word;overflow-wrap:break-word;">{subject_html}</td></tr>',
            f'<tr><td style="padding-bottom:6px;font-family:{FONT};font-size:11px;color:{C_MUTED};border-bottom:1px solid {C_DIVIDER};word-wrap:break-word;overflow-wrap:break-word;">'
            f'<span style="color:{C_TEXT};font-weight:bold;">{sender}</span>'
            f' &nbsp;&middot;&nbsp; <span style="color:{C_MUTED};">{received}</span>{badge_sep}</td></tr>',
        ]

        if is_invoice:
            amount_raw = _esc(item.get("amount", ""))
            has_amount = bool(
                amount_raw
                and amount_raw.lower()
                not in (
                    "не вказано", "не указано", "not specified", "nie podano", "nicht angegeben",
                    "no indicado", "non précisé", "non indicato", "não informado", "belirtilmedi",
                    "n/a", "none", "-", "—", "",
                )
            )
            due_date = _esc(_clean_due_date(item.get("due_date", "")))
            if has_amount or due_date:
                amt_val = amount_raw if has_amount else loc["not_specified"]
                due_val = due_date if due_date else loc["check_invoice"]
                due_color = C_IMPORTANT_INK if due_date else C_MUTED
                inner_rows.append(
                    f"""<tr><td style="padding-top:6px;font-family:{FONT};">
                      <table width="100%" cellpadding="0" cellspacing="0" border="0" style="table-layout:fixed;border-collapse:collapse;border:1px solid #CBE1F5;">
                        <tr>
                          <td width="55%" bgcolor="{C_INVOICE_BG}" style="background-color:{C_INVOICE_BG};padding:5px 10px;border-right:1px solid #CBE1F5;font-family:{FONT};font-size:12px;word-wrap:break-word;">
                            <span style="font-family:{FONT};font-size:10px;font-weight:bold;color:{C_INVOICE_INK};letter-spacing:0.4px;text-transform:uppercase;">{loc["amount_label"]}</span>&nbsp;
                            <span style="font-family:{FONT};font-size:13px;font-weight:bold;color:{C_BRAND_NAVY};">{amt_val}</span>
                          </td>
                          <td width="45%" bgcolor="#F8FBFF" style="background-color:#F8FBFF;padding:5px 10px;font-family:{FONT};font-size:12px;word-wrap:break-word;">
                            <span style="font-family:{FONT};font-size:10px;font-weight:bold;color:{C_MUTED};letter-spacing:0.4px;text-transform:uppercase;">{loc["due_label"]}</span>&nbsp;
                            <span style="font-family:{FONT};font-size:12px;font-weight:bold;color:{due_color};">{due_val}</span>
                          </td>
                        </tr>
                      </table>
                    </td></tr>"""
                )

        if recap:
            inner_rows.append(
                f'<tr><td style="padding-top:6px;font-family:{FONT};font-size:12.5px;color:{C_TEXT};line-height:1.45;word-wrap:break-word;overflow-wrap:break-word;">{recap}</td></tr>'
            )

        raw_attachments = item.get("attachments")
        attachments = (
            [str(a) for a in raw_attachments if a]
            if isinstance(raw_attachments, (list, tuple))
            else []
        )
        if attachments:
            att_chips = "&nbsp;".join(
                _tag(_esc(a), "#F1F5F9", C_TEXT, bold=False, border="#DCE4EE") for a in attachments[:5]
            )
            inner_rows.append(
                f'<tr><td style="padding-top:5px;font-family:{FONT};font-size:11px;color:{C_MUTED};line-height:1.6;word-wrap:break-word;">'
                f'<span style="font-family:{FONT};font-size:10px;font-weight:bold;color:{C_MUTED};text-transform:uppercase;">{loc["files_label"]}</span>&nbsp;{att_chips}</td></tr>'
            )

        blocks.append(
            f"""<table width="100%" cellpadding="0" cellspacing="0" border="0" style="table-layout:fixed;border-collapse:collapse;border:1px solid {C_CARD_BORDER};">
              <tr>
                <td width="3" bgcolor="{accent_color}" style="background-color:{accent_color};font-size:1px;line-height:1px;">&nbsp;</td>
                <td bgcolor="{C_CARD_BG}" style="background-color:{C_CARD_BG};padding:9px 12px;font-family:{FONT};">
                  <table width="100%" cellpadding="0" cellspacing="0" border="0" style="table-layout:fixed;border-collapse:collapse;">
                    {''.join(inner_rows)}
                  </table>
                </td>
              </tr>
            </table>"""
        )
        if idx < len(items) - 1:
            blocks.append(_spacer(6))

    return "\n".join(blocks)


def _render_fyi_table(items: List[Dict[str, Any]], lang: str = "uk") -> str:
    if not items:
        return ""
    loc = get_digest_locale(lang)
    trs: List[str] = []
    for idx, item in enumerate(items):
        row_bg = "#FFFFFF" if idx % 2 == 0 else "#FAFBFD"
        open_url = _safe_aimail_url(item.get("open_url"))
        subj = _esc(item.get("subject", ""))
        received_raw = str(item.get("received") or "")
        subj_html = (
            f'<a href="{_esc(open_url)}" style="font-family:{FONT};font-weight:bold;color:{C_BRAND_NAVY};text-decoration:none;">'
            f'<font color="{C_BRAND_NAVY}"><span style="font-family:{FONT};color:{C_BRAND_NAVY};text-decoration:none;">{subj}</span></font></a>'
            if open_url
            else f'<b style="font-family:{FONT};color:{C_INK};">{subj}</b>'
        )
        badge_html = _reply_badge(str(item.get("reply_status") or ""), received_raw, lang=lang)
        status_html = f'<div style="padding-top:3px;">{badge_html}</div>' if badge_html else ""
        border_b = "" if idx == len(items) - 1 else f"border-bottom:1px solid {C_DIVIDER};"
        trs.append(
            f"""<tr>
              <td bgcolor="{row_bg}" valign="top" style="background-color:{row_bg};padding:6px 9px;{border_b}font-family:{FONT};font-size:11.5px;color:{C_TEXT};line-height:1.35;word-wrap:break-word;overflow-wrap:break-word;">
                <span style="color:{C_INK};font-weight:bold;">{_style_emails(item.get('sender', ''), C_INK)}</span><br/>
                <span style="font-size:10.5px;color:{C_MUTED};">{_esc(received_raw)}</span>{status_html}
              </td>
              <td bgcolor="{row_bg}" valign="top" style="background-color:{row_bg};padding:6px 9px;{border_b}font-family:{FONT};font-size:11.5px;color:{C_TEXT};line-height:1.38;word-wrap:break-word;overflow-wrap:break-word;">
                {subj_html}<br/><span style="color:{C_MUTED};">{_esc(item.get('summary', ''))}</span>
              </td>
            </tr>"""
        )
    return f"""
    <table width="100%" cellpadding="0" cellspacing="0" border="0" style="table-layout:fixed;border-collapse:collapse;border:1px solid {C_CARD_BORDER};background-color:#FFFFFF;">
      <tr>
        <th bgcolor="#F4F7FA" align="left" width="30%" style="background-color:#F4F7FA;padding:6px 9px;font-family:{FONT};font-size:10px;font-weight:bold;color:#475569;letter-spacing:0.4px;text-transform:uppercase;border-bottom:1px solid {C_CARD_BORDER};">{loc["col_sender"]}</th>
        <th bgcolor="#F4F7FA" align="left" style="background-color:#F4F7FA;padding:6px 9px;font-family:{FONT};font-size:10px;font-weight:bold;color:#475569;letter-spacing:0.4px;text-transform:uppercase;border-bottom:1px solid {C_CARD_BORDER};">{loc["col_subject_summary"]}</th>
      </tr>
      {''.join(trs)}
    </table>
    """


def _render_category_sections(
    urgent: List[Dict[str, Any]],
    invoices: List[Dict[str, Any]],
    important: List[Dict[str, Any]],
    fyi: List[Dict[str, Any]],
    lang: str = "uk",
) -> List[str]:
    loc = get_digest_locale(lang)
    parts: List[str] = []
    if urgent:
        parts.append(
            _section_header(loc["sec_urgent"], len(urgent), C_URGENT, C_URGENT_BG, C_URGENT_INK)
            + _render_cards(urgent, C_URGENT, lang=lang)
        )
    if important:
        parts.append(
            _section_header(loc["sec_important"], len(important), C_IMPORTANT, C_IMPORTANT_BG, C_IMPORTANT_INK)
            + _render_cards(important, C_IMPORTANT, lang=lang)
        )
    if invoices:
        parts.append(
            _section_header(loc["sec_invoices"], len(invoices), C_INVOICE, C_INVOICE_BG, C_INVOICE_INK)
            + _render_cards(invoices, C_INVOICE, is_invoice=True, lang=lang)
        )
    if fyi:
        parts.append(
            _section_header(loc["sec_fyi"], len(fyi), C_FYI, C_FYI_BG, C_FYI_INK)
            + _render_fyi_table(fyi, lang=lang)
        )
    return parts


def build_digest_email(
    analysis: Dict[str, Any],
    stats: Dict[str, Any],
    provider_label: str,
    lookback_hours: int,
    mailbox_label: str = "",
    lang: str = "uk",
    trigger_label: str = "",
) -> Tuple[str, str]:
    lang = normalize_lang_code(lang)
    loc = get_digest_locale(lang)
    now_str = datetime.datetime.now().strftime("%d.%m.%Y %H:%M")
    urgent = analysis.get("urgent") or []
    invoices = analysis.get("invoices") or []
    important = analysis.get("important") or []
    fyi = analysis.get("fyi") or []
    ai_skipped = int(analysis.get("skipped_count") or 0)
    pre_skipped = int(stats.get("skipped_bulk", 0)) + int(stats.get("skipped_sender", 0))
    total_scanned = int(stats.get("collected", 0)) + pre_skipped
    total_filtered = min(total_scanned, ai_skipped + pre_skipped)

    checked_stores = [str(s) for s in (stats.get("store_names") or []) if s]
    item_mailboxes: List[str] = []
    for sec in (urgent, invoices, important, fyi):
        for it in sec:
            mb = str(it.get("mailbox") or "").strip()
            if mb and mb not in item_mailboxes:
                item_mailboxes.append(mb)

    if mailbox_label:
        single_mailbox, multi_mailbox = mailbox_label, False
    elif len(checked_stores) > 1 or len(item_mailboxes) > 1:
        single_mailbox, multi_mailbox = "", True
    elif len(item_mailboxes) == 1:
        single_mailbox, multi_mailbox = item_mailboxes[0], False
    elif len(checked_stores) == 1:
        single_mailbox, multi_mailbox = checked_stores[0], False
    else:
        single_mailbox, multi_mailbox = "", False

    subj_parts = [f"{loc['subj_urgent']}: {len(urgent)}"]
    if invoices:
        subj_parts.append(f"{loc['subj_invoices']}: {len(invoices)}")
    subj_parts.append(f"{loc['subj_important']}: {len(important)}")
    scope_tag = f" [{single_mailbox}]" if single_mailbox else ""
    trig_text = format_digest_trigger(trigger_label, lang)
    trig_tag = f" ({trig_text})" if trig_text else ""
    subject = f"{DIGEST_SUBJECT_PREFIX}{scope_tag} {now_str}{trig_tag} — " + ", ".join(subj_parts)

    sections: List[str] = []
    if multi_mailbox:
        grouped: "OrderedDict[str, Dict[str, List[Dict[str, Any]]]]" = OrderedDict()
        for sname in checked_stores:
            grouped[sname] = {"urgent": [], "invoices": [], "important": [], "fyi": []}
        for key, items in (("urgent", urgent), ("invoices", invoices), ("important", important), ("fyi", fyi)):
            for it in items:
                mb = str(it.get("mailbox") or loc["other_mailbox"]).strip()
                grouped.setdefault(mb, {"urgent": [], "invoices": [], "important": [], "fyi": []})[key].append(it)
        per_store_counts = stats.get("per_store_counts") or {}
        for mb_name, mb_data in grouped.items():
            u, inv, imp, fl = mb_data["urgent"], mb_data["invoices"], mb_data["important"], mb_data["fyi"]
            scanned_n = per_store_counts.get(mb_name)
            sections.append(
                _mailbox_block_header(mb_name, len(u), len(inv), len(imp), len(fl), scanned_cnt=scanned_n, lang=lang)
                + "".join(_render_category_sections(u, inv, imp, fl, lang=lang))
            )
    else:
        sections = _render_category_sections(urgent, invoices, important, fyi, lang=lang)

    if not sections:
        sections.append(
            _spacer(12)
            + f'<table width="100%" cellpadding="0" cellspacing="0" border="0" style="table-layout:fixed;border-collapse:collapse;">'
            f'<tr><td bgcolor="#FFFFFF" style="background-color:#FFFFFF;border:1px solid {C_CARD_BORDER};padding:14px 16px;'
            f'font-family:{FONT};font-size:13px;color:{C_TEXT};">{loc["empty_digest"]}</td></tr></table>'
        )

    header_mb_html = (
        f' &nbsp;<span style="font-family:{FONT};color:#38BDF8;font-weight:normal;">&middot;</span>&nbsp; '
        f'<span style="font-family:{FONT};font-size:15px;font-weight:normal;color:#E2E8F0;">'
        f'{_style_emails(single_mailbox, "#E2E8F0")}</span>'
        if single_mailbox
        else ""
    )

    summary_raw = str(analysis.get("overall_summary") or "").strip()
    summary_text = _style_emails(summary_raw, C_INK) if summary_raw else ""
    summary_block = (
        f"""<table width="100%" cellpadding="0" cellspacing="0" border="0" style="table-layout:fixed;border-collapse:collapse;border:1px solid #CBE1F5;">
          <tr>
            <td width="3" bgcolor="{C_BRAND_ACCENT}" style="background-color:{C_BRAND_ACCENT};font-size:1px;line-height:1px;">&nbsp;</td>
            <td bgcolor="{C_INVOICE_BG}" style="background-color:{C_INVOICE_BG};padding:8px 11px;font-family:{FONT};font-size:12px;color:{C_INK};line-height:1.45;word-wrap:break-word;overflow-wrap:break-word;">
              <span style="font-family:{FONT};font-size:10px;font-weight:bold;color:{C_INVOICE_INK};letter-spacing:0.5px;text-transform:uppercase;">{loc["summary_label"]}</span>&nbsp;{summary_text}
            </td>
          </tr>
        </table>"""
        if summary_text
        else ""
    )

    stores_meta = (
        loc["mailboxes_meta"].format(n=stats.get("stores_checked", 1))
        if multi_mailbox
        else loc["scanned_meta"].format(n=total_scanned)
    )
    try:
        unaccounted_n = max(0, int(analysis.get("unaccounted_count") or 0))
    except (TypeError, ValueError):
        unaccounted_n = 0
    unclassified_row = (
        f'<tr><td colspan="2" style="font-family:{FONT};font-size:10.5px;font-weight:bold;'
        f'color:{C_IMPORTANT_INK};padding-bottom:4px;">'
        f'{_esc(loc["unclassified_note"].format(n=unaccounted_n))}</td></tr>'
        if unaccounted_n > 0
        else ""
    )
    html_body = f"""<!DOCTYPE html>
<html>
<head><meta charset="utf-8">
<style type="text/css">
  body, table, td, p, div, span, a {{ font-family: {FONT}; }}
  a {{ text-decoration: none; }}
</style>
</head>
<body bgcolor="{C_CANVAS}" style="margin:0;padding:8px;background-color:{C_CANVAS};font-family:{FONT};color:{C_INK};">
  <table width="100%" align="center" cellpadding="0" cellspacing="0" border="0" style="max-width:800px;margin:0 auto;table-layout:fixed;border-collapse:collapse;border:1px solid {C_CARD_BORDER};background-color:#FFFFFF;">
    <tr>
      <td height="3" bgcolor="{C_BRAND_SKY}" style="height:3px;background-color:{C_BRAND_SKY};font-size:1px;line-height:3px;">&nbsp;</td>
    </tr>
    <tr>
      <td bgcolor="{C_HEADER_BG}" style="background-color:{C_HEADER_BG};padding:10px 14px;font-family:{FONT};word-wrap:break-word;">
        <table width="100%" cellpadding="0" cellspacing="0" border="0" style="table-layout:fixed;border-collapse:collapse;">
          <tr>
            <td align="left" valign="middle" style="font-family:{FONT};font-size:17px;font-weight:bold;color:#FFFFFF;line-height:1.2;">AI Digest{header_mb_html}</td>
            <td width="120" align="right" valign="middle" style="font-family:{FONT};font-size:10px;font-weight:bold;color:#7DD3FC;letter-spacing:0.6px;text-transform:uppercase;">AI Mail Checker</td>
          </tr>
          <tr>
            <td colspan="2" style="font-family:{FONT};font-size:11px;color:#CBD5E1;padding-top:3px;word-wrap:break-word;">{now_str} &nbsp;&middot;&nbsp; {lookback_hours} {loc["hours_short"]} &nbsp;&middot;&nbsp; {stores_meta} &nbsp;&middot;&nbsp; {_esc(provider_label)}</td>
          </tr>
        </table>
      </td>
    </tr>
    <tr>
      <td bgcolor="#FFFFFF" style="background-color:#FFFFFF;border-bottom:1px solid {C_CARD_BORDER};padding:0;">
        <table width="100%" cellpadding="0" cellspacing="0" border="0" style="table-layout:fixed;border-collapse:collapse;">
          <tr>
            {_kpi_cell(loc["kpi_urgent"], str(len(urgent)), C_URGENT if urgent else C_MUTED, bg=C_URGENT_BG if urgent else "#FFFFFF")}
            {_kpi_cell(loc["kpi_important"], str(len(important)), C_IMPORTANT if important else C_MUTED, bg=C_IMPORTANT_BG if important else "#FFFFFF")}
            {_kpi_cell(loc["kpi_invoices"], str(len(invoices)), C_INVOICE if invoices else C_MUTED, bg=C_INVOICE_BG if invoices else "#FFFFFF")}
            {_kpi_cell(loc["kpi_emails"], str(total_scanned), C_INK, sublabel=f"-{total_filtered}", is_last=True)}
          </tr>
        </table>
      </td>
    </tr>
    <tr>
      <td bgcolor="{C_CANVAS}" style="background-color:{C_CANVAS};padding:10px 12px 14px 12px;font-family:{FONT};word-wrap:break-word;">
        {summary_block}
        {''.join(sections)}
      </td>
    </tr>
    <tr>
      <td bgcolor="#FFFFFF" style="background-color:#FFFFFF;padding:7px 14px;border-top:1px solid {C_CARD_BORDER};font-family:{FONT};font-size:10.5px;color:{C_MUTED};word-wrap:break-word;">
        <table width="100%" cellpadding="0" cellspacing="0" border="0" style="table-layout:fixed;border-collapse:collapse;">
          {unclassified_row}
          <tr>
            <td align="left" style="font-family:{FONT};font-size:10.5px;color:{C_MUTED};">{loc["footer_hint"]}</td>
            <td width="115" align="right" style="font-family:{FONT};font-size:10.5px;font-weight:bold;color:#475569;">AI Mail Checker</td>
          </tr>
        </table>
      </td>
    </tr>
  </table>
</body>
</html>"""
    return subject, html_body
