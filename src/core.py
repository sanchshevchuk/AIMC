import base64
import copy
import ctypes
from ctypes import wintypes
import datetime
import hashlib
import json
import logging
import os
import platform
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import uuid
import winreg
from pathlib import Path
from typing import Any, Callable, Dict, Iterable, List, Optional, Set, Tuple

import pythoncom
import win32com.client

from . import APP_NAME, AUTHOR_NAME, __version__

logger = logging.getLogger(__name__)

RETENTION_SECONDS = 30 * 24 * 3600
LINK_RETENTION_SECONDS = 60 * 24 * 3600
HISTORY_MAX_ITEMS = 30
UNINSTALL_REG_KEY = r"Software\Microsoft\Windows\CurrentVersion\Uninstall\AIMailChecker"
STOP_EVENT_NAME = "Local\\AIMailCheckerStopEvent"
RUN_MUTEX_NAME = "Local\\AIMailCheckerRunMutex"
STATE_LOCK = threading.RLock()

DEFAULT_PROMPT = (
    "Analyze the incoming emails and help the mailbox owner make sure nothing important is missed.\n"
    "1. Put into 'urgent' ONLY truly urgent emails: deadlines, overdue items, critical requests "
    "from clients, partners, management, or legal matters (excluding payment invoices). "
    "NEVER put payment confirmations or 'for your information' emails into 'urgent' — move them to 'fyi'.\n"
    "2. Put into 'invoices' EVERY unprocessed/unpaid invoice, bill, act, billing statement, payment request, "
    "and service renewal (e.g., рахунок, рахунок+акт, акт, інформація щодо розрахунків, invoice, billing) — "
    "NEVER place an unpaid/unhandled invoice into 'fyi', even if the amount or due date is only inside an attached PDF "
    "(leave 'amount' or 'due_date' empty if not in text). Move an invoice to 'fyi' ONLY if it already has status "
    "'Forwarded'/'Replied' OR a later email explicitly confirms payment/approval/forwarding for payment. "
    "Merge duplicate invoices into a single item.\n"
    "3. Put into 'important' other actionable work emails awaiting a reply or decision.\n"
    "4. Put into 'fyi' only meaningful work/personal informational emails (brief, 1 line).\n"
    "5. Count in 'skipped_count' (hide completely, even from 'fyi'): ads, promos, newsletters, "
    "one-time verification/OTP codes, Outlook test messages, automated Google/Maps/YouTube/Apple notifications, and spam.\n"
    "6. Merge multiple messages from the same thread (same subject/RE:) into ONE summary item "
    "(use 'email_index' of the newest message in the thread).\n"
    "7. Pay close attention to 'To' vs 'CC' and reply status: if the mailbox owner is only in 'CC', "
    "do not assign another person's task to them (treat as FYI/monitoring). If a message already has status "
    "'Replied' or 'Forwarded', do NOT place it in 'urgent', 'invoices', or 'important' — move it to 'fyi' or skip it. "
    "For every item keep the exact 'email_index', mailbox name, and a concise single-paragraph recap "
    "(1-2 sentences covering essence, deadline, and needed action)."
)

DEFAULT_CONFIG: Dict[str, Any] = {
    "setup_completed": False,
    "provider": "gemini",
    "providers": {
        "gemini": {
            "api_key": "",
            "model": "gemini-flash-lite-latest",
            "base_url": "https://generativelanguage.googleapis.com/v1beta",
        },
        "openai": {
            "api_key": "",
            "model": "gpt-4.1-mini",
            "base_url": "https://api.openai.com/v1",
        },
        "claude": {
            "api_key": "",
            "model": "claude-haiku-4-5",
            "base_url": "https://api.anthropic.com/v1",
        },
        "openai_compatible": {
            "api_key": "ollama",
            "model": "qwen2.5:7b",
            "base_url": "http://localhost:11434/v1",
        },
    },
    "outlook": {
        "selected_stores": [],
        "target_store": "",
        "digest_folder_name": "AI Digest",
        "digest_scope": "combined",
        "lookback_hours": 24,
        "max_emails_per_store": 50,
        "only_unread": False,
        "reinclude_unread": True,
        "skip_replied": False,
        "skip_bulk": True,
        "exclude_senders": [
            "noreply@",
            "no-reply@",
            "donotreply@",
            "mailer-daemon@",
            "newsletter@",
        ],
    },
    "schedule": {
        "check_on_outlook_start": True,
        "launch_outlook_on_schedule": True,
        "outlook_start_delay_sec": 45,
        "times": ["09:00", "17:00"],
        "min_interval_minutes": 30,
        "autostart_windows": True,
    },
    "prompt": {
        "language": "uk",
        "custom_instructions": DEFAULT_PROMPT,
    },
    "updates": {
        "auto_check": True,
        "check_interval_hours": 24,
    },
}


# ---------------------------------------------------------------------------
# Typed Win32 Kernel32, Windows DPAPI Secret Protection & Privacy Redaction
# ---------------------------------------------------------------------------

_DPAPI_PREFIX = "dpapi:"
_CRYPTPROTECT_UI_FORBIDDEN = 0x1


class _DATA_BLOB(ctypes.Structure):
    _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_byte))]


def _get_kernel32() -> Any:
    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    k32.CreateMutexW.argtypes = [wintypes.LPVOID, wintypes.BOOL, wintypes.LPCWSTR]
    k32.CreateMutexW.restype = wintypes.HANDLE
    k32.OpenEventW.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.LPCWSTR]
    k32.OpenEventW.restype = wintypes.HANDLE
    k32.CreateEventW.argtypes = [wintypes.LPVOID, wintypes.BOOL, wintypes.BOOL, wintypes.LPCWSTR]
    k32.CreateEventW.restype = wintypes.HANDLE
    k32.SetEvent.argtypes = [wintypes.HANDLE]
    k32.SetEvent.restype = wintypes.BOOL
    k32.WaitForSingleObject.argtypes = [wintypes.HANDLE, wintypes.DWORD]
    k32.WaitForSingleObject.restype = wintypes.DWORD
    k32.CloseHandle.argtypes = [wintypes.HANDLE]
    k32.CloseHandle.restype = wintypes.BOOL
    k32.LocalFree.argtypes = [wintypes.HLOCAL]
    k32.LocalFree.restype = wintypes.HLOCAL
    k32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
    k32.OpenProcess.restype = wintypes.HANDLE
    k32.QueryFullProcessImageNameW.argtypes = [
        wintypes.HANDLE,
        wintypes.DWORD,
        wintypes.LPWSTR,
        ctypes.POINTER(wintypes.DWORD),
    ]
    k32.QueryFullProcessImageNameW.restype = wintypes.BOOL
    return k32


def try_acquire_mutex(name: str) -> Optional[int]:
    """Acquire a named Win32 mutex; returns handle on success or None if already held."""
    k32 = _get_kernel32()
    ctypes.set_last_error(0)
    handle = k32.CreateMutexW(None, False, name)
    err = ctypes.get_last_error()
    if not handle:
        return None
    if err == 183:  # ERROR_ALREADY_EXISTS
        k32.CloseHandle(handle)
        return None
    return int(handle)


def release_handle(handle: Optional[int]) -> None:
    if handle:
        try:
            _get_kernel32().CloseHandle(handle)
        except Exception:
            pass


def dpapi_encrypt(plaintext: str) -> str:
    """Encrypt a secret string for the current Windows user via DPAPI (zero external deps)."""
    if not plaintext or plaintext.startswith(_DPAPI_PREFIX):
        return plaintext
    raw = plaintext.encode("utf-8")
    buf = (ctypes.c_byte * len(raw)).from_buffer_copy(raw)
    blob_in = _DATA_BLOB(len(raw), buf)
    blob_out = _DATA_BLOB()
    crypt32 = ctypes.WinDLL("crypt32", use_last_error=True)
    crypt32.CryptProtectData.argtypes = [
        ctypes.POINTER(_DATA_BLOB),
        wintypes.LPCWSTR,
        ctypes.POINTER(_DATA_BLOB),
        wintypes.LPVOID,
        wintypes.LPVOID,
        wintypes.DWORD,
        ctypes.POINTER(_DATA_BLOB),
    ]
    crypt32.CryptProtectData.restype = wintypes.BOOL
    if not crypt32.CryptProtectData(
        ctypes.byref(blob_in),
        "AIMailChecker",
        None,
        None,
        None,
        _CRYPTPROTECT_UI_FORBIDDEN,
        ctypes.byref(blob_out),
    ):
        raise OSError(f"CryptProtectData failed (winerr={ctypes.get_last_error()})")
    try:
        encrypted = ctypes.string_at(blob_out.pbData, blob_out.cbData)
    finally:
        _get_kernel32().LocalFree(blob_out.pbData)
    return _DPAPI_PREFIX + base64.b64encode(encrypted).decode("ascii")


def dpapi_decrypt(value: str) -> str:
    """Decrypt a 'dpapi:...' secret for the current Windows user; returns plaintext values unchanged."""
    if not value or not value.startswith(_DPAPI_PREFIX):
        return value
    raw = base64.b64decode(value[len(_DPAPI_PREFIX) :])
    buf = (ctypes.c_byte * len(raw)).from_buffer_copy(raw)
    blob_in = _DATA_BLOB(len(raw), buf)
    blob_out = _DATA_BLOB()
    crypt32 = ctypes.WinDLL("crypt32", use_last_error=True)
    crypt32.CryptUnprotectData.argtypes = [
        ctypes.POINTER(_DATA_BLOB),
        ctypes.POINTER(wintypes.LPWSTR),
        ctypes.POINTER(_DATA_BLOB),
        wintypes.LPVOID,
        wintypes.LPVOID,
        wintypes.DWORD,
        ctypes.POINTER(_DATA_BLOB),
    ]
    crypt32.CryptUnprotectData.restype = wintypes.BOOL
    if not crypt32.CryptUnprotectData(
        ctypes.byref(blob_in),
        None,
        None,
        None,
        None,
        _CRYPTPROTECT_UI_FORBIDDEN,
        ctypes.byref(blob_out),
    ):
        raise OSError(f"CryptUnprotectData failed (winerr={ctypes.get_last_error()})")
    try:
        decrypted = ctypes.string_at(blob_out.pbData, blob_out.cbData)
    finally:
        _get_kernel32().LocalFree(blob_out.pbData)
    return decrypted.decode("utf-8")


def _encrypt_config_secrets(cfg: Dict[str, Any]) -> Dict[str, Any]:
    out = copy.deepcopy(cfg)
    providers = out.get("providers")
    if isinstance(providers, dict):
        for pkey, pcfg in providers.items():
            if not isinstance(pcfg, dict):
                continue
            preserved = str(pcfg.pop("_dpapi_preserved", "") or "")
            raw_key = str(pcfg.get("api_key") or "").strip()
            if not raw_key:
                if preserved.startswith(_DPAPI_PREFIX):
                    pcfg["api_key"] = preserved
                continue
            if raw_key.startswith(_DPAPI_PREFIX):
                continue
            if pkey == "openai_compatible" and raw_key.lower() == "ollama":
                continue
            try:
                pcfg["api_key"] = dpapi_encrypt(raw_key)
            except Exception as exc:
                logger.warning("DPAPI encrypt skipped for provider '%s': %s", pkey, exc)
    return out


def _decrypt_config_secrets(cfg: Dict[str, Any]) -> Dict[str, Any]:
    providers = cfg.get("providers")
    if isinstance(providers, dict):
        for pkey, pcfg in providers.items():
            if not isinstance(pcfg, dict):
                continue
            val = str(pcfg.get("api_key") or "")
            if val.startswith(_DPAPI_PREFIX):
                try:
                    pcfg["api_key"] = dpapi_decrypt(val)
                    pcfg.pop("_dpapi_preserved", None)
                except Exception as exc:
                    logger.error("DPAPI decrypt failed for provider '%s': %s", pkey, exc)
                    pcfg["_dpapi_preserved"] = val
                    pcfg["api_key"] = ""
    return cfg


_CARD_CANDIDATE_RE = re.compile(r"(?<!\d)(?:\d[ -]?){13,19}(?!\d)")
_IBAN_RE = re.compile(r"\b[A-Z]{2}\d{2}(?:[ ]?[A-Z0-9]{4}){2,7}(?:[ ]?[A-Z0-9]{1,4})?\b")
_SECRET_ASSIGN_RE = re.compile(
    r"(\b(?:password|passwd|pwd|пароль|pin[\s-]*code|пін[\s-]*код|secret[\s-]*key|api[\s_-]*key|access[\s_-]*token)\s*[:=]\s*)(\S+)",
    re.IGNORECASE,
)
_OTP_RE = re.compile(
    r"(\b(?:otp|verification\s+code|security\s+code|one-time\s+(?:code|password|passcode)|код\s+підтвердження|код\s+доступу|одноразовий\s+код)\s*[:\-–]?\s*)(\d{4,8}\b)",
    re.IGNORECASE,
)


def _luhn_valid(digits: str) -> bool:
    if not (13 <= len(digits) <= 19) or not digits.isdigit():
        return False
    total = 0
    rev = digits[::-1]
    for idx, ch in enumerate(rev):
        n = int(ch)
        if idx % 2 == 1:
            n *= 2
            if n > 9:
                n -= 9
        total += n
    return total % 10 == 0


def redact_sensitive_text(text: str) -> str:
    """Redact payment cards (Luhn-checked), IBANs, explicit passwords/keys, and OTP codes before cloud AI."""
    if not text:
        return text

    def _mask_card(m: re.Match) -> str:
        raw = m.group(0)
        digits = re.sub(r"[ -]", "", raw)
        if _luhn_valid(digits):
            return "[REDACTED-CARD]"
        return raw

    out = _CARD_CANDIDATE_RE.sub(_mask_card, text)
    out = _IBAN_RE.sub("[REDACTED-IBAN]", out)
    out = _SECRET_ASSIGN_RE.sub(r"\1[REDACTED]", out)
    out = _OTP_RE.sub(r"\1[REDACTED-OTP]", out)
    return out


_DIAG_EMAIL_RE = re.compile(r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b")
_DIAG_TOKEN_RE = re.compile(
    r"(?:AIza[0-9A-Za-z_\-]{20,}|sk-(?:ant-|proj-)?[0-9A-Za-z_\-]{16,}|Bearer\s+[0-9A-Za-z._\-]{12,}|([?&](?:key|api_key|token)=)[^&\s]+)",
    re.IGNORECASE,
)
_DIAG_USERPATH_RE = re.compile(r"([A-Za-z]:\\Users\\)([^\\/\r\n]+)", re.IGNORECASE)


def sanitize_diagnostic_text(text: str) -> str:
    """Scrub API keys, tokens, email addresses, Windows usernames, and sensitive data from diagnostics."""
    if not text:
        return ""
    out = redact_sensitive_text(text)

    def _mask_tok(m: re.Match) -> str:
        prefix = m.group(1)
        return f"{prefix}[REDACTED]" if prefix else "[REDACTED]"

    out = _DIAG_TOKEN_RE.sub(_mask_tok, out)
    out = _DIAG_EMAIL_RE.sub("[email]", out)
    out = _DIAG_USERPATH_RE.sub(r"\1[user]", out)
    return out


def build_diagnostic_report(include_logs: bool = True, max_log_lines: int = 80) -> str:
    """Build a privacy-sanitized technical diagnostic report for bug reports (never includes API keys or mail text)."""
    cfg = load_config()
    state = load_state()
    prov = str(cfg.get("provider") or "gemini")
    pcfg = (cfg.get("providers") or {}).get(prov) or {}
    model = str(pcfg.get("model") or "")
    ol = cfg.get("outlook") or {}
    sc = cfg.get("schedule") or {}
    pr = cfg.get("prompt") or {}

    lines = [
        f"=== {APP_NAME} Diagnostics ===",
        f"Generated: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        f"App version: {__version__} (frozen={bool(getattr(sys, 'frozen', False))}, python={sys.version.split()[0]})",
        f"OS: {platform.platform()}",
        f"UI/Digest language: {pr.get('language', 'uk')}",
        f"Provider / Model: {prov} / {model}",
        f"Outlook: scope={ol.get('digest_scope', 'combined')}, lookback={ol.get('lookback_hours', 24)}h, "
        f"max_per_store={ol.get('max_emails_per_store', 50)}, selected_stores={len(ol.get('selected_stores') or [])}, "
        f"only_unread={bool(ol.get('only_unread', False))}, reinclude_unread={bool(ol.get('reinclude_unread', True))}, "
        f"skip_replied={bool(ol.get('skip_replied', False))}, "
        f"skip_bulk={bool(ol.get('skip_bulk', True))}",
        f"Trusted aimail:// protocol: {is_aimail_protocol_trusted()}",
        f"Schedule: on_start={bool(sc.get('check_on_outlook_start', True))}, "
        f"launch_minimized={bool(sc.get('launch_outlook_on_schedule', True))}, "
        f"times={sc.get('times') or []}, delay={sc.get('outlook_start_delay_sec', 45)}s, "
        f"min_interval={sc.get('min_interval_minutes', 30)}m, autostart={bool(sc.get('autostart_windows', True))}",
    ]

    history = [h for h in (state.get("history") or []) if isinstance(h, dict)][:5]
    if history:
        lines.append("")
        lines.append("=== Recent Checks (sanitized) ===")
        for h in history:
            t_str = str(h.get("time") or "")
            trig = str(h.get("trigger") or "")
            st_code = str(h.get("status") or "")
            msg = sanitize_diagnostic_text(str(h.get("message") or ""))
            lines.append(f"- [{t_str}] ({trig}) {st_code}: {msg}")

    if include_logs:
        log_file = get_log_dir() / "ai_mail_checker.log"
        lines.append("")
        lines.append(f"=== Recent Log Tail (last {max_log_lines} lines, sanitized) ===")
        if log_file.exists():
            try:
                raw_lines = log_file.read_text(encoding="utf-8", errors="replace").splitlines()
                tail = raw_lines[-max(1, int(max_log_lines)):]
                lines.extend(sanitize_diagnostic_text(ln) for ln in tail)
            except Exception as exc:
                lines.append(f"(Could not read log file: {exc})")
        else:
            lines.append("(No log file yet)")

    return "\n".join(lines) + "\n"


# ---------------------------------------------------------------------------
# Paths, Atomic Config & State
# ---------------------------------------------------------------------------

def get_app_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def get_asset_path(filename: str) -> Path:
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        candidate = Path(meipass) / "assets" / filename
        if candidate.exists():
            return candidate
    return get_app_dir() / "assets" / filename


def get_config_path() -> Path:
    return get_app_dir() / "config.json"


def get_state_path() -> Path:
    return get_app_dir() / "state.json"


def get_log_dir() -> Path:
    log_dir = get_app_dir() / "logs"
    log_dir.mkdir(parents=True, exist_ok=True)
    return log_dir


def _deep_merge(base: Dict[str, Any], override: Dict[str, Any]) -> Dict[str, Any]:
    result = copy.deepcopy(base)
    for k, v in override.items():
        if isinstance(v, dict) and isinstance(result.get(k), dict):
            result[k] = _deep_merge(result[k], v)
        else:
            result[k] = copy.deepcopy(v)
    return result


def _atomic_write_json(path: Path, data: Dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = path.with_name(
        f"{path.name}.tmp.{os.getpid()}.{threading.get_ident()}.{uuid.uuid4().hex[:8]}"
    )
    try:
        with open(tmp_path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
            f.flush()
            os.fsync(f.fileno())
        last_err: Optional[OSError] = None
        for attempt in range(6):
            try:
                os.replace(tmp_path, path)
                last_err = None
                break
            except PermissionError as exc:
                last_err = exc
                time.sleep(0.03 * (attempt + 1))
        if last_err is not None:
            raise last_err
    except Exception:
        try:
            if tmp_path.exists():
                tmp_path.unlink()
        except Exception:
            pass
        raise


def _backup_corrupt_file(path: Path, exc: Exception) -> None:
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    backup = path.with_name(f"{path.name}.corrupt.{stamp}")
    try:
        # Quarantine (move) once instead of copying so background polling never spams .corrupt.* backups
        os.replace(path, backup)
        logger.error("Corrupt JSON in %s (%s) — moved to %s", path.name, exc, backup.name)
    except Exception:
        try:
            shutil.copy2(path, backup)
            logger.error("Corrupt JSON in %s (%s) — backed up to %s", path.name, exc, backup.name)
        except Exception as bk_exc:
            logger.error("Corrupt JSON in %s (%s); backup failed: %s", path.name, exc, bk_exc)


def load_config() -> Dict[str, Any]:
    cfg_path = get_config_path()
    if not cfg_path.exists():
        return copy.deepcopy(DEFAULT_CONFIG)
    try:
        with open(cfg_path, "r", encoding="utf-8") as f:
            loaded = json.load(f)
        if not isinstance(loaded, dict):
            raise ValueError("config root is not a JSON object")
        merged = _deep_merge(DEFAULT_CONFIG, loaded)
        return _decrypt_config_secrets(merged)
    except Exception as exc:
        _backup_corrupt_file(cfg_path, exc)
        return copy.deepcopy(DEFAULT_CONFIG)


def save_config(cfg: Dict[str, Any]) -> None:
    disk_cfg = _encrypt_config_secrets(cfg)
    _atomic_write_json(get_config_path(), disk_cfg)


def needs_first_run_wizard(cfg: Optional[Dict[str, Any]] = None) -> bool:
    """Return True only for fresh unconfigured installs (never interrupts existing upgraded users)."""
    data = cfg if cfg is not None else load_config()
    if bool(data.get("setup_completed")):
        return False
    prov = str(data.get("provider") or "gemini").strip()
    if prov == "openai_compatible":
        return False
    providers = data.get("providers") or {}
    for cloud_key in ("gemini", "openai", "claude"):
        pcfg = providers.get(cloud_key)
        if isinstance(pcfg, dict) and str(pcfg.get("api_key") or "").strip():
            return False
    # If an existing install already ran checks previously, treat setup as completed
    try:
        if get_state_path().exists():
            st = load_state()
            if float(st.get("last_run_ts") or 0.0) > 0.0:
                return False
    except Exception:
        pass
    return True


def _empty_state() -> Dict[str, Any]:
    return {
        "seen_ids": {},
        "links": {},
        "history": [],
        "last_run_ts": 0.0,
        "last_run_str": "",
        "last_status": "",
        "last_scheduled_slots": {},
        "last_update_check_ts": 0.0,
        "notified_update_version": "",
    }


def _safe_float_ts(val: Any) -> float:
    try:
        return float(val)
    except (TypeError, ValueError):
        return 0.0


def load_state() -> Dict[str, Any]:
    with STATE_LOCK:
        path = get_state_path()
        if not path.exists():
            return _empty_state()
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if not isinstance(data, dict):
                raise ValueError("state root is not a JSON object")
            defaults = _empty_state()
            for k, v in defaults.items():
                cur = data.get(k)
                if isinstance(v, dict):
                    data[k] = cur if isinstance(cur, dict) else {}
                elif isinstance(v, list):
                    data[k] = cur if isinstance(cur, list) else []
                elif isinstance(v, (int, float)):
                    data[k] = _safe_float_ts(cur) if cur is not None else v
                else:
                    data.setdefault(k, v)
            return data
        except Exception as exc:
            _backup_corrupt_file(path, exc)
            return _empty_state()


def save_state(state: Dict[str, Any]) -> None:
    with STATE_LOCK:
        now = time.time()
        raw_seen = state.get("seen_ids")
        seen_dict = raw_seen if isinstance(raw_seen, dict) else {}
        state["seen_ids"] = {
            k: v
            for k, v in seen_dict.items()
            if isinstance(v, (int, float)) and now - v <= RETENTION_SECONDS
        }
        raw_links = state.get("links")
        links_dict = raw_links if isinstance(raw_links, dict) else {}
        state["links"] = {
            k: v
            for k, v in links_dict.items()
            if isinstance(v, dict) and now - _safe_float_ts(v.get("ts", 0)) <= LINK_RETENTION_SECONDS
        }
        raw_slots = state.get("last_scheduled_slots")
        if not isinstance(raw_slots, dict):
            state["last_scheduled_slots"] = {}
        history = state.get("history")
        if isinstance(history, list):
            state["history"] = [h for h in history if isinstance(h, dict)][:HISTORY_MAX_ITEMS]
        else:
            state["history"] = []
        _atomic_write_json(get_state_path(), state)


def append_run_history(
    state: Dict[str, Any],
    status: str,
    trigger: str,
    message: str,
    details: str = "",
) -> None:
    now = datetime.datetime.now()
    entry = {
        "ts": time.time(),
        "time": now.strftime("%d.%m %H:%M"),
        "trigger": (trigger or "Перевірка").strip(),
        "status": status,  # "ok" | "empty" | "error"
        "message": " ".join(str(message or "").split())[:220],
        "details": str(details or message or "").strip()[:1500],
    }
    history = state.get("history")
    if not isinstance(history, list):
        history = []
    history.insert(0, entry)
    state["history"] = history[:HISTORY_MAX_ITEMS]


def get_seen_id_set(state: Dict[str, Any]) -> Set[str]:
    seen = state.get("seen_ids")
    return set(seen.keys()) if isinstance(seen, dict) else set()


def mark_ids_seen(state: Dict[str, Any], entry_ids: Iterable[str]) -> None:
    now = time.time()
    seen = state.get("seen_ids")
    if not isinstance(seen, dict):
        seen = {}
        state["seen_ids"] = seen
    for eid in entry_ids:
        if eid:
            seen[eid] = now


def register_email_link(state: Dict[str, Any], entry_id: str, store_id: str = "") -> str:
    token = hashlib.sha256(f"{store_id}:{entry_id}".encode("utf-8")).hexdigest()[:12]
    links = state.get("links")
    if not isinstance(links, dict):
        links = {}
        state["links"] = links
    links[token] = {
        "entry_id": entry_id,
        "store_id": store_id,
        "ts": time.time(),
    }
    return f"aimail://open/{token}"


def resolve_email_link(token: str) -> Optional[Tuple[str, str]]:
    links = load_state().get("links")
    entry = links.get(token) if isinstance(links, dict) else None
    if not isinstance(entry, dict):
        return None
    eid = str(entry.get("entry_id") or "")
    sid = str(entry.get("store_id") or "")
    return (eid, sid) if eid else None


# ---------------------------------------------------------------------------
# Windows Registry, Per-User Installer & Uninstaller
# ---------------------------------------------------------------------------

def get_per_user_install_dir() -> Path:
    local_app = os.environ.get("LOCALAPPDATA") or str(Path.home() / "AppData" / "Local")
    return Path(local_app) / "AIMailChecker"


def get_start_menu_dir() -> Path:
    roaming = os.environ.get("APPDATA") or str(Path.home() / "AppData" / "Roaming")
    return Path(roaming) / "Microsoft" / "Windows" / "Start Menu" / "Programs" / APP_NAME


def _resolve_launch_target(install_dir: Path, is_frozen: bool) -> Tuple[str, str]:
    if is_frozen:
        return str(install_dir / "AIMailChecker.exe"), ""
    pythonw = Path(sys.executable).with_name("pythonw.exe")
    exe = str(pythonw if pythonw.exists() else sys.executable)
    return exe, f'"{install_dir / "main.py"}"'


def _register_protocol_cmd(open_cmd: str, include_trust: bool = False) -> None:
    base = r"Software\Classes\aimail"
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, base) as key:
        winreg.SetValueEx(key, "", 0, winreg.REG_SZ, "URL:AI Mail Checker Protocol")
        winreg.SetValueEx(key, "URL Protocol", 0, winreg.REG_SZ, "")
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, base + r"\shell\open\command") as cmd_key:
        winreg.SetValueEx(cmd_key, "", 0, winreg.REG_SZ, open_cmd)

    if include_trust:
        # Classic Outlook honors Trusted Protocols ONLY under Software\Policies\Microsoft\Office\...
        for office_ver in ("16.0", "15.0", "14.0"):
            prefix = (
                rf"Software\Policies\Microsoft\Office\{office_ver}\Common\Security"
                rf"\Trusted Protocols\All Applications\aimail:"
            )
            try:
                with winreg.CreateKey(winreg.HKEY_CURRENT_USER, prefix):
                    pass
            except Exception:
                pass


def _join_cmd(exe: str, base_args: str, extra: str = "") -> str:
    return " ".join(part for part in (f'"{exe}"', base_args, extra) if part)


def register_url_protocol(include_trust: bool = False) -> None:
    exe, base_args = _resolve_launch_target(get_app_dir(), bool(getattr(sys, "frozen", False)))
    _register_protocol_cmd(_join_cmd(exe, base_args, '--open "%1"'), include_trust=include_trust)


def _is_aimail_protocol_trusted_in_hive(root: int) -> bool:
    for office_ver in ("16.0", "15.0", "14.0"):
        subkey = (
            rf"Software\Policies\Microsoft\Office\{office_ver}\Common\Security"
            rf"\Trusted Protocols\All Applications\aimail:"
        )
        try:
            with winreg.OpenKey(root, subkey, 0, winreg.KEY_READ):
                return True
        except OSError:
            continue
    return False


def is_aimail_protocol_trusted(include_hklm: bool = True) -> bool:
    """True only when aimail: exists under Office Policies Trusted Protocols (which Outlook actually honors)."""
    if _is_aimail_protocol_trusted_in_hive(winreg.HKEY_CURRENT_USER):
        return True
    if include_hklm:
        return _is_aimail_protocol_trusted_in_hive(winreg.HKEY_LOCAL_MACHINE)
    return False


def _write_and_launch_add_trust_reg() -> Path:
    """Write a UTF-16 .reg file for Office Policies Trusted Protocols and open it for UAC confirmation."""
    reg_path = Path(tempfile.gettempdir()) / "trust_aimail_protocol.reg"
    reg_content = (
        "Windows Registry Editor Version 5.00\r\n\r\n"
        "[HKEY_CURRENT_USER\\Software\\Policies\\Microsoft\\Office\\16.0\\Common\\Security\\Trusted Protocols\\All Applications\\aimail:]\r\n\r\n"
        "[HKEY_CURRENT_USER\\Software\\Policies\\Microsoft\\Office\\15.0\\Common\\Security\\Trusted Protocols\\All Applications\\aimail:]\r\n\r\n"
        "[HKEY_CURRENT_USER\\Software\\Policies\\Microsoft\\Office\\14.0\\Common\\Security\\Trusted Protocols\\All Applications\\aimail:]\r\n"
    )
    reg_path.write_text(reg_content, encoding="utf-16")
    os.startfile(str(reg_path))
    return reg_path


def apply_trust_aimail_protocol() -> Tuple[bool, str]:
    try:
        register_url_protocol(include_trust=True)
        if is_aimail_protocol_trusted():
            return (
                True,
                "Протокол aimail:// успішно додано до довірених протоколів Microsoft Office (Trusted Protocols).\n\n"
                "Перезапустіть Outlook 1 раз, щоб попередження безпеки при кліку по темі листа більше не з'являлися.",
            )
    except Exception as exc:
        logger.warning("Direct registry trust_aimail_protocol failed: %s", exc)

    # HKCU\Software\Policies requires UAC elevation when protected by Windows;
    # generate a UTF-16 .reg file in %TEMP% (works even from standalone AIMailChecker.exe).
    try:
        _write_and_launch_add_trust_reg()
        return (
            True,
            "Гілка Office Policies захищена Windows — відкрито запит Редактора реєстру для додавання aimail://.\n\n"
            "Підтвердьте додавання («Так») та перезапустіть Outlook 1 раз.",
        )
    except Exception as exc:
        return False, f"Не вдалося застосувати trust_aimail_protocol.reg: {exc}"


def _write_and_launch_remove_trust_reg() -> Path:
    """Write a UTF-16 .reg removal file for Office Trusted Protocols and open it for UAC confirmation."""
    reg_path = Path(tempfile.gettempdir()) / "remove_trust_aimail_protocol.reg"
    reg_content = (
        "Windows Registry Editor Version 5.00\r\n\r\n"
        "[-HKEY_CURRENT_USER\\Software\\Policies\\Microsoft\\Office\\16.0\\Common\\Security\\Trusted Protocols\\All Applications\\aimail:]\r\n"
        "[-HKEY_CURRENT_USER\\Software\\Policies\\Microsoft\\Office\\15.0\\Common\\Security\\Trusted Protocols\\All Applications\\aimail:]\r\n"
        "[-HKEY_CURRENT_USER\\Software\\Policies\\Microsoft\\Office\\14.0\\Common\\Security\\Trusted Protocols\\All Applications\\aimail:]\r\n"
        "[-HKEY_CURRENT_USER\\Software\\Microsoft\\Office\\16.0\\Common\\Security\\Trusted Protocols\\All Applications\\aimail:]\r\n"
        "[-HKEY_CURRENT_USER\\Software\\Microsoft\\Office\\15.0\\Common\\Security\\Trusted Protocols\\All Applications\\aimail:]\r\n"
        "[-HKEY_CURRENT_USER\\Software\\Microsoft\\Office\\14.0\\Common\\Security\\Trusted Protocols\\All Applications\\aimail:]\r\n"
    )
    reg_path.write_text(reg_content, encoding="utf-16")
    os.startfile(str(reg_path))
    return reg_path


def remove_trust_aimail_protocol() -> Tuple[bool, str]:
    for office_ver in ("16.0", "15.0", "14.0"):
        for prefix in (
            rf"Software\Microsoft\Office\{office_ver}\Common\Security\Trusted Protocols\All Applications\aimail:",
            rf"Software\Policies\Microsoft\Office\{office_ver}\Common\Security\Trusted Protocols\All Applications\aimail:",
        ):
            _delete_reg_tree(winreg.HKEY_CURRENT_USER, prefix)

    if not is_aimail_protocol_trusted(include_hklm=False):
        if _is_aimail_protocol_trusted_in_hive(winreg.HKEY_LOCAL_MACHINE):
            return (
                False,
                "Запис trust_aimail_protocol задано на рівні системи (HKLM / групова політика) — "
                "видалити його може лише адміністратор.",
            )
        return (
            True,
            "Запис trust_aimail_protocol видалено з Office Trusted Protocols.\n\n"
            "Перезапустіть Outlook 1 раз, щоб повернути стандартне вікно підтвердження безпеки.",
        )

    # HKCU\Software\Policies requires UAC elevation to delete; open a standard .reg removal file
    try:
        _write_and_launch_remove_trust_reg()
        return (
            True,
            "Ключ у гілці Policies захищений Windows — відкрито запит на видалення в Редакторі реєстру.\n\n"
            "Підтвердьте видалення («Так») та перезапустіть Outlook 1 раз.",
        )
    except Exception as exc:
        return False, f"Не вдалося видалити запис Trusted Protocols із реєстру: {exc}"


def set_windows_autostart(enabled: bool, command_override: str = "") -> None:
    run_key = r"Software\Microsoft\Windows\CurrentVersion\Run"
    if not command_override:
        if getattr(sys, "frozen", False):
            command_override = f'"{sys.executable}"'
        else:
            pythonw = Path(sys.executable).with_name("pythonw.exe")
            exe = str(pythonw if pythonw.exists() else sys.executable)
            command_override = f'"{exe}" "{get_app_dir() / "run_tray.pyw"}"'

    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, run_key, 0, winreg.KEY_SET_VALUE) as key:
        if enabled:
            winreg.SetValueEx(key, "AIMailChecker", 0, winreg.REG_SZ, command_override)
        else:
            try:
                winreg.DeleteValue(key, "AIMailChecker")
            except FileNotFoundError:
                pass


def get_windows_uptime_seconds() -> float:
    """Return seconds elapsed since Windows booted via kernel32.GetTickCount64."""
    try:
        k32 = ctypes.WinDLL("kernel32", use_last_error=True)
        k32.GetTickCount64.argtypes = []
        k32.GetTickCount64.restype = ctypes.c_uint64
        return float(k32.GetTickCount64()) / 1000.0
    except Exception:
        return 999999.0


def boot_grace_remaining_seconds(
    min_uptime_sec: float = 120.0,
    uptime_sec: Optional[float] = None,
) -> float:
    """Return remaining seconds to wait after Windows boot so AV/WSC/network settle."""
    up = get_windows_uptime_seconds() if uptime_sec is None else float(uptime_sec)
    return max(0.0, float(min_uptime_sec) - max(0.0, up))


def find_due_schedule_slot(
    times: Iterable[Any],
    now: datetime.datetime,
    last_scheduled_slots: Optional[Dict[str, str]] = None,
    last_run_ts: float = 0.0,
    catchup_minutes: int = 60,
) -> Tuple[Optional[str], List[str]]:
    """Return (due_slot, consumed_slots) for today's scheduled times, supporting sleep catch-up.

    A slot ``HH:MM`` is due if:
    - ``0 <= (now - slot_dt) <= catchup_minutes`` minutes,
    - it has not already fired today (``last_scheduled_slots.get(slot) != today``), and
    - no mail check has already completed at or after ``slot_dt`` (``last_run_ts < slot_dt.timestamp()``).

    If multiple slots are overdue within the catch-up window, returns the latest slot along with
    all overdue slots so the caller can mark them handled together without back-to-back runs.
    """
    today = now.strftime("%Y-%m-%d")
    slots_done = last_scheduled_slots or {}
    catchup_sec = max(60, int(catchup_minutes) * 60)
    matching: List[Tuple[datetime.datetime, str]] = []
    seen_slots: Set[str] = set()

    for raw in times or ():
        text = str(raw or "").strip()
        if ":" not in text:
            continue
        parts = text.split(":", 1)
        if len(parts) != 2:
            continue
        try:
            hour = int(parts[0].strip())
            minute = int(parts[1].strip())
        except ValueError:
            continue
        if not (0 <= hour <= 23 and 0 <= minute <= 59):
            continue

        slot_str = f"{hour:02d}:{minute:02d}"
        if slot_str in seen_slots:
            continue
        seen_slots.add(slot_str)

        slot_dt = now.replace(hour=hour, minute=minute, second=0, microsecond=0)
        elapsed = (now - slot_dt).total_seconds()
        if elapsed < 0:
            prev_dt = slot_dt - datetime.timedelta(days=1)
            prev_elapsed = (now - prev_dt).total_seconds()
            if 0 <= prev_elapsed <= catchup_sec:
                slot_dt = prev_dt
                elapsed = prev_elapsed
            else:
                continue
        elif elapsed > catchup_sec:
            continue

        slot_date = slot_dt.strftime("%Y-%m-%d")
        if slots_done.get(slot_str) in (slot_date, today) or slots_done.get(text) in (slot_date, today):
            continue

        if last_run_ts and float(last_run_ts) >= slot_dt.timestamp():
            continue

        matching.append((slot_dt, slot_str))

    if not matching:
        return None, []
    matching.sort(key=lambda item: item[0])
    return matching[-1][1], [slot for _, slot in matching]


def sync_installed_version_meta() -> None:
    """Keep DisplayVersion in Windows Uninstall registry synced after auto-updates."""
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, UNINSTALL_REG_KEY, 0, winreg.KEY_SET_VALUE) as key:
            winreg.SetValueEx(key, "DisplayVersion", 0, winreg.REG_SZ, __version__)
    except OSError:
        pass


def clean_subprocess_env() -> Dict[str, str]:
    """Return an environment stripped of PyInstaller 5/6 (_PYI_*, _MEI*) vars so child processes boot cleanly."""
    env = os.environ.copy()
    meipass = getattr(sys, "_MEIPASS", None)
    for key in list(env.keys()):
        upper = key.upper()
        if upper.startswith(("_PYI_", "_MEI")) or upper in (
            "TCL_LIBRARY",
            "TK_LIBRARY",
            "PYTHONHOME",
            "PYTHONPATH",
        ):
            env.pop(key, None)
    if meipass and "PATH" in env:
        mei_norm = os.path.normcase(os.path.normpath(str(meipass)))
        parts = [
            p for p in env["PATH"].split(os.pathsep)
            if p and not os.path.normcase(os.path.normpath(p)).startswith(mei_norm)
        ]
        env["PATH"] = os.pathsep.join(parts)
    return env


def is_url_protocol_registered() -> bool:
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Classes\aimail\shell\open\command", 0, winreg.KEY_READ):
            return True
    except OSError:
        return False


def cleanup_stale_update_backups() -> None:
    """Remove leftover AIMailChecker.exe.old/.new rollback backups after a clean boot."""
    app_dir = get_app_dir()
    for fname in ("AIMailChecker.exe.old", "AIMailChecker.exe.new"):
        try:
            stale = app_dir / fname
            if stale.exists():
                stale.unlink()
        except Exception:
            pass


def signal_running_tray_to_stop(wait_sec: float = 2.0) -> None:
    k32 = _get_kernel32()
    handle = k32.OpenEventW(0x0002, False, STOP_EVENT_NAME)
    if handle:
        try:
            k32.SetEvent(handle)
        finally:
            k32.CloseHandle(handle)
        time.sleep(wait_sec)


def _get_process_image_name(pid: int) -> str:
    """Return the lowercase executable basename for a Win32 PID, or '' if inaccessible."""
    if sys.platform != "win32" or pid <= 0:
        return ""
    PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
    k32 = _get_kernel32()
    hproc = k32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
    if not hproc:
        return ""
    try:
        size = wintypes.DWORD(1024)
        buf = ctypes.create_unicode_buffer(size.value)
        if k32.QueryFullProcessImageNameW(hproc, 0, buf, ctypes.byref(size)):
            return Path(buf.value).name.lower()
    finally:
        k32.CloseHandle(hproc)
    return ""


def _is_aimc_window_process(exe_name: str, title: str, is_frozen: bool) -> bool:
    low = (exe_name or "").strip().lower()
    if low == "aimailchecker.exe":
        return True
    if not is_frozen and low in ("python.exe", "pythonw.exe") and (title or "").startswith(APP_NAME):
        return True
    return False


def close_other_app_windows(wait_sec: float = 0.5) -> int:
    """Gracefully send WM_CLOSE only to other AIMailChecker GUI processes (never browsers/Explorer/editors)."""
    if sys.platform != "win32":
        return 0
    closed = 0
    try:
        user32 = ctypes.WinDLL("user32", use_last_error=True)
        enum_proc_t = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
        user32.EnumWindows.argtypes = [enum_proc_t, wintypes.LPARAM]
        user32.EnumWindows.restype = wintypes.BOOL
        user32.GetWindowTextLengthW.argtypes = [wintypes.HWND]
        user32.GetWindowTextLengthW.restype = ctypes.c_int
        user32.GetWindowTextW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
        user32.GetWindowTextW.restype = ctypes.c_int
        user32.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
        user32.GetWindowThreadProcessId.restype = wintypes.DWORD
        user32.PostMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
        user32.PostMessageW.restype = wintypes.BOOL

        my_pid = os.getpid()
        is_frozen = bool(getattr(sys, "frozen", False))
        WM_CLOSE = 0x0010
        targets = []
        pid_exe_cache: Dict[int, str] = {}

        @enum_proc_t
        def _cb(hwnd: int, _lparam: int) -> bool:
            pid = wintypes.DWORD(0)
            user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
            pid_int = int(pid.value)
            if pid_int == my_pid or pid_int <= 0:
                return True
            length = user32.GetWindowTextLengthW(hwnd)
            if length <= 0:
                return True
            buf = ctypes.create_unicode_buffer(length + 1)
            user32.GetWindowTextW(hwnd, buf, length + 1)
            title = buf.value or ""
            if not is_frozen and not title.startswith(APP_NAME):
                return True
            if pid_int not in pid_exe_cache:
                pid_exe_cache[pid_int] = _get_process_image_name(pid_int)
            if _is_aimc_window_process(pid_exe_cache[pid_int], title, is_frozen):
                targets.append(hwnd)
            return True

        user32.EnumWindows(_cb, 0)
        for hwnd in targets:
            if user32.PostMessageW(hwnd, WM_CLOSE, 0, 0):
                closed += 1
        if closed > 0 and wait_sec > 0:
            time.sleep(wait_sec)
    except Exception as exc:
        logger.debug("close_other_app_windows skipped: %s", exc)
    return closed


def _delete_reg_tree(root: int, subkey: str) -> None:
    # Open with KEY_READ (not KEY_ALL_ACCESS) because HKCU\Software\Policies denies WRITE_DAC/OWNER
    children = []
    try:
        with winreg.OpenKey(root, subkey, 0, winreg.KEY_READ) as key:
            idx = 0
            while True:
                try:
                    children.append(winreg.EnumKey(key, idx))
                    idx += 1
                except OSError:
                    break
    except OSError:
        pass

    for child in children:
        _delete_reg_tree(root, f"{subkey}\\{child}")

    for view_flag in (0, winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY):
        try:
            if view_flag:
                winreg.DeleteKeyEx(root, subkey, view_flag, 0)
            else:
                winreg.DeleteKey(root, subkey)
            return
        except OSError:
            continue


def _create_shortcut(
    lnk_path: Path,
    target: str,
    arguments: str = "",
    working_dir: str = "",
    description: str = "",
    icon_location: str = "",
) -> None:
    lnk_path.parent.mkdir(parents=True, exist_ok=True)
    pythoncom.CoInitialize()
    try:
        shell = win32com.client.Dispatch("WScript.Shell")
        sc = shell.CreateShortCut(str(lnk_path))
        sc.TargetPath = target
        sc.Arguments = arguments
        sc.WorkingDirectory = working_dir
        sc.Description = description
        if icon_location:
            sc.IconLocation = icon_location
        sc.Save()
    finally:
        pythoncom.CoUninitialize()


def is_running_from_uninstalled_exe() -> bool:
    """True when launched as a frozen .exe from outside %LOCALAPPDATA%\\AIMailChecker (e.g., Downloads)."""
    if not getattr(sys, "frozen", False):
        return False
    try:
        exe_dir = Path(sys.executable).resolve().parent
        inst_dir = get_per_user_install_dir().resolve()
        return exe_dir != inst_dir
    except Exception:
        return False


def install_per_user(
    enable_autostart: bool = True,
    quiet: bool = False,
    progress_cb: Optional[Callable[[int, str], None]] = None,
    include_trust: bool = True,
    language: Optional[str] = None,
) -> Path:
    def _report(pct: int, msg: str) -> None:
        if progress_cb is not None:
            try:
                progress_cb(pct, msg)
            except Exception:
                pass

    is_frozen = bool(getattr(sys, "frozen", False))
    use_uk = str(language or "").strip().lower() == "uk"
    _report(10, "Зупинка попереднього фонового процесу..." if use_uk else "Stopping previous background process...")
    signal_running_tray_to_stop(wait_sec=1.5)
    close_other_app_windows(wait_sec=0.4)

    _report(30, "Копіювання файлів програми та іконок..." if use_uk else "Copying application files and icons...")
    if is_frozen:
        install_dir = get_per_user_install_dir()
        install_dir.mkdir(parents=True, exist_ok=True)
        src_exe = Path(sys.executable).resolve()
        dst_exe = (install_dir / "AIMailChecker.exe").resolve()
        same_binary = False
        if dst_exe.exists():
            try:
                same_binary = os.path.samefile(src_exe, dst_exe)
            except OSError:
                same_binary = src_exe == dst_exe
        if not same_binary:
            tmp_exe = install_dir / f"AIMailChecker.exe.tmp.{os.getpid()}"
            try:
                shutil.copy2(src_exe, tmp_exe)
                last_err: Optional[OSError] = None
                for attempt in range(10):
                    try:
                        os.replace(tmp_exe, dst_exe)
                        last_err = None
                        break
                    except PermissionError as exc:
                        last_err = exc
                        time.sleep(0.3)
                if last_err is not None:
                    raise last_err
            except Exception:
                try:
                    if tmp_exe.exists():
                        tmp_exe.unlink()
                except Exception:
                    pass
                raise
        assets_dst = install_dir / "assets"
        assets_dst.mkdir(parents=True, exist_ok=True)
        for icon_name in ("app.ico", "uninstall.ico"):
            src_ico = get_asset_path(icon_name)
            if src_ico.exists():
                shutil.copy2(src_ico, assets_dst / icon_name)
    else:
        install_dir = get_app_dir()

    exe, base_args = _resolve_launch_target(install_dir, is_frozen)
    app_ico = install_dir / "assets" / "app.ico"
    uninst_ico = install_dir / "assets" / "uninstall.ico"
    app_ico_str = str(app_ico) if app_ico.exists() else exe
    uninst_ico_str = str(uninst_ico) if uninst_ico.exists() else app_ico_str

    _report(55, "Реєстрація протоколу aimail://..." if use_uk else "Registering aimail:// protocol...")
    _register_protocol_cmd(_join_cmd(exe, base_args, '--open "%1"'), include_trust=include_trust)

    _report(
        72,
        "Створення ярликів «Пуск» і запису в «Програмах та засобах»..."
        if use_uk
        else "Creating Start Menu shortcuts & Installed Apps entry...",
    )
    uninstall_cmd = _join_cmd(exe, base_args, "--uninstall")
    quiet_uninstall_cmd = _join_cmd(exe, base_args, "--uninstall --quiet")
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, UNINSTALL_REG_KEY) as key:
        winreg.SetValueEx(key, "DisplayName", 0, winreg.REG_SZ, APP_NAME)
        winreg.SetValueEx(key, "DisplayVersion", 0, winreg.REG_SZ, __version__)
        winreg.SetValueEx(key, "Publisher", 0, winreg.REG_SZ, AUTHOR_NAME)
        winreg.SetValueEx(key, "InstallDate", 0, winreg.REG_SZ, datetime.datetime.now().strftime("%Y%m%d"))
        winreg.SetValueEx(key, "InstallLocation", 0, winreg.REG_SZ, str(install_dir))
        winreg.SetValueEx(key, "UninstallString", 0, winreg.REG_SZ, uninstall_cmd)
        winreg.SetValueEx(key, "QuietUninstallString", 0, winreg.REG_SZ, quiet_uninstall_cmd)
        winreg.SetValueEx(key, "DisplayIcon", 0, winreg.REG_SZ, app_ico_str)
        winreg.SetValueEx(key, "NoModify", 0, winreg.REG_DWORD, 1)
        winreg.SetValueEx(key, "NoRepair", 0, winreg.REG_DWORD, 1)
        winreg.SetValueEx(key, "EstimatedSize", 0, winreg.REG_DWORD, 25000)

    sm_dir = get_start_menu_dir()
    _create_shortcut(
        sm_dir / f"{APP_NAME}.lnk",
        exe,
        base_args,
        str(install_dir),
        "Запустити AI Mail Checker у треї",
        app_ico_str,
    )
    _create_shortcut(
        sm_dir / f"Налаштування {APP_NAME}.lnk",
        exe,
        f"{base_args} --settings".strip(),
        str(install_dir),
        "Відкрити налаштування AI Mail Checker",
        app_ico_str,
    )
    _create_shortcut(
        sm_dir / f"Видалити {APP_NAME}.lnk",
        exe,
        f"{base_args} --uninstall".strip(),
        str(install_dir),
        "Видалити AI Mail Checker для поточного користувача",
        uninst_ico_str,
    )

    _report(90, "Налаштування автозапуску Windows..." if use_uk else "Configuring Windows autostart...")
    if enable_autostart:
        set_windows_autostart(True, f'"{exe}" {base_args}'.strip())
    else:
        try:
            set_windows_autostart(False)
        except Exception:
            pass

    cfg_file = install_dir / "config.json"
    existing_cfg: Dict[str, Any] = copy.deepcopy(DEFAULT_CONFIG)
    skip_cfg_write = False
    cfg_existed = cfg_file.exists()
    if cfg_existed:
        try:
            with open(cfg_file, "r", encoding="utf-8") as f:
                loaded = json.load(f)
            if isinstance(loaded, dict):
                existing_cfg = _deep_merge(DEFAULT_CONFIG, loaded)
            else:
                raise ValueError("config root is not a JSON object")
        except (json.JSONDecodeError, ValueError) as exc:
            logger.warning("Corrupt config.json during install, backing up before reset: %s", exc)
            _backup_corrupt_file(cfg_file, exc)
            cfg_existed = False
        except OSError as exc:
            logger.warning("Failed to read existing config.json during install (preserving file): %s", exc)
            skip_cfg_write = True

    if not skip_cfg_write:
        existing_cfg.setdefault("schedule", {})["autostart_windows"] = bool(enable_autostart)
        if language and not cfg_existed:
            existing_cfg.setdefault("prompt", {})["language"] = str(language)

        # Auto-detect and pre-fill target_store for AI Digest if not set yet
        ol_cfg = existing_cfg.setdefault("outlook", {})
        if not str(ol_cfg.get("target_store") or "").strip():
            try:
                from .outlook import list_stores

                stores = list_stores()
                chosen = next((s["display_name"] for s in stores if s.get("is_default") and s.get("has_inbox")), "")
                if not chosen:
                    chosen = next((s["display_name"] for s in stores if s.get("is_default")), "")
                if not chosen:
                    chosen = next((s["display_name"] for s in stores if s.get("has_inbox")), "")
                if not chosen and stores:
                    chosen = str(stores[0].get("display_name") or "")
                if chosen:
                    ol_cfg["target_store"] = chosen
            except Exception as exc:
                logger.debug("Skipping auto target_store detection during install: %s", exc)

        try:
            _atomic_write_json(cfg_file, _encrypt_config_secrets(existing_cfg))
        except Exception as exc:
            logger.warning("Failed to write config.json during install: %s", exc)

    _report(
        100,
        f"{APP_NAME} v{__version__} успішно встановлено!"
        if use_uk
        else f"{APP_NAME} v{__version__} installed successfully!",
    )

    if not quiet:
        msg = (
            f"{APP_NAME} v{__version__} встановлено для поточного користувача.\n\n"
            f"Папка: {install_dir}\n"
            f"Ярлики додано в меню «Пуск», а видалення доступне у «Програмах та засобах» Windows."
        )
        ctypes.windll.user32.MessageBoxW(None, msg, APP_NAME, 0x40)

    return install_dir


def _build_uninstall_cleanup_vbs(per_user_dir: Path, keep_cfg: bool = False) -> str:
    """Build a silent UTF-16 VBScript that removes the install folder cleanly after process exit."""
    escaped_dir = str(per_user_dir).replace('"', '""')
    if keep_cfg:
        delete_body = (
            "  For Each f In fso.GetFolder(target).Files\r\n"
            '    If LCase(f.Name) <> "config.json" Then fso.DeleteFile f.Path, True\r\n'
            "  Next\r\n"
            "  For Each sf In fso.GetFolder(target).SubFolders\r\n"
            "    fso.DeleteFolder sf.Path, True\r\n"
            "  Next\r\n"
            '  If Not fso.FileExists(target & "\\AIMailChecker.exe") And fso.GetFolder(target).SubFolders.Count = 0 Then Exit For\r\n'
        )
    else:
        delete_body = (
            "  If fso.FolderExists(target) Then fso.DeleteFolder target, True\r\n"
            "  If Not fso.FolderExists(target) Then Exit For\r\n"
        )
    return (
        'Set fso = CreateObject("Scripting.FileSystemObject")\r\n'
        "WScript.Sleep 1200\r\n"
        f'target = "{escaped_dir}"\r\n'
        "For i = 1 To 30\r\n"
        "  On Error Resume Next\r\n"
        "  If fso.FolderExists(target) Then\r\n"
        f"{delete_body}"
        "  Else\r\n"
        "    Exit For\r\n"
        "  End If\r\n"
        "  On Error GoTo 0\r\n"
        "  WScript.Sleep 500\r\n"
        "Next\r\n"
        "On Error Resume Next\r\n"
        "fso.DeleteFile WScript.ScriptFullName, True\r\n"
    )


def uninstall_per_user(quiet: bool = False, keep_config: Optional[bool] = None) -> bool:
    if not quiet:
        ans = ctypes.windll.user32.MessageBoxW(
            None,
            f"Видалити {APP_NAME} для поточного користувача?\n\n"
            "Буде вимкнено автозапуск, видалено ярлики, протокол aimail:// та пункт у «Програмах».\n"
            "Ваші листи в Outlook (у т.ч. папка AI Digest) залишаться недоторканими.",
            f"Видалення {APP_NAME}",
            0x04 | 0x20,
        )
        if ans != 6:
            return False
        if keep_config is None and (get_per_user_install_dir() / "config.json").exists():
            keep_ans = ctypes.windll.user32.MessageBoxW(
                None,
                "Зберегти налаштування та API-ключі (config.json) на випадок повторного встановлення?\n\n"
                "Натисніть «Так», щоб залишити config.json, або «Ні», щоб видалити всі файли програми.",
                f"Видалення {APP_NAME}",
                0x04 | 0x20,
            )
            keep_config = (keep_ans == 6)
    keep_cfg = bool(keep_config)

    signal_running_tray_to_stop(wait_sec=1.5)
    close_other_app_windows(wait_sec=0.5)

    try:
        set_windows_autostart(False)
    except Exception:
        pass

    _delete_reg_tree(winreg.HKEY_CURRENT_USER, r"Software\Classes\aimail")
    for office_ver in ("16.0", "15.0", "14.0"):
        for prefix in (
            rf"Software\Policies\Microsoft\Office\{office_ver}\Common\Security\Trusted Protocols\All Applications\aimail:",
            rf"Software\Microsoft\Office\{office_ver}\Common\Security\Trusted Protocols\All Applications\aimail:",
        ):
            _delete_reg_tree(winreg.HKEY_CURRENT_USER, prefix)

    policies_reg_opened = False
    if is_aimail_protocol_trusted(include_hklm=False) and not quiet:
        try:
            _write_and_launch_remove_trust_reg()
            policies_reg_opened = True
        except Exception as exc:
            logger.warning("Failed to launch Policies Trusted Protocols cleanup .reg: %s", exc)

    sm_dir = get_start_menu_dir()
    if sm_dir.exists():
        shutil.rmtree(sm_dir, ignore_errors=True)

    _delete_reg_tree(winreg.HKEY_CURRENT_USER, UNINSTALL_REG_KEY)

    # Release open log file handles inside %LOCALAPPDATA%\AIMailChecker\logs before folder deletion
    try:
        logging.shutdown()
    except Exception:
        pass

    # Show completion dialog BEFORE spawning cleanup .vbs so waiting on user click never exhausts .vbs retries
    if not quiet:
        done_msg = f"{APP_NAME} успішно видалено для поточного користувача."
        if policies_reg_opened:
            done_msg += (
                "\n\nЯкщо відкрився запит Редактора реєстру для видалення ключа Office Policies — "
                "підтвердьте його («Так»)."
            )
        ctypes.windll.user32.MessageBoxW(None, done_msg, APP_NAME, 0x40)

    per_user_dir = get_per_user_install_dir()
    if per_user_dir.exists():
        vbs_path = Path(tempfile.gettempdir()) / f"aimc_cleanup_{os.getpid()}.vbs"
        vbs_code = _build_uninstall_cleanup_vbs(per_user_dir, keep_cfg=keep_cfg)
        try:
            vbs_path.write_text(vbs_code, encoding="utf-16")
            subprocess.Popen(
                ["wscript.exe", "//B", "//Nologo", str(vbs_path)],
                cwd=tempfile.gettempdir(),
                env=clean_subprocess_env(),
                stdin=subprocess.DEVNULL,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                close_fds=True,
            )
        except Exception:
            pass

    return True
