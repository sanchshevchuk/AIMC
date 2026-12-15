"""Self-updater via GitHub Releases (sanchshevchuk/AIMC).

Safely checks the latest GitHub Release, verifies SHA-256 checksum when present,
replaces only AIMailChecker.exe while keeping config.json / state.json / logs
untouched, and restarts the app automatically.
"""

from dataclasses import dataclass
import hashlib
import logging
import os
from pathlib import Path
import re
import subprocess
import sys
import tempfile
from typing import Any, Callable, Optional, Tuple
from urllib.parse import urljoin, urlparse
import webbrowser

import requests

from . import APP_NAME, EXE_ASSET_NAME, GITHUB_REPO, __version__
from .core import clean_subprocess_env, close_other_app_windows, signal_running_tray_to_stop

logger = logging.getLogger(__name__)

_VER_NUM_RE = re.compile(r"\d+")
_MIN_EXE_BYTES = 1_000_000  # Sanity floor (~1 MB) so HTML error pages never overwrite the binary
_MAX_EXE_BYTES = 150 * 1024 * 1024  # 150 MB upper cap
_TRUSTED_GITHUB_HOSTS = ("github.com", "api.github.com")
_TRUSTED_GITHUB_SUFFIXES = (".githubusercontent.com",)


@dataclass
class UpdateInfo:
    current_version: str
    latest_version: str
    has_update: bool
    release_url: str
    download_url: str = ""
    sha256_url: str = ""
    asset_name: str = EXE_ASSET_NAME
    asset_size: int = 0
    release_notes: str = ""
    published_at: str = ""


def _assert_trusted_github_url(url: str) -> None:
    parsed = urlparse((url or "").strip())
    host = (parsed.hostname or "").lower()
    if parsed.scheme != "https":
        raise RuntimeError(f"Blocked non-HTTPS update URL: {url}")
    if host not in _TRUSTED_GITHUB_HOSTS and not any(host.endswith(sfx) for sfx in _TRUSTED_GITHUB_SUFFIXES):
        raise RuntimeError(f"Blocked untrusted update host: {host or '(empty)'}")


def parse_version(raw: str) -> Tuple[int, ...]:
    core = str(raw or "").strip().lstrip("vV").split("-", 1)[0].split("+", 1)[0]
    nums = [int(x) for x in _VER_NUM_RE.findall(core)]
    return tuple(nums) if nums else (0,)


def _version_sort_key(raw: str) -> Tuple[Tuple[int, ...], int, Tuple[Any, ...]]:
    """Return a SemVer-compatible sort key where 1.0.0-rc1 < 1.0.0."""
    s = str(raw or "").strip().lstrip("vV").split("+", 1)[0]
    if "-" in s:
        core_part, pre_part = s.split("-", 1)
        is_final = 0
        pre_tokens: Tuple[Any, ...] = tuple(
            (0, int(tok)) if tok.isdigit() else (1, tok.lower())
            for tok in re.split(r"[.\-]", pre_part)
            if tok
        )
    else:
        core_part = s
        is_final = 1
        pre_tokens = ()
    nums = [int(x) for x in _VER_NUM_RE.findall(core_part)] or [0]
    return tuple(nums), is_final, pre_tokens


def is_newer_version(latest: str, current: str = __version__) -> bool:
    a_nums, a_fin, a_pre = _version_sort_key(latest)
    b_nums, b_fin, b_pre = _version_sort_key(current)
    max_len = max(len(a_nums), len(b_nums))
    a_pad = a_nums + (0,) * (max_len - len(a_nums))
    b_pad = b_nums + (0,) * (max_len - len(b_nums))
    return (a_pad, a_fin, a_pre) > (b_pad, b_fin, b_pre)


def check_for_updates(repo: str = GITHUB_REPO, timeout: int = 12) -> UpdateInfo:
    api_url = f"https://api.github.com/repos/{repo}/releases/latest"
    headers = {
        "Accept": "application/vnd.github+json",
        "User-Agent": f"AIMailChecker/{__version__}",
    }
    resp = requests.get(api_url, headers=headers, timeout=timeout)
    if resp.status_code == 404:
        return UpdateInfo(
            current_version=__version__,
            latest_version=__version__,
            has_update=False,
            release_url=f"https://github.com/{repo}/releases",
        )
    if resp.status_code == 403 and (
        resp.headers.get("X-RateLimit-Remaining") == "0" or "rate limit" in (resp.text or "").lower()
    ):
        raise RuntimeError("GitHub API rate limit exceeded (HTTP 403). Please try again later.")
    if resp.status_code != 200:
        raise RuntimeError(f"GitHub Releases HTTP {resp.status_code}")

    data = resp.json()
    tag = str(data.get("tag_name") or "").strip()
    latest = tag.lstrip("vV") or __version__
    release_url = str(data.get("html_url") or f"https://github.com/{repo}/releases")
    notes = str(data.get("body") or "").strip()
    published_at = str(data.get("published_at") or "").strip()

    download_url = ""
    sha256_url = ""
    asset_name = EXE_ASSET_NAME
    asset_size = 0
    sha_candidates = []

    for asset in data.get("assets") or []:
        name = str(asset.get("name") or "").strip()
        dl = str(asset.get("browser_download_url") or "").strip()
        low = name.lower()
        if not name or not dl:
            continue
        if low == EXE_ASSET_NAME.lower() or (not download_url and low.endswith(".exe")):
            download_url = dl
            asset_name = name
            asset_size = int(asset.get("size") or 0)
        elif low.endswith(".sha256") or "sha256" in low:
            sha_candidates.append((low, dl))

    expected_sha_name = f"{asset_name.lower()}.sha256"
    for low, dl in sha_candidates:
        if low == expected_sha_name:
            sha256_url = dl
            break
    if not sha256_url:
        for low, dl in sha_candidates:
            if low.endswith(".sha256") and Path(asset_name).stem.lower() in low:
                sha256_url = dl
                break
    if not sha256_url and sha_candidates:
        sha256_url = next((dl for low, dl in sha_candidates if "sha256sum" in low), sha_candidates[0][1])

    return UpdateInfo(
        current_version=__version__,
        latest_version=latest,
        has_update=is_newer_version(latest, __version__),
        release_url=release_url,
        download_url=download_url,
        sha256_url=sha256_url,
        asset_name=asset_name,
        asset_size=asset_size,
        release_notes=notes,
        published_at=published_at,
    )


def _parse_sha256_for_asset(text: str, asset_name: str = EXE_ASSET_NAME) -> str:
    """Parse a .sha256 / SHA256SUMS file strictly matching asset_name (fail-closed on ambiguity)."""
    target = Path(asset_name or EXE_ASSET_NAME).name.lower()
    named_hashes = []
    bare_hashes = []

    for raw_line in (text or "").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#"):
            continue
        # GNU coreutils / CertUtil / standard format: "<64-hex>  [*]<filename>"
        m_gnu = re.match(r"^([0-9a-fA-F]{64})\s+\*?(.+)$", line)
        if m_gnu:
            fname = Path(m_gnu.group(2).strip().strip('"')).name.lower()
            named_hashes.append((m_gnu.group(1).lower(), fname))
            continue
        # BSD format: "SHA256 (<filename>) = <64-hex>"
        m_bsd = re.match(r"^SHA256\s*\((.+?)\)\s*=\s*([0-9a-fA-F]{64})$", line, re.IGNORECASE)
        if m_bsd:
            fname = Path(m_bsd.group(1).strip().strip('"')).name.lower()
            named_hashes.append((m_bsd.group(2).lower(), fname))
            continue
        if re.fullmatch(r"[0-9a-fA-F]{64}", line):
            bare_hashes.append(line.lower())

    for digest, fname in named_hashes:
        if fname == target:
            return digest
    if not named_hashes and len(bare_hashes) == 1:
        return bare_hashes[0]
    raise RuntimeError(
        f"Invalid or mismatched SHA-256 checksum for '{asset_name}' in release asset — update aborted."
    )


def _get_trusted_github(
    url: str,
    *,
    stream: bool = False,
    timeout: int = 15,
    max_redirects: int = 5,
) -> requests.Response:
    """GET a trusted GitHub URL, validating every redirect target before following it."""
    current = url
    headers = {"User-Agent": f"AIMailChecker/{__version__}"}
    for _ in range(max_redirects + 1):
        _assert_trusted_github_url(current)
        resp = requests.get(
            current,
            headers=headers,
            stream=stream,
            timeout=timeout,
            allow_redirects=False,
        )
        status = getattr(resp, "status_code", 0)
        resp_headers = getattr(resp, "headers", None) or {}
        location = resp_headers.get("Location") or resp_headers.get("location")
        if status in (301, 302, 303, 307, 308) and location:
            next_url = urljoin(current, str(location))
            try:
                resp.close()
            except Exception:
                pass
            _assert_trusted_github_url(next_url)
            current = next_url
            continue
        if getattr(resp, "url", ""):
            _assert_trusted_github_url(resp.url)
        return resp
    raise RuntimeError("Too many redirects while downloading update.")


def _fetch_expected_sha256(sha256_url: str, asset_name: str = EXE_ASSET_NAME, timeout: int = 15) -> str:
    if not sha256_url:
        raise RuntimeError("Release is missing a SHA-256 checksum asset — update aborted.")
    resp = _get_trusted_github(sha256_url, stream=False, timeout=timeout)
    if resp.status_code != 200:
        raise RuntimeError(f"Failed to download SHA-256 checksum (HTTP {resp.status_code}) — update aborted.")
    return _parse_sha256_for_asset(resp.text, asset_name=asset_name)


def _download_binary(
    url: str,
    dest_path: Path,
    progress_cb: Optional[Callable[[int, int], None]] = None,
    timeout: int = 120,
) -> Tuple[str, int]:
    hasher = hashlib.sha256()
    with _get_trusted_github(url, stream=True, timeout=timeout) as resp:
        if resp.status_code != 200:
            raise RuntimeError(f"Download failed (HTTP {resp.status_code})")
        total = int(resp.headers.get("Content-Length") or 0)
        if total > _MAX_EXE_BYTES:
            raise RuntimeError(f"Update binary exceeds maximum allowed size ({total} bytes).")
        done = 0
        with open(dest_path, "wb") as f:
            for chunk in resp.iter_content(chunk_size=65536):
                if not chunk:
                    continue
                done += len(chunk)
                if done > _MAX_EXE_BYTES:
                    raise RuntimeError("Update download exceeded maximum allowed size limit.")
                f.write(chunk)
                hasher.update(chunk)
                if progress_cb is not None:
                    progress_cb(done, total)
    return hasher.hexdigest().lower(), done


def _validate_exe(
    path: Path,
    expected_sha256: Optional[str],
    actual_sha256: str,
    expected_size: int = 0,
    actual_size: Optional[int] = None,
) -> None:
    if not path.exists():
        raise RuntimeError("Завантажений файл не знайдено.")
    file_size = path.stat().st_size
    if file_size < _MIN_EXE_BYTES or file_size > _MAX_EXE_BYTES:
        raise RuntimeError("Завантажений файл пошкоджений або має некоректний розмір.")
    if expected_size > 0 and file_size != expected_size:
        raise RuntimeError(f"Розмір завантаженого файлу не збігається ({file_size} != {expected_size}).")
    if actual_size is not None and actual_size != file_size:
        raise RuntimeError("Помилка запису файлу оновлення на диск.")
    with open(path, "rb") as f:
        magic = f.read(2)
    if magic != b"MZ":
        raise RuntimeError("Завантажений файл не є виконуваним файлом Windows (.exe).")
    if not expected_sha256 or not re.fullmatch(r"[0-9a-f]{64}", expected_sha256.lower()):
        raise RuntimeError("Відсутня валідна контрольна сума SHA-256 — оновлення скасовано.")
    if actual_sha256.lower() != expected_sha256.lower():
        raise RuntimeError("Контрольна сума SHA-256 не збігається — оновлення скасовано.")


def _build_swap_vbs(staged_exe: Path, current_exe: Path, reopen_settings: bool = False) -> str:
    """Build a rollback-safe UTF-16 VBScript helper that swaps dst -> dst.old -> src -> dst."""
    src_vbs = str(staged_exe).replace('"', '""')
    dst_vbs = str(current_exe).replace('"', '""')
    bak_vbs = str(current_exe.with_name(current_exe.name + ".old")).replace('"', '""')
    reopen_vbs = (
        '  WScript.Sleep 600\r\n'
        '  sh.Run """" & dst & """ --settings", 1, False\r\n'
        if reopen_settings
        else ""
    )
    return (
        'Set fso = CreateObject("Scripting.FileSystemObject")\r\n'
        'Set sh = CreateObject("WScript.Shell")\r\n'
        f'src = "{src_vbs}"\r\n'
        f'dst = "{dst_vbs}"\r\n'
        f'bak = "{bak_vbs}"\r\n'
        "WScript.Sleep 2000\r\n"
        "swapped = False\r\n"
        "For i = 1 To 40\r\n"
        "  On Error Resume Next\r\n"
        "  Err.Clear\r\n"
        "  If fso.FileExists(bak) Then fso.DeleteFile bak, True\r\n"
        "  Err.Clear\r\n"
        "  moved_old = False\r\n"
        "  If fso.FileExists(dst) Then\r\n"
        "    fso.MoveFile dst, bak\r\n"
        "    If Err.Number = 0 Then moved_old = True\r\n"
        "  End If\r\n"
        "  If Err.Number = 0 Then\r\n"
        "    fso.MoveFile src, dst\r\n"
        "    If Err.Number = 0 Then\r\n"
        "      swapped = True\r\n"
        "      If fso.FileExists(bak) Then fso.DeleteFile bak, True\r\n"
        "      Exit For\r\n"
        "    ElseIf moved_old And fso.FileExists(bak) Then\r\n"
        "      Err.Clear\r\n"
        "      fso.MoveFile bak, dst\r\n"
        "    End If\r\n"
        "  End If\r\n"
        "  On Error GoTo 0\r\n"
        "  WScript.Sleep 500\r\n"
        "Next\r\n"
        "On Error Resume Next\r\n"
        'Set pEnv = sh.Environment("Process")\r\n'
        'pEnv.Remove("_PYI_APPLICATION_HOME_DIR")\r\n'
        'pEnv.Remove("_PYI_ARCHIVE_FILE")\r\n'
        'pEnv.Remove("_PYI_PARENT_PROCESS_LEVEL")\r\n'
        'pEnv.Remove("_PYI_SPLASH_IPC")\r\n'
        'pEnv.Remove("_MEIPASS2")\r\n'
        "On Error GoTo 0\r\n"
        "If swapped Then\r\n"
        '  sh.CurrentDirectory = fso.GetParentFolderName(dst)\r\n'
        '  sh.Run """" & dst & """ --just-updated", 0, False\r\n'
        f"{reopen_vbs}"
        "Else\r\n"
        "  On Error Resume Next\r\n"
        "  If fso.FileExists(src) Then fso.DeleteFile src, True\r\n"
        "  If fso.FileExists(dst) Then\r\n"
        '    sh.CurrentDirectory = fso.GetParentFolderName(dst)\r\n'
        '    sh.Run """" & dst & """", 0, False\r\n'
        "  End If\r\n"
        "  On Error GoTo 0\r\n"
        "End If\r\n"
        "On Error Resume Next\r\n"
        "fso.DeleteFile WScript.ScriptFullName, True\r\n"
    )


def download_and_launch_update(
    info: UpdateInfo,
    progress_cb: Optional[Callable[[int, int], None]] = None,
    reopen_settings: bool = False,
) -> Tuple[bool, str]:
    """Download the new AIMailChecker.exe and spawn a clean swap-and-restart helper.

    When running from Python source (not frozen .exe), opens the GitHub Release
    page instead of touching the developer's working tree.
    """
    if not getattr(sys, "frozen", False):
        if info.release_url:
            _assert_trusted_github_url(info.release_url)
            webbrowser.open(info.release_url)
        return (
            False,
            f"Програму запущено з вихідного коду.\n\n"
            f"Відкрито сторінку релізу v{info.latest_version} на GitHub.\n"
            f"Для оновлення з репозиторію виконайте: git pull",
        )

    if not info.download_url:
        if info.release_url:
            _assert_trusted_github_url(info.release_url)
            webbrowser.open(info.release_url)
        return (
            False,
            f"У релізі v{info.latest_version} ще не прикріплено файл {EXE_ASSET_NAME}. "
            f"Відкрито сторінку релізу на GitHub.",
        )

    current_exe = Path(sys.executable).resolve()
    staged_exe = current_exe.with_name(current_exe.name + ".new")

    expected_sha = _fetch_expected_sha256(info.sha256_url, asset_name=info.asset_name)
    try:
        actual_sha, actual_size = _download_binary(info.download_url, staged_exe, progress_cb=progress_cb)
        _validate_exe(staged_exe, expected_sha, actual_sha, expected_size=info.asset_size, actual_size=actual_size)
    except Exception:
        try:
            if staged_exe.exists():
                staged_exe.unlink()
        except Exception:
            pass
        raise

    # Stop background tray and any other AIMailChecker windows cleanly before swapping the executable
    signal_running_tray_to_stop(wait_sec=0.8)
    close_other_app_windows(wait_sec=0.4)

    # Use native Windows GUI host (wscript.exe + .vbs): zero console/Terminal flash,
    # rollback-safe swap (dst -> dst.old -> src -> dst), cleans PyInstaller 6 _PYI_* vars.
    pid = os.getpid()
    helper_path = Path(tempfile.gettempdir()) / f"aimc_update_{pid}.vbs"
    vbs_script = _build_swap_vbs(staged_exe, current_exe, reopen_settings=reopen_settings)
    helper_path.write_text(vbs_script, encoding="utf-16")

    subprocess.Popen(
        ["wscript.exe", "//B", "//Nologo", str(helper_path)],
        cwd=tempfile.gettempdir(),
        env=clean_subprocess_env(),
        stdin=subprocess.DEVNULL,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        close_fds=True,
    )
    logger.info("Staged update v%s -> %s; silent wscript helper launched.", info.latest_version, current_exe)
    return (
        True,
        f"{APP_NAME} оновлюється до v{info.latest_version} і зараз перезапуститься.\n"
        f"Усі ваші налаштування (API-ключ, скриньки, розклад) збережено.",
    )
