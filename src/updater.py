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
from typing import Callable, Optional, Tuple
import webbrowser

import requests

from . import APP_NAME, EXE_ASSET_NAME, GITHUB_REPO, __version__
from .core import get_app_dir, signal_running_tray_to_stop

logger = logging.getLogger(__name__)

_VER_NUM_RE = re.compile(r"\d+")
_MIN_EXE_BYTES = 1_000_000  # Sanity floor (~1 MB) so HTML error pages never overwrite the binary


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


def parse_version(raw: str) -> Tuple[int, ...]:
    nums = [int(x) for x in _VER_NUM_RE.findall(str(raw or ""))]
    return tuple(nums) if nums else (0,)


def is_newer_version(latest: str, current: str = __version__) -> bool:
    a = list(parse_version(latest))
    b = list(parse_version(current))
    max_len = max(len(a), len(b))
    a.extend([0] * (max_len - len(a)))
    b.extend([0] * (max_len - len(b)))
    return tuple(a) > tuple(b)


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
            sha256_url = dl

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


def _fetch_expected_sha256(sha256_url: str, timeout: int = 15) -> Optional[str]:
    if not sha256_url:
        return None
    resp = requests.get(
        sha256_url,
        headers={"User-Agent": f"AIMailChecker/{__version__}"},
        timeout=timeout,
    )
    if resp.status_code != 200:
        return None
    m = re.search(r"\b([0-9a-fA-F]{64})\b", resp.text)
    return m.group(1).lower() if m else None


def _download_binary(
    url: str,
    dest_path: Path,
    progress_cb: Optional[Callable[[int, int], None]] = None,
    timeout: int = 120,
) -> str:
    hasher = hashlib.sha256()
    with requests.get(
        url,
        headers={"User-Agent": f"AIMailChecker/{__version__}"},
        stream=True,
        timeout=timeout,
    ) as resp:
        if resp.status_code != 200:
            raise RuntimeError(f"Download failed (HTTP {resp.status_code})")
        total = int(resp.headers.get("Content-Length") or 0)
        done = 0
        with open(dest_path, "wb") as f:
            for chunk in resp.iter_content(chunk_size=65536):
                if not chunk:
                    continue
                f.write(chunk)
                hasher.update(chunk)
                done += len(chunk)
                if progress_cb is not None:
                    progress_cb(done, total)
    return hasher.hexdigest().lower()


def _validate_exe(path: Path, expected_sha256: Optional[str], actual_sha256: str) -> None:
    if not path.exists() or path.stat().st_size < _MIN_EXE_BYTES:
        raise RuntimeError("Завантажений файл пошкоджений або замалий.")
    with open(path, "rb") as f:
        magic = f.read(2)
    if magic != b"MZ":
        raise RuntimeError("Завантажений файл не є виконуваним файлом Windows (.exe).")
    if expected_sha256 and actual_sha256 != expected_sha256:
        raise RuntimeError("Контрольна сума SHA-256 не збігається — оновлення скасовано.")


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
            webbrowser.open(info.release_url)
        return (
            False,
            f"Програму запущено з вихідного коду.\n\n"
            f"Відкрито сторінку релізу v{info.latest_version} на GitHub.\n"
            f"Для оновлення з репозиторію виконайте: git pull",
        )

    if not info.download_url:
        if info.release_url:
            webbrowser.open(info.release_url)
        return (
            False,
            f"У релізі v{info.latest_version} ще не прикріплено файл {EXE_ASSET_NAME}. "
            f"Відкрито сторінку релізу на GitHub.",
        )

    current_exe = Path(sys.executable).resolve()
    staged_exe = current_exe.with_name(current_exe.name + ".new")

    expected_sha = _fetch_expected_sha256(info.sha256_url)
    try:
        actual_sha = _download_binary(info.download_url, staged_exe, progress_cb=progress_cb)
        _validate_exe(staged_exe, expected_sha, actual_sha)
    except Exception:
        try:
            if staged_exe.exists():
                staged_exe.unlink()
        except Exception:
            pass
        raise

    # Stop background tray cleanly before swapping the executable
    signal_running_tray_to_stop(wait_sec=1.0)

    # Create a tiny self-deleting Windows helper script to swap .exe and relaunch silently
    # config.json, state.json, and logs/ remain completely untouched!
    pid = os.getpid()
    helper_path = Path(tempfile.gettempdir()) / f"aimc_update_{pid}.cmd"
    reopen_line = f'start "" "{current_exe}" --settings\r\n' if reopen_settings else ""
    script = (
        "@echo off\r\n"
        "setlocal\r\n"
        f'set "SRC={staged_exe}"\r\n'
        f'set "DST={current_exe}"\r\n'
        "for /L %%i in (1,1,30) do (\r\n"
        '  move /Y "%SRC%" "%DST%" >nul 2>&1\r\n'
        "  if not errorlevel 1 goto :launched\r\n"
        "  ping 127.0.0.1 -n 2 >nul 2>&1\r\n"
        ")\r\n"
        "goto :cleanup\r\n"
        ":launched\r\n"
        f'start "" "{current_exe}" --just-updated\r\n'
        f"{reopen_line}"
        ":cleanup\r\n"
        'del /F /Q "%~f0" >nul 2>&1\r\n'
    )
    helper_path.write_text(script, encoding="utf-8")

    si = subprocess.STARTUPINFO()
    si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
    si.wShowWindow = 0  # SW_HIDE
    subprocess.Popen(
        ["cmd.exe", "/c", str(helper_path)],
        cwd=str(get_app_dir()),
        startupinfo=si,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        stdin=subprocess.DEVNULL,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        close_fds=True,
    )
    logger.info("Staged update v%s -> %s; helper launched.", info.latest_version, current_exe)
    return (
        True,
        f"{APP_NAME} оновлюється до v{info.latest_version} і зараз перезапуститься.\n"
        f"Усі ваші налаштування (API-ключ, скриньки, розклад) збережено.",
    )
