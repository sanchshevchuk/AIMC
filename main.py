import argparse
import ctypes
import logging
import sys
from logging.handlers import RotatingFileHandler
from urllib.parse import urlparse

from src import APP_NAME, __version__
from src.ai import run_check, test_connection
from src.core import (
    get_log_dir,
    get_per_user_install_dir,
    install_per_user,
    is_running_from_uninstalled_exe,
    load_config,
    register_url_protocol,
    resolve_email_link,
    uninstall_per_user,
)
from src.outlook import list_stores, open_email_in_outlook


def setup_logging(verbose: bool = False) -> None:
    if is_running_from_uninstalled_exe():
        log_dir = get_per_user_install_dir() / "logs"
        log_dir.mkdir(parents=True, exist_ok=True)
        log_file = log_dir / "ai_mail_checker.log"
    else:
        log_file = get_log_dir() / "ai_mail_checker.log"
    handlers = [
        RotatingFileHandler(log_file, maxBytes=2 * 1024 * 1024, backupCount=3, encoding="utf-8")
    ]
    if verbose or not getattr(sys, "frozen", False):
        handlers.append(logging.StreamHandler(sys.stdout))

    logging.basicConfig(
        level=logging.DEBUG if verbose else logging.INFO,
        format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
        handlers=handlers,
    )


def _show_error_box(message: str) -> None:
    try:
        ctypes.windll.user32.MessageBoxW(None, message, APP_NAME, 0x10)
    except Exception:
        print(message, file=sys.stderr)


def _handle_open_url(raw_url: str) -> int:
    token = urlparse(raw_url.strip()).path.strip("/").split("/")[-1]
    if not token:
        _show_error_box(f"Некоректне посилання: {raw_url}")
        return 1
    resolved = resolve_email_link(token)
    if not resolved:
        _show_error_box("Посилання на лист застаріло або не знайдено.")
        return 1
    entry_id, store_id = resolved
    try:
        open_email_in_outlook(entry_id, store_id)
        return 0
    except Exception as exc:
        logging.exception("Failed to open email via aimail:// link")
        _show_error_box(f"Не вдалося відкрити лист в Outlook:\n{exc}")
        return 1


def main() -> int:
    parser = argparse.ArgumentParser(description=f"{APP_NAME} v{__version__}")
    parser.add_argument("--settings", action="store_true", help="Open settings UI")
    parser.add_argument("--check-now", action="store_true", help="Run one check immediately")
    parser.add_argument("--all", action="store_true", help="Include already seen emails within window")
    parser.add_argument("--offline-preview", action="store_true", help="Generate preview without AI API")
    parser.add_argument("--open", dest="open_url", help="Open Outlook email from aimail:// URL")
    parser.add_argument("--install", action="store_true", help="Install per-user (no admin)")
    parser.add_argument("--uninstall", action="store_true", help="Uninstall for current user")
    parser.add_argument("--quiet", action="store_true", help="Suppress confirmation dialogs")
    parser.add_argument("--register-protocol", action="store_true", help="Register aimail:// protocol")
    parser.add_argument("--list-stores", action="store_true", help="List Outlook stores")
    parser.add_argument("--test-ai", action="store_true", help="Test AI connection")
    parser.add_argument("--check-update", action="store_true", help="Check GitHub Releases for a newer version")
    parser.add_argument("--just-updated", action="store_true", help=argparse.SUPPRESS)
    parser.add_argument("--verbose", action="store_true", help="Enable debug logging")
    args = parser.parse_args()

    setup_logging(verbose=args.verbose)

    if args.open_url:
        return _handle_open_url(args.open_url)

    if args.install:
        if args.quiet:
            install_per_user(enable_autostart=True, quiet=True)
            return 0
        from src.ui import run_installer_wizard

        return 0 if run_installer_wizard() else 1

    if args.uninstall:
        return 0 if uninstall_per_user(quiet=args.quiet) else 1

    if args.register_protocol:
        register_url_protocol()
        print("Протокол aimail:// успішно зареєстровано.")
        return 0

    if args.list_stores:
        for idx, s in enumerate(list_stores(), start=1):
            mark = " [DEFAULT]" if s["is_default"] else ""
            print(f"{idx}. {s['display_name']} — Inbox items: {s['inbox_count']}{mark}")
        return 0

    if args.test_ai:
        ok, msg = test_connection(load_config())
        print(msg)
        return 0 if ok else 1

    if args.check_update:
        from src.updater import check_for_updates

        info = check_for_updates()
        if info.has_update:
            print(f"Update available: v{info.current_version} -> v{info.latest_version} ({info.release_url})")
        else:
            print(f"Up to date: v{info.current_version}")
        return 0

    if args.settings:
        from src.ui import open_settings_window

        open_settings_window()
        return 0

    if args.check_now:
        res = run_check(ignore_seen=args.all, offline_preview=args.offline_preview, skip_if_empty=False)
        print(res.get("message", "Done"))
        return 0 if res.get("ok") else 1

    # If user double-clicked a downloaded AIMailChecker.exe outside the install folder, launch the Installer Wizard
    if is_running_from_uninstalled_exe() and not args.just_updated:
        from src.ui import run_installer_wizard

        return 0 if run_installer_wizard() else 1

    from src.ui import TrayMonitor

    TrayMonitor(just_updated=args.just_updated).run()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
