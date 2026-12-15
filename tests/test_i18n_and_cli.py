import unittest
from unittest.mock import patch

import main as app_main
from src.i18n import DIGEST_LOCALES, LANGUAGE_CHOICES, URGENT_SUBJ_RE, format_digest_trigger
from src.outlook import build_digest_email
from src.ui_i18n import UI_STRINGS


class TestI18nAndCLI(unittest.TestCase):
    def test_ui_and_digest_catalog_parity(self) -> None:
        codes = [code for code, _ in LANGUAGE_CHOICES]
        self.assertEqual(set(codes), set(UI_STRINGS.keys()))
        self.assertEqual(set(codes), set(DIGEST_LOCALES.keys()))

        en_ui = set(UI_STRINGS["en"].keys())
        en_dig = set(DIGEST_LOCALES["en"].keys())
        for code in codes:
            self.assertEqual(set(UI_STRINGS[code].keys()), en_ui, f"UI_STRINGS mismatch in {code}")
            self.assertEqual(set(DIGEST_LOCALES[code].keys()), en_dig, f"DIGEST_LOCALES mismatch in {code}")
            # Urgent subject label for every language must match tray regex
            urgent_lbl = DIGEST_LOCALES[code]["subj_urgent"]
            self.assertIsNotNone(
                URGENT_SUBJ_RE.search(f"[AI Digest] 13.12 — {urgent_lbl}: 1"),
                f"URGENT_SUBJ_RE did not match {code}: {urgent_lbl}",
            )

    def test_open_url_token_validation(self) -> None:
        errors = []
        with (
            patch.object(app_main, "_show_error_box", side_effect=errors.append),
            patch.object(app_main, "_current_lang", return_value="en"),
            patch.object(app_main, "resolve_email_link", return_value=("EID", "SID")) as mock_resolve,
            patch.object(app_main, "open_email_in_outlook") as mock_open,
        ):
            for bad_url in (
                "aimail://open/../../etc/passwd",
                "aimail://open/short",
                "aimail://open/ZZZZZZZZZZZZ",
                "http://open/0123456789ab",
                "aimail://open/0123456789ab;calc.exe",
            ):
                rc = app_main._handle_open_url(bad_url)
                self.assertEqual(rc, 1, f"Should reject {bad_url}")
            mock_resolve.assert_not_called()

            # Valid 12-char lowercase hex token succeeds
            rc_ok = app_main._handle_open_url("aimail://open/0123456789ab")
            self.assertEqual(rc_ok, 0)
            mock_resolve.assert_called_once_with("0123456789ab")
            mock_open.assert_called_once_with("EID", "SID")

    def test_cli_flags_validation(self) -> None:
        with patch("sys.argv", ["main.py", "--all"]):
            with self.assertRaises(SystemExit) as ctx:
                app_main.main()
            self.assertEqual(ctx.exception.code, 2)

    def test_cli_wizard_flag_dispatches(self) -> None:
        with (
            patch("sys.argv", ["main.py", "--wizard"]),
            patch.object(app_main, "setup_logging"),
            patch.object(app_main, "cleanup_stale_update_backups"),
            patch("src.ui.open_setup_wizard") as mock_wizard,
        ):
            rc = app_main.main()
            self.assertEqual(rc, 0)
            mock_wizard.assert_called_once()

    def test_cli_feedback_flag_dispatches(self) -> None:
        with (
            patch("sys.argv", ["main.py", "--feedback"]),
            patch.object(app_main, "setup_logging"),
            patch.object(app_main, "cleanup_stale_update_backups"),
            patch("src.ui.open_feedback_window") as mock_fb,
        ):
            rc = app_main.main()
            self.assertEqual(rc, 0)
            mock_fb.assert_called_once()

    def test_digest_subject_includes_localized_trigger_mode(self) -> None:
        self.assertEqual(format_digest_trigger("Старт Outlook", "uk"), "Старт Outlook")
        self.assertEqual(format_digest_trigger("outlook_start", "en"), "On Startup")
        self.assertEqual(format_digest_trigger("Розклад 09:00", "uk"), "Розклад 09:00")
        self.assertEqual(format_digest_trigger("schedule_13:00", "en"), "Schedule 13:00")
        self.assertEqual(format_digest_trigger("Усі за період", "uk"), "Вручну")
        self.assertEqual(format_digest_trigger("Трей: нові", "en"), "Manual")
        self.assertEqual(format_digest_trigger("", "uk"), "")

        analysis = {"urgent": [{"subject": "A"}], "invoices": [], "important": [], "fyi": []}
        stats = {"collected": 1, "store_names": ["work@example.com"]}
        subj_uk, _ = build_digest_email(analysis, stats, "gemini", 24, lang="uk", trigger_label="Розклад 09:00")
        self.assertTrue(subj_uk.startswith("[AI Digest]"))
        self.assertIn("(Розклад 09:00)", subj_uk)
        self.assertIsNotNone(URGENT_SUBJ_RE.search(subj_uk))

        subj_en, _ = build_digest_email(analysis, stats, "gemini", 24, lang="en", trigger_label="Старт Outlook")
        self.assertIn("(On Startup)", subj_en)

        subj_man, _ = build_digest_email(analysis, stats, "gemini", 24, lang="uk", trigger_label="Нові листи")
        self.assertIn("(Вручну)", subj_man)


if __name__ == "__main__":
    unittest.main()
