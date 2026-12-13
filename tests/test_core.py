import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from src import core


class TestCoreStorageAndSecurity(unittest.TestCase):
    def test_atomic_config_save_dpapi_and_corrupt_backup(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            cfg_path = tmp_dir / "config.json"
            with patch.object(core, "get_config_path", return_value=cfg_path):
                cfg = core.load_config()
                cfg["providers"]["gemini"]["api_key"] = "AIzaSyTestSecretKey1234567890"
                cfg["providers"]["openai_compatible"]["api_key"] = "ollama"
                core.save_config(cfg)

                # In-memory dict must stay plaintext
                self.assertEqual(cfg["providers"]["gemini"]["api_key"], "AIzaSyTestSecretKey1234567890")

                # On disk on Windows, cloud API key must be DPAPI-encrypted; ollama stays plain
                raw_disk = json.loads(cfg_path.read_text(encoding="utf-8"))
                if sys.platform == "win32":
                    self.assertTrue(raw_disk["providers"]["gemini"]["api_key"].startswith("dpapi:"))
                self.assertEqual(raw_disk["providers"]["openai_compatible"]["api_key"], "ollama")

                # Loading back transparently decrypts to plaintext
                loaded = core.load_config()
                self.assertEqual(loaded["providers"]["gemini"]["api_key"], "AIzaSyTestSecretKey1234567890")

                # Legacy plaintext config still loads cleanly
                raw_disk["providers"]["gemini"]["api_key"] = "AIzaSyLegacyPlaintextKey123456"
                cfg_path.write_text(json.dumps(raw_disk), encoding="utf-8")
                legacy = core.load_config()
                self.assertEqual(legacy["providers"]["gemini"]["api_key"], "AIzaSyLegacyPlaintextKey123456")

                # Corrupt JSON is backed up to .corrupt.* rather than silently forgotten
                cfg_path.write_text("{broken json!!!", encoding="utf-8")
                fallback = core.load_config()
                self.assertEqual(fallback["provider"], "gemini")
                backups = list(tmp_dir.glob("config.json.corrupt.*"))
                self.assertEqual(len(backups), 1)
                self.assertEqual(backups[0].read_text(encoding="utf-8"), "{broken json!!!")

    def test_atomic_state_save_and_corrupt_backup(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            st_path = tmp_dir / "state.json"
            with patch.object(core, "get_state_path", return_value=st_path):
                st = core.load_state()
                url = core.register_email_link(st, "ENTRY123", "STORE1")
                self.assertTrue(url.startswith("aimail://open/"))
                core.save_state(st)

                token = url.rsplit("/", 1)[-1]
                self.assertEqual(core.resolve_email_link(token), ("ENTRY123", "STORE1"))

                st_path.write_text("[not-a-dict]", encoding="utf-8")
                recovered = core.load_state()
                self.assertIsInstance(recovered, dict)
                self.assertEqual(len(list(tmp_dir.glob("state.json.corrupt.*"))), 1)

    def test_redact_sensitive_text(self) -> None:
        sample = (
            "Invoice #2026-00412 for 15,400.00 UAH due 20.12.2026.\n"
            "Card: 4532 0151 1283 0366\n"
            "Tracking: 1234567890123456\n"
            "IBAN: UA213223130000026007233566001\n"
            "Password: SuperSecret!42\n"
            "Пароль: MyPass99\n"
            "Your verification code: 482910\n"
            "Код підтвердження: 7391\n"
        )
        redacted = core.redact_sensitive_text(sample)
        self.assertIn("Invoice #2026-00412", redacted)
        self.assertIn("15,400.00 UAH", redacted)
        self.assertIn("20.12.2026", redacted)
        # Non-Luhn tracking number must not be mangled
        self.assertIn("1234567890123456", redacted)
        # Sensitive fields must be redacted
        self.assertNotIn("4532 0151 1283 0366", redacted)
        self.assertIn("[REDACTED-CARD]", redacted)
        self.assertNotIn("UA213223130000026007233566001", redacted)
        self.assertIn("[REDACTED-IBAN]", redacted)
        self.assertNotIn("SuperSecret!42", redacted)
        self.assertNotIn("MyPass99", redacted)
        self.assertNotIn("482910", redacted)
        self.assertNotIn("7391", redacted)
        self.assertIn("[REDACTED-OTP]", redacted)

    @unittest.skipUnless(sys.platform == "win32", "Windows-only Win32 mutex test")
    def test_win32_mutex_lifecycle(self) -> None:
        name = "Local\\AIMailCheckerUnitTestMutex_v070"
        h1 = core.try_acquire_mutex(name)
        self.assertIsNotNone(h1)
        try:
            h2 = core.try_acquire_mutex(name)
            self.assertIsNone(h2)
        finally:
            core.release_handle(h1)
        h3 = core.try_acquire_mutex(name)
        self.assertIsNotNone(h3)
        core.release_handle(h3)


if __name__ == "__main__":
    unittest.main()
