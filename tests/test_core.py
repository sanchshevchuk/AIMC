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

    def test_needs_first_run_wizard_logic(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            st_path = Path(tmp) / "state.json"
            with patch.object(core, "get_state_path", return_value=st_path):
                fresh = core.copy.deepcopy(core.DEFAULT_CONFIG)
                self.assertTrue(core.needs_first_run_wizard(fresh))

                # Completed flag disables wizard even if user skipped AI setup
                completed = core.copy.deepcopy(core.DEFAULT_CONFIG)
                completed["setup_completed"] = True
                self.assertFalse(core.needs_first_run_wizard(completed))

                # Existing upgraded user with cloud API key must NOT be forced into wizard
                upgraded = core.copy.deepcopy(core.DEFAULT_CONFIG)
                upgraded["providers"]["gemini"]["api_key"] = "AIzaSyExistingUserKey123456"
                self.assertFalse(core.needs_first_run_wizard(upgraded))

                # Local Ollama user must NOT be forced into wizard
                ollama = core.copy.deepcopy(core.DEFAULT_CONFIG)
                ollama["provider"] = "openai_compatible"
                self.assertFalse(core.needs_first_run_wizard(ollama))

                # Existing install with prior run timestamp in state.json
                st_path.write_text(json.dumps({"last_run_ts": 1700000000.0}), encoding="utf-8")
                self.assertFalse(core.needs_first_run_wizard(fresh))

    def test_uninstall_cleanup_vbs_variants(self) -> None:
        target = Path(r"C:\Users\Test\AppData\Local\AIMailChecker")
        full_vbs = core._build_uninstall_cleanup_vbs(target, keep_cfg=False)
        self.assertIn("fso.DeleteFolder target, True", full_vbs)
        self.assertIn("For i = 1 To 30", full_vbs)
        self.assertIn("WScript.ScriptFullName", full_vbs)

        keep_vbs = core._build_uninstall_cleanup_vbs(target, keep_cfg=True)
        self.assertIn('LCase(f.Name) <> "config.json"', keep_vbs)
        self.assertIn("fso.DeleteFolder sf.Path, True", keep_vbs)
        self.assertIn("SubFolders.Count = 0", keep_vbs)

    def test_uninstall_shows_dialog_before_vbs_and_cleans_policies(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            inst_dir = Path(tmp) / "AIMailChecker"
            inst_dir.mkdir()
            (inst_dir / "AIMailChecker.exe").write_bytes(b"MZ")
            sm_dir = Path(tmp) / "StartMenu"
            sm_dir.mkdir()

            events = []

            def fake_msgbox(_hwnd, text, _title, _flags):
                events.append(("msgbox", str(text)))
                return 6  # IDYES

            def fake_popen(cmd, **_kwargs):
                events.append(("popen", list(cmd)))

            with (
                patch.object(core, "get_per_user_install_dir", return_value=inst_dir),
                patch.object(core, "get_start_menu_dir", return_value=sm_dir),
                patch.object(core, "signal_running_tray_to_stop"),
                patch.object(core, "close_other_app_windows", side_effect=lambda **_kw: events.append(("close_win", None)) or 1),
                patch.object(core, "set_windows_autostart"),
                patch.object(core, "_delete_reg_tree"),
                patch.object(core, "is_aimail_protocol_trusted", return_value=True),
                patch.object(
                    core,
                    "_write_and_launch_remove_trust_reg",
                    side_effect=lambda: events.append(("policies_reg", None)) or Path(tmp) / "rm.reg",
                ),
                patch.object(core.logging, "shutdown", side_effect=lambda: events.append(("log_shutdown", None))),
                patch.object(core.ctypes.windll.user32, "MessageBoxW", side_effect=fake_msgbox),
                patch.object(core.subprocess, "Popen", side_effect=fake_popen),
            ):
                ok = core.uninstall_per_user(quiet=False, keep_config=False)

            self.assertTrue(ok)
            self.assertFalse(sm_dir.exists())
            kinds = [e[0] for e in events]
            self.assertIn("close_win", kinds)
            self.assertIn("policies_reg", kinds)
            self.assertIn("log_shutdown", kinds)
            # Final completion MessageBox MUST happen BEFORE spawning wscript cleanup .vbs
            last_msgbox_idx = max(i for i, e in enumerate(events) if e[0] == "msgbox")
            popen_idx = next(i for i, e in enumerate(events) if e[0] == "popen")
            self.assertLess(last_msgbox_idx, popen_idx)
            self.assertEqual(events[popen_idx][1][0], "wscript.exe")
            # Cleanup temp vbs created during test
            vbs_arg = Path(events[popen_idx][1][-1])
            if vbs_arg.exists():
                vbs_arg.unlink()

    def test_apply_trust_protocol_falls_back_to_temp_reg_when_policies_blocked(self) -> None:
        launched = []
        with (
            patch.object(core, "register_url_protocol"),
            patch.object(core, "is_aimail_protocol_trusted", return_value=False),
            patch.object(core.os, "startfile", side_effect=launched.append),
        ):
            ok, msg = core.apply_trust_aimail_protocol()

        self.assertTrue(ok)
        self.assertIn("Policies", msg)
        self.assertEqual(len(launched), 1)
        reg_path = Path(launched[0])
        self.assertTrue(reg_path.exists())
        content = reg_path.read_text(encoding="utf-16")
        self.assertIn(
            "[HKEY_CURRENT_USER\\Software\\Policies\\Microsoft\\Office\\16.0\\Common\\Security\\Trusted Protocols\\All Applications\\aimail:]",
            content,
        )
        reg_path.unlink()

    def test_process_filter_rejects_browsers_and_explorer(self) -> None:
        self.assertTrue(core._is_aimc_window_process("AIMailChecker.exe", "AI Mail Checker v0.7.5", is_frozen=True))
        self.assertFalse(core._is_aimc_window_process("chrome.exe", "AI Mail Checker — GitHub", is_frozen=True))
        self.assertFalse(core._is_aimc_window_process("msedge.exe", "AI Mail Checker — GitHub", is_frozen=False))
        self.assertFalse(core._is_aimc_window_process("explorer.exe", "AI Mail Checker", is_frozen=False))
        self.assertFalse(core._is_aimc_window_process("Code.exe", "AI Mail Checker", is_frozen=False))
        self.assertTrue(core._is_aimc_window_process("pythonw.exe", "AI Mail Checker v0.7.5", is_frozen=False))
        self.assertFalse(core._is_aimc_window_process("pythonw.exe", "AI Mail Checker v0.7.5", is_frozen=True))

    def test_corrupt_moved_once_and_dpapi_blob_preserved_on_decrypt_failure(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            cfg_path = tmp_dir / "config.json"
            with patch.object(core, "get_config_path", return_value=cfg_path):
                # 1. Corrupt file is moved once; repeated load_config() must NOT spam backups
                cfg_path.write_text("{corrupt", encoding="utf-8")
                core.load_config()
                core.load_config()
                self.assertFalse(cfg_path.exists())
                self.assertEqual(len(list(tmp_dir.glob("config.json.corrupt.*"))), 1)

                # 2. Failed DPAPI decrypt keeps in-memory key empty while preserving disk blob across save_config()
                raw = core.copy.deepcopy(core.DEFAULT_CONFIG)
                raw["providers"]["gemini"]["api_key"] = "dpapi:QUJDREVGRw=="
                cfg_path.write_text(json.dumps(raw), encoding="utf-8")

                with patch.object(core, "dpapi_decrypt", side_effect=OSError("DPAPI transient error")):
                    loaded = core.load_config()
                self.assertEqual(loaded["providers"]["gemini"]["api_key"], "")
                core.save_config(loaded)
                saved_disk = json.loads(cfg_path.read_text(encoding="utf-8"))
                self.assertEqual(saved_disk["providers"]["gemini"]["api_key"], "dpapi:QUJDREVGRw==")
                self.assertNotIn("_dpapi_preserved", saved_disk["providers"]["gemini"])


if __name__ == "__main__":
    unittest.main()
