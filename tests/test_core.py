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

    def test_find_due_schedule_slot_exact_catchup_and_dedup(self) -> None:
        import datetime

        times = ["09:00", "13:00", "17:00", "bad", "25:99"]
        yesterday_ts = datetime.datetime(2026, 12, 14, 19, 26).timestamp()

        # 1. Exact minute match
        slot, consumed = core.find_due_schedule_slot(
            times, datetime.datetime(2026, 12, 15, 9, 0, 12), {}, last_run_ts=yesterday_ts
        )
        self.assertEqual(slot, "09:00")
        self.assertEqual(consumed, ["09:00"])

        # 2. Catch-up within 60 minutes after PC sleep
        slot, consumed = core.find_due_schedule_slot(
            times, datetime.datetime(2026, 12, 15, 9, 38, 0), {}, last_run_ts=yesterday_ts
        )
        self.assertEqual(slot, "09:00")
        self.assertEqual(consumed, ["09:00"])

        # 3. Outside 60-minute catch-up window -> do not fire stale morning slot at 10:30
        slot, consumed = core.find_due_schedule_slot(
            times, datetime.datetime(2026, 12, 15, 10, 30, 0), {}, last_run_ts=yesterday_ts
        )
        self.assertIsNone(slot)
        self.assertEqual(consumed, [])

        # 4. Already fired today -> skipped
        slot, _ = core.find_due_schedule_slot(
            times,
            datetime.datetime(2026, 12, 15, 9, 10, 0),
            {"09:00": "2026-12-15"},
            last_run_ts=yesterday_ts,
        )
        self.assertIsNone(slot)

        # 5. Already checked at 09:10 (e.g. Outlook start) -> 09:00 slot already satisfied
        post_slot_ts = datetime.datetime(2026, 12, 15, 9, 10, 19).timestamp()
        slot, _ = core.find_due_schedule_slot(
            times, datetime.datetime(2026, 12, 15, 9, 45, 0), {}, last_run_ts=post_slot_ts
        )
        self.assertIsNone(slot)

        # 6. Multiple overdue slots within catch-up window -> pick latest and consume all
        slot, consumed = core.find_due_schedule_slot(
            ["09:00", "09:30"], datetime.datetime(2026, 12, 15, 9, 40, 0), {}, last_run_ts=yesterday_ts
        )
        self.assertEqual(slot, "09:30")
        self.assertEqual(consumed, ["09:00", "09:30"])

    def test_tray_schedule_silent_outlook_launch(self) -> None:
        import datetime
        from src import outlook, ui

        # Enabled by default (protected by 2-minute Windows boot grace period)
        self.assertTrue(core.DEFAULT_CONFIG["schedule"]["launch_outlook_on_schedule"])
        self.assertEqual(core.boot_grace_remaining_seconds(120.0, uptime_sec=25.0), 95.0)
        self.assertEqual(core.boot_grace_remaining_seconds(120.0, uptime_sec=120.0), 0.0)
        self.assertEqual(core.boot_grace_remaining_seconds(120.0, uptime_sec=5000.0), 0.0)

        # launch_outlook_minimized uses SW_SHOWMINNOACTIVE (7) with /recycle when Outlook is closed
        popen_calls = []

        def fake_popen(cmd, **kw):
            popen_calls.append((cmd, kw))
            return None

        with (
            patch.object(outlook, "is_outlook_running", return_value=False),
            patch.object(outlook, "find_outlook_exe", return_value=r"C:\Fake\OUTLOOK.EXE"),
            patch.object(outlook.subprocess, "Popen", side_effect=fake_popen),
        ):
            self.assertTrue(outlook.launch_outlook_minimized())
        self.assertEqual(len(popen_calls), 1)
        self.assertEqual(popen_calls[0][0], [r"C:\Fake\OUTLOOK.EXE", "/recycle"])
        self.assertEqual(popen_calls[0][1]["startupinfo"].wShowWindow, 7)

        # TrayMonitor._check_schedule_slots defers during 2-min Windows boot grace, then launches when ready
        saved_states = []
        triggered = []
        mon = ui.TrayMonitor()
        fixed_now = datetime.datetime(2026, 12, 15, 9, 5, 0)
        sc = {"times": ["09:00"], "launch_outlook_on_schedule": True, "min_interval_minutes": 30}

        class _FakeDT(datetime.datetime):
            @classmethod
            def now(cls, tz=None):
                return fixed_now

        with (
            patch.object(ui.datetime, "datetime", _FakeDT),
            patch.object(ui, "load_state", side_effect=lambda: {"last_run_ts": 0.0, "last_scheduled_slots": {}}),
            patch.object(ui, "save_state", side_effect=saved_states.append),
            patch.object(ui, "launch_outlook_minimized", return_value=True) as mock_launch,
            patch.object(mon, "trigger_check", side_effect=lambda *a, **k: triggered.append(a)),
            patch.object(mon, "_notify") as mock_notify,
            patch.object(mon, "_set_state"),
        ):
            # During Windows boot grace (< 120s uptime) -> defers cleanly without launching or consuming slot
            with patch.object(ui, "boot_grace_remaining_seconds", return_value=75.0):
                self.assertIsNone(mon._check_schedule_slots(sc, running_now=False))
                self.assertEqual(mock_launch.call_count, 0)
                self.assertEqual(len(saved_states), 0)

            with patch.object(ui, "boot_grace_remaining_seconds", return_value=0.0):
                # Closed + enabled -> silently launches Outlook without noisy toast and defers check
                res_slot = mon._check_schedule_slots(sc, running_now=False)
                self.assertEqual(res_slot, "09:00")
                self.assertEqual(mock_launch.call_count, 1)
                self.assertEqual(mock_notify.call_count, 0)
                self.assertEqual(triggered, [])
                self.assertEqual(saved_states[-1]["last_scheduled_slots"]["09:00"], "2026-12-15")

                # Closed + disabled -> does NOT launch Outlook or mark slot done
                sc_off = {"times": ["09:00"], "launch_outlook_on_schedule": False, "min_interval_minutes": 30}
                saved_before = len(saved_states)
                res_off = mon._check_schedule_slots(sc_off, running_now=False)
                self.assertIsNone(res_off)
                self.assertEqual(mock_launch.call_count, 1)
                self.assertEqual(len(saved_states), saved_before)

                # Running -> triggers check immediately without launching Outlook
                res_open = mon._check_schedule_slots(sc, running_now=True)
                self.assertIsNone(res_open)
                self.assertEqual(mock_launch.call_count, 1)
                self.assertEqual(len(triggered), 1)
                self.assertEqual(triggered[0][0], "schedule_09:00")

    def test_diagnostic_report_sanitizes_secrets_emails_and_usernames(self) -> None:
        raw_log = (
            "2026-12-15 09:10:19 [INFO] src.ai: OK -> Папка 'boss.private@company.ua -> AI Digest'\n"
            "2026-12-15 09:10:20 [ERROR] Key AIzaSyD1234567890ABCDEFGHIJKLMN failed for sk-proj-secret1234567890abcd\n"
            r"2026-12-15 09:10:21 [INFO] Path C:\Users\sanch\AppData\Local\AIMailChecker\config.json"
        )
        with tempfile.TemporaryDirectory() as tmp:
            log_dir = Path(tmp)
            (log_dir / "ai_mail_checker.log").write_text(raw_log, encoding="utf-8")
            cfg = core.copy.deepcopy(core.DEFAULT_CONFIG)
            cfg["providers"]["gemini"]["api_key"] = "AIzaSyD9999999999SECRETKEYVALUE12345"
            cfg["outlook"]["selected_stores"] = ["boss.private@company.ua"]
            st = {
                "history": [
                    {
                        "time": "15.12 09:10",
                        "trigger": "Розклад 09:00",
                        "status": "ok",
                        "message": "Delivered to boss.private@company.ua",
                    }
                ]
            }
            with (
                patch.object(core, "load_config", return_value=cfg),
                patch.object(core, "load_state", return_value=st),
                patch.object(core, "get_log_dir", return_value=log_dir),
                patch.object(core, "is_aimail_protocol_trusted", return_value=True),
            ):
                report = core.build_diagnostic_report(include_logs=True, max_log_lines=20)

        self.assertIn("App version:", report)
        self.assertIn("selected_stores=1", report)
        self.assertNotIn("boss.private@company.ua", report)
        self.assertNotIn("AIzaSyD", report)
        self.assertNotIn("sk-proj-secret", report)
        self.assertNotIn(r"\Users\sanch", report)
        self.assertIn("[email]", report)
        self.assertIn("[REDACTED]", report)
        self.assertIn(r"C:\Users\[user]", report)

    def test_tray_opens_settings_and_feedback_in_process_without_subprocess(self) -> None:
        from src import ui

        mon = ui.TrayMonitor()
        mon._ui_host_active = True
        with (
            patch.object(ui.subprocess, "Popen") as mock_popen,
            patch.object(ui, "_spawn_app_process") as mock_spawn,
        ):
            mon._open_settings(None, None)
            mon._open_feedback(None, None)
            mock_popen.assert_not_called()
            mock_spawn.assert_not_called()

        self.assertEqual(mon._ui_queue.get_nowait(), "open_settings")
        self.assertEqual(mon._ui_queue.get_nowait(), "open_feedback")

    def test_tray_icon_animations_all_states(self) -> None:
        from src import ui

        ui._TRAY_ANIM_CACHE.clear()
        expected = {
            "waiting": (1, False),
            "idle": (1, False),
            "pending": (6, True),
            "busy": (6, True),
            "unread": (2, True),
            "urgent": (2, True),
            "error": (2, True),
        }
        for state, (cnt, animated) in expected.items():
            frames, interval = ui._get_tray_animation(state)
            self.assertEqual(len(frames), cnt, f"Unexpected frame count for {state}")
            self.assertEqual(interval > 0.0, animated, f"Unexpected animation flag for {state}")
            for fr in frames:
                self.assertEqual(fr.size, (64, 64))
                self.assertEqual(fr.mode, "RGBA")
            # Second call returns cached tuple
            self.assertIs(ui._get_tray_animation(state)[0], frames)

    def test_concurrent_atomic_state_writes_and_null_state_recovery(self) -> None:
        import threading

        with tempfile.TemporaryDirectory() as tmp:
            state_path = Path(tmp) / "state.json"
            errors = []

            def writer(idx: int) -> None:
                try:
                    for j in range(10):
                        core.save_state({"seen_ids": {f"k_{idx}_{j}": 9999999999.0}, "links": {}, "history": []})
                except Exception as exc:
                    errors.append(exc)

            with patch.object(core, "get_state_path", return_value=state_path):
                threads = [threading.Thread(target=writer, args=(i,)) for i in range(6)]
                for t in threads:
                    t.start()
                for t in threads:
                    t.join()
                self.assertEqual(errors, [])

                # Null fields and bad link ts must not crash load_state/save_state
                state_path.write_text(
                    json.dumps({"seen_ids": None, "links": {"tok": {"entry_id": "e1", "ts": "bad"}}, "history": None}),
                    encoding="utf-8",
                )
                st = core.load_state()
                self.assertEqual(st["seen_ids"], {})
                self.assertEqual(st["history"], [])
                core.save_state(st)

    def test_find_due_schedule_slot_midnight_catchup(self) -> None:
        import datetime

        # Slot at 23:45 on Dec 15, wake up at 00:10 on Dec 16 -> due within 60 min catch-up
        now = datetime.datetime(2026, 12, 16, 0, 10, 0)
        old_ts = datetime.datetime(2026, 12, 15, 20, 0, 0).timestamp()
        slot, consumed = core.find_due_schedule_slot(["23:45"], now, {}, last_run_ts=old_ts, catchup_minutes=60)
        self.assertEqual(slot, "23:45")
        self.assertEqual(consumed, ["23:45"])

        # Already marked done for Dec 15 -> skipped
        slot2, _ = core.find_due_schedule_slot(["23:45"], now, {"23:45": "2026-12-15"}, last_run_ts=old_ts, catchup_minutes=60)
        self.assertIsNone(slot2)


if __name__ == "__main__":
    unittest.main()
