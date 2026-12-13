import hashlib
import tempfile
import unittest
from pathlib import Path
from unittest.mock import MagicMock, patch

from src import updater


class TestUpdaterSecurity(unittest.TestCase):
    def test_semver_prerelease_comparison(self) -> None:
        self.assertFalse(updater.is_newer_version("1.0.0-rc1", "1.0.0"))
        self.assertTrue(updater.is_newer_version("1.0.0", "1.0.0-rc1"))
        self.assertTrue(updater.is_newer_version("1.0.0-rc2", "1.0.0-rc1"))
        self.assertTrue(updater.is_newer_version("0.7.0", "0.6.9"))
        self.assertFalse(updater.is_newer_version("0.6.9", "0.7.0"))

    def test_trusted_github_url_whitelist(self) -> None:
        updater._assert_trusted_github_url("https://github.com/sanchshevchuk/AIMC/releases/download/v0.7.0/AIMailChecker.exe")
        updater._assert_trusted_github_url("https://objects.githubusercontent.com/github-production-release-asset/123")
        updater._assert_trusted_github_url("https://release-assets.githubusercontent.com/asset")

        for bad in (
            "http://github.com/sanchshevchuk/AIMC/releases/download/v0.7.0/AIMailChecker.exe",
            "https://evil.example/AIMailChecker.exe",
            "https://github.com.evil.example/AIMailChecker.exe",
            "file:///C:/temp/AIMailChecker.exe",
            "",
        ):
            with self.assertRaises(RuntimeError):
                updater._assert_trusted_github_url(bad)

    def test_fail_closed_sha256_and_size_validation(self) -> None:
        with self.assertRaises(RuntimeError):
            updater._fetch_expected_sha256("")

        r404 = MagicMock(status_code=404, url="https://github.com/sanchshevchuk/AIMC/x.sha256", text="")
        with patch("requests.get", return_value=r404):
            with self.assertRaises(RuntimeError):
                updater._fetch_expected_sha256("https://github.com/sanchshevchuk/AIMC/x.sha256")

        with tempfile.TemporaryDirectory() as tmp:
            exe = Path(tmp) / "AIMailChecker.exe.new"
            payload = b"MZ" + b"\x00" * (updater._MIN_EXE_BYTES + 10)
            exe.write_bytes(payload)
            digest = hashlib.sha256(payload).hexdigest()

            # Valid file passes
            updater._validate_exe(exe, digest, digest, expected_size=len(payload), actual_size=len(payload))

            # Missing expected_sha256 MUST fail closed
            with self.assertRaises(RuntimeError):
                updater._validate_exe(exe, None, digest, expected_size=len(payload), actual_size=len(payload))

            # Hash mismatch MUST fail
            with self.assertRaises(RuntimeError):
                updater._validate_exe(exe, "0" * 64, digest, expected_size=len(payload), actual_size=len(payload))

            # Exact size mismatch MUST fail
            with self.assertRaises(RuntimeError):
                updater._validate_exe(exe, digest, digest, expected_size=len(payload) + 1, actual_size=len(payload))

    def test_rate_limit_403_message(self) -> None:
        r403 = MagicMock(status_code=403, headers={"X-RateLimit-Remaining": "0"}, text="API rate limit exceeded")
        with patch("requests.get", return_value=r403):
            with self.assertRaises(RuntimeError) as ctx:
                updater.check_for_updates()
        self.assertIn("rate limit", str(ctx.exception).lower())

    def test_swap_vbs_has_rollback_and_pyi_cleanup(self) -> None:
        vbs = updater._build_swap_vbs(
            Path(r"C:\App\AIMailChecker.exe.new"),
            Path(r"C:\App\AIMailChecker.exe"),
            reopen_settings=True,
        )
        self.assertIn("fso.MoveFile dst, bak", vbs)
        self.assertIn("fso.MoveFile src, dst", vbs)
        self.assertIn("fso.MoveFile bak, dst", vbs)
        self.assertIn('_PYI_APPLICATION_HOME_DIR', vbs)


if __name__ == "__main__":
    unittest.main()
