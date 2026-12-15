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
        self.assertIn("Else\r\n", vbs)
        self.assertIn("If fso.FileExists(src) Then fso.DeleteFile src, True", vbs)

    def test_redirect_to_untrusted_host_blocked_before_following(self) -> None:
        r302 = MagicMock(
            status_code=302,
            headers={"Location": "https://evil.example/AIMailChecker.exe.sha256"},
            url="https://github.com/sanchshevchuk/AIMC/releases/download/v1.0.0/AIMailChecker.exe.sha256",
        )
        with patch("requests.get", return_value=r302) as mock_get:
            with self.assertRaises(RuntimeError) as ctx:
                updater._fetch_expected_sha256(
                    "https://github.com/sanchshevchuk/AIMC/releases/download/v1.0.0/AIMailChecker.exe.sha256"
                )
        self.assertIn("untrusted", str(ctx.exception).lower())
        self.assertEqual(mock_get.call_count, 1)

    def test_sha256_asset_selection_and_filename_parsing(self) -> None:
        h_other = "1" * 64
        h_target = "a" * 64
        multi = f"{h_other}  OtherTool.zip\n{h_target}  *AIMailChecker.exe\n"
        self.assertEqual(updater._parse_sha256_for_asset(multi, "AIMailChecker.exe"), h_target)

        bsd = f"SHA256 (AIMailChecker.exe) = {h_target.upper()}\n"
        self.assertEqual(updater._parse_sha256_for_asset(bsd, "AIMailChecker.exe"), h_target)

        # Single bare hash succeeds, but ambiguous multi-hash without filename match fails closed
        self.assertEqual(updater._parse_sha256_for_asset(f"{h_target}\n", "AIMailChecker.exe"), h_target)
        with self.assertRaises(RuntimeError):
            updater._parse_sha256_for_asset(f"{h_other}  OtherTool.zip\n{h_target}  Wrong.exe\n", "AIMailChecker.exe")
        with self.assertRaises(RuntimeError):
            updater._parse_sha256_for_asset(f"{h_other}\n{h_target}\n", "AIMailChecker.exe")

        # check_for_updates prefers exact <asset_name>.sha256 over other sha256 assets
        release_resp = MagicMock(status_code=200)
        release_resp.json = lambda: {
            "tag_name": "v9.9.9",
            "html_url": "https://github.com/sanchshevchuk/AIMC/releases/tag/v9.9.9",
            "assets": [
                {"name": "AIMailChecker.exe", "browser_download_url": "https://github.com/sanchshevchuk/AIMC/releases/download/v9.9.9/AIMailChecker.exe", "size": 5000000},
                {"name": "AIMailChecker.exe.sha256", "browser_download_url": "https://github.com/sanchshevchuk/AIMC/releases/download/v9.9.9/AIMailChecker.exe.sha256"},
                {"name": "source.tar.gz.sha256", "browser_download_url": "https://github.com/sanchshevchuk/AIMC/releases/download/v9.9.9/source.tar.gz.sha256"},
            ],
        }
        with patch("requests.get", return_value=release_resp):
            info = updater.check_for_updates()
        self.assertTrue(info.sha256_url.endswith("AIMailChecker.exe.sha256"))


if __name__ == "__main__":
    unittest.main()
