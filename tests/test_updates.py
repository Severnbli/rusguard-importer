import hashlib
import io
import json
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import unittest
from pathlib import Path
from unittest.mock import patch

import updates


class UpdateTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.clean_temp, temp)
        self.directory = Path(temp.name)
        self.target = self.directory / "RusGuardImporter"
        self.target.write_bytes(b"old executable")
        self.installation = updates.Installation(self.target, "RusGuardImporter-x86_64.AppImage")
        self.contents = b"new executable"
        self.url = f"{updates.RELEASES_URL}/download/v1.10.0/{self.installation.asset_name}"
        self.asset = updates.Asset(self.url, len(self.contents), hashlib.sha256(self.contents).hexdigest())

    @staticmethod
    def clean_temp(temp):
        # Windows can keep the directory open until the restarted test executable exits.
        deadline = time.monotonic() + 5
        while True:
            try:
                temp.cleanup()
                return
            except PermissionError:
                if time.monotonic() >= deadline:
                    raise
                time.sleep(0.1)

    def check_release(self, version, **overrides):
        asset = {
            "name": self.installation.asset_name,
            "browser_download_url": self.url,
            "size": self.asset.size,
            "digest": f"sha256:{self.asset.sha256}",
        }
        asset.update(overrides)
        response = io.BytesIO(json.dumps({"tag_name": "v1.10.0", "assets": [asset]}).encode())
        with patch.object(updates, "VERSION", version), patch.object(updates, "urlopen", return_value=response):
            return updates.check_for_update(self.installation)

    def test_selects_verified_platform_asset_for_newer_release(self):
        release = self.check_release("v1.9.0")
        self.assertEqual(release, updates.Release("v1.10.0", self.asset))

    def test_current_or_newer_version_does_not_update(self):
        for version in ("v1.10.0", "v2.0.0"):
            with self.subTest(version=version):
                self.assertIsNone(self.check_release(version))

    def test_missing_digest_or_unexpected_url_requires_manual_update(self):
        for overrides in ({"digest": None}, {"browser_download_url": "https://example.com/asset"}):
            with self.subTest(overrides=overrides):
                self.assertEqual(self.check_release("v1.9.0", **overrides), updates.Release("v1.10.0", None))

    def test_verified_download_is_staged_beside_executable(self):
        progress = []
        with patch.object(updates, "urlopen", return_value=io.BytesIO(self.contents)):
            path = updates.download(self.asset, self.installation, progress.append, threading.Event())
        self.assertEqual(path.parent, self.directory)
        self.assertEqual(path.read_bytes(), self.contents)
        self.assertEqual(progress, [len(self.contents)])
        self.assertEqual(self.target.read_bytes(), b"old executable")

    def test_invalid_or_cancelled_download_leaves_no_staging_file(self):
        for contents, cancel, error in (
            (b"tampered bytes", False, ValueError),
            (self.contents[:-1], False, ValueError),
            (self.contents, True, updates.DownloadCancelled),
        ):
            with self.subTest(error=error, cancel=cancel, size=len(contents)):
                cancelled = threading.Event()
                if cancel:
                    cancelled.set()
                with patch.object(updates, "urlopen", return_value=io.BytesIO(contents)):
                    with self.assertRaises(error):
                        updates.download(self.asset, self.installation, lambda _: None, cancelled)
                self.assertEqual(list(self.directory.iterdir()), [self.target])
                self.assertEqual(self.target.read_bytes(), b"old executable")

    @unittest.skipUnless(sys.platform == "linux", "AppImage installation")
    def test_replaces_appimage_and_restarts_with_clean_environment(self):
        self.target.chmod(0o751)
        staged = self.directory / "staged"
        staged.write_bytes(self.contents)
        with patch.dict(os.environ, {"APPIMAGE": str(self.target), "LD_LIBRARY_PATH_ORIG": "/original"}):
            with patch.object(subprocess, "Popen") as launch:
                updates.install(staged, self.installation)
        self.assertEqual(self.target.read_bytes(), self.contents)
        self.assertEqual(self.target.stat().st_mode & 0o777, 0o751)
        self.assertFalse(staged.exists())
        self.assertEqual(launch.call_args.args[0], [str(self.target)])
        env = launch.call_args.kwargs["env"]
        self.assertNotIn("APPIMAGE", env)
        self.assertEqual(env["LD_LIBRARY_PATH"], "/original")

    @unittest.skipUnless(sys.platform == "win32", "Windows EXE installation")
    def test_windows_helper_replaces_executable_after_parent_exit(self):
        # A quoted filename exercises passing literal paths to PowerShell.
        source = Path(os.environ["SystemRoot"]) / "System32/where.exe"
        executable = self.directory / "old 'version'.exe"
        staged = self.directory / "staged.tmp"
        shutil.copyfile(source, executable)
        with executable.open("ab") as old:
            old.write(b"old version")
        shutil.copyfile(source, staged)
        runner = (
            "import sys, time, updates\n"
            "from pathlib import Path\n"
            "staged, target = map(Path, sys.argv[1:])\n"
            "updates.install(staged, updates.Installation(target, 'RusGuardImporter.exe'))\n"
            "time.sleep(2)\n"
            "assert staged.exists()\n"
        )
        subprocess.run([sys.executable, "-c", runner, str(staged), str(executable)], check=True, timeout=10)
        deadline = time.monotonic() + 15
        while staged.exists() and time.monotonic() < deadline:
            time.sleep(0.1)
        self.assertFalse(staged.exists())
        self.assertEqual(executable.read_bytes(), source.read_bytes())


if __name__ == "__main__":
    unittest.main()
