"""Exercise the real release shell in an isolated repo with a recording gh stub."""
from __future__ import annotations

import hashlib
import os
from pathlib import Path
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest


ROOT = Path(__file__).resolve().parents[1]
PACKAGES = (
    "DesktopTestTool-windows-setup.exe",
    "DesktopTestTool-windows.zip",
    "DesktopTestTool-macos.zip",
    "DesktopTestTool-linux-amd64.deb",
    "DesktopTestTool-linux-arm64.deb",
)


@unittest.skipUnless(sys.platform != "win32" and shutil.which("bash") and shutil.which("git"), "release shell runs on POSIX")
class PublishReleaseTests(unittest.TestCase):
    def setUp(self):
        self.temporary = TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.base = Path(self.temporary.name)
        self.git("init", "-q")
        self.git("-c", "user.name=Synthetic Test", "-c", "user.email=synthetic@example.invalid",
                 "commit", "--allow-empty", "-m", "isolated synthetic commit", "-q")
        self.sha = self.git("rev-parse", "HEAD").strip()
        self.assets = self.base / "release-assets"
        self.assets.mkdir()
        for package in PACKAGES:
            (self.assets / package).write_bytes(f"synthetic package: {package}".encode())
        self.recording = self.base / "gh-args.txt"
        bin_path = self.base / "bin"
        bin_path.mkdir()
        stub = bin_path / "gh"
        stub.write_text('#!/usr/bin/env bash\nprintf "%s\\n" "$@" > "$RELEASE_TEST_RECORD"\n', encoding="utf-8")
        stub.chmod(0o755)
        self.environment = dict(os.environ, PATH=str(bin_path) + os.pathsep + os.environ["PATH"],
                                RELEASE_TEST_RECORD=str(self.recording), RELEASE_TAG="v0.0.37", RELEASE_SHA=self.sha)

    def git(self, *args):
        return subprocess.check_output(["git", "-c", "commit.gpgsign=false", "-c", "core.hooksPath=" + str(self.base / "no-hooks"), *args],
                                       cwd=self.base, text=True, stderr=subprocess.STDOUT)

    def publish(self):
        return subprocess.run(["bash", str(ROOT / "scripts/publish_release.sh")], cwd=self.base,
                              env=self.environment, text=True, capture_output=True, timeout=15)

    def test_new_release_supplies_all_packages_and_exact_commit(self):
        result = self.publish()
        self.assertEqual(result.returncode, 0, result.stderr)
        arguments = self.recording.read_text().splitlines()
        self.assertEqual(arguments[:3], ["release", "create", "v0.0.37"])
        self.assertCountEqual(
            arguments[3:arguments.index("--target")],
            [f"release-assets/{name}" for name in (*PACKAGES, "SHA256SUMS.txt")],
        )
        manifest = (self.assets / "SHA256SUMS.txt").read_text().splitlines()
        self.assertCountEqual(manifest, [
            f"{hashlib.sha256((self.assets / name).read_bytes()).hexdigest()}  {name}"
            for name in PACKAGES
        ])
        self.assertEqual(arguments[arguments.index("--target") + 1], self.sha)

    def test_wrong_commit_tag_stops_before_publishing(self):
        self.git("tag", "v0.0.37")
        self.git("-c", "user.name=Synthetic Test", "-c", "user.email=synthetic@example.invalid",
                 "commit", "--allow-empty", "-m", "second isolated commit", "-q")
        self.environment["RELEASE_SHA"] = self.git("rev-parse", "HEAD").strip()
        result = self.publish()
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("different commit", result.stderr)
        self.assertFalse(self.recording.exists())

    def test_matching_tag_can_be_published(self):
        self.git("tag", "v0.0.37")
        result = self.publish()
        self.assertEqual(result.returncode, 0, result.stderr)

    def test_missing_or_empty_package_blocks_release(self):
        for name in PACKAGES:
            path = self.assets / name
            content = path.read_bytes()
            for empty in (False, True):
                with self.subTest(package=name, empty=empty):
                    if empty:
                        path.write_bytes(b"")
                    else:
                        path.unlink()
                    result = self.publish()
                    self.assertNotEqual(result.returncode, 0)
                    self.assertIn(name, result.stderr)
                    self.assertFalse(self.recording.exists())
                    path.write_bytes(content)


if __name__ == "__main__":
    unittest.main()
