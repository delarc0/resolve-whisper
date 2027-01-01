"""Run the actual updater against a disposable local remote and a failing setup."""
import os
from pathlib import Path
import shutil
import subprocess
import tempfile
import unittest
from unittest.mock import patch
import venv

import caption


class TestUpdate(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        self.checkout = self.root / "install with spaces"
        self.remote = self.root / "remote"
        self.remote.mkdir()
        windows = os.name == "nt"
        ext = "ps1" if windows else "sh"
        script = "update." + ext
        self.command = (["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", script]
                        if windows else ["bash", script])
        shutil.copy(Path(__file__).resolve().parents[1] / script, self.remote)
        setup = self.remote / ("setup." + ext)
        setup.write_text("exit 7\n" if windows else "#!/bin/sh\nexit 7\n")
        setup.chmod(0o755)
        (self.remote / ".gitignore").write_text(".venv/\n")
        self.git("init", "--quiet", "-b", "main")
        self.git("add", ".")
        self.git("-c", "user.name=Test", "-c", "user.email=test@example.invalid",
                 "-c", "commit.gpgsign=false", "commit", "-qm", "Fixture")
        self.git("clone", "-q", str(self.remote), str(self.checkout))
        self.edit = self.checkout / "my edit.txt"
        self.edit.write_text("keep this")

    def git(self, *args):
        subprocess.run(["git", *args], cwd=self.remote, check=True, timeout=15)

    def update(self):
        env = dict(os.environ, TMPDIR=str(self.root), TEMP=str(self.root), TMP=str(self.root))
        proc = subprocess.run(self.command, cwd=self.checkout, env=env, capture_output=True,
                              text=True, errors="replace", timeout=45)
        self.assertNotEqual(proc.returncode, 0)
        self.assertNotIn("Update complete", proc.stdout)
        return proc.stdout

    def test_busy_install_stays_untouched_then_broken_edit_can_be_stashed(self):
        venv.EnvBuilder(with_pip=False).create(self.checkout / ".venv")
        broken = self.checkout / "caption.py"
        broken.write_text("invalid python!")
        with patch.object(caption, "LOCK_FILE", str(self.root / "resolve_whisper.lock")):
            self.assertTrue(caption._acquire_run_lock())
            try:
                self.assertIn("caption", self.update())
                self.assertTrue(broken.exists())
                self.assertTrue(self.edit.exists())
            finally:
                caption._release_run_lock()
        self.assertIn("git stash pop", self.update())
        self.assertFalse(broken.exists())
        subprocess.run(["git", "stash", "pop", "-q"], cwd=self.checkout, check=True, timeout=15)
        self.assertEqual(broken.read_text(), "invalid python!")

    @unittest.skipIf(os.name == "nt", "Mac installer")
    def test_macos_13_stops_before_touching_checkout_or_environment(self):
        for name, body in (("uname", 'case "$1" in -m) echo arm64;; -s) echo Darwin;; esac'),
                           ("sw_vers", "echo 13.7.8")):
            stub = self.root / name
            stub.write_text("#!/bin/sh\n" + body + "\n")
            stub.chmod(0o755)
        shutil.copy(Path(__file__).resolve().parents[1] / "setup.sh", self.checkout)
        # Expose only the tools needed for the preflight, never real package managers.
        for tool in ("dirname", "cut"):
            target = shutil.which(tool)
            assert target is not None, tool
            (self.root / tool).symlink_to(target)
        with patch.dict(os.environ, PATH=str(self.root)):
            for script in ("setup.sh", "update.sh"):
                result = subprocess.run(["/bin/bash", script], cwd=self.checkout, capture_output=True,
                                        text=True, timeout=10)
                self.assertNotEqual(result.returncode, 0)
                self.assertIn("requires macOS 14", result.stdout)
                self.assertEqual(self.edit.read_text(), "keep this")
                self.assertFalse((self.checkout / ".venv").exists())

    def test_failed_fetch_does_not_stash(self):
        self.remote.rename(self.root / "unavailable")
        self.update()
        self.assertEqual(self.edit.read_text(), "keep this")

    def test_failed_setup_explains_how_to_recover_edits(self):
        self.assertIn("git stash pop", self.update())
        self.assertFalse(self.edit.exists())
        subprocess.run(["git", "stash", "pop", "-q"], cwd=self.checkout, check=True, timeout=15)
        self.assertEqual(self.edit.read_text(), "keep this")
