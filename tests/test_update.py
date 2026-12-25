"""Run the actual updater against a disposable local remote and a failing setup."""
import os
from pathlib import Path
import shutil
import subprocess
import tempfile
import unittest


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
        proc = subprocess.run(self.command, cwd=self.checkout, capture_output=True,
                              text=True, errors="replace", timeout=45)
        self.assertNotEqual(proc.returncode, 0)
        self.assertNotIn("Update complete", proc.stdout)
        return proc.stdout

    def test_failed_fetch_does_not_stash(self):
        self.remote.rename(self.root / "unavailable")
        self.update()
        self.assertEqual(self.edit.read_text(), "keep this")

    def test_failed_setup_explains_how_to_recover_edits(self):
        self.assertIn("git stash pop", self.update())
        self.assertFalse(self.edit.exists())
        subprocess.run(["git", "stash", "pop", "-q"], cwd=self.checkout, check=True, timeout=15)
        self.assertEqual(self.edit.read_text(), "keep this")
