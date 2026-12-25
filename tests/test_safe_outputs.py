"""Existing captions, unrelated media, and preferences survive a new run."""
import tempfile
import unittest
from argparse import Namespace
from pathlib import Path
from unittest.mock import Mock, patch

import caption
import config
import platforminfo


class TestFiles(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        self.source = self.root / "clip.wav"
        self.source.write_bytes(b"recording")
        self.args = Namespace(file=str(self.source), output=None, no_ui=True,
                              language=None, fps=None, max_words=None, max_lines=None, max_chars=None)

    def test_existing_srt_is_preserved(self):
        first = self.source.with_suffix(".srt")
        first.write_text("already edited")
        (self.root / "clip (2).srt").touch()
        with patch("caption._install_cancel_signal"), patch("caption._write_status"), \
                patch("caption._transcribe_to_srt", return_value=0) as transcribe:
            self.assertEqual(caption.run_file_mode(self.args), 0)
        self.assertEqual(first.read_text(), "already edited")
        self.assertEqual(transcribe.call_args.args[1], str(self.root / "clip (3).srt"))

    def test_explicit_output_cannot_overwrite_media(self):
        self.args.output = self.args.file
        with patch("caption._transcribe_to_srt") as transcribe:
            self.assertEqual(caption.run_file_mode(self.args), 1)
        transcribe.assert_not_called()
        self.assertEqual(self.source.read_bytes(), b"recording")

    def test_new_config_keeps_all_srts(self):
        self.assertEqual(config.DEFAULT_CONFIG["keep_srt_days"], 0)

    def test_output_path_expands_user_and_respects_override(self):
        with patch.dict(config.cfg, output_dir="~/Captions"):
            self.assertEqual(platforminfo.captions_dir(), str(Path.home() / "Captions"))
            self.assertEqual(platforminfo.captions_dir(str(self.root)), str(self.root))

    def test_second_launch_cannot_truncate_first_log(self):
        with patch("sys.argv", ["caption.py"]), patch("caption._acquire_run_lock", return_value=False), \
                patch("caption._attach_run_log") as attach:
            self.assertEqual(caption.main(), 1)
        attach.assert_not_called()

    def test_settings_crash_is_not_cancel(self):
        with patch("caption.subprocess.run") as run:
            run.return_value.returncode = 1
            run.return_value.stderr = "dialog crashed"
            with self.assertRaisesRegex(RuntimeError, "dialog crashed"):
                caption._run_settings_dialog()
            run.return_value.returncode = 3
            self.assertIsNone(caption._run_settings_dialog())

    def test_settings_failure_log_includes_build(self):
        with patch("sys.argv", ["caption.py", "--dialog"]), \
                patch("caption._run_settings_dialog", side_effect=RuntimeError("failed")), \
                patch("caption._acquire_run_lock", return_value=True), \
                patch("caption._release_run_lock"), patch("caption._attach_run_log"), \
                patch("caption._stamp_build") as stamp:
            self.assertEqual(caption.main(), 1)
        stamp.assert_called_once()

    def test_windows_cancel_without_status_still_requests_stop_and_closes(self):
        with patch.dict("sys.modules", tkinter=Mock(), ui_theme=Mock()):
            from progress_ui import ProgressUI
        ui = Mock(_pid=None, _cancelling=False, status_file=str(self.root / "status"))
        with patch("sys.platform", "win32"):
            ProgressUI._on_cancel(ui)
        self.assertTrue(Path(ui.status_file + ".cancel").exists())
        ui.root.after.assert_called_once_with(500, ui._close)
