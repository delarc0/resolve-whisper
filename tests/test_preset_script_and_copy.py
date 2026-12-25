"""The preset-repair script, and progress copy.

create_audio_only_preset.py is what the health check tells users to run when
the render preset looks wrong, so it is a remedy: it has to work, and it has
to leave the user's Deliver page exactly as it found it.
"""
import os
from pathlib import Path
import sys
import subprocess
import unittest

APP_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, APP_DIR)

from resolve_api import _audio_codec_warning  # noqa: E402


def _src(name):
    return (Path(APP_DIR) / name).read_text(encoding="utf-8")


PRESET_SCRIPT = _src("create_audio_only_preset.py")
CAPTION = _src("caption.py")
CHECK = _src("check.py")
RESOLVE_API = _src("resolve_api.py")


class TestPresetScriptIsRunnable(unittest.TestCase):
    def test_repair_command_loads_without_resolve(self):
        result = subprocess.run([sys.executable, os.path.join(APP_DIR, "create_audio_only_preset.py"),
                                 "--help"], capture_output=True, text=True, timeout=15)
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn("--force", result.stdout)

    def test_explains_a_factory_preset_instead_of_a_falsy_return(self):
        # Resolve 21 ships 'Audio Only' as a factory preset: it cannot be
        # deleted, and audio formats were removed from
        # SetCurrentRenderFormatAndCodec, so --force cannot succeed there.
        self.assertIn("factory preset on Resolve", PRESET_SCRIPT)


class FakeResolve:
    """Just enough Resolve for the version gate."""

    def __init__(self, version):
        self._version = version

    def GetVersionString(self):
        return self._version


class TestCodecAdviceIsActionable(unittest.TestCase):
    """A warning telling someone to run a command that cannot work on their
    version is worse than no warning."""

    def test_resolve_21_is_told_there_is_nothing_to_fix(self):
        note = _audio_codec_warning({"AudioCodec": "aac"}, FakeResolve("21.1.1"))
        self.assertIn("nothing to fix", note)
        self.assertNotIn("create_audio_only_preset", note)

    def test_older_resolve_is_told_wav_is_faster(self):
        note = _audio_codec_warning({"AudioCodec": "aac"}, FakeResolve("18.6.6"))
        self.assertIn("WAV/PCM preset transcribes faster", note)
        self.assertNotIn("nothing to fix", note)

    def test_pcm_says_nothing_at_all(self):
        self.assertEqual("", _audio_codec_warning({"AudioCodec": "LinearPCM"},
                                                  FakeResolve("21.1.1")))

    def test_render_path_passes_the_resolve_handle(self):
        # Without it the 21 branch above is unreachable on the render path,
        # and Resolve 21 users were told to run a repair that cannot work.
        self.assertIn("_audio_codec_warning(job_settings, _safe(get_resolve))",
                      RESOLVE_API)

    def test_recreate_advice_is_gated_below_21(self):
        self.assertIn("if _resolve_major(resolve) < 21:", CHECK)
        idx = CHECK.find("if _resolve_major(resolve) < 21:")
        following = CHECK[idx:idx + 400]
        self.assertIn("create_audio_only_preset.py --force", following,
                      "the recreate advice must sit inside the version gate")


class TestProgressCopyDoesNotRepeatItself(unittest.TestCase):
    """The window shows a stage title and a detail line. A detail that just
    restates the title reads as a stuck window and wastes the only line
    available for real information."""

    def test_transcribing_detail_does_not_restate_the_title(self):
        self.assertNotIn('_write_status("transcribing", "Transcribing audio..."',
                         CAPTION)

if __name__ == "__main__":
    unittest.main()
