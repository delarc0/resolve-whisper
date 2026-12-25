"""The Deliver page must survive a run untouched.

The tool drives the render queue to get timeline audio, which mutates project
state the user owns: the render preset, format/codec, output path, the queue
itself, and the page they are looking at. Every one of those has to be handed
back. These are source-shape tests because the behaviour lives in calls to a
Resolve API that isn't importable without Resolve running; the live check is
`caption.py --check`.
"""
import os
from pathlib import Path
import unittest

APP_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
MODULES = ("resolve_api.py", "check.py", "caption.py")
SOURCES = {name: Path(os.path.join(APP_DIR, name)).read_text(encoding="utf-8")
           for name in MODULES}


def function_body(name):
    """Source of a top-level function, from whichever module defines it."""
    for src in SOURCES.values():
        lines = src.split("\n")
        start = next((i for i, l in enumerate(lines)
                      if l.startswith(f"def {name}(")), None)
        if start is None:
            continue
        end = next((i for i, l in enumerate(lines[start + 1:], start + 1)
                    if l and not l[0].isspace()), len(lines))
        return "\n".join(lines[start:end])
    raise AssertionError(
        f"no module defines {name}(); this test guards its behaviour, so a "
        "rename has to be noticed, not swallowed")


class TestUserIsNotStrandedOnDeliver(unittest.TestCase):
    """Resolve switches itself to Deliver during AddRenderJob/StartRendering.
    Anything that returns early has to put the user back."""

    def test_page_restore_helper_exists(self):
        body = function_body("_restore_page")
        self.assertIn("GetCurrentPage", body)
        self.assertIn("OpenPage", body)

    def test_helper_is_a_noop_without_a_snapshot(self):
        body = function_body("_restore_page")
        self.assertIn("if not resolve or not saved_page:", body,
                      "must not navigate when it never learned the origin page")

    def test_resolve_mode_restores_page_in_finally(self):
        body = function_body("run_resolve_mode")
        self.assertIn("saved_page = _safe(resolve.GetCurrentPage)", body)
        tail = body.split("finally:", 1)
        self.assertEqual(len(tail), 2)
        self.assertIn("_restore_page(resolve, saved_page)", tail[1],
                      "failure paths leave the user on the Deliver page")

    def test_success_path_does_not_fight_the_restore(self):
        # The happy path deliberately lands on Edit (captions are there); the
        # finally must not then drag the user back to wherever they started.
        body = function_body("run_resolve_mode")
        self.assertIn('saved_page = "edit"', body)
        self.assertLess(body.find('saved_page = "edit"'),
                        body.find('resolve.OpenPage("edit")'))

    def test_check_mode_restores_page(self):
        body = function_body("run_check_mode")
        self.assertIn("_restore_page(resolve, saved_page)", body)


if __name__ == "__main__":
    unittest.main()
