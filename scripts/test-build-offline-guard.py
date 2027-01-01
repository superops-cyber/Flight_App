"""Verify the legacy generator refuses to overwrite a PWA worktree."""
import importlib.util
import os
from pathlib import Path
import sys
import tempfile
import unittest


source = Path(__file__).resolve().parent.parent / "build_offline.py"
sys.dont_write_bytecode = True
spec = importlib.util.spec_from_file_location("legacy_offline_build", source)
module = importlib.util.module_from_spec(spec)
spec.loader.exec_module(module)


class BuildGuardTest(unittest.TestCase):
    def test_refuses_a_different_working_directory(self):
        with tempfile.TemporaryDirectory() as tmp:
            previous = os.getcwd()
            try:
                os.chdir(tmp)
                with self.assertRaisesRegex(RuntimeError, "backend source directory"):
                    module.build()
                self.assertFalse((Path(tmp) / "offline_build").exists())
            finally:
                os.chdir(previous)

    def test_refuses_existing_pwa_output(self):
        with tempfile.TemporaryDirectory() as tmp:
            previous, old_file = os.getcwd(), module.__file__
            try:
                module.__file__ = str(Path(tmp) / "build_offline.py")
                os.chdir(tmp)
                target = Path(tmp) / "offline_build"
                target.mkdir()
                marker = target / "flight-oauth-transport.js"
                marker.write_text("unchanged", encoding="utf-8")
                with self.assertRaisesRegex(RuntimeError, "existing PWA"):
                    module.build()
                self.assertEqual(marker.read_text(encoding="utf-8"), "unchanged")
                self.assertFalse((target / "index.html").exists())
            finally:
                module.__file__ = old_file
                os.chdir(previous)


if __name__ == "__main__":
    unittest.main()
