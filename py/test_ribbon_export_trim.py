#!/usr/bin/env python3
"""Self-test for py/ribbon_export_trim.py (FU-180, aeBibleAddin follow-up register, 2026-12-26): --check writes nothing, lists
each file that regeneration would change and exits 1; a normal run writes the trimmed modules (CRLF) and RoutineLog.md (LF).
Every case runs on a small made-up src/ folder in a temporary directory, never on the real aeRibbon/src.

Run (WSL, like every Python tool here):  python3 -I py/test_ribbon_export_trim.py
"""
import contextlib
import importlib.util
import io
import sys
import tempfile
import unittest
from pathlib import Path

sys.dont_write_bytecode = True  # do not leave py/__pycache__ behind

HERE = Path(__file__).resolve().parent
SPEC = importlib.util.spec_from_file_location("ribbon_export_trim", HERE / "ribbon_export_trim.py")
trim = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(trim)

RIBBON_XML = '<customUI xmlns="x"><ribbon><button id="b1" onAction="OnNav"/></ribbon></customUI>\n'
RIBBON_CLASS = (
    'VERSION 1.0 CLASS\nAttribute VB_Name = "aeRibbonClass"\nOption Explicit\n'
    'Public Sub OnNav(control As Object)\n    Helper\nEnd Sub\n'
    'Private Sub Helper()\n    Debug.Print "kept"\nEnd Sub\n'
    'Private Sub Unused()\n    Debug.Print "dropped"\nEnd Sub\n'
)
EMPTY_MODULE = 'Attribute VB_Name = "{name}"\nOption Explicit\n'
OUTPUT_COUNT = len(trim.TRIM_FILES) + len(trim.ASIS_FILES) + 1  # every module and RoutineLog.md


class Fixture:
    """A made-up repository: ribbon XML, a src/ folder with every TRIM and AS-IS module, an empty aeRibbon output."""

    def __init__(self, root: Path):
        self.src = root / "src"
        self.out = root / "aeRibbon" / "src"
        self.log = root / "aeRibbon" / "RoutineLog.md"
        self.xml = root / "customUI14backupRWB.xml"
        self.src.mkdir(parents=True)
        self.xml.write_text(RIBBON_XML, encoding="utf-8")
        for fname in trim.TRIM_FILES + trim.ASIS_FILES:
            text = RIBBON_CLASS if fname == "aeRibbonClass.cls" else EMPTY_MODULE.format(name=fname.split(".")[0])
            (self.src / fname).write_text(text, encoding="utf-8", newline="\r\n")

    def run(self, check):
        printed = io.StringIO()
        with contextlib.redirect_stdout(printed):
            code = trim.run(check, src_dir=self.src, out_dir=self.out, log_path=self.log, ribbon_xml=self.xml)
        return code, printed.getvalue()

    def snapshot(self):
        root = self.out.parent
        return {path: path.read_bytes() for path in root.rglob("*") if path.is_file()} if root.exists() else {}

    def edit_src(self, old, new):
        path = self.src / "aeRibbonClass.cls"
        path.write_bytes(path.read_bytes().replace(old.encode(), new.encode()))


class Check(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.repo = Fixture(Path(self.tmp.name))

    def tearDown(self):
        self.tmp.cleanup()

    def test_check_on_missing_output_lists_every_file_and_creates_nothing(self):
        code, printed = self.repo.run(check=True)
        self.assertEqual(code, trim.EXIT_DRIFT)
        self.assertEqual(printed.count("WOULD CHANGE"), OUTPUT_COUNT)
        self.assertFalse(self.repo.out.parent.exists())

    def test_check_after_a_write_passes(self):
        self.assertEqual(self.repo.run(check=False)[0], trim.EXIT_OK)
        code, printed = self.repo.run(check=True)
        self.assertEqual(code, trim.EXIT_OK)
        self.assertIn("CHECK OK", printed)

    def test_a_changed_kept_routine_fails_the_check_and_nothing_is_written(self):
        self.repo.run(check=False)
        before = self.repo.snapshot()
        self.repo.edit_src('"kept"', '"kept, changed"')
        code, printed = self.repo.run(check=True)
        self.assertEqual(code, trim.EXIT_DRIFT)
        self.assertEqual(printed.count("WOULD CHANGE"), 1)
        self.assertIn("aeRibbonClass.cls", printed)
        self.assertEqual(self.repo.snapshot(), before)

    def test_a_changed_dropped_routine_does_not_fail_the_check(self):
        self.repo.run(check=False)
        self.repo.edit_src('"dropped"', '"dropped, changed"')
        self.assertEqual(self.repo.run(check=True)[0], trim.EXIT_OK)

    def test_a_new_reachable_routine_changes_the_module_and_the_log(self):
        self.repo.run(check=False)
        self.repo.edit_src("    Helper\r\n", "    Helper\r\n    Unused\r\n")
        code, printed = self.repo.run(check=True)
        self.assertEqual(code, trim.EXIT_DRIFT)
        self.assertIn("aeRibbonClass.cls", printed)
        self.assertIn("RoutineLog.md", printed)


class Write(unittest.TestCase):
    def test_write_keeps_reachable_routines_with_crlf_and_a_lf_log(self):
        with tempfile.TemporaryDirectory() as tmp:
            repo = Fixture(Path(tmp))
            self.assertEqual(repo.run(check=False)[0], trim.EXIT_OK)
            module = (repo.out / "aeRibbonClass.cls").read_bytes()
            log = repo.log.read_bytes()
        self.assertIn(b"Sub Helper()\r\n", module)
        self.assertNotIn(b"Unused", module)
        self.assertNotIn(b"\n", module.replace(b"\r\n", b""))
        self.assertNotIn(b"\r", log)
        self.assertIn(b"| aeRibbonClass.cls | Unused | REMOVED |", log)


if __name__ == "__main__":
    unittest.main()
