#!/usr/bin/env python3
"""Self-test for py/quality_ratchet.py (R1217-7, 2026-12-17): each rule on a small piece of code, the ratchet's arithmetic, and the
real py/ tools against the stored baseline.

Run (WSL, like every Python tool here):  python3 -I py/test_quality_ratchet.py
"""
import importlib.util
import sys
import unittest
from pathlib import Path

sys.dont_write_bytecode = True  # do not leave py/__pycache__ behind

HERE = Path(__file__).resolve().parent
SPEC = importlib.util.spec_from_file_location("quality_ratchet", HERE / "quality_ratchet.py")
ratchet = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(ratchet)


def kinds(text):
    return [fault[0] for fault in ratchet.faults_of(text)]


class Rules(unittest.TestCase):
    def test_clean_code_has_no_fault(self):
        self.assertEqual(kinds("LIMIT = 40\n\n\ndef twice(value):\n    return value * 2\n"), [])

    def test_a_long_line(self):
        self.assertEqual(kinds("NAME = '" + "x" * ratchet.MAX_COLUMNS + "'\n"), ["columns"])

    def test_a_long_function(self):
        body = "".join("    total = 0\n" for _ in range(ratchet.MAX_FUNCTION_LINES))
        self.assertEqual(kinds("def long_one():\n" + body), ["length"])

    def test_one_letter_names_and_the_underscore(self):
        found = kinds("def f(x):\n    for i in range(x):\n        pass\n    _ = [y for y in x]\n    return x\n")
        self.assertEqual(found.count("names"), 3, "x, i and y; not the underscore, not the function name f")

    def test_numbers_inside_code_and_named_constants(self):
        self.assertEqual(kinds("def wait():\n    return 5\n"), ["numbers"])
        self.assertEqual(kinds("TIMEOUT = 5\nLIMITS = {'a': 7}\n"), [], "values of UPPER_CASE module constants are named")
        self.assertEqual(kinds("def step(value):\n    return value - 1 + 2 * 0\n"), [], "0, 1, 2 and -1 are allowed")
        self.assertEqual(kinds("lower = 3\n"), ["numbers"], "a lower-case module name is not a constant")
        self.assertEqual(kinds("FLAG = True\n\n\ndef on():\n    return False\n"), [], "booleans are not numbers")


class Arithmetic(unittest.TestCase):
    def test_increases_and_lowered(self):
        baseline = {"a.py": {"names": 3}}
        current = {"a.py": {"columns": 0, "length": 0, "names": 4, "numbers": 0},
                   "b.py": {"columns": 1, "length": 0, "names": 0, "numbers": 0}}
        self.assertEqual(ratchet.increases(baseline, current), ["a.py: names 4 (baseline 3)", "b.py: columns 1 (baseline 0)"])
        better = {"a.py": {"columns": 0, "length": 0, "names": 2, "numbers": 0}}
        self.assertEqual(ratchet.lowered(baseline, better), {"a.py": {"names": 2}})
        self.assertEqual(ratchet.lowered(baseline, {"a.py": dict.fromkeys(ratchet.KINDS, 0)}), {}, "a clean file leaves the table")


class RealTools(unittest.TestCase):
    def test_the_tools_are_no_worse_than_the_baseline(self):
        current = {name: ratchet.counts_of(found) for name, found in ratchet.measure_all().items()}
        self.assertEqual(ratchet.increases(ratchet.load_baseline(), current), [])

    def test_the_ratchet_itself_and_the_tests_are_clean_or_not_measured(self):
        self.assertEqual(ratchet.faults_of((HERE / "quality_ratchet.py").read_text(encoding="utf8")), [])
        self.assertNotIn("test_quality_ratchet.py", [path.name for path in ratchet.measured_files()])


if __name__ == "__main__":
    unittest.main()
