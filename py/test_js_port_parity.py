#!/usr/bin/env python3
"""Self-test for py/js_port_parity.py's wiring tiers (added 2026-10-21).

Builds a tiny fake aeBibleAddin tree in a temp folder and checks that each Case lands in the
expected tier, including the two situations that broke the older name-matching heuristic:
a pure core that is only passed as an ARGUMENT to a tested/hooked wrapper, and the UI walk
not leaking into audit-spike.ts through wireUpAuditSpike.

Run (WSL, like every Python tool here):  python3 -I py/test_js_port_parity.py
"""
import importlib.util
import sys
import tempfile
import unittest
from pathlib import Path

sys.dont_write_bytecode = True  # do not leave py/__pycache__ behind

HERE = Path(__file__).resolve().parent
SPEC = importlib.util.spec_from_file_location("js_port_parity", HERE / "js_port_parity.py")
parity = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(parity)

FILES = {
    "taskpane/src/taskpane.ts": """\
import { uiFn } from './x'
import { wireUp } from './audit-spike'
import { helperUser } from './y'
import * as ns from './barrel'
import { renamedOne as local, type T } from './reexp.js'
export function boot() {
  wireUp()
  helperUser('a')
  ns.viaBarrel()
  local()
  return uiFn()
}
""",
    "taskpane/src/audit-spike.ts": """\
import { wrapSpike, coreHooked } from './x'
import { sameName } from './w'
export function wireUp() {
  return { hook: () => wrapSpike(1), other: () => coreHooked(), third: () => sameName() }
}
""",
    # FU-182: y.ts is reached by the UI and has a PARAMETER named like the Case 907 function of w.ts.
    "taskpane/src/y.ts": """\
export function helperUser(sameName: string) {
  return sameName.length
}
""",
    "taskpane/src/w.ts": """\
// Case 907 - called only by a console hook; its name is also a parameter in y.ts
export function sameName() {
  return 7
}
""",
    "taskpane/src/barrel.ts": """\
export * from './v'
""",
    "taskpane/src/v.ts": """\
// Case 908 - reached by the UI through a namespace import of an export-star barrel
export function viaBarrel() {
  return 8
}
""",
    "taskpane/src/reexp.ts": """\
export { original as renamedOne } from './z'
""",
    "taskpane/src/z.ts": """\
// Case 909 - reached by the UI through an aliased re-export and an aliased import
export function original() {
  return 9
}
""",
    "taskpane/src/x.ts": """\
// Case 901 - reachable from the UI
export function uiFn() {
  return 1
}

// Case 902 - a pure core only PASSED to a wrapper that the console hooks call
export function coreSpike() {
  return 2
}
export function wrapSpike(c: number) {
  return run(c, coreSpike)
}

// Case 903 - tested, but no UI path and no hook
export function testedOnly() {
  return 3
}

// Case 904 - nothing reaches it
export function nowhere() {
  return 4
}

// Case 906 - called directly by a console hook
export function coreHooked() {
  return 6
}

// Case 905 is only mentioned in prose, with no function below it.
""",
    "taskpane/src/x.test.ts": """\
import { testedOnly, wrapSpike } from './x'
testedOnly()
wrapSpike(1)
""",
}


class WiringTiers(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls._tmp = tempfile.TemporaryDirectory()
        root = Path(cls._tmp.name)
        for rel, body in FILES.items():
            path = root / rel
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text(body, encoding="utf-8")
        cls.status = parity.load_js_status(root)

    @classmethod
    def tearDownClass(cls):
        cls._tmp.cleanup()

    def tier(self, case):
        return self.status[case]["status"]

    def test_ui_reachable_is_live(self):
        self.assertEqual(self.tier(901), "LIVE-WIRED")

    def test_core_passed_to_a_hooked_wrapper_is_spike_wired(self):
        # the core is never called by name outside the wrapper; the wrapper is called by the hook
        self.assertEqual(self.tier(902), "SPIKE-WIRED")

    def test_ui_walk_does_not_leak_into_the_console_hooks(self):
        # taskpane.ts calls wireUp (in audit-spike.ts); that must not make hooked functions LIVE
        self.assertEqual(self.tier(906), "SPIKE-WIRED")

    def test_tested_but_unwired_is_an_orphan(self):
        self.assertEqual(self.tier(903), "TESTED-ONLY")

    def test_unreferenced_function_is_ported_not_wired(self):
        self.assertEqual(self.tier(904), "PORTED-NOT-WIRED")

    def test_prose_only_mention_stays_mentioned(self):
        self.assertEqual(self.tier(905), "MENTIONED")

    def test_a_same_named_identifier_in_another_file_is_not_a_call(self):
        # FU-182: before, the parameter `sameName` in the UI-reached y.ts made w.ts's sameName LIVE
        self.assertEqual(self.tier(907), "SPIKE-WIRED")

    def test_namespace_import_through_an_export_star_barrel_is_followed(self):
        self.assertEqual(self.tier(908), "LIVE-WIRED")

    def test_aliased_reexport_and_aliased_import_are_followed(self):
        self.assertEqual(self.tier(909), "LIVE-WIRED")

    def test_strip_code_ignores_comments_imports_and_urls(self):
        code = parity.strip_code(
            "import { foo } from './a'\n// call foo( here\nconst u = 'https://x.y/z'\n/* foo */\nexport function bar() { return 1 }\n"
        )
        self.assertNotIn("foo", code)
        self.assertIn("https://x.y/z", code)
        self.assertIn("bar", code)


class TestListCases(unittest.TestCase):
    """R1217-19 MP-2 (2026-12-31): the Case numbers come from the one-line DispatchTest and the test list files."""

    def test_one_line_cases_and_case_lines_give_their_numbers(self):
        block = [
            "Private Sub DispatchTest(ByVal TestNum As Long)",
            "    Select Case TestNum",
            "    Case 1: ResultArray(TestNum) = CountA",
            "    Case 2: ResultArray(TestNum) = CountB(\"a: b\")",
            "    Case 3",
            "    Case 4 To 5, 6",
            "    Case Else: Debug.Print \"none\"",
            "    End Select",
        ]
        self.assertEqual(parity.parse_vba_case_numbers(block), {1, 2, 3, 4, 5, 6})

    def test_the_list_numbers_and_the_described_numbers(self):
        with tempfile.TemporaryDirectory() as folder:
            tsv = Path(folder) / "tests.tsv"
            text = Path(folder) / "tests.en-US.txt"
            tsv.write_text("# comment\n1\t0\t-\tCountA\tCountA\n2\t0\t-\tCountB\tCountB\n", encoding="utf-8")
            text.write_text("# comment\n1 = Rule: one = 1\n2.hint = a hint only\n", encoding="utf-8")
            saved = (parity.TEST_LIST_FILE, parity.TEST_TEXT_FILE)
            parity.TEST_LIST_FILE, parity.TEST_TEXT_FILE = tsv, text
            try:
                self.assertEqual(parity.test_list_numbers(), {1, 2})
                self.assertEqual(parity.description_numbers(), {1}, "Test 2 has a hint but no description")
            finally:
                parity.TEST_LIST_FILE, parity.TEST_TEXT_FILE = saved

    def test_the_real_files_agree(self):
        max_tests, expected, issues = parity.load_vba_cases()
        self.assertEqual(issues, [])
        self.assertEqual(expected, set(range(1, max_tests + 1)))


if __name__ == "__main__":
    unittest.main(verbosity=2)
