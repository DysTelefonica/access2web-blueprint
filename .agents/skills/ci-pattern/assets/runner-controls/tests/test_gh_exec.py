#!/usr/bin/env python3
"""`gh_exec.py`: los helpers `gh api` que comparte `rerun_run.py` (#1978). Stdlib exclusivamente.

Sacados de `safe_merge.py` sin cambio de comportamiento. Estos tests fijan que `rerun_run` los usa
desde aqui y que sus fallos siguen siendo `MergeFailClosedError` (exit 2, HR-3).
"""
import sys
import unittest
from pathlib import Path

ASSET_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ASSET_DIR))

import gh_exec  # noqa: E402
import rerun_run  # noqa: E402


class SharedHelpersTest(unittest.TestCase):
    def test_rerun_run_uses_the_shared_helpers(self):
        self.assertIs(rerun_run.gh_json, gh_exec.gh_json)
        self.assertIs(rerun_run.run_command, gh_exec.run_command)
        self.assertIs(rerun_run.MergeFailClosedError, gh_exec.MergeFailClosedError)
        self.assertEqual(rerun_run.GH_TIMEOUT, gh_exec.GH_TIMEOUT)

    def test_the_api_failures_are_fail_closed_errors(self):
        for error in (gh_exec.GhCallFailedError("x"), gh_exec.GhApiFailedError(1, "boom"),
                      gh_exec.GhJsonInvalidError("bad")):
            with self.subTest(error=type(error).__name__):
                self.assertIsInstance(error, gh_exec.MergeFailClosedError)

    def test_gh_api_failure_message_names_the_code_and_stderr(self):
        message = str(gh_exec.GhApiFailedError(22, "Not Found"))
        self.assertIn("22", message)
        self.assertIn("Not Found", message)


if __name__ == "__main__":
    unittest.main()
