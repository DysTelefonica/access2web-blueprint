#!/usr/bin/env python3
"""Solape de workflows (#783, #1735): la detección compartida, sin red ni git.

El gate del merge y el preflight local usan `shared_workflow_files`; aquí se fija
el criterio puro. Los casos con git real están en la suite del preflight.
"""

import importlib.util
import unittest
from pathlib import Path

MODULE = Path(__file__).resolve().parents[1] / "workflow_overlap.py"
spec = importlib.util.spec_from_file_location("workflow_overlap_under_test", MODULE)
OVERLAP = importlib.util.module_from_spec(spec)
spec.loader.exec_module(OVERLAP)

CI = ".github/workflows/ci.yml"
LINT = ".github/workflows/lint.yml"


class SharedWorkflowFilesTests(unittest.TestCase):
    def test_the_same_workflow_changed_on_both_sides_is_shared(self):
        self.assertEqual(OVERLAP.shared_workflow_files([CI, "src/a.py"], [CI, "docs/b.md"]), [CI])

    def test_different_workflows_do_not_overlap(self):
        self.assertEqual(OVERLAP.shared_workflow_files([CI], [LINT]), [])

    def test_a_branch_that_does_not_touch_workflows_has_no_overlap(self):
        self.assertEqual(OVERLAP.shared_workflow_files(["docs/a.md"], [CI]), [])

    def test_a_branch_that_only_touches_workflows_is_not_an_overlap_without_the_base(self):
        self.assertEqual(OVERLAP.shared_workflow_files([CI], ["docs/a.md"]), [])


if __name__ == "__main__":
    unittest.main()
