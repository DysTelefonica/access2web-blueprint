#!/usr/bin/env python3
# ci-pattern asset tests — auditor de respaldo con estado (DysTelefonica/team-skills#1940)
"""Auditor de respaldo (caja negra): lee el último SHA auditado, audita `último..HEAD` con la lógica del
detective post-push, deduplica por `incident-sha` y falla cerrado (2) si no puede leer el estado.
La API es el doble HTTP local de runner-controls; solo stdlib."""
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from _github_stub import github_stub, stub_env
from test_push_compliance import BASE, REPO, SHA, base_state, contract

ASSET = Path(__file__).resolve().parent.parent / "check_push_backup.py"
STATE_URL = f"https://github.com/{REPO}/issues/5"
INCIDENT_URL = f"https://github.com/{REPO}/issues/9"


def state_issue(last: str = BASE, number: int = 5) -> dict:
    return {"number": number, "state": "open", "html_url": STATE_URL, "title": "push-audit-state: main",
            "labels": [{"name": "push-audit-state"}], "body": f"<!-- last-audited-sha: {last} -->"}


def backed_state(*issues: dict) -> dict:
    state = base_state()
    state["base_tips"] = {"main": SHA}
    state["issue_list"] = list(issues)
    return state


def violating(state: dict) -> dict:
    state["pulls"][SHA] = []  # el commit llegó a main sin PR mergeado
    return state


class BackupAuditorTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name)
        self.addCleanup(self._tmp.cleanup)

    def run_audit(self, state: dict, *extra: str, branch: str = "main") -> subprocess.CompletedProcess:
        (self.root / "contract.json").write_text(json.dumps(contract()), encoding="utf-8")
        with github_stub(self.root / "state.json", state) as base:
            return subprocess.run(
                [sys.executable, str(ASSET), "--repo", REPO, "--branch", branch,
                 "--contract", str(self.root / "contract.json"),
                 "--wait-seconds", "0", "--poll-seconds", "1", *extra],
                capture_output=True, text=True, env=stub_env(base), timeout=60)

    def final(self) -> dict:
        return json.loads((self.root / "state.json").read_text(encoding="utf-8"))

    def writes(self) -> list:
        return [call for call in self.final()["calls"] if not call.startswith("GET ")]

    def test_clean_range_exits_zero_and_advances_the_state_to_head(self) -> None:
        proc = self.run_audit(backed_state(state_issue()))
        self.assertEqual(proc.returncode, 0, proc.stdout + proc.stderr)
        final = self.final()
        self.assertEqual(final["created_issues"], [])
        self.assertTrue(any(f"compare/{BASE}...{SHA}" in c for c in final["calls"]), final["calls"])
        self.assertEqual(final["patched_issues"],
                         [{"number": 5, "body": f"<!-- last-audited-sha: {SHA} -->"}])

    def test_state_equal_to_head_audits_nothing(self) -> None:
        proc = self.run_audit(backed_state(state_issue(SHA)))
        self.assertEqual(proc.returncode, 0, proc.stdout + proc.stderr)
        self.assertEqual(self.writes(), [])
        self.assertFalse(any("/compare/" in c for c in self.final()["calls"]))

    def test_violation_opens_the_incident_with_marker_and_advances_the_state(self) -> None:
        proc = self.run_audit(violating(backed_state(state_issue())))
        self.assertEqual(proc.returncode, 1, proc.stdout + proc.stderr)
        final = self.final()
        self.assertEqual(len(final["created_issues"]), 1, final)
        created = final["created_issues"][0]
        self.assertIn(f"<!-- incident-sha: {SHA} -->", created["body"])
        self.assertEqual(created["labels"], ["priority:p0"])
        self.assertIn(f"{BASE}..{SHA}", created["body"])
        self.assertEqual([p["number"] for p in final["patched_issues"]], [5])
        self.assertIn("INCIDENT ISSUE", proc.stdout)

    def test_open_incident_with_same_marker_gets_a_comment_not_a_second_issue(self) -> None:
        incident = {"number": 9, "state": "open", "html_url": INCIDENT_URL,
                    "title": "[P0] incident", "labels": [{"name": "priority:p0"}],
                    "body": f"previo\n<!-- incident-sha: {SHA} -->"}
        proc = self.run_audit(violating(backed_state(state_issue(), incident)))
        self.assertEqual(proc.returncode, 1, proc.stdout + proc.stderr)
        final = self.final()
        self.assertEqual(final["created_issues"], [])
        self.assertEqual([c["path"] for c in final["comments"]], [f"repos/{REPO}/issues/9/comments"])
        self.assertIn(INCIDENT_URL, proc.stdout)
        self.assertEqual([p["number"] for p in final["patched_issues"]], [5])

    def test_incident_with_another_marker_does_not_dedupe(self) -> None:
        other = {"number": 9, "state": "open", "html_url": INCIDENT_URL, "title": "[P0] incident",
                 "labels": [{"name": "priority:p0"}], "body": f"<!-- incident-sha: {BASE} -->"}
        proc = self.run_audit(violating(backed_state(state_issue(), other)))
        self.assertEqual(proc.returncode, 1, proc.stdout + proc.stderr)
        self.assertEqual(len(self.final()["created_issues"]), 1)

    def test_missing_state_fails_closed_without_writing(self) -> None:
        proc = self.run_audit(backed_state())
        self.assertEqual(proc.returncode, 2, proc.stdout + proc.stderr)
        self.assertIn("--bootstrap", proc.stderr)
        self.assertEqual(self.writes(), [])

    def test_errors_and_findings_cite_the_hr_and_the_gate_path(self) -> None:
        cita = "[HR-34 assets/runner-controls/check_push_backup.py]"
        failed = self.run_audit(backed_state())
        self.assertTrue(failed.stderr.startswith(f"{cita} fail-closed:"), failed.stderr)
        found = self.run_audit(violating(backed_state(state_issue())))
        self.assertIn(f"{cita}   VIOLATION", found.stdout)

    def test_bootstrap_creates_the_state_at_head_and_audits_nothing(self) -> None:
        proc = self.run_audit(backed_state(), "--bootstrap")
        self.assertEqual(proc.returncode, 0, proc.stdout + proc.stderr)
        created = self.final()["created_issues"]
        self.assertEqual(len(created), 1)
        self.assertEqual(created[0]["title"], "push-audit-state: main")
        self.assertEqual(created[0]["labels"], ["push-audit-state"])
        self.assertIn(f"<!-- last-audited-sha: {SHA} -->", created[0]["body"])
        self.assertFalse(any("/compare/" in c for c in self.final()["calls"]))

    def test_bootstrap_does_not_overwrite_an_existing_state(self) -> None:
        proc = self.run_audit(backed_state(state_issue()), "--bootstrap")
        self.assertEqual(proc.returncode, 2, proc.stdout + proc.stderr)
        self.assertEqual(self.writes(), [])

    def test_unreadable_state_fails_closed(self) -> None:
        state = backed_state(state_issue())
        state["issue_list_error"] = True
        proc = self.run_audit(state)
        self.assertEqual(proc.returncode, 2, proc.stdout + proc.stderr)
        self.assertEqual(self.writes(), [])

    def test_two_state_issues_fail_closed(self) -> None:
        proc = self.run_audit(backed_state(state_issue(), state_issue(number=6)))
        self.assertEqual(proc.returncode, 2, proc.stdout + proc.stderr)
        self.assertEqual(self.writes(), [])

    def test_state_without_a_sha_marker_fails_closed(self) -> None:
        broken = {**state_issue(), "body": "sin marcador"}
        proc = self.run_audit(backed_state(broken))
        self.assertEqual(proc.returncode, 2, proc.stdout + proc.stderr)
        self.assertEqual(self.writes(), [])

    def test_unreadable_head_fails_closed_and_keeps_the_state(self) -> None:
        state = backed_state(state_issue())
        state["base_tips"] = {}
        proc = self.run_audit(state)
        self.assertEqual(proc.returncode, 2, proc.stdout + proc.stderr)
        self.assertEqual(self.writes(), [])

    def test_range_the_api_cannot_return_in_full_keeps_the_state(self) -> None:
        state = backed_state(state_issue())
        state["compare"] = {"total_commits": 300, "commits": state["compare"]["commits"]}
        proc = self.run_audit(state)
        self.assertEqual(proc.returncode, 2, proc.stdout + proc.stderr)
        self.assertEqual(self.writes(), [])

    def test_branch_not_protected_by_contract_fails_closed(self) -> None:
        proc = self.run_audit(backed_state(state_issue()), branch="feature")
        self.assertEqual(proc.returncode, 2, proc.stdout + proc.stderr)
        self.assertEqual(self.writes(), [])

    def test_incident_not_opened_leaves_the_state_unchanged(self) -> None:
        state = violating(backed_state(state_issue()))
        state["issue_post_error"] = True
        proc = self.run_audit(state)
        self.assertEqual(proc.returncode, 2, proc.stdout + proc.stderr)
        self.assertNotIn("patched_issues", self.final())


if __name__ == "__main__":
    unittest.main()
