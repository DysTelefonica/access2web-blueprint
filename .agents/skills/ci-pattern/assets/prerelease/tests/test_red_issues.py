#!/usr/bin/env python3
"""#1929: la noche en rojo abre una issue prioritaria por job rojo (red_issues.py).

Un test por regla. La API se inyecta: un fake en memoria, sin red.
"""

import importlib.util
import unittest
import urllib.parse
from pathlib import Path

ASSET = Path(__file__).resolve().parents[1] / "red_issues.py"
spec = importlib.util.spec_from_file_location("red_issues", ASSET)
RI = importlib.util.module_from_spec(spec)
spec.loader.exec_module(RI)

REPO = "DysTelefonica/example"
RUN = 4242
SHA = "a" * 40
URL = "https://github.com/DysTelefonica/example/actions/runs/4242"


class FakeApi:
    """Stand-in del cliente REST: issues abiertas, comentarios y etiquetas en memoria."""

    def __init__(self, open_issues=(), labels=(), fail_on=None):
        self.issues = [dict(i) for i in open_issues]
        self.comments = {}
        self.labels = set(labels)
        self.created = []
        self.fail_on = fail_on
        self.next_number = 900

    def __call__(self, method, path, body=None):
        if self.fail_on and self.fail_on in path:
            raise RI.ApiError("boom", status=500)
        if method == "GET" and path.startswith(f"repos/{REPO}/labels/"):
            name = urllib.parse.unquote(path.rsplit("/", 1)[1])
            return {"name": name} if name in self.labels else None
        if method == "POST" and path == f"repos/{REPO}/labels":
            self.labels.add(body["name"])
            return body
        if method == "GET" and path.startswith(f"repos/{REPO}/issues?"):
            return [i for i in self.issues if RI.FIX_LABEL in i["labels"]]
        if method == "POST" and path == f"repos/{REPO}/issues":
            self.next_number += 1
            issue = {"number": self.next_number, "title": body["title"], "labels": body["labels"],
                     "body": body["body"], "state": "open"}
            self.issues.append(issue)
            self.created.append(issue)
            return issue
        route = path.split("?")[0]
        if route.startswith(f"repos/{REPO}/issues/") and route.endswith("/comments"):
            number = int(route.split("/")[4])
            if method == "GET":
                return [{"body": c} for c in self.comments.get(number, [])]
            self.comments.setdefault(number, []).append(body["body"])
            return {"body": body["body"]}
        raise AssertionError(f"ruta no prevista: {method} {path}")


def needs(**results):
    return {job: {"result": result} for job, result in results.items()}


def run_report(api, jobs):
    return RI.report(api, REPO, RI.RunInfo(RUN, URL, SHA), jobs)


def open_issue(number, job):
    return {"number": number, "title": f"{RI.TITLE_PREFIX}{job}", "labels": [RI.FIX_LABEL], "state": "open"}


class RedJobsTest(unittest.TestCase):
    def test_t2_failure_and_cancelled_are_red_and_success_is_not(self):
        jobs = needs(build="failure", **{"e2e-full": "cancelled", "trivy": "success", "gate": "skipped"})
        self.assertEqual(RI.red_jobs(jobs), ["build", "e2e-full"])

    def test_t7_a_failed_candidate_counts_as_red(self):
        self.assertEqual(RI.red_jobs(needs(candidate="failure", build="success")), ["candidate"])


class ReportTest(unittest.TestCase):
    def test_t3_a_red_job_without_an_open_issue_opens_one_with_the_label(self):
        api = FakeApi(labels={RI.FIX_LABEL})
        summary = run_report(api, needs(build="failure"))
        self.assertEqual(len(api.created), 1)
        self.assertEqual(api.created[0]["title"], f"{RI.TITLE_PREFIX}build")
        self.assertEqual(api.created[0]["labels"], [RI.FIX_LABEL])
        self.assertIn(URL, api.created[0]["body"])
        self.assertIn(SHA, api.created[0]["body"])
        self.assertEqual(summary.created, 1)

    def test_t4_a_red_job_with_an_open_issue_comments_and_does_not_open_another(self):
        api = FakeApi(open_issues=[open_issue(7, "build")], labels={RI.FIX_LABEL})
        run_report(api, needs(build="failure"))
        self.assertEqual(api.created, [])
        self.assertEqual(len(api.comments[7]), 1)
        self.assertIn(URL, api.comments[7][0])
        self.assertIn(SHA, api.comments[7][0])

    def test_t5_the_same_run_twice_does_not_repeat_the_comment(self):
        api = FakeApi(open_issues=[open_issue(7, "build")], labels={RI.FIX_LABEL})
        run_report(api, needs(build="failure"))
        run_report(api, needs(build="failure"))
        self.assertEqual(len(api.comments[7]), 1)

    def test_t6_a_missing_label_is_created_and_an_unreadable_api_fails_closed(self):
        api = FakeApi(labels=set())
        run_report(api, needs(build="failure"))
        self.assertIn(RI.FIX_LABEL, api.labels)
        broken = FakeApi(labels={RI.FIX_LABEL}, fail_on="issues?")
        with self.assertRaises(RI.ReportError):
            run_report(broken, needs(build="failure"))
        self.assertEqual(broken.created, [])

    def test_t8_a_green_night_creates_nothing_and_comments_the_open_issues(self):
        api = FakeApi(open_issues=[open_issue(7, "build")], labels={RI.FIX_LABEL})
        summary = run_report(api, needs(build="success", candidate="success"))
        self.assertEqual(api.created, [])
        self.assertEqual(summary.created, 0)
        self.assertEqual(len(api.comments[7]), 1)
        self.assertIn("Verde en run", api.comments[7][0])
        self.assertIn(URL, api.comments[7][0])

    def test_green_night_without_open_issues_is_silent(self):
        api = FakeApi(labels={RI.FIX_LABEL})
        run_report(api, needs(build="success"))
        self.assertEqual(api.created, [])
        self.assertEqual(api.comments, {})


if __name__ == "__main__":
    unittest.main()
