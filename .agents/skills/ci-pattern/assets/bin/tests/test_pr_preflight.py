#!/usr/bin/env python3
"""Suite de paridad de `ci-pattern pr preflight` (#865).

Verifica que el preflight emite el mismo veredicto y texto que cada gate
individual reutilizado, sin reglas nuevas ni copia de lógica. Cada caso
carga el módulo en proceso (mismo patrón que las suites de gate) y
compara contra el texto literal que el gate emite.
"""

from __future__ import annotations

import ast
import http.client
import importlib.machinery
import importlib.util
import io
import json
import os
import subprocess
import sys
import tempfile
import threading
import unittest
import uuid
from contextlib import redirect_stderr, redirect_stdout
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "tests"))
from _cp1252_locale import run_code_under_cp1252_locale  # noqa: E402
from _fake_gh import GH_ENV, guard_fake_gh, install_fake_gh  # noqa: E402

PREFLIGHT = Path(__file__).resolve().parents[1] / "pr_preflight.py"
CLI = PREFLIGHT.parent / "ci-pattern"
ISSUE_SPEC_GATE = Path(__file__).resolve().parents[2] / "issue-spec" / "check_issue_spec.py"
PR_SIZE_GATE = PREFLIGHT.parent.parent / "pr-size" / "check_pr_size.py"
BRANCH_NAME_GATE = Path(__file__).resolve().parents[2] / "branch-name" / "check_branch_name.py"
PR_CONTRACT_GATE = Path(__file__).resolve().parents[2] / "pr-contract" / "check_pr_contract.py"
CI_YML = ".github/workflows/ci.yml"
LINT_YML = ".github/workflows/lint.yml"
DEFAULT_BRANCH_PATTERN = (
    r"^(feat|fix|chore|docs|style|refactor|perf|test|build|ci|revert)/[a-z0-9._-]+$")


def _load(name, path):
    spec = importlib.util.spec_from_loader(
        name, importlib.machinery.SourceFileLoader(name, str(path)))
    mod = importlib.util.module_from_spec(spec)
    sys.modules[name] = mod
    spec.loader.exec_module(mod)
    return mod


def _run_cli(*argv):
    env = {k: v for k, v in os.environ.items()
           if k not in ("GITHUB_TOKEN", "GITHUB_EVENT_PATH")}
    env["GITHUB_API_URL"] = "http://127.0.0.1:9"
    proc = subprocess.run(  # noqa: S603 — CLI del propio repo, args controlados.
        [sys.executable, str(PREFLIGHT), *argv],
        capture_output=True, text=True, check=False, env=env)
    return proc.returncode, proc.stdout, proc.stderr


def _invoke(preflight, kwargs):
    kwargs.setdefault("branch", None)
    out, err = io.StringIO(), io.StringIO()
    with redirect_stdout(out), redirect_stderr(err):
        code = preflight.run_preflight(**kwargs)
    return code, out.getvalue(), err.getvalue()


def _body_file(tmp, body):
    path = Path(tmp) / "body.md"
    path.write_text(body, encoding="utf-8")
    return str(path)


def _git(repo, *args):
    proc = subprocess.run(  # noqa: S603 — git del fixture, args controlados.
        ["git", "-C", str(repo), *args],
        capture_output=True, text=True, check=False, timeout=30)
    if proc.returncode != 0:
        raise AssertionError(f"git {' '.join(args)} failed: {proc.stderr}")
    return proc


def _draft_repo(tmp, changed_lines):
    repo = Path(tmp) / "repo"
    repo.mkdir()
    _git(repo, "init", "-q", "-b", "main")
    _git(repo, "config", "user.name", "preflight fixture")
    _git(repo, "config", "user.email", "preflight@example.invalid")
    (repo / "base.txt").write_text("base\n", encoding="utf-8")
    _git(repo, "add", "base.txt")
    _git(repo, "commit", "-q", "-m", "chore: base")
    _git(repo, "switch", "-q", "-c", "feature/draft")
    (repo / "change.txt").write_text(
        "".join(f"line {index}\n" for index in range(changed_lines)),
        encoding="utf-8")
    _git(repo, "add", "change.txt")
    _git(repo, "commit", "-q", "-m", "feat: draft")
    return repo


def _canonical_issue(body):
    return subprocess.run(  # noqa: S603 — gate canónico, args controlados.
        [sys.executable, str(ISSUE_SPEC_GATE), "local", "--body-file", str(body)],
        capture_output=True, text=True, check=False, timeout=30)


def _canonical_size(repo, labels):
    label_arg = ",".join(labels) or ","
    return subprocess.run(  # noqa: S603 — gate canónico, args controlados.
        [sys.executable, str(PR_SIZE_GATE), "--base-ref", "main",
         "--labels", label_arg, "--json"],
        cwd=repo, capture_output=True, text=True, check=False, timeout=30)


def _run_draft(repo, body, labels, env=None):
    command = [sys.executable, str(CLI), "pr", "preflight", "--draft",
               "--pr-body", str(body), "--base", "main"]
    for label in labels:
        command.extend(("--label", label))
    command.append("--json")
    return subprocess.run(  # noqa: S603 — CLI pública, args controlados.
        command, cwd=repo, capture_output=True, text=True, check=False,
        timeout=30, env=env)


class BranchNameParityTests(unittest.TestCase):
    """Mismos casos que ``test_check_branch_name.py``."""

    @classmethod
    def setUpClass(cls):
        cls.preflight = _load("pr_preflight_under_test_branch", PREFLIGHT)
        # Carga previa bajo el nombre canónico para que ``_load_gate`` del
        # preflight (``name="check_branch_name"``) recupere el MISMO módulo y
        # la misma clase ``BadPatternError``/``EmptyRefError``.
        _load("check_branch_name", BRANCH_NAME_GATE)
        cls.tmp = tempfile.mkdtemp()

    def _kwargs(self, branch, **overrides):
        bf = _body_file(self.tmp, "Closes #12\n")
        kw = dict(body_file=bf, branch=branch)
        kw.update(overrides)
        return kw

    def test_conforming_branch_passes(self):
        for branch in ("feat/pr-preflight", "fix/a", "docs/v1.2_notes"):
            with self.subTest(branch=branch):
                code, _, err = _invoke(self.preflight, self._kwargs(branch))
                self.assertEqual(code, 0)
                self.assertIn("[branch-name] OK", err)

    def test_non_conforming_branch_warns_without_blocking(self):
        for branch in ("Feat/x", "feature/x", "feat/", "main2"):
            with self.subTest(branch=branch):
                code, _, err = _invoke(self.preflight, self._kwargs(branch))
                self.assertEqual(code, 0, err)
                self.assertIn("[branch-name] AVISO", err)
                self.assertNotIn("FAIL", err)
                self.assertIn(branch, err)
                self.assertIn("<type>/<", err)

    def test_empty_branch_fails_with_exit_two(self):
        code, _, err = _invoke(self.preflight, self._kwargs(""))
        self.assertEqual(code, 2)
        self.assertIn("the head ref is empty", err)

    def test_unreadable_pattern_is_exit_two(self):
        code, _, err = _invoke(
            self.preflight, self._kwargs("feat/x", branch_pattern="("))
        self.assertEqual(code, 2)
        self.assertIn("pattern", err.lower())


class PrTitleParityTests(unittest.TestCase):
    """HR-93 (#1726): el preflight mide el título del PR como lo mide la CI."""

    @classmethod
    def setUpClass(cls):
        cls.preflight = _load("pr_preflight_under_test_prtitle", PREFLIGHT)
        cls.tmp = tempfile.mkdtemp()

    def test_the_title_is_measured_like_the_ci_does(self):
        bf = _body_file(self.tmp, "Closes #12\n")
        code, _, err = _invoke(self.preflight,
                               dict(body_file=bf, title="feat(pr): el tipo va aquí"))
        self.assertEqual(code, 0, err)
        self.assertNotIn("pr-title", err)
        code, _, err = _invoke(self.preflight,
                               dict(body_file=bf, title="el tipo va aquí"))
        self.assertEqual(code, 1, err)
        self.assertIn("[pr-title] pr-title: HR-93", err)
        code, _, err = _invoke(self.preflight, dict(body_file=bf, title=""))
        self.assertEqual(code, 1, err)


class IssueSpecLocalParityTests(unittest.TestCase):
    """Mismos casos que ``ReferenceFormTests`` del gate."""

    @classmethod
    def setUpClass(cls):
        cls.preflight = _load("pr_preflight_under_test_issuelocal", PREFLIGHT)
        cls.tmp = tempfile.mkdtemp()

    def test_closes_issue_passes_locally(self):
        bf = _body_file(self.tmp, "Closes #12\n")
        code, _, err = _invoke(self.preflight, dict(body_file=bf))
        self.assertEqual(code, 0)
        self.assertIn("[issue-spec]", err)

    def test_no_reference_fails_and_points_to_depends_on(self):
        bf = _body_file(self.tmp, "Sin enlace a ninguna issue.\n")
        code, _, err = _invoke(self.preflight, dict(body_file=bf))
        self.assertEqual(code, 1)
        self.assertIn("[issue-spec] issue-spec: el cuerpo no enlaza ninguna issue", err)

    def test_cross_repository_reference_fails_when_repo_known(self):
        bf = _body_file(self.tmp, "Closes other/repo#12\n")
        code, _, err = _invoke(self.preflight, dict(body_file=bf, repository="team/skills"))
        self.assertEqual(code, 1)
        self.assertIn("la referencia apunta a otro repositorio", err)

    def test_refs_inside_inline_code_is_not_a_reference(self):
        bf = _body_file(self.tmp, "Ejemplo: `Refs #12`, nada más.\n")
        code, _, err = _invoke(self.preflight, dict(body_file=bf))
        self.assertEqual(code, 1)
        self.assertIn("[issue-spec] issue-spec: el cuerpo no enlaza", err)


class IssueSpecRemoteParityTests(unittest.TestCase):
    """Mismos casos que ``RemoteRuleTests`` del gate."""

    @classmethod
    def setUpClass(cls):
        # Carga previa bajo el nombre canónico para que ``_load_gate`` del
        # preflight (``name="check_issue_spec"``) recupere el MISMO módulo y
        # la misma clase ``GitHubApiError``.
        cls.issue_spec = _load("check_issue_spec", ISSUE_SPEC_GATE)
        cls.preflight = _load("pr_preflight_under_test_issueremote", PREFLIGHT)
        cls.tmp = tempfile.mkdtemp()

    def _fetcher(self, *labels):
        def fetch(number):
            return {"number": number, "labels": [{"name": n} for n in labels],
                    "body": ""}
        return fetch

    def test_typed_issue_passes(self):
        bf = _body_file(self.tmp, "Closes #12\n")
        code, _, err = _invoke(self.preflight,
                               dict(body_file=bf, repository="owner/repo",
                                    fetch_issue=self._fetcher("type:feature")))
        self.assertEqual(code, 0, err)
        self.assertIn("[issue-spec]", err)

    def test_issue_without_approval_passes(self):
        # R1 (DysTelefonica/team-skills#1093): la etiqueta de aprobación ya no bloquea.
        bf = _body_file(self.tmp, "Closes #12\n")
        code, _, err = _invoke(self.preflight,
                               dict(body_file=bf, repository="owner/repo",
                                    fetch_issue=self._fetcher("type:feature")))
        self.assertEqual(code, 0, err)

    def test_missing_type_label_does_not_block(self):
        # R1 (DysTelefonica/team-skills#1093): el gate ya no mira las etiquetas de la
        # issue, así que una issue sin `type:*` tampoco bloquea.
        bf = _body_file(self.tmp, "Closes #12\n")
        code, _, err = _invoke(self.preflight,
                               dict(body_file=bf, repository="owner/repo",
                                    fetch_issue=self._fetcher()))
        self.assertEqual(code, 0, err)

    def test_api_error_fails_closed(self):
        def fetch(_number):
            raise self.issue_spec.GitHubApiError("upstream timeout")  # noqa: TRY003
        bf = _body_file(self.tmp, "Closes #12\n")
        code, _, err = _invoke(self.preflight,
                               dict(body_file=bf, repository="owner/repo",
                                    fetch_issue=fetch))
        self.assertEqual(code, 2)
        self.assertIn("cannot read", err)

    def _by_number(self, labels_by_number):
        def fetch(number):
            return {"number": number, "body": "",
                    "labels": [{"name": n} for n in labels_by_number[number]]}
        return fetch

    def test_closes_typed_issue_with_other_refs_passes(self):
        # #913 (a): una Refs tipada es informativa.
        bf = _body_file(self.tmp, "Closes #12\nRefs #13\n")
        code, _, err = _invoke(self.preflight,
                               dict(body_file=bf, repository="owner/repo",
                                    fetch_issue=self._by_number({
                                        12: ["type:bug"],
                                        13: ["type:chore"]})))
        self.assertEqual(code, 0, err)

    def test_only_refs_to_untyped_issue_passes(self):
        # R1 (DysTelefonica/team-skills#1093): lo que importa es que la PR enlace una
        # issue; sus etiquetas no bloquean.
        bf = _body_file(self.tmp, "Refs #13\n")
        code, _, err = _invoke(self.preflight,
                               dict(body_file=bf, repository="owner/repo",
                                    fetch_issue=self._by_number({13: []})))
        self.assertEqual(code, 0, err)


class DocsEvidenceParityTests(unittest.TestCase):
    """Paridad con ``check_docs_evidence`` de ``check_pr_contract.py``."""

    @classmethod
    def setUpClass(cls):
        cls.preflight = _load("pr_preflight_under_test_docs", PREFLIGHT)

    def _kwargs(self, *, policy_text, body, files):
        tmp = Path(tempfile.mkdtemp())
        policy_path = tmp / "policy.json"
        policy_path.write_text(policy_text, encoding="utf-8")
        files_path = tmp / "files.txt"
        files_path.write_text("\n".join(files), encoding="utf-8")
        body_path = tmp / "body.md"
        body_path.write_text(body, encoding="utf-8")
        return dict(body_file=str(body_path), policy=str(policy_path),
                    changed_files_file=str(files_path))

    def test_missing_docs_evidence_emits_gate_warning(self):
        policy = json.dumps({})
        code, _, err = _invoke(self.preflight, self._kwargs(
            policy_text=policy, body="Closes #12\n", files=["app/x.py"]))
        self.assertEqual(code, 0)
        self.assertIn("[docs-evidence] HR-64: docs_evidence no declarado", err)

    def test_touched_doc_page_without_section_is_an_advisory(self):
        # #1093 R1 (decisión del dueño, 2026-10-23): HR-64 avisa y no bloquea,
        # igual que el gate de la CI: el preflight sale 0 y lo dice.
        policy = json.dumps({"docs_evidence": {
            "pages": [{"page": "docs/x.md", "covers": ["app/x.py"]}],
            "checklists": {}}})
        code, _, err = _invoke(self.preflight, self._kwargs(
            policy_text=policy, body="Closes #12\n", files=["app/x.py"]))
        self.assertEqual(code, 0)
        self.assertIn("[docs-evidence] AVISO: HR-64: el PR toca app/x.py", err)
        self.assertIn("Documentación", err)


class OutputFormatTests(unittest.TestCase):
    """Formato de salida y JSON."""

    @classmethod
    def setUpClass(cls):
        cls.preflight = _load("pr_preflight_under_test_format", PREFLIGHT)
        cls.tmp = tempfile.mkdtemp()

    def test_clean_run_prints_each_gate_ok(self):
        bf = _body_file(self.tmp, "Closes #12\n")
        code, _, err = _invoke(self.preflight, dict(body_file=bf, branch="feat/pr-preflight"))
        self.assertEqual(code, 0)
        self.assertIn("[branch-name] OK", err)
        self.assertIn("[issue-spec]", err)

    def test_json_output(self):
        bf = _body_file(self.tmp, "Sin enlace.\n")
        code, out, _ = _invoke(self.preflight,
                               dict(body_file=bf, branch="feat/x", as_json=True))
        self.assertEqual(code, 1)
        payload = json.loads(out)
        self.assertFalse(payload["clean"])
        gates = {f["gate"] for f in payload["findings"]}
        self.assertIn("branch-name", gates)
        self.assertIn("issue-spec", gates)

    def test_missing_body_file_is_usage_error(self):
        code, _, err = _run_cli("--pr-body", "/no/such/file.md")
        self.assertEqual(code, 2, err)
        self.assertIn("cuerpo", err.lower())


class GateReuseContractTests(unittest.TestCase):
    """El preflight NO copia lógica: reusa las funciones de los gates."""

    def test_branch_name_reuses_evaluate(self):
        # El preflight reusa ``evaluate`` byte a byte; si copiara lógica, el
        # texto divergiría. Este test pinea el contrato del gate.
        gate = _load("check_branch_name", BRANCH_NAME_GATE)
        ok, _ = gate.evaluate("feat/x", gate.compile_pattern(DEFAULT_BRANCH_PATTERN),
                              frozenset(), "")
        self.assertTrue(ok)

    def test_issue_spec_reuses_validate_body(self):
        gate = _load("check_issue_spec", ISSUE_SPEC_GATE)
        body = "Sin enlace.\n"
        # Idempotencia: el veredicto es estable.
        self.assertEqual(gate.validate_body(body), gate.validate_body(body))


class DraftPreflightParityTests(unittest.TestCase):
    """El borrador local tiene el veredicto de los gates canónicos."""

    def test_body_without_reference_matches_issue_spec_local(self):
        with tempfile.TemporaryDirectory() as tmp:
            repo = _draft_repo(tmp, changed_lines=1)
            body = Path(tmp) / "body.md"
            body.write_text("Sin Refs ni Closes.\n", encoding="utf-8")

            canonical_issue = _canonical_issue(body)
            canonical_size = _canonical_size(repo, [])
            draft = _run_draft(repo, body, [])

            self.assertEqual(canonical_issue.returncode, 1, canonical_issue.stderr)
            self.assertEqual(canonical_size.returncode, 0, canonical_size.stderr)
            self.assertEqual(draft.returncode, canonical_issue.returncode, draft.stderr)
            payload = json.loads(draft.stdout)
            self.assertFalse(payload["clean"])
            issue_failures = [
                finding for finding in payload["findings"]
                if finding["gate"] == "issue-spec" and finding["code"] == "fail"
            ]
            self.assertEqual(len(issue_failures), 1)
            # #1755: el gate antepone `[HR-n ruta]` a su línea; el borrador local
            # dice la misma causa sin esa cita.
            verdict = canonical_issue.stderr.splitlines()[0].split("] ", 1)[1]
            self.assertIn(verdict, issue_failures[0]["detail"])
            self.assertFalse(any(
                finding["gate"] == "pr-size" and finding["code"] == "fail"
                for finding in payload["findings"]
            ))

    def test_size_over_budget_matches_size_gate(self):
        with tempfile.TemporaryDirectory() as tmp:
            repo = _draft_repo(tmp, changed_lines=401)
            body = Path(tmp) / "body.md"
            body.write_text("Refs #1113\n", encoding="utf-8")

            canonical_issue = _canonical_issue(body)
            canonical_size = _canonical_size(repo, ["type:feature"])
            draft = _run_draft(repo, body, ["type:feature"])

            self.assertEqual(canonical_issue.returncode, 0, canonical_issue.stderr)
            self.assertEqual(canonical_size.returncode, 1, canonical_size.stderr)
            size_payload = json.loads(canonical_size.stdout)
            self.assertEqual(size_payload["status"], "fail")
            self.assertGreater(size_payload["indicators"]["changed_lines"],
                               size_payload["ceilings"]["changed_lines"])
            self.assertEqual(draft.returncode, canonical_size.returncode, draft.stderr)
            payload = json.loads(draft.stdout)
            self.assertFalse(payload["clean"])
            self.assertTrue(any(
                finding["gate"] == "pr-size" and finding["code"] == "fail"
                for finding in payload["findings"]
            ))

    def test_valid_small_draft_passes_both_gates_without_api_or_gh(self):
        api_calls = []
        ambient_seen = []
        api_prefix = f"/draft-preflight-{uuid.uuid4().hex}/"
        ambient_path = f"/ambient-{uuid.uuid4().hex}"

        class TrapHandler(BaseHTTPRequestHandler):
            def do_GET(self):  # noqa: N802 — nombre fijado por http.server.
                if self.path == ambient_path:
                    ambient_seen.append(self.path)
                if self.path.startswith(api_prefix):
                    api_calls.append(self.path)
                self.send_response(500)
                self.send_header("Content-Length", "0")
                self.end_headers()

            def log_message(self, *_args):
                return

        server = ThreadingHTTPServer(("127.0.0.1", 0), TrapHandler)
        thread = threading.Thread(target=server.serve_forever, daemon=True)
        thread.start()
        try:
            with tempfile.TemporaryDirectory() as tmp:
                repo = _draft_repo(tmp, changed_lines=1)
                body = Path(tmp) / "body.md"
                body.write_text("Refs #1113\n", encoding="utf-8")
                labels = ["type:feature", "scope:tests"]
                gh_marker = Path(tmp) / "gh-called"
                gh_bin = Path(tmp) / "bin"
                gh = install_fake_gh(
                    gh_bin,
                    "from pathlib import Path\n"
                    f"Path({str(gh_marker)!r}).write_text('called', encoding='utf-8')\n"
                    "raise SystemExit(99)\n")
                excluded = {
                    "BASE_REF", "GH_TOKEN", "GITHUB_API_URL", "GITHUB_EVENT_PATH",
                    "GITHUB_TOKEN", "GIT_CONFIG_COUNT", "PR_LABELS",
                }
                env = {
                    key: value for key, value in os.environ.items()
                    if key not in excluded
                    and not key.startswith("GIT_CONFIG_KEY_")
                    and not key.startswith("GIT_CONFIG_VALUE_")
                }
                git_config = Path(tmp) / "gitconfig"
                git_config.write_text("", encoding="utf-8")
                env["GIT_CONFIG_GLOBAL"] = str(git_config)
                env["GIT_CONFIG_NOSYSTEM"] = "1"
                env["GITHUB_TOKEN"] = "present-but-unused"
                env["GITHUB_API_URL"] = (
                    f"http://127.0.0.1:{server.server_address[1]}{api_prefix}")
                env["PATH"] = f"{gh_bin}{os.pathsep}{env.get('PATH', os.defpath)}"
                env[GH_ENV] = str(gh)
                guard_fake_gh(env, tmp)

                ambient = http.client.HTTPConnection(
                    "127.0.0.1", server.server_address[1], timeout=5)
                try:
                    ambient.request("GET", ambient_path)
                    ambient.getresponse().read()
                finally:
                    ambient.close()

                canonical_issue = _canonical_issue(body)
                canonical_size = _canonical_size(repo, labels)
                draft = _run_draft(repo, body, labels, env=env)

                self.assertEqual(canonical_issue.returncode, 0,
                                 canonical_issue.stderr)
                self.assertEqual(canonical_size.returncode, 0,
                                 canonical_size.stderr)
                self.assertEqual(draft.returncode, 0, draft.stderr)
                payload = json.loads(draft.stdout)
                self.assertTrue(payload["clean"])
                self.assertEqual(ambient_seen, [ambient_path])
                self.assertEqual(api_calls, [])
                self.assertFalse(gh_marker.exists())
        finally:
            server.shutdown()
            server.server_close()


def _issue_api_handler(issues):
    """Fabrica una clase Handler con su propio dict de issues (#941).

    Sustituye al antiguo atributo de clase que el modulo tenia antes (un
    ``issues = {}`` a nivel de clase era mutable y se compartia entre clases
    de test del mismo modulo). Cada Stub lleva su propio ``issues`` en el
    cierre, aislado de cualquier otro Stub
    paralelo.
    """

    class Stub(BaseHTTPRequestHandler):
        def do_GET(self):  # noqa: N802 — nombre fijado por http.server.
            number = self.path.rsplit("/", 1)[-1]
            issue = issues.get(number)
            status, payload = (200, issue) if issue else (404, {"message": "Not Found"})
            data = json.dumps(payload).encode("utf-8")
            self.send_response(status)
            self.send_header("Content-Type", "application/json")
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)

        def log_message(self, *_args):
            return

    return Stub


class CliTokenPathTests(unittest.TestCase):
    """``main()`` por la CLI pública, con y sin ``--token`` (#924)."""

    @classmethod
    def setUpClass(cls):
        cls.preflight = _load("pr_preflight_under_test_cli_token", PREFLIGHT)
        cls.tmp = tempfile.mkdtemp()
        cls.issues = {"12": {
            "number": 12, "body": "",
            "labels": [{"name": "status:approved"}, {"name": "type:bug"}]}}
        cls.handler_cls = _issue_api_handler(cls.issues)
        cls.server = ThreadingHTTPServer(("127.0.0.1", 0), cls.handler_cls)
        cls.api_url = f"http://127.0.0.1:{cls.server.server_address[1]}"
        cls.thread = threading.Thread(target=cls.server.serve_forever, daemon=True)
        cls.thread.start()

    @classmethod
    def tearDownClass(cls):
        cls.server.shutdown()
        cls.server.server_close()

    def _main(self, *extra):
        bf = _body_file(self.tmp, "Closes #12\n")
        argv = ["--pr-body", bf, "--repository", "owner/repo",
                "--branch", "feat/924-preflight-token", *extra]
        # ``main`` fija UTF-8 con ``reconfigure``: el sustituto necesita ser un TextIOWrapper.
        out = io.TextIOWrapper(io.BytesIO(), encoding="utf-8", write_through=True)
        err_buf = io.BytesIO()
        err = io.TextIOWrapper(err_buf, encoding="utf-8", write_through=True)
        with redirect_stdout(out), redirect_stderr(err):
            code = self.preflight.main(argv)
        return code, err_buf.getvalue().decode("utf-8")

    def test_token_run_checks_linked_issue_through_the_api(self):
        code, err = self._main("--token", "fake", "--api-url", self.api_url)
        self.assertEqual(code, 0, err)
        self.assertIn("[issue-spec]", err)

    def test_run_without_token_keeps_local_only_verdict(self):
        code, err = self._main()
        self.assertEqual(code, 0, err)
        self.assertIn("[issue-spec]", err)


def _load_snippet(name, path):
    """Snippet that loads ``path`` as module ``mod`` in the cp1252 child."""
    return (
        "import importlib.machinery, importlib.util\n"
        f"loader = importlib.machinery.SourceFileLoader({name!r}, {str(path)!r})\n"
        f"spec = importlib.util.spec_from_loader({name!r}, loader)\n"
        "mod = importlib.util.module_from_spec(spec)\n"
        "loader.exec_module(mod)\n"
    )


class WorkflowOverlapTests(unittest.TestCase):
    """#1735: el preflight avisa antes del push si rama y base tocan el mismo workflow."""

    @staticmethod
    def _repo(tmp, branch_files, base_files):
        repo = Path(tmp) / "repo"
        repo.mkdir()
        _git(repo, "init", "-q", "-b", "main")
        _git(repo, "config", "user.name", "preflight fixture")
        _git(repo, "config", "user.email", "preflight@example.invalid")
        for name in (CI_YML, LINT_YML, "docs/a.md"):
            (repo / name).parent.mkdir(parents=True, exist_ok=True)
            (repo / name).write_text("v0\n", encoding="utf-8")
        _git(repo, "add", "-A")
        _git(repo, "commit", "-q", "-m", "chore: base")
        _git(repo, "switch", "-q", "-c", "feature/overlap")
        WorkflowOverlapTests._commit(repo, branch_files, "feat: rama")
        _git(repo, "switch", "-q", "main")
        WorkflowOverlapTests._commit(repo, base_files, "chore: base avanza")
        _git(repo, "switch", "-q", "feature/overlap")
        return repo

    @staticmethod
    def _commit(repo, files, message):
        for name in files:
            (repo / name).write_text(f"{message}\n", encoding="utf-8")
        _git(repo, "add", "-A")
        _git(repo, "commit", "-q", "-m", message)

    @staticmethod
    def _overlap_findings(repo, tmp):
        body = Path(tmp) / "body.md"
        body.write_text("Closes #1\n", encoding="utf-8")
        proc = _run_draft(repo, body, [])
        findings = json.loads(proc.stdout)["findings"]
        return proc, [item for item in findings if item["gate"] == "workflow-overlap"]

    def test_shared_workflow_is_an_advisory_naming_the_file_and_the_action(self):
        with tempfile.TemporaryDirectory() as tmp:
            repo = self._repo(tmp, [CI_YML], [CI_YML])
            proc, found = self._overlap_findings(repo, tmp)
            self.assertEqual(proc.returncode, 0, proc.stderr)
            self.assertEqual([item["code"] for item in found], ["advisory"])
            self.assertIn(CI_YML, found[0]["detail"])
            self.assertIn("git merge main", found[0]["detail"])

    def test_different_workflows_do_not_overlap(self):
        with tempfile.TemporaryDirectory() as tmp:
            repo = self._repo(tmp, [CI_YML], [LINT_YML])
            _, found = self._overlap_findings(repo, tmp)
            self.assertEqual(found, [])

    def test_a_branch_that_does_not_touch_workflows_is_silent(self):
        with tempfile.TemporaryDirectory() as tmp:
            repo = self._repo(tmp, ["docs/a.md"], [CI_YML])
            _, found = self._overlap_findings(repo, tmp)
            self.assertEqual(found, [])

    def test_only_the_branch_touching_workflows_is_silent(self):
        with tempfile.TemporaryDirectory() as tmp:
            repo = self._repo(tmp, [CI_YML], ["docs/a.md"])
            _, found = self._overlap_findings(repo, tmp)
            self.assertEqual(found, [])


class GitOutputEncodingTests(unittest.TestCase):
    """#1601: the detected branch is UTF-8 whatever the locale code page."""

    def test_git_head_reads_a_non_ascii_branch_under_cp1252(self):
        with tempfile.TemporaryDirectory() as tmp:
            repo = _draft_repo(tmp, 1)
            _git(repo, "switch", "-q", "-c", "fix/sección-Á")
            code, out, err = run_code_under_cp1252_locale(
                _load_snippet("preflight_cp1252", PREFLIGHT)
                + f"print(ascii(mod._git_head({str(repo)!r})))\n")
            self.assertEqual(code, 0, err)
            self.assertEqual(ast.literal_eval(out.strip()), "fix/sección-Á")


if __name__ == "__main__":
    unittest.main()

