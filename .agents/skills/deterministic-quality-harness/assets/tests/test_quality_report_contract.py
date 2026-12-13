# HARNESS-PROVENANCE: deterministic-quality-harness v2.4.0 — assets/tests/test_quality_report_contract.py
"""Contract tests for the quality-report subprocess boundary."""

from __future__ import annotations

import importlib.util
import json
import subprocess
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS = ROOT / "scripts"


def _load_quality_report():
    name = "quality_report_contract_subject"
    if str(SCRIPTS) not in sys.path:
        sys.path.insert(0, str(SCRIPTS))
    spec = importlib.util.spec_from_file_location(name, SCRIPTS / "quality_report.py")
    assert spec and spec.loader
    module = importlib.util.module_from_spec(spec)
    sys.modules[name] = module
    spec.loader.exec_module(module)
    return module


def _pass_envelope(gate: str = "layers") -> dict:
    return {
        "gate": gate,
        "status": "pass",
        "indicators": {},
        "ceilings": {},
        "findings": [],
    }


def _bound_envelope(module, root: Path, gate: str = "layers") -> dict:
    policy = module.load_policy(module.DEFAULT_POLICY_PATH)
    envelope = _pass_envelope(gate)
    envelope.update(module.build_evidence(root, policy, gate))
    envelope["subjects"] = {
        "checked": [item["path"] for item in envelope["subject_manifest"]],
        "skipped": [],
        "unclassified": [],
    }
    return envelope


def _completed(envelope: object, returncode: int = 0) -> subprocess.CompletedProcess[str]:
    return subprocess.CompletedProcess(
        args=["gate"], returncode=returncode, stdout=json.dumps(envelope), stderr=""
    )


@pytest.mark.parametrize(
    ("returncode", "status"),
    [(1, "pass"), (0, "fail")],
)
def test_run_gate_rejects_exit_code_status_disagreement(
    monkeypatch, tmp_path, returncode: int, status: str
) -> None:
    module = _load_quality_report()
    (tmp_path / "app").mkdir()
    (tmp_path / "app" / "subject.py").write_text("VALUE = 1\n", encoding="utf-8")
    envelope = _bound_envelope(module, tmp_path)
    envelope["status"] = status
    monkeypatch.setattr(
        module.subprocess,
        "run",
        lambda *args, **kwargs: _completed(envelope, returncode),
    )

    result = module.run_gate("layers", SCRIPTS, "check_layers.py", tmp_path, ())

    assert result["gate"] == "layers"
    assert result["status"] == "error"
    assert f"exit code {returncode}" in result["detail"]


def test_run_gate_rejects_invalid_json(monkeypatch, tmp_path) -> None:
    module = _load_quality_report()
    invalid = subprocess.CompletedProcess(args=["gate"], returncode=0, stdout="{", stderr="")
    monkeypatch.setattr(module.subprocess, "run", lambda *args, **kwargs: invalid)

    result = module.run_gate("layers", SCRIPTS, "check_layers.py", tmp_path, ())

    assert result["gate"] == "layers"
    assert result["status"] == "error"


@pytest.mark.parametrize(
    "envelope",
    [
        {},
        {"gate": "layers", "status": "pass", "indicators": {}, "findings": []},
        {
            "gate": "layers",
            "status": "pass",
            "indicators": [],
            "ceilings": {},
            "findings": [],
        },
    ],
)
def test_run_gate_rejects_malformed_or_incomplete_envelope(
    monkeypatch, tmp_path, envelope: dict
) -> None:
    module = _load_quality_report()
    monkeypatch.setattr(module.subprocess, "run", lambda *args, **kwargs: _completed(envelope))

    result = module.run_gate("layers", SCRIPTS, "check_layers.py", tmp_path, ())

    assert result["gate"] == "layers"
    assert result["status"] == "error"


def test_run_gate_rejects_wrong_gate_identity(monkeypatch, tmp_path) -> None:
    module = _load_quality_report()
    monkeypatch.setattr(
        module.subprocess,
        "run",
        lambda *args, **kwargs: _completed(_pass_envelope("complexity")),
    )

    result = module.run_gate("layers", SCRIPTS, "check_layers.py", tmp_path, ())

    assert result["gate"] == "layers"
    assert result["status"] == "error"
    assert "expected 'layers'" in result["detail"]


def test_build_report_rejects_candidate_identity_mismatch(tmp_path) -> None:
    module = _load_quality_report()
    (tmp_path / "app").mkdir()
    (tmp_path / "app" / "subject.py").write_text("VALUE = 1\n", encoding="utf-8")
    first = _bound_envelope(module, tmp_path, "layers")
    second = _bound_envelope(module, tmp_path, "complexity")
    second["candidate"] = {"commit": "other", "tree": "other"}

    report = module.build_report(tmp_path, [first, second], "2026-08-12")

    assert report["status"] == "fail"
    assert report["failed_gates"] == ["complexity"]
    assert "candidate identity mismatch" in second["detail"]


def test_build_report_rejects_scope_identity_mismatch(tmp_path) -> None:
    module = _load_quality_report()
    (tmp_path / "app").mkdir()
    (tmp_path / "app" / "subject.py").write_text("VALUE = 1\n", encoding="utf-8")
    first = _bound_envelope(module, tmp_path, "layers")
    second = _bound_envelope(module, tmp_path, "complexity")
    second["scope_identity"] = "sha256:stale"

    report = module.build_report(tmp_path, [first, second], "2026-08-12")

    assert report["status"] == "fail"
    assert "scope identity mismatch" in second["detail"]


def test_build_report_rejects_tool_identity_mismatch(tmp_path) -> None:
    module = _load_quality_report()
    (tmp_path / "app").mkdir()
    (tmp_path / "app" / "subject.py").write_text("VALUE = 1\n", encoding="utf-8")
    envelope = _bound_envelope(module, tmp_path, "layers")
    envelope["tool"]["sha256"] = "stale"

    report = module.build_report(tmp_path, [envelope], "2026-08-12")

    assert report["status"] == "fail"
    assert "tool identity mismatch" in envelope["detail"]


def test_build_report_rejects_reused_evidence_after_subject_change(tmp_path) -> None:
    module = _load_quality_report()
    (tmp_path / "app").mkdir()
    subject = tmp_path / "app" / "subject.py"
    subject.write_text("VALUE = 1\n", encoding="utf-8")
    stale = _bound_envelope(module, tmp_path, "layers")
    subject.write_text("VALUE = 2\n", encoding="utf-8")

    report = module.build_report(tmp_path, [stale], "2026-08-12")

    assert report["status"] == "fail"
    assert "scope identity no longer matches" in stale["detail"]


def _git(root: Path, *args: str) -> None:
    result = subprocess.run(
        ["git", "-C", str(root), *args],
        capture_output=True,
        text=True,
        check=False,
        encoding="utf-8",
    )
    assert result.returncode == 0, result.stderr


def test_retired_pr_gates_are_not_reintroduced_here(monkeypatch, tmp_path) -> None:
    """#1011 (D1 de #809): `branch_name` y `pr_size` ya no son de DQH.

    Su canon es `ci-pattern`, que ya ejecuta cada consumer. Este test era la
    prueba de que los dos gates se ejecutaban con entradas válidas; ese objeto
    desapareció con las copias, así que ahora fija el otro extremo: que
    `--include-pr-gates` ya no añade gates y que el registro no vuelve a
    listarlos. Si alguien reintroduce una copia local, el informe los
    ejecutaría y este test falla.
    """
    module = _load_quality_report()
    repo = tmp_path / "repo"
    repo.mkdir()
    _git(repo, "init", "-b", "main")
    _git(repo, "config", "user.name", "Harness Test")
    _git(repo, "config", "user.email", "harness@example.invalid")
    (repo / "README.md").write_text("fixture\n", encoding="utf-8")
    _git(repo, "add", "README.md")
    _git(repo, "commit", "-m", "test: seed fixture")
    monkeypatch.setenv("BRANCH_NAME", "fix/15-aggregator-contract")
    monkeypatch.setenv("BASE_REF", "main")
    monkeypatch.setattr(module, "GATES", ())

    assert module.PR_GATES == (), (
        "PR_GATES volvio a listar gates: el canon de pr-size y branch-name es "
        "ci-pattern, no DQH"
    )

    result = module.main(
        [
            "--root",
            str(repo),
            "--scripts",
            str(SCRIPTS),
            "--out",
            str(repo / "quality-report.json"),
            "--policy-date",
            "2026-08-12",
            "--include-pr-gates",
        ]
    )

    assert result == 0
    report = json.loads((repo / "quality-report.json").read_text(encoding="utf-8"))
    assert [gate["gate"] for gate in report["gates"]] == [], (
        "el informe incluyo gates de PR: las copias de DQH estan retiradas, "
        "asi que este indicador tiene que salir vacio"
    )


def _subset_policy(tmp_path: Path, *names: str) -> Path:
    payload = json.loads((ROOT / "quality-policy.json").read_text(encoding="utf-8"))
    payload["gates"] = {name: payload["gates"][name] for name in names}
    policy_path = tmp_path / "quality-policy.json"
    policy_path.write_text(json.dumps(payload), encoding="utf-8")
    return policy_path


def _run_subset_report(monkeypatch, tmp_path, silent_gate: str | None) -> tuple[dict, list[str]]:
    module = _load_quality_report()
    root = tmp_path / "repo"
    (root / "app").mkdir(parents=True)
    (root / "app" / "subject.py").write_text("VALUE = 1\n", encoding="utf-8")
    policy_path = _subset_policy(tmp_path, "complexity", "dry", "mutation_sites", "mutation")
    monkeypatch.setattr(module, "DEFAULT_POLICY_PATH", policy_path)
    envelopes = {
        gate: _bound_envelope(module, root, gate) for gate in ("complexity", "dry", "mutation_sites")
    }
    executed: list[str] = []

    def fake_run(command, *args, **kwargs):
        if command[0] == "git":
            return subprocess.CompletedProcess(args=command, returncode=128, stdout="", stderr="")
        gate = next(name for name, script, _ in module.GATES if command[1].endswith(script))
        executed.append(gate)
        if gate == silent_gate:
            return subprocess.CompletedProcess(args=command, returncode=1, stdout="", stderr="")
        return _completed(envelopes[gate])

    monkeypatch.setattr(module.subprocess, "run", fake_run)
    out = tmp_path / "quality-report.json"
    result = module.main(
        ["--root", str(root), "--out", str(out), "--policy-date", "2026-08-12"]
    )
    report = json.loads(out.read_text(encoding="utf-8"))
    assert result == (0 if report["status"] == "pass" else 1)
    return report, executed


def test_report_expects_only_the_envelopes_of_declared_gates(monkeypatch, tmp_path) -> None:
    report, executed = _run_subset_report(monkeypatch, tmp_path, silent_gate=None)

    assert executed == ["complexity", "mutation_sites", "dry"]
    assert [gate["gate"] for gate in report["gates"]] == executed
    assert report["status"] == "pass"
    assert report["failed_gates"] == []


def test_report_fails_when_a_declared_gate_produces_no_envelope(monkeypatch, tmp_path) -> None:
    report, executed = _run_subset_report(monkeypatch, tmp_path, silent_gate="dry")

    assert executed == ["complexity", "mutation_sites", "dry"]
    assert report["status"] == "fail"
    assert report["failed_gates"] == ["dry"]


def test_report_rejects_an_envelope_of_an_undeclared_gate(monkeypatch, tmp_path) -> None:
    module = _load_quality_report()
    (tmp_path / "app").mkdir()
    (tmp_path / "app" / "subject.py").write_text("VALUE = 1\n", encoding="utf-8")
    layers = _bound_envelope(module, tmp_path, "layers")
    monkeypatch.setattr(
        module, "DEFAULT_POLICY_PATH", _subset_policy(tmp_path, "complexity", "dry")
    )

    report = module.build_report(tmp_path, [layers], "2026-08-12")

    assert report["failed_gates"] == ["layers"]
    assert "'layers' is not governed" in layers["detail"]
