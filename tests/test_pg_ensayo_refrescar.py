"""Refresh of the rehearsal reference copy (scripts/pg-ensayo/refrescar_referencia.py, #1961)."""

import hashlib
import importlib.util
import json
import os
import subprocess
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scripts" / "pg-ensayo" / "refrescar_referencia.py"
PASSWORD = "s3cr3t-Pw-9f2"


def _module(path: Path, name: str):
    spec = importlib.util.spec_from_file_location(name, path)
    module = importlib.util.module_from_spec(spec)
    sys.path.insert(0, str(path.parent))
    spec.loader.exec_module(module)
    return module


def _run(*args: str, env: dict | None = None) -> subprocess.CompletedProcess:
    return subprocess.run(
        [sys.executable, str(SCRIPT), *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        env={**os.environ, **(env or {})},
    )


@pytest.fixture
def mod():
    return _module(SCRIPT, "refrescar_referencia")


@pytest.fixture
def world(tmp_path, monkeypatch):
    origen, referencia = tmp_path / "datos", tmp_path / "access2web-datos"
    origen.mkdir()
    referencia.mkdir()
    (origen / "B1.accdb").write_bytes(b"origin-B1")
    (origen / "B2.accdb").write_bytes(b"origin-B2")
    (referencia / "B1.accdb").write_bytes(b"old-reference-B1")
    (referencia / "B3.accdb").write_bytes(b"untouched-B3")
    monkeypatch.setenv("ACCDB_PASSWORD", PASSWORD)
    return origen, referencia


def _snapshot(world) -> dict:
    return {str(p): p.read_bytes() for p in sorted(world[0].parent.rglob("*")) if p.is_file()}


def _args(world, *extra: str):
    origen, referencia = world
    return ["--origen", str(origen), "--referencia", str(referencia), *extra]


def test_dry_run_writes_nothing_and_lists_the_plan(world):
    before = _snapshot(world)
    result = _run(*_args(world, "--backends", "B1", "B2"), env={"ACCDB_PASSWORD": PASSWORD})
    assert result.returncode == 0, result.stderr
    lines = [line for line in result.stdout.splitlines() if line.startswith(("B1", "B2"))]
    assert len(lines) == 2
    assert "9 bytes" in lines[0] and "16 bytes" in lines[0] and "se sustituiría" in lines[0]
    assert "9 bytes" in lines[1] and "no existe en la referencia" in lines[1]
    assert _snapshot(world) == before
    assert not (world[1].parent / "access2web-datos-archivo").exists()
    assert PASSWORD not in result.stdout + result.stderr


@pytest.mark.parametrize(
    "case",
    [
        "unc-origin",
        "unc-reference",
        "same",
        "inside",
        "laccdb-origin",
        "laccdb-ref",
        "missing",
        "no-password",
    ],
)
def test_refusals_exit_2_and_touch_nothing(case, mod, world, capsys, monkeypatch):
    origen, referencia = world
    argv = _args(world, "--backends", "B1", "--aplicar")
    if case == "unc-origin":
        argv[1] = "\\\\srv\\datos"
    elif case == "unc-reference":
        argv[3] = "//srv/ref"
    elif case == "same":
        argv[3] = str(origen)
    elif case == "inside":
        (origen / "sub").mkdir()
        argv[1] = str(origen / "sub")
        argv[3] = str(origen)
    elif case == "laccdb-origin":
        (origen / "B1.laccdb").write_bytes(b"")
    elif case == "laccdb-ref":
        (referencia / "B1.laccdb").write_bytes(b"")
    elif case == "missing":
        argv[argv.index("B1")] = "Nope"
    elif case == "no-password":
        monkeypatch.setenv("ACCDB_PASSWORD", "")
    before = _snapshot(world)
    code = mod.main(argv)
    captured = capsys.readouterr()
    assert code == 2
    assert captured.err.startswith("error: refused: ")
    assert captured.out == ""
    assert _snapshot(world) == before
    assert not (referencia.parent / "access2web-datos-archivo").exists()


def test_apply_archives_copies_and_writes_manifest(mod, world, capsys):
    origen, referencia = world
    manifest = referencia / "manifiesto-referencia.json"
    manifest.write_text(
        json.dumps({"backends": {"B3": {"bytes": 12, "sha256": "x", "origen_mtime": "m"}}}),
        encoding="utf-8",
    )
    code = mod.main(_args(world, "--backends", "B1", "B2", "--aplicar"))
    captured = capsys.readouterr()
    assert code == 0, captured.err
    archive = referencia.parent / "access2web-datos-archivo"
    archived = list(archive.glob("*/B1.accdb"))
    assert len(archived) == 1 and archived[0].read_bytes() == b"old-reference-B1"
    assert not list(archive.glob("*/B2.accdb"))
    assert (referencia / "B1.accdb").read_bytes() == b"origin-B1"
    assert (origen / "B1.accdb").read_bytes() == b"origin-B1"
    assert not [p for p in referencia.iterdir() if "tmp" in p.name]
    data = json.loads(manifest.read_text(encoding="utf-8"))
    assert data["origen"] == str(origen) and data["fecha"]
    for name in ("B1", "B2"):
        real = (referencia / f"{name}.accdb").read_bytes()
        assert data["backends"][name]["bytes"] == len(real)
        assert data["backends"][name]["sha256"] == hashlib.sha256(real).hexdigest()
        assert data["backends"][name]["origen_mtime"]
    assert data["backends"]["B3"] == {"bytes": 12, "sha256": "x", "origen_mtime": "m"}
    assert PASSWORD not in captured.out + captured.err
