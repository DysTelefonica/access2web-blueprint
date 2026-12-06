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


class FakeLink:
    def __init__(self, name: str, connect: str, fail: bool = False):
        self.Name, self.Connect, self.SourceTableName, self.fail = name, connect, name, fail
        self.refreshed = 0

    def RefreshLink(self):
        self.refreshed += 1
        if self.fail:
            raise RuntimeError(f"cannot refresh with PWD={PASSWORD}")


class FakeDb:
    def __init__(self, dao, path: str, links: list):
        self.dao, self.path, self.TableDefs = dao, path, links

    def Close(self):
        self.dao.calls.append(("close", self.path))


class FakeDao:
    """Stands in for DAO.DBEngine.120; writing to a backend changes its bytes."""

    def __init__(self, links_by_backend: dict):
        self.links_by_backend, self.calls = links_by_backend, []

    def OpenDatabase(self, path, exclusive, read_only, connect):
        self.calls.append(("open", Path(path).name, exclusive, read_only, connect))
        if not read_only:
            with open(path, "ab") as handle:
                handle.write(b"RELINKED")
        return FakeDb(self, path, self.links_by_backend[Path(path).stem])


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


def _links(origen: Path):
    inside = "MS Access;DATABASE=" + str(origen / "B2.accdb")
    in_reference = "MS Access;DATABASE=" + str(origen.parent / "access2web-datos" / "B3.accdb")
    return {
        "B1": [
            FakeLink("TbInside", inside),
            FakeLink("TbElsewhere", in_reference),
            FakeLink("TbOdbc", "ODBC;DRIVER={PostgreSQL};SERVER=h;PWD=x;"),
            FakeLink("TbBroken", inside, fail=True),
        ],
        "B2": [FakeLink("TbLocal", "")],
    }


def _fake_extractor(calls: list):
    def extract(path, out_dir, password):
        calls.append((Path(path).name, Path(out_dir), password))
        Path(out_dir).mkdir(parents=True, exist_ok=True)
        (Path(out_dir) / "erd.json").write_text(json.dumps({"tables": []}), encoding="utf-8")
        return 0, f"extracted with {password}"

    return extract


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
    argv = _args(world, "--backends", "B1", "--aplicar", "--erd-dir", str(origen.parent / "erd"))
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
    code = mod.main(argv, dao_factory=lambda: pytest.fail("DAO must not open"))
    captured = capsys.readouterr()
    assert code == 2
    assert captured.err.startswith("error: refused: ")
    assert captured.out == ""
    assert _snapshot(world) == before
    assert not (referencia.parent / "access2web-datos-archivo").exists()


def test_apply_archives_copies_relinks_and_writes_manifest(mod, world, capsys):
    origen, referencia = world
    manifest = referencia / "manifiesto-referencia.json"
    manifest.write_text(
        json.dumps({"backends": {"B3": {"bytes": 12, "sha256": "x", "origen_mtime": "m"}}}),
        encoding="utf-8",
    )
    dao, extractions = FakeDao(_links(origen)), []
    erd = referencia.parent / "erd"
    code = mod.main(
        _args(world, "--backends", "B1", "B2", "--aplicar", "--erd-dir", str(erd)),
        dao_factory=lambda: dao,
        extractor=_fake_extractor(extractions),
    )
    captured = capsys.readouterr()
    assert code == 1  # TbBroken failed RefreshLink
    assert "TbBroken" in captured.err and "problem" in captured.err
    archive = referencia.parent / "access2web-datos-archivo"
    archived = list(archive.glob("*/B1.accdb"))
    assert len(archived) == 1 and archived[0].read_bytes() == b"old-reference-B1"
    assert not list(archive.glob("*/B2.accdb"))
    assert (referencia / "B1.accdb").read_bytes() == b"origin-B1RELINKED"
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
    assert extractions == [
        ("B1.accdb", erd / "B1", PASSWORD),
        ("B2.accdb", erd / "B2", PASSWORD),
    ]
    assert PASSWORD not in captured.out + captured.err


def test_relink_repoints_origin_links_and_keeps_reference_links(mod, world, capsys):
    origen, referencia = world
    links = _links(origen)
    dao = FakeDao(links)
    mod.main(
        _args(world, "--backends", "B1", "--aplicar", "--erd-dir", str(referencia.parent / "e")),
        dao_factory=lambda: dao,
        extractor=_fake_extractor([]),
    )
    by_name = {t.Name: t for t in links["B1"]}
    assert by_name["TbInside"].Connect == "MS Access;DATABASE=" + str(referencia / "B2.accdb")
    assert by_name["TbInside"].refreshed == 1
    assert by_name["TbElsewhere"].Connect == "MS Access;DATABASE=" + str(referencia / "B3.accdb")
    assert by_name["TbElsewhere"].refreshed == 0
    assert by_name["TbOdbc"].Connect.startswith("ODBC;") and by_name["TbOdbc"].refreshed == 0
    opened = [c for c in dao.calls if c[0] == "open"]
    assert opened[0] == ("open", "B1.accdb", False, False, f";PWD={PASSWORD}")
    assert ("close", str(referencia / "B1.accdb")) in dao.calls


def test_external_link_with_a_copy_in_the_reference_is_repointed(mod, world, capsys):
    # #1987: a production copy links to \\datoste; the reference has that backend.
    origen, referencia = world
    link = FakeLink("TbProd", r"MS Access;PWD=x;DATABASE=\\datoste\apps\B3.accdb")
    code = mod.main(
        _args(world, "--backends", "B1", "--aplicar", "--erd-dir", str(referencia.parent / "e")),
        dao_factory=lambda: FakeDao({"B1": [link]}),
        extractor=_fake_extractor([]),
    )
    captured = capsys.readouterr()
    assert code == 0, captured.err
    assert link.Connect == "MS Access;PWD=x;DATABASE=" + str(referencia / "B3.accdb")
    assert link.refreshed == 1
    assert f"link: B1: TbProd -> {referencia / 'B3.accdb'}" in captured.out
    assert (referencia / "B1.accdb").read_bytes() == b"origin-B1RELINKED"


@pytest.mark.parametrize("case", ["no-copy", "refresh-fails"])
@pytest.mark.parametrize("backend", ["B1", "B2"])  # B1 replaces a copy, B2 is new
def test_link_that_stays_outside_the_reference_keeps_the_previous_copy(
    case, backend, mod, world, capsys
):
    origen, referencia = world
    target = r"\\datoste\apps\Missing.accdb" if case == "no-copy" else r"\\datoste\apps\B3.accdb"
    manifest = referencia / "manifiesto-referencia.json"
    manifest.write_text(json.dumps({"backends": {}}), encoding="utf-8")
    extractions = []
    links = [FakeLink("TbProd", "MS Access;DATABASE=" + target, fail=case == "refresh-fails")]
    before = _snapshot(world)
    code = mod.main(
        _args(world, "--backends", backend, "--aplicar", "--erd-dir", str(referencia.parent / "e")),
        dao_factory=lambda: FakeDao({backend: links}),
        extractor=_fake_extractor(extractions),
    )
    captured = capsys.readouterr()
    assert code == 1
    assert f"problem: {backend}: TbProd: points outside the reference: {target}" in captured.err
    assert (
        f"problem: {backend}: not refreshed; the reference keeps its previous copy" in captured.err
    )
    assert f"refreshed: {backend}" not in captured.out
    assert _snapshot(world) == before
    assert not list((referencia.parent / "access2web-datos-archivo").glob("*/*"))
    assert extractions == []
    assert PASSWORD not in captured.out + captured.err


@pytest.mark.parametrize("aplicar", [False, True])
def test_retired_backend_is_refused(aplicar, mod, world, capsys):
    origen, referencia = world
    (referencia / "manifiesto-referencia.json").write_text(
        json.dumps({"backends": {}, "retirados": {"B2": "decision 31 (#1967)"}}), encoding="utf-8"
    )
    argv = _args(world, "--backends", "B1", "B2")
    if aplicar:
        argv += ["--aplicar", "--erd-dir", str(referencia.parent / "e")]
    before = _snapshot(world)
    code = mod.main(argv, dao_factory=lambda: pytest.fail("DAO must not open"))
    captured = capsys.readouterr()
    assert code == 2
    assert captured.err == "error: refused: retired backend: B2 (decision 31 (#1967))\n"
    assert captured.out == ""
    assert _snapshot(world) == before
    assert not (referencia.parent / "access2web-datos-archivo").exists()


def test_erd_diff_tables_and_fields(mod):
    old = {
        "tables": [
            {
                "name": "TbA",
                "fields": [
                    {"name": "ID", "type": 4, "required": True, "attributes": 1},
                    {"name": "Gone", "type": 10, "required": False, "attributes": 2},
                ],
            },
            {"name": "TbRemoved", "fields": []},
        ]
    }
    new = {
        "tables": [
            {
                "name": "TbA",
                "fields": [
                    {"name": "ID", "type": 4, "required": True, "attributes": 17},
                    {"name": "Added", "type": 10, "required": False, "attributes": 2},
                ],
            },
            {"name": "TbNew", "fields": []},
        ]
    }
    diff = mod.erd_diff(old, new)
    assert "tabla añadida: TbNew" in diff
    assert "tabla quitada: TbRemoved" in diff
    assert "TbA: campo añadido: Added" in diff
    assert "TbA: campo quitado: Gone" in diff
    assert "TbA.ID attributes 1 -> 17" in diff
    assert len(diff) == 5
    assert mod.erd_diff(new, new) == []
    changed = mod.erd_diff(
        {"tables": [{"name": "T", "fields": [{"name": "F", "type": 3, "required": False}]}]},
        {"tables": [{"name": "T", "fields": [{"name": "F", "type": 4, "required": True}]}]},
    )
    assert changed == ["T.F type 3 -> 4", "T.F required False -> True"]


def test_apply_prints_diff_against_previous_erd(mod, world, capsys):
    origen, referencia = world
    anterior = referencia.parent / "anterior"
    (anterior / "B1").mkdir(parents=True)
    (anterior / "B1" / "erd.json").write_text(
        json.dumps({"tables": [{"name": "TbOld", "fields": []}]}), encoding="utf-8-sig"
    )
    code = mod.main(
        _args(
            world,
            "--backends",
            "B1",
            "--aplicar",
            "--erd-dir",
            str(referencia.parent / "e"),
            "--erd-anterior",
            str(anterior),
        ),
        dao_factory=lambda: FakeDao({"B1": []}),
        extractor=_fake_extractor([]),
    )
    out = capsys.readouterr().out
    assert code == 0
    assert "tabla quitada: TbOld" in out
    assert "tabla añadida" not in out


def test_password_never_printed_even_when_extraction_fails(mod, world, capsys):
    def failing(path, out_dir, password):
        return 1, f"boom ACCDB_PASSWORD={password} PWD={password}"

    code = mod.main(
        _args(world, "--backends", "B1", "--aplicar", "--erd-dir", str(world[1].parent / "e")),
        dao_factory=lambda: FakeDao({"B1": _links(world[0])["B1"][:3]}),
        extractor=failing,
    )
    captured = capsys.readouterr()
    assert code == 1
    assert PASSWORD not in captured.out + captured.err
    assert "***" in captured.out + captured.err
