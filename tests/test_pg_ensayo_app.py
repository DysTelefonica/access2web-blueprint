"""Rehearsal of one application in its own prefixed schemas (pg-ensayo/ensayo_app.py, #1854)."""

import shutil
from pathlib import Path

import pytest

from tests.test_pg_ensayo_shims import ROOT, _module

SCRIPT = ROOT / "scripts" / "pg-ensayo" / "ensayo_app.py"
NEEDS = "falta en la carpeta: {} (lo necesitan: Prueba_Datos)"


def _app():
    return _module(SCRIPT, "ensayo_app")


def _plan(*rounds: str):
    """Fake make_shims.py plan: one stderr per round, the last one repeated."""
    calls = []

    def plan(folder: Path):
        calls.append(sorted(p.name for p in folder.iterdir()))
        return 1, "", rounds[min(len(calls), len(rounds)) - 1]

    return plan, calls


class _FakePg:
    def __init__(self, rows):
        self.rows = rows

    def execute(self, sql, params=None):
        return self.rows


@pytest.mark.parametrize(
    ("app", "prefijo", "expected"),
    [("NoConformidades", None, "noconformidades_"), ("AGEDYS_ECO", None, "agedys_eco_")]
    + [("HPS", "hps_t2_", "hps_t2_")],
)
def test_the_prefix_is_the_lowercase_application_and_an_underscore(app, prefijo, expected) -> None:
    assert _app().prefix_for(app, prefijo) == expected


@pytest.mark.parametrize(("app", "prefijo"), [("Gestión", None), ("HPS", "Hps_"), ("HPS", "")])
def test_a_prefix_outside_ascii_lowercase_digits_and_underscore_is_refused(app, prefijo) -> None:
    module = _app()
    with pytest.raises(module.UsageError, match=r"\[a-z0-9_\]"):
        module.prefix_for(app, prefijo)


def test_the_schema_is_the_prefix_before_the_owner_legacy_schema() -> None:
    app = _app()
    assert app.schema_for("hps_", "HPST") == "hps_hpst_legacy"
    assert app.schema_for("agedys_eco_", "AGEDYS_DATOS") == "agedys_eco_agedys_legacy"
    assert len(app.schema_for("p" * 40 + "_", "NoConformidades_Datos")) == 63
    with pytest.raises(app.UsageError, match="over 63 bytes"):
        app.schema_for("p" * 41 + "_", "NoConformidades_Datos")


def test_recargar_is_refused_while_another_client_is_connected() -> None:
    app = _app()
    with pytest.raises(app.UsageError, match=r"pid 4242 \(MSACCESS, 127\.0\.0\.1\)"):
        app.refuse_shared_database(_FakePg([(4242, "MSACCESS", "127.0.0.1")]))
    app.refuse_shared_database(_FakePg([]))


def test_closure_copies_each_backend_the_plan_names_until_none_is_missing(tmp_path) -> None:
    reference, folder = tmp_path / "ref", tmp_path / "app"
    reference.mkdir()
    folder.mkdir()
    for name in ("Prueba_Datos", "Otra_Datos", "HPST"):
        (reference / f"{name}.accdb").write_bytes(name.encode())
    shutil.copy2(reference / "Prueba_Datos.accdb", folder)
    plan, calls = _plan(NEEDS.format("OTRA_DATOS.accdb"), NEEDS.format("HPST.accdb"), "")
    _app().close_links(folder, reference, plan)
    assert calls[-1] == ["HPST.accdb", "Otra_Datos.accdb", "Prueba_Datos.accdb"]
    assert len(calls) == 3
    assert (folder / "Otra_Datos.accdb").read_bytes() == b"Otra_Datos"


def test_closure_fails_naming_what_the_reference_copy_lacks(tmp_path: Path) -> None:
    reference, folder = tmp_path / "ref", tmp_path / "app"
    reference.mkdir()
    folder.mkdir()
    plan, _ = _plan(NEEDS.format("AGEDYS_DATOS.accdb"))
    app = _app()
    with pytest.raises(app.UsageError, match="not in the reference copy .*: AGEDYS_DATOS.accdb"):
        app.close_links(folder, reference, plan)
    assert list(folder.iterdir()) == []


def test_closure_stops_after_its_rounds_when_the_plan_keeps_asking(tmp_path: Path) -> None:
    reference, folder = tmp_path / "ref", tmp_path / "app"
    reference.mkdir()
    folder.mkdir()
    (reference / "Otra_Datos.accdb").write_bytes(b"x")
    plan, calls = _plan(NEEDS.format("Otra_Datos.accdb"))
    app = _app()
    with pytest.raises(app.UsageError, match="not reached in 3 rounds: Otra_Datos.accdb"):
        app.close_links(folder, reference, plan, rounds=3)
    assert len(calls) == 3


def test_summary_lists_rows_verify_mismatches_and_read_only_tables() -> None:
    shims = (
        "== Prueba_Datos.accdb\nlink: TbPadre -> p_prueba_legacy.tbpadre\n"
        "link: TbLibre -> p_prueba_legacy.tblibre [solo lectura por ODBC]\n"
        "verify: Prueba_Datos: TbPadre: shim 3, pg 3\n"
    )
    steps = [
        ("load Prueba_Datos", 0, "TbPadre: access 3, pg 3\ntotal: 1 tables, access 3, pg 3\n", ""),
        (
            "load Otra_Datos",
            1,
            "total: 1 tables, access 2, pg 1\n",
            "mismatch: TbOtra: access 2 vs pg 1\n",
        ),
        ("make_shims --apply", 0, shims, ""),
    ]
    lines, problems = _app().summarize(steps, ("s3cr3t",))
    assert lines == [
        "rows: Prueba_Datos: total: 1 tables, access 3, pg 3",
        "rows: Otra_Datos: total: 1 tables, access 2, pg 1",
        "verify: Prueba_Datos: TbPadre: shim 3, pg 3",
        "solo lectura: Prueba_Datos: TbLibre",
    ]
    assert problems == [
        "failed: load Otra_Datos: exit 1",
        "load Otra_Datos: mismatch: TbOtra: access 2 vs pg 1",
    ]


def test_summary_reports_a_password_in_any_output_without_printing_it() -> None:
    steps = [("make_shims --apply", 0, "PWD=s3cr3t;", ""), ("load X", 0, "", "pw hunter2")]
    lines, problems = _app().summarize(steps, ("hunter2", "s3cr3t", ""))
    assert problems == [
        "secret: make_shims --apply: the output holds a password",
        "secret: load X: the output holds a password",
    ]
    assert not any(s in line for line in lines + problems for s in ("hunter2", "s3cr3t"))
