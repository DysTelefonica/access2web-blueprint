"""Backends-cascarón: ODBC links to <owner>_legacy (scripts/pg-ensayo/make_shims.py, #1854)."""

import importlib.util
import os
import subprocess
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scripts" / "pg-ensayo" / "make_shims.py"
REF = r"MS Access;DATABASE=C:\00repos\access2web-datos"
# Shapes taken from the TableDefs of the reference copy of NoConformidades_Datos and its peers.
CATALOGS = {
    "NoConformidades_Datos": {
        "TbNoConformidades": ("", ""),
        "TbExpedientes": (REF + r"\Expedientes_datos.accdb", "TbExpedientes"),
        "TbProyectos": (r"MS Access;DATABASE=\\srv\d\gestion_riesgos_datos.accdb", "TbProyectos"),
        "TbProyectosVia": (REF + r"\Expedientes_datos.accdb", "TbGestionRiesgos"),
        "TbComunicados": (REF + r"\AGEDYS_DATOS.accdb", "TbComunicados"),
        "TbHoja": (r"Excel 12.0 Xml;HDR=YES;DATABASE=C:\x\libro.xlsx", "Hoja1$"),
        "TbYaPg": ("ODBC;DRIVER={PostgreSQL Unicode(x64)};PWD=x;", "noconformidades_legacy.TbYaPg"),
    },
    "Expedientes_datos": {
        "TbComunicados": (REF + r"\AGEDYS_DATOS.accdb", "TbComunicados"),
        "TbUsuarios_HPS": (REF + r"\HPST.accdb", "TbUsuarios"),
        "TbExpedientes": ("", ""),
        "TbGestionRiesgos": (REF + r"\Gestion_Riesgos_Datos.accdb", "TbProyectos"),
    },
    "Gestion_Riesgos_Datos": {"TbProyectos": ("", "")},
}


def _module(path: Path, name: str):
    spec = importlib.util.spec_from_file_location(name, path)
    module = importlib.util.module_from_spec(spec)
    sys.path.insert(0, str(path.parent))
    spec.loader.exec_module(module)
    return module


def _run(script: Path, *args: str, env: dict | None = None) -> subprocess.CompletedProcess:
    return subprocess.run(
        [sys.executable, str(script), *args],
        capture_output=True,
        encoding="utf-8",
        timeout=600,
        check=False,
        env=dict(os.environ) | (env or {}),
    )


def _resolve(table: str, backend: str = "NoConformidades_Datos", prefix: str = ""):
    return _module(SCRIPT, "make_shims").resolve(backend, table, CATALOGS, prefix)


@pytest.mark.parametrize(
    ("table", "expected"),
    [
        ("TbNoConformidades", ("link", "noconformidades_legacy", "TbNoConformidades")),
        ("TbExpedientes", ("link", "expedientes_legacy", "TbExpedientes")),
        ("tbproyectos", ("link", "gestion_riesgos_legacy", "TbProyectos")),
        ("TbProyectosVia", ("link", "gestion_riesgos_legacy", "TbProyectos")),
        ("TbYaPg", ("odbc", "noconformidades_legacy", "TbYaPg")),
        ("TbHoja", ("untouched", "Excel 12.0 Xml", "")),
    ],
)
def test_each_table_resolves_to_its_owner_backend_schema_without_chains(table, expected) -> None:
    assert _resolve(table) == expected


def test_schema_prefix_is_put_before_the_owner_schema() -> None:
    assert _resolve("TbExpedientes", prefix="t5_x_")[1] == "t5_x_expedientes_legacy"


def test_password_is_masked_in_any_output() -> None:
    text = "ODBC;UID=u;PWD={s3c;r}}t};SERVER=h; then s3cr3t"
    masked = _module(SCRIPT, "make_shims").mask(text, "s3cr3t")
    assert masked == "ODBC;UID=u;PWD=***;SERVER=h; then ***"


def test_closure_names_each_missing_backend_and_who_needs_it() -> None:
    assert _module(SCRIPT, "make_shims").closure(CATALOGS) == [
        "falta en la carpeta: AGEDYS_DATOS.accdb"
        " (lo necesitan: Expedientes_datos, NoConformidades_Datos)",
        "falta en la carpeta: HPST.accdb (lo necesitan: Expedientes_datos)",
    ]


def test_a_closed_folder_has_no_closure_lines() -> None:
    closed = {"Gestion_Riesgos_Datos": CATALOGS["Gestion_Riesgos_Datos"]}
    assert _module(SCRIPT, "make_shims").closure(closed) == []


def test_dry_run_plan_marks_pseudo_index_read_only_and_missing_targets() -> None:
    module = _module(SCRIPT, "make_shims")
    pg_tables = {
        ("expedientes_legacy", "TbExpedientes"): (False, ["IDExpediente"]),
        ("gestion_riesgos_legacy", "TbProyectos"): (False, None),
    }
    lines, problems = module.plan_backend("Expedientes_datos", CATALOGS, "", pg_tables)
    assert lines == [
        "== Expedientes_datos.accdb",
        "link: TbExpedientes -> expedientes_legacy.TbExpedientes [pseudo-index IDExpediente]",
        "link: TbGestionRiesgos -> gestion_riesgos_legacy.TbProyectos [solo lectura por ODBC]",
    ]
    missing = "owner backend {} is not in the folder"
    assert problems == [
        f"problem: Expedientes_datos: TbComunicados: {missing.format('AGEDYS_DATOS.accdb')}",
        f"problem: Expedientes_datos: TbUsuarios_HPS: {missing.format('HPST.accdb')}",
    ]
    _, problems = module.plan_backend("Gestion_Riesgos_Datos", CATALOGS, "", {})
    assert problems == [
        "problem: Gestion_Riesgos_Datos: TbProyectos:"
        " gestion_riesgos_legacy.TbProyectos not in PostgreSQL"
    ]


@pytest.mark.parametrize(
    "folder",
    [
        r"\\servidor\datos\NoConformidades-pg",
        r"C:\00repos\access2web-datos",
        r"c:/00repos/access2web-datos/sub",
        r"C:\00repos\datos",
        "C:\\00repos\\datos\\",
    ],
)
def test_shared_reference_and_unc_folders_are_refused_with_exit_2(folder: str) -> None:
    result = _run(SCRIPT, folder)
    assert result.returncode == 2
    assert result.stderr.startswith("error: refused:"), result.stderr
    assert result.stdout == ""


def test_a_copy_under_the_shared_folder_is_not_refused() -> None:
    assert _module(SCRIPT, "make_shims").refusal(r"C:\00repos\datos\NoConformidades-pg") is None


def test_folder_with_an_open_backend_lock_is_refused(tmp_path: Path) -> None:
    (tmp_path / "Prueba_Datos.accdb").write_bytes(b"")
    (tmp_path / "Prueba_Datos.laccdb").write_bytes(b"")
    result = _run(SCRIPT, str(tmp_path))
    assert result.returncode == 2
    assert "Prueba_Datos.laccdb" in result.stderr
    assert (tmp_path / "Prueba_Datos.accdb").read_bytes() == b""
