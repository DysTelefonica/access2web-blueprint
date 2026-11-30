"""risk-patterns.py counts the VBA that would not survive PostgreSQL behind ODBC (#1850)."""

from __future__ import annotations

import csv
import subprocess
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
SCRIPT = ROOT / "scripts" / "dysflow-erd" / "risk-patterns.py"

EXISTING = """Option Compare Database
Option Explicit

Public Function Siguiente() As Long
    Dim db As DAO.Database, rs As DAO.Recordset
    sql = "SELECT * FROM T WHERE N LIKE '*a*'"
    sql = "SELECT * FROM T WHERE F > #01/01/2020#"
    sql = "SELECT * FROM T WHERE F < Date()"
    rs.Seek "=", 1
    Set rs = db.OpenRecordset("T")
    rs.AddNew
    Siguiente = DMax("Id", "T") + 1
End Function
"""

# (family, line with the function inside SQL, same function in a literal that is not SQL)
FAMILIES = [
    ("iif", 'sql = "SELECT IIf(Activo, 1, 0) FROM T"', 'msg = "Use IIf(a, b, c)"'),
    ("nz", 'sql = "SELECT Nz(Importe, 0) FROM T"', 'msg = "Nz(Importe, 0)"'),
    ("dominio", "sql = \"UPDATE T SET N = DCount('Id', 'U')\"", "msg = \"DCount('Id', 'U')\""),
    ("format", "sql = \"SELECT Format(F, 'yyyy') FROM T\"", "msg = \"Format(F, 'yyyy')\""),
    ("texto", 'sql = "SELECT Left(Nombre, 3) FROM T"', 'msg = "Left(Nombre, 3)"'),
    ("conversion", 'sql = "SELECT CLng(Codigo) FROM T"', 'msg = "CLng(Codigo)"'),
    ("booleano", 'sql = "UPDATE T SET Activo = True"', 'msg = "Activo = True"'),
    ("concatenacion", "sql = \"SELECT Nombre & ' ' & Ape FROM T\"", 'msg = "Pulse A & B"'),
]
CONCAT_VALUE = ('sql = "SELECT * FROM T WHERE Id = " & lngId', 'msg = "Total: " & lngId')


def _module(*body: str) -> str:
    return "Option Compare Database\n\nPublic Sub Prueba()\n" + "\n".join(body) + "\nEnd Sub\n"


def _run(tmp_path: Path, code: str, module: str = "Riesgos.bas") -> tuple[list, list]:
    src = tmp_path / "in" / "src" / "Repo" / "src" / "modules"
    src.mkdir(parents=True)
    (src / module).write_text(code, encoding="utf-8")
    (tmp_path / "in" / "bases.tsv").write_text("App\tRepo\tmain@0000000\n", encoding="utf-8")
    out = tmp_path / "out"
    result = subprocess.run(
        [sys.executable, str(SCRIPT), str(tmp_path / "in"), str(out)],
        capture_output=True,
        text=True,
        check=False,
        encoding="utf-8",
        timeout=60,
    )
    assert result.returncode == 0, result.stdout + result.stderr

    def read(name: str) -> list:
        text = (out / name).read_text(encoding="utf-8")
        return list(csv.DictReader(text.splitlines(), delimiter="\t"))

    return read("patterns.tsv"), read("summary.tsv")


def _hits(rows: list, pattern: str, family: str = "") -> list:
    return [
        (r["line"], r["code"]) for r in rows if (r["pattern"], r["family"]) == (pattern, family)
    ]


@pytest.mark.parametrize(
    ("pattern", "hits", "files"),
    [
        ("max_mas_uno", "1", "1"),
        ("like_comodin", "1", "1"),
        ("fecha_almohadilla", "1", "1"),
        ("fecha_en_sql", "1", "1"),
        ("seek_tabla", "1", "1"),
        ("sin_dbseechanges", "1", "1"),
        ("sin_dbseechanges_edita", "1", "1"),
        ("option_compare_database", "1", "1"),
    ],
)
def test_existing_pattern_keeps_its_count(tmp_path: Path, pattern, hits, files) -> None:
    _, summary = _run(tmp_path, EXISTING)
    rows = [r for r in summary if r["pattern"] == pattern]
    assert [(r["app"], r["hits"], r["files"], r["family"]) for r in rows] == [
        ("App", hits, files, "")
    ]


@pytest.mark.parametrize(("family", "sql", "_other"), FAMILIES)
def test_sql_funcion_access_counts_the_family_inside_sql(tmp_path: Path, family, sql, _other):
    rows, summary = _run(tmp_path, _module("    " + sql))
    assert _hits(rows, "sql_funcion_access", family) == [("4", sql)]
    counted = [
        (r["hits"], r["files"])
        for r in summary
        if (r["pattern"], r["family"]) == ("sql_funcion_access", family)
    ]
    assert counted == [("1", "1")]


@pytest.mark.parametrize(("family", "sql", "other"), FAMILIES)
def test_sql_funcion_access_ignores_comments_non_sql_literals_and_test_modules(
    tmp_path: Path, family, sql, other
):
    rows, _ = _run(tmp_path / "a", _module("    ' " + sql, "    " + other))
    assert _hits(rows, "sql_funcion_access", family) == []
    rows, _ = _run(tmp_path / "b", _module("    " + sql), module="Test_Riesgos.bas")
    assert _hits(rows, "sql_funcion_access", family) == []


def test_sql_concatena_valor_counts_sql_literal_followed_by_a_value(tmp_path: Path) -> None:
    rows, summary = _run(tmp_path, _module("    " + CONCAT_VALUE[0]))
    assert _hits(rows, "sql_concatena_valor") == [("4", CONCAT_VALUE[0])]
    counted = [(r["hits"], r["files"]) for r in summary if r["pattern"] == "sql_concatena_valor"]
    assert counted == [("1", "1")]


def test_sql_concatena_valor_ignores_comments_non_sql_literals_and_test_modules(
    tmp_path: Path,
) -> None:
    joined = 'sql = "SELECT * FROM T " & "WHERE Id = 1"'
    rows, _ = _run(tmp_path / "a", _module("    ' " + CONCAT_VALUE[0], "    " + CONCAT_VALUE[1]))
    assert _hits(rows, "sql_concatena_valor") == []
    rows, _ = _run(tmp_path / "b", _module("    " + joined))
    assert _hits(rows, "sql_concatena_valor") == []
    rows, _ = _run(tmp_path / "c", _module("    " + CONCAT_VALUE[0]), module="Test_Riesgos.bas")
    assert _hits(rows, "sql_concatena_valor") == []
