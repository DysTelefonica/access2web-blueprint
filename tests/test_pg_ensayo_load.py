"""Loader Access backend -> <app>_legacy (scripts/pg-ensayo/load_legacy.py, #1854, D92)."""

import collections
import datetime
import decimal
import hashlib
import importlib.util
import json
import os
import secrets
import subprocess
import sys
import uuid
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scripts" / "pg-ensayo" / "load_legacy.py"
DDL_SCRIPT = ROOT / "scripts" / "pg-ensayo" / "erd_to_ddl.py"
FIXTURE_ERD = ROOT / "tests" / "fixtures" / "pg_ensayo" / "erd_load_sample.json"
PGENSAYO_ENV = Path.home() / ".a2w" / "pgensayo.env"
ACE = "Microsoft Access Driver (*.mdb, *.accdb)"
ACCDB_PASSWORD = "t4-" + secrets.token_hex(6)


def _module(path: Path, name: str):
    spec = importlib.util.spec_from_file_location(name, path)
    module = importlib.util.module_from_spec(spec)
    sys.path.insert(0, str(path.parent))
    spec.loader.exec_module(module)
    return module


def _run(*args: str, env: dict | None = None) -> subprocess.CompletedProcess:
    command = [sys.executable, str(SCRIPT), *args]
    return subprocess.run(
        command,
        capture_output=True,
        encoding="utf-8",
        timeout=300,
        check=False,
        env=dict(os.environ) | (env or {}),
    )


def _dsn() -> str:
    for line in PGENSAYO_ENV.read_text(encoding="utf-8").splitlines():
        if line.startswith("PGENSAYO_PASSWORD="):
            password = line.split("=", 1)[1].strip()
            return (
                f"host=127.0.0.1 port=25432 dbname=a2w_ensayo user=a2w_ensayo password={password}"
            )
    raise LookupError("PGENSAYO_PASSWORD")


def _pg_or_skip():
    psycopg = pytest.importorskip("psycopg")
    if not PGENSAYO_ENV.is_file():
        pytest.skip("no .a2w/pgensayo.env in the home directory")
    try:
        return psycopg.connect(_dsn(), autocommit=True, connect_timeout=5)
    except psycopg.OperationalError:
        pytest.skip("a2w-pgensayo-postgres is not reachable on 127.0.0.1:25432")


def _build_accdb(path: Path) -> None:
    """Create the fixture backend: two related tables, AutoNumber, Yes/No, Date, Memo, OLE."""
    pyodbc = pytest.importorskip("pyodbc")
    client = pytest.importorskip("win32com.client")
    if ACE not in pyodbc.drivers():
        pytest.skip("the Access ODBC driver is not installed")
    try:
        catalog = client.Dispatch("ADOX.Catalog")
        catalog.Create(
            f"Provider=Microsoft.ACE.OLEDB.12.0;Data Source={path};"
            f"Jet OLEDB:Database Password={ACCDB_PASSWORD};Jet OLEDB:Engine Type=6"
        )
        catalog.ActiveConnection.Close()
    except Exception as error:  # noqa: BLE001 - any COM failure means ACE OLEDB is unusable here
        pytest.skip(f"ACE OLEDB cannot create a database: {error}")
    connection = pyodbc.connect(
        f"Driver={{{ACE}}};DBQ={path};PWD={ACCDB_PASSWORD}", autocommit=True
    )
    connection.execute(
        "CREATE TABLE TbPadre (IDPadre COUNTER CONSTRAINT PrimaryKey PRIMARY KEY,"
        " Nombre TEXT(50), Activo YESNO, Alta DATETIME, Notas MEMO, Foto LONGBINARY)"
    )
    connection.execute(
        "CREATE TABLE TbHijo (IDHijo COUNTER CONSTRAINT PrimaryKey PRIMARY KEY,"
        " IDPadre LONG, Detalle TEXT(50))"
    )
    connection.execute("CREATE TABLE TbVacia (IDVacia COUNTER CONSTRAINT PrimaryKey PRIMARY KEY)")
    insert = "INSERT INTO TbPadre (Nombre, Activo, Alta, Notas, Foto) VALUES (?, ?, ?, ?, ?)"
    connection.execute(
        insert, "Uno", True, datetime.datetime(2024, 2, 29, 13, 45, 10), "ñ" * 300, b"\x00\x01"
    )
    connection.execute(insert, "Dos", False, None, None, None)
    connection.execute(insert, "Tres", True, datetime.datetime(1999, 12, 31), "", None)
    connection.execute("DELETE FROM TbPadre WHERE IDPadre = 2")
    for padre, detalle in ((3, "hijo de tres"), (1, "hijo de uno"), (3, "otro")):
        connection.execute("INSERT INTO TbHijo (IDPadre, Detalle) VALUES (?, ?)", padre, detalle)
    connection.close()


def _put_nul(path: Path) -> None:
    """Store U+0000 in a Text and a Memo value, as found in Lanzadera_Datos."""
    pyodbc = pytest.importorskip("pyodbc")
    connection = pyodbc.connect(
        f"Driver={{{ACE}}};DBQ={path};PWD={ACCDB_PASSWORD}", autocommit=True
    )
    connection.execute(
        "UPDATE TbPadre SET Nombre = ?, Notas = ? WHERE IDPadre = 3", "Tr\x00es", "a\x00b\x00c"
    )
    assert connection.execute("SELECT Notas FROM TbPadre WHERE IDPadre = 3").fetchone()[0] == (
        "a\x00b\x00c"
    )
    connection.close()


@pytest.fixture
def nul_backend(tmp_path: Path):
    source = tmp_path / "Prueba_Datos.accdb"
    _build_accdb(source)
    _put_nul(source)
    connection = _pg_or_skip()
    schema = f"t4_nul_{secrets.token_hex(4)}_legacy"
    env = {"T4_DSN": _dsn(), "T4_ACCDB_PASSWORD": ACCDB_PASSWORD}
    args = [str(source), "--erd", str(FIXTURE_ERD), "--backend", "Prueba_Datos", "--schema", schema]
    args += ["--dsn-env", "T4_DSN", "--password-env", "T4_ACCDB_PASSWORD"]
    try:
        _apply_ddl(connection, schema)
        yield args, env, connection, schema
    finally:
        connection.execute(f'DROP SCHEMA IF EXISTS "{schema}" CASCADE')
        connection.close()


def _apply_ddl(connection, schema: str) -> None:
    ddl = _module(DDL_SCRIPT, "erd_to_ddl")
    types = json.loads(ddl.MAPPING.read_text(encoding="utf-8"))["types"]
    erd = json.loads(FIXTURE_ERD.read_text(encoding="utf-8"))
    sql, _, _ = ddl.generate(erd, "Prueba_Datos", schema, "none", types)
    connection.execute(sql)


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


@pytest.mark.parametrize(
    ("value", "access_type", "expected"),
    [
        (-1, 1, -1),
        (True, 1, -1),
        (0, 1, 0),
        (False, 1, 0),
        (None, 1, 0),  # Access Yes/No is never NULL; the column is smallint NOT NULL.
        (datetime.datetime(2024, 2, 29, 13, 45, 10), 8, datetime.datetime(2024, 2, 29, 13, 45, 10)),
        (datetime.date(1999, 12, 31), 8, datetime.datetime(1999, 12, 31)),
        ("ñ" * 300, 12, "ñ" * 300),
        ("", 10, ""),
        (bytearray(b"\x00\x01"), 11, b"\x00\x01"),
        (
            "{0B1D4F0E-3C2A-4E5B-9C1D-2E3F4A5B6C7D}",
            15,
            uuid.UUID("0b1d4f0e-3c2a-4e5b-9c1d-2e3f4a5b6c7d"),
        ),
        (decimal.Decimal("12.5000"), 5, decimal.Decimal("12.5000")),
        (2147483647, 4, 2147483647),
    ],
)
def test_access_values_convert_to_the_target_type(value, access_type, expected) -> None:
    converted = _module(SCRIPT, "load_legacy").convert(value, access_type)
    assert converted == expected
    assert type(converted) is type(expected)


def test_nul_is_stripped_from_text_and_memo_and_counted_per_field() -> None:
    convert = _module(SCRIPT, "load_legacy").convert
    nuls = collections.Counter()
    assert convert("1.0\x00\x00", 10, nuls, ("TbA", "Version")) == "1.0"
    assert convert("\x00x", 12, nuls, ("TbA", "Cambio")) == "x"
    assert convert("y\x00", 12, nuls, ("TbA", "Cambio")) == "y"
    assert nuls == {("TbA", "Version"): 1, ("TbA", "Cambio"): 2}


def test_values_without_nul_or_not_text_are_left_unchanged_and_uncounted() -> None:
    convert = _module(SCRIPT, "load_legacy").convert
    nuls = collections.Counter()
    assert convert("sin nul", 10, nuls, ("TbA", "Nombre")) == "sin nul"
    assert convert("", 12, nuls, ("TbA", "Notas")) == ""
    assert convert(bytearray(b"\x00\x01"), 11, nuls, ("TbA", "Foto")) == b"\x00\x01"
    assert nuls == {}


class _FakePg:
    """Answers the value check's SELECT by primary key with a fixed stored value."""

    def __init__(self, stored: str) -> None:
        self.stored = stored

    def execute(self, sql: str, params) -> list[tuple]:
        return [(self.stored,)]


def test_value_check_names_each_field_whose_pg_value_differs_from_access_without_nul() -> None:
    check = _module(SCRIPT, "load_legacy").check_nul_values
    table = {"name": "TbA", "indexes": [{"primary": True, "fields": ["ID"]}]}
    samples = {("TbA", "Version"): [((7,), "1.0")]}
    assert check(_FakePg("1.0"), "x_legacy", [table], samples) == []
    assert check(_FakePg("1."), "x_legacy", [table], samples) == [
        "value mismatch: TbA.Version: key [7]"
    ]


def test_unconvertible_value_raises_naming_the_value() -> None:
    with pytest.raises(ValueError, match="not-a-guid"):
        _module(SCRIPT, "load_legacy").convert("not-a-guid", 15)


def test_report_lists_every_table_with_totals_and_exit_0_when_counts_match() -> None:
    lines, code = _module(SCRIPT, "load_legacy").report([("TbA", 3, 3), ("TbB", 0, 0)])
    assert code == 0
    assert lines == [
        "TbA: access 3, pg 3",
        "TbB: access 0, pg 0",
        "total: 2 tables, access 3, pg 3",
    ]


def test_report_exits_1_and_names_each_mismatch() -> None:
    lines, code = _module(SCRIPT, "load_legacy").report([("TbA", 3, 2), ("TbB", 1, 1)])
    assert code == 1
    assert "mismatch: TbA: access 3 vs pg 2" in lines
    assert not any(line.startswith("mismatch: TbB") for line in lines)


def test_report_in_dry_run_shows_access_counts_only() -> None:
    lines, code = _module(SCRIPT, "load_legacy").report([("TbA", 5, None)])
    assert (lines, code) == (["TbA: access 5", "total: 1 tables, access 5"], 0)


def test_unc_source_is_refused_with_exit_2(tmp_path: Path) -> None:
    erd = str(tmp_path / "erd.json")
    result = _run(r"\\servidor\datos\X_Datos.accdb", "--erd", erd, "--backend", "X")
    assert result.returncode == 2
    assert "UNC" in result.stderr
    assert result.stdout == ""


def test_missing_source_or_dsn_variable_exits_2(tmp_path: Path) -> None:
    erd = str(tmp_path / "erd.json")
    missing = _run(str(tmp_path / "no.accdb"), "--erd", erd, "--backend", "X")
    assert missing.returncode == 2
    assert "no.accdb" in missing.stderr
    source = tmp_path / "X_Datos.accdb"
    source.write_bytes(b"")
    no_dsn = _run(str(source), "--erd", erd, "--backend", "X", "--dsn-env", "T4_NO_DSN")
    assert no_dsn.returncode == 2
    assert "T4_NO_DSN" in no_dsn.stderr


@pytest.mark.integration
def test_fixture_backend_loads_into_a_throwaway_schema(tmp_path: Path) -> None:
    source = tmp_path / "Prueba_Datos.accdb"
    _build_accdb(source)
    connection = _pg_or_skip()
    schema = f"t4_check_{secrets.token_hex(4)}_legacy"
    dsn = _dsn()
    env = {"T4_DSN": dsn, "T4_ACCDB_PASSWORD": ACCDB_PASSWORD}
    args = [str(source), "--erd", str(FIXTURE_ERD), "--backend", "Prueba_Datos", "--schema", schema]
    args += ["--dsn-env", "T4_DSN", "--password-env", "T4_ACCDB_PASSWORD"]
    before = _sha256(source)
    try:
        missing = _run(*args, env=env)
        assert missing.returncode == 2
        assert "TbPadre" in missing.stderr
        _apply_ddl(connection, schema)
        dry = _run(*args, "--dry-run", env=env)
        assert dry.returncode == 0, dry.stderr
        assert "TbPadre: access 2" in dry.stdout
        assert connection.execute(f'SELECT count(*) FROM "{schema}".TbPadre').fetchone()[0] == 0
        for _ in range(2):
            loaded = _run(*args, env=env)
            assert loaded.returncode == 0, loaded.stderr
        assert "TbPadre: access 2, pg 2" in loaded.stdout
        assert "TbHijo: access 3, pg 3" in loaded.stdout
        assert "total: 3 tables, access 5, pg 5" in loaded.stdout
        assert ACCDB_PASSWORD not in loaded.stdout + loaded.stderr
        assert dsn.split("password=")[1] not in loaded.stdout + loaded.stderr
        rows = connection.execute(
            # Unquoted, as ACE sends them: the tables and columns are created lowercase.
            "SELECT IDPadre, Nombre, Activo, Alta, Notas, Foto"
            f' FROM "{schema}".TbPadre ORDER BY IDPadre'
        ).fetchall()
        assert rows == [
            (1, "Uno", -1, datetime.datetime(2024, 2, 29, 13, 45, 10), "ñ" * 300, b"\x00\x01"),
            (3, "Tres", -1, datetime.datetime(1999, 12, 31), "", None),
        ]
        assert connection.execute(
            f'SELECT IDPadre FROM "{schema}".TbHijo ORDER BY IDHijo'
        ).fetchall() == [(3,), (1,), (3,)]
        for table, column, expected in (("TbPadre", "IDPadre", 4), ("TbVacia", "IDVacia", 1)):
            sequence = f"pg_get_serial_sequence('\"{schema}\".{table}', '{column.lower()}')"
            assert connection.execute(f"SELECT nextval({sequence})").fetchone()[0] == expected
        assert _sha256(source) == before
        assert sorted(p.name for p in tmp_path.iterdir()) == ["Prueba_Datos.accdb"]
    finally:
        connection.execute(f'DROP SCHEMA IF EXISTS "{schema}" CASCADE')
        connection.close()


@pytest.mark.integration
def test_nul_in_text_and_memo_is_stripped_reported_and_value_checked(nul_backend) -> None:
    args, env, connection, schema = nul_backend
    loaded = _run(*args, env=env)
    assert loaded.returncode == 0, loaded.stderr
    assert "TbPadre: access 2, pg 2" in loaded.stdout
    assert "NUL eliminados: TbPadre.Nombre = 1 valores" in loaded.stdout
    assert "NUL eliminados: TbPadre.Notas = 1 valores" in loaded.stdout
    assert "Prueba_Datos -> " + schema + ": committed" in loaded.stderr
    assert connection.execute(
        f'SELECT Nombre, Notas FROM "{schema}".TbPadre ORDER BY IDPadre'
    ).fetchall() == [("Uno", "ñ" * 300), ("Tres", "abc")]


@pytest.mark.integration
def test_strict_nul_exits_1_listing_the_fields_and_loads_nothing(nul_backend) -> None:
    args, env, connection, schema = nul_backend
    strict = _run(*args, "--strict-nul", env=env)
    assert strict.returncode == 1
    assert "error: --strict-nul: TbPadre.Nombre = 1 valores con NUL" in strict.stderr
    assert "error: --strict-nul: TbPadre.Notas = 1 valores con NUL" in strict.stderr
    assert "NUL eliminados" not in strict.stdout
    assert "Prueba_Datos -> " + schema + ": rolled back" in strict.stderr
    assert connection.execute(f'SELECT count(*) FROM "{schema}".TbPadre').fetchone()[0] == 0


def test_quarantine_tables_are_not_loaded_and_the_others_are_unchanged() -> None:
    ddl = _module(DDL_SCRIPT, "erd_to_ddl")
    erd = {"tables": [{"name": n, "linked": False} for n in ("TbB", "zzCUARENTENA_TbA", "TbA")]}
    erd["tables"].append({"name": "zzCUARENTENA_Vinculada", "linked": True})
    kept, quarantined = ddl.local_tables(erd)
    assert [t["name"] for t in kept] == ["TbA", "TbB"]
    assert quarantined == ["zzCUARENTENA_TbA"]
