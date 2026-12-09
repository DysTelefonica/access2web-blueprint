"""Backends-cascarón: ODBC links to <owner>_legacy (scripts/pg-ensayo/make_shims.py, #1854)."""

import hashlib
import importlib.util
import json
import os
import re
import secrets
import subprocess
import sys
import time
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scripts" / "pg-ensayo" / "make_shims.py"
LOADER = ROOT / "scripts" / "pg-ensayo" / "load_legacy.py"
DDL_SCRIPT = ROOT / "scripts" / "pg-ensayo" / "erd_to_ddl.py"
PGENSAYO_ENV = Path.home() / ".a2w" / "pgensayo.env"
PG_DRIVER = "PostgreSQL Unicode(x64)"
# Gestion_Riesgos_Datos table whose "<schema>.<table>" passes the 64 characters of SourceTableName.
LONG_TABLE = "TbValoresPosiblesPlazoCalidadCosteVulnerabilidad"
DB_FAIL_ON_ERROR = 128
DB_OPEN_SNAPSHOT = 4
ACCDB_PASSWORD = "t5-" + secrets.token_hex(6)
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


def _dsn() -> str:
    for line in PGENSAYO_ENV.read_text(encoding="utf-8").splitlines():
        if line.startswith("PGENSAYO_PASSWORD="):
            password = line.split("=", 1)[1].strip()
            return (
                f"host=127.0.0.1 port=25432 dbname=a2w_ensayo user=a2w_ensayo password={password}"
            )
    raise LookupError("PGENSAYO_PASSWORD")


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _resolve(table: str, backend: str = "NoConformidades_Datos", prefix: str = ""):
    return _module(SCRIPT, "make_shims").resolve(backend, table, CATALOGS, prefix)


def _field(name: str, type_: int, attributes: int = 1) -> dict:
    size = 4 if type_ == 4 else 20
    return {"name": name, "type": type_, "size": size, "required": False, "defaultValue": ""} | {
        "attributes": attributes
    }


def _erd(*tables: tuple) -> dict:
    entries = []
    for name, fields, indexes in tables:
        entries.append({"name": name, "linked": False, "fields": fields, "indexes": indexes})
    return {"tables": entries, "relations": []}


def _build_backends(folder: Path, dao):
    """Otra_Datos owns TbOtra; Prueba_Datos has five local tables and a link to TbOtra.

    TbGrande holds about 1 MB so that compaction after the conversion must shrink the file.
    """
    locale = f";LANGID=0x0409;CP=1252;COUNTRY=0;pwd={ACCDB_PASSWORD}"
    pk = [{"name": "PrimaryKey", "primary": True, "unique": True, "fields": ["IDPadre"]}]
    unique = [{"name": "Codigo", "primary": False, "unique": True, "fields": ["Codigo"]}]
    erds = {
        "Otra_Datos": _erd(
            (
                "TbOtra",
                [_field("IDOtra", 4, 17), _field("Texto", 10)],
                [pk[0] | {"fields": ["IDOtra"]}],
            )
        ),
        "Prueba_Datos": _erd(
            ("TbPadre", [_field("IDPadre", 4, 17), _field("Nombre", 10)], pk),
            ("TbUnica", [_field("Codigo", 10)], unique),
            ("TbLibre", [_field("IDPadre", 4), _field("Nota", 10)], []),
            (
                "TbGrande",
                [_field("IDGrande", 4, 17), _field("Texto", 12)],
                [pk[0] | {"fields": ["IDGrande"]}],
            ),
            (LONG_TABLE, [_field("IDValor", 4)], [pk[0] | {"fields": ["IDValor"]}]),
        ),
    }
    statements = {
        "Otra_Datos": [
            "CREATE TABLE TbOtra (IDOtra COUNTER CONSTRAINT PrimaryKey PRIMARY KEY,"
            " Texto TEXT(20))",
            "INSERT INTO TbOtra (Texto) VALUES ('a')",
            "INSERT INTO TbOtra (Texto) VALUES ('b')",
        ],
        "Prueba_Datos": [
            "CREATE TABLE TbPadre (IDPadre COUNTER CONSTRAINT PrimaryKey PRIMARY KEY,"
            " Nombre TEXT(20))",
            "CREATE TABLE TbUnica (Codigo TEXT(20) CONSTRAINT Codigo UNIQUE)",
            "CREATE TABLE TbLibre (IDPadre LONG CONSTRAINT FkPadre REFERENCES TbPadre (IDPadre),"
            " Nota TEXT(20))",
        ]
        + [f"INSERT INTO TbPadre (Nombre) VALUES ('{n}')" for n in ("uno", "dos", "tres")]
        + ["INSERT INTO TbUnica (Codigo) VALUES ('A')", "INSERT INTO TbUnica (Codigo) VALUES ('B')"]
        + ["INSERT INTO TbLibre (IDPadre, Nota) VALUES (1, 'n')"]
        + ["CREATE TABLE TbGrande (IDGrande COUNTER CONSTRAINT PrimaryKey PRIMARY KEY, Texto MEMO)"]
        + [f"INSERT INTO TbGrande (Texto) VALUES ('{f'x{i}' * 400}')" for i in range(300)]
        + [f"CREATE TABLE {LONG_TABLE} (IDValor LONG CONSTRAINT PrimaryKey PRIMARY KEY)"]
        + [f"INSERT INTO {LONG_TABLE} (IDValor) VALUES ({i})" for i in (1, 2)],
    }
    for backend, sqls in statements.items():
        db = dao.CreateDatabase(str(folder / f"{backend}.accdb"), locale, 128)
        for sql in sqls:
            db.Execute(sql)
        if backend == "Prueba_Datos":
            connect = f";DATABASE={folder / 'Otra_Datos.accdb'};PWD={ACCDB_PASSWORD}"
            db.TableDefs.Append(db.CreateTableDef("TbOtraVinculada", 0, "TbOtra", connect))
        db.Close()
        (folder / f"{backend}.erd.json").write_text(json.dumps(erds[backend]), encoding="utf-8")


@pytest.mark.parametrize(
    ("table", "expected"),
    [
        ("TbNoConformidades", ("link", "noconformidades_legacy", "tbnoconformidades")),
        ("TbExpedientes", ("link", "expedientes_legacy", "tbexpedientes")),
        ("tbproyectos", ("link", "gestion_riesgos_legacy", "tbproyectos")),
        ("TbProyectosVia", ("link", "gestion_riesgos_legacy", "tbproyectos")),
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
        ("expedientes_legacy", "tbexpedientes"): (False, ["idexpediente"]),
        ("gestion_riesgos_legacy", "tbproyectos"): (False, None),
    }
    lines, problems, links = module.plan_backend("Expedientes_datos", CATALOGS, "", pg_tables)
    assert lines == [
        "== Expedientes_datos.accdb",
        "link: TbExpedientes -> expedientes_legacy.tbexpedientes [pseudo-index idexpediente]",
        "link: TbGestionRiesgos -> gestion_riesgos_legacy.tbproyectos [solo lectura por ODBC]",
    ]
    missing = "owner backend {} is not in the folder"
    assert problems == [
        f"problem: Expedientes_datos: TbComunicados: {missing.format('AGEDYS_DATOS.accdb')}",
        f"problem: Expedientes_datos: TbUsuarios_HPS: {missing.format('HPST.accdb')}",
    ]
    assert links == [
        ("TbExpedientes", "expedientes_legacy", "tbexpedientes", ["idexpediente"]),
        ("TbGestionRiesgos", "gestion_riesgos_legacy", "tbproyectos", None),
    ]
    _, problems, links = module.plan_backend("Gestion_Riesgos_Datos", CATALOGS, "", {})
    assert problems == [
        "problem: Gestion_Riesgos_Datos: TbProyectos:"
        " gestion_riesgos_legacy.tbproyectos not in PostgreSQL"
    ]
    assert links == []


def test_connect_string_is_dsn_less_with_the_password_braced() -> None:
    module = _module(SCRIPT, "make_shims")
    dsn = "host=127.0.0.1 port=25432 dbname=a2w_ensayo user=a2w_ensayo password='s3c;r}t'"
    connect = module.odbc_connect(dsn, PG_DRIVER)
    assert connect == (
        "ODBC;DRIVER={PostgreSQL Unicode(x64)};SERVER=127.0.0.1;PORT=25432;"
        "DATABASE=a2w_ensayo;UID=a2w_ensayo;PWD={s3c;r}}t};"
    )


def test_a_source_name_over_64_characters_is_reached_through_the_search_path() -> None:
    module = _module(SCRIPT, "make_shims")
    schema = "gestion_riesgos_legacy"
    assert module.source_name(schema, LONG_TABLE) == LONG_TABLE
    fits = "T" * (64 - len(schema) - 1)
    assert module.source_name(schema, fits) == f"{schema}.{fits}"
    targets = [(schema, LONG_TABLE), ("noconformidades_legacy", "TbNoConformidades")]
    assert module.folder_connect("ODBC;X;", targets) == (
        'ODBC;X;ConnSettings={SET search_path TO "gestion_riesgos_legacy"};',
        [],
    )
    assert module.folder_connect("ODBC;X;", targets[1:]) == ("ODBC;X;", [])


def test_a_search_path_with_more_than_one_schema_is_a_plan_problem() -> None:
    # Measured: psqlODBC finds a table-only link only in the first schema of the search_path.
    module = _module(SCRIPT, "make_shims")
    targets = [("gestion_riesgos_legacy", LONG_TABLE), ("noconformidades_legacy", "t" * 54)]
    _, problems = module.folder_connect("ODBC;X;", targets)
    assert problems == [
        "problem: the search_path needs 2 schemas (gestion_riesgos_legacy, noconformidades_legacy),"
        " and psqlODBC finds a table-only link only in the first"
    ]


def test_the_search_path_holds_only_the_schemas_of_long_names() -> None:
    module = _module(SCRIPT, "make_shims")
    backends = ("agedys", "expedientes", "gestion_riesgos", "hpst", "noconformidades", "registro")
    targets = [(f"expedientes_{b}_legacy", "tbcorta") for b in backends]
    assert module.folder_connect("ODBC;X;", targets) == ("ODBC;X;", [])
    targets.append(("expedientes_gestion_riesgos_legacy", LONG_TABLE))
    connect, problems = module.folder_connect("ODBC;X;", targets)
    setting = 'SET search_path TO "expedientes_gestion_riesgos_legacy"'
    assert connect == f"ODBC;X;ConnSettings={{{setting}}};"
    assert problems == []


def test_a_connect_string_longer_than_access_accepts_is_a_plan_problem() -> None:
    module = _module(SCRIPT, "make_shims")
    limit = module.MAX_CONNECT
    fits = "ODBC;" + "x" * (limit - 5)
    assert module.folder_connect(fits, []) == (fits, [])
    too_long = fits + "y"
    assert module.folder_connect(too_long, []) == (
        too_long,
        [
            f"problem: the connect string of the links has {limit + 1} characters,"
            f" over the {limit} that Access accepts"
        ],
    )


def test_a_link_through_the_search_path_resolves_to_its_schema() -> None:
    stored = (
        "ODBC;DRIVER={PostgreSQL Unicode(x64)};DATABASE=a2w_ensayo;PWD=***;CA=d;"
        'A6={SET search_path TO "correos_legacy", "gestion_riesgos_legacy"};A7=100;'
    )
    catalogs = {"Gestion_Riesgos_Datos": {LONG_TABLE: (stored, LONG_TABLE)}}
    pg_tables = {("gestion_riesgos_legacy", LONG_TABLE): (True, None)}
    resolved = _module(SCRIPT, "make_shims").resolve(
        "Gestion_Riesgos_Datos", LONG_TABLE, catalogs, "", pg_tables
    )
    assert resolved == ("odbc", "gestion_riesgos_legacy", LONG_TABLE)


def test_a_source_name_stored_cut_at_64_characters_resolves_to_the_full_table() -> None:
    cut = f"gestion_riesgos_legacy.{LONG_TABLE}"[:64]
    catalogs = {"Gestion_Riesgos_Datos": {LONG_TABLE: ("ODBC;DRIVER={x};", cut)}}
    pg_tables = {("gestion_riesgos_legacy", LONG_TABLE): (True, None)}
    resolved = _module(SCRIPT, "make_shims").resolve(
        "Gestion_Riesgos_Datos", LONG_TABLE, catalogs, "", pg_tables
    )
    assert resolved == ("odbc", "gestion_riesgos_legacy", LONG_TABLE)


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


@pytest.fixture
def loaded_folder(tmp_path: Path):
    """Otra_Datos and Prueba_Datos built, with their DDL and data in throwaway schemas."""
    client = pytest.importorskip("win32com.client")
    pyodbc = pytest.importorskip("pyodbc")
    psycopg = pytest.importorskip("psycopg")
    if PG_DRIVER not in pyodbc.drivers() or not PGENSAYO_ENV.is_file():
        pytest.skip("psqlODBC x64 or .a2w/pgensayo.env is missing on this machine")
    try:
        dao = client.Dispatch("DAO.DBEngine.120")
    except Exception as error:  # noqa: BLE001 - any COM failure means ACE DAO is unusable here
        pytest.skip(f"ACE DAO is not available: {error}")
    try:
        pg = psycopg.connect(_dsn(), autocommit=True, connect_timeout=5)
    except psycopg.OperationalError:
        pytest.skip("a2w-pgensayo-postgres is not reachable on 127.0.0.1:25432")
    ddl = _module(DDL_SCRIPT, "erd_to_ddl")
    prefix = f"t5_check_{secrets.token_hex(4)}_"
    schemas = {b: prefix + ddl.default_schema(b) for b in ("Otra_Datos", "Prueba_Datos")}
    env = {"T5_DSN": _dsn(), "T5_ACCDB_PASSWORD": ACCDB_PASSWORD}
    common = ["--dsn-env", "T5_DSN", "--password-env", "T5_ACCDB_PASSWORD"]
    folder = tmp_path / "copias"
    folder.mkdir()
    types = json.loads(ddl.MAPPING.read_text(encoding="utf-8"))["types"]
    try:
        _build_backends(folder, dao)
        for backend, schema in schemas.items():
            erd_path = folder / f"{backend}.erd.json"
            erd = json.loads(erd_path.read_text(encoding="utf-8"))
            pg.execute(ddl.generate(erd, backend, schema, "none", types)[0])
            args = [str(folder / f"{backend}.accdb"), "--erd", str(erd_path), "--backend", backend]
            loaded = _run(LOADER, *args, "--schema", schema, *common, env=env)
            assert loaded.returncode == 0, loaded.stderr
            erd_path.unlink()
        shims = [str(folder), "--schema-prefix", prefix, *common]
        yield dao, pg, folder, schemas, env, shims
    finally:
        for schema in schemas.values():
            pg.execute(f'DROP SCHEMA IF EXISTS "{schema}" CASCADE')
        pg.close()


@pytest.mark.integration
def test_shims_link_every_table_to_postgres_and_counts_match(loaded_folder) -> None:
    dao, _, folder, schemas, env, shims = loaded_folder
    dry = _run(SCRIPT, *shims, env=env)
    assert dry.returncode == 0, dry.stderr
    assert f"link: TbOtraVinculada -> {schemas['Otra_Datos']}.tbotra" in dry.stdout
    assert f"link: TbUnica -> {schemas['Prueba_Datos']}.tbunica [pseudo-index codigo]" in dry.stdout
    assert "[solo lectura por ODBC]" in dry.stdout.split("link: TbLibre")[1].splitlines()[0]
    shim = folder / "Prueba_Datos.accdb"
    before = shim.stat().st_size
    hashes = {p.name: _sha256(p) for p in folder.iterdir()}
    failed = _run(SCRIPT, *shims, "--apply", "--driver", "Controlador inexistente", env=env)
    assert failed.returncode == 1
    assert "error: Prueba_Datos.accdb:" in failed.stderr
    assert {p.name: _sha256(p) for p in folder.iterdir()} == hashes
    applied = _run(SCRIPT, *shims, "--apply", env=env)
    assert applied.returncode == 0, applied.stderr
    output = applied.stdout + applied.stderr
    for line in (
        "TbPadre: shim 3, pg 3",
        "TbOtraVinculada: shim 2, pg 2",
        "TbOtra: shim 2, pg 2",
        "TbGrande: shim 300, pg 300",
        f"{LONG_TABLE}: shim 2, pg 2",
        f"compact: Prueba_Datos.accdb: {before} -> {shim.stat().st_size} bytes",
    ):
        assert line in applied.stdout
    assert shim.stat().st_size < before // 2
    assert sorted(p.name for p in folder.iterdir()) == [
        "Otra_Datos.accdb",
        "Prueba_Datos.accdb",
    ]
    with pytest.raises(Exception, match="(?i)contrase|password"):
        dao.OpenDatabase(str(shim), False, True, ";PWD=")
    assert ACCDB_PASSWORD not in output
    assert _dsn().split("password=")[1] not in output
    db = dao.OpenDatabase(str(shim), False, True, f";PWD={ACCDB_PASSWORD}")
    try:
        links = {t.Name: t.Connect[:5] for t in db.TableDefs if not t.Name.startswith("MSys")}
        assert links == dict.fromkeys(
            ("TbPadre", "TbUnica", "TbLibre", "TbGrande", LONG_TABLE, "TbOtraVinculada"),
            "ODBC;",
        )
        assert db.OpenRecordset("TbUnica", 2).Updatable
        assert not db.OpenRecordset("TbLibre", 2).Updatable
    finally:
        db.Close()
    again = _run(SCRIPT, *shims, env=env)
    assert again.returncode == 0, again.stderr
    assert f"odbc: TbPadre -> {schemas['Prueba_Datos']}.tbpadre" in again.stdout
    assert f"odbc: {LONG_TABLE} -> {schemas['Prueba_Datos']}.{LONG_TABLE.lower()}" in again.stdout


def _container_log_since(since: int) -> str:
    """PostgreSQL's log, which the container writes to stderr, from `since` (Unix seconds)."""
    command = ["wsl.exe", "-e", "docker", "logs", "--since", str(since), "a2w-pgensayo-postgres"]
    result = subprocess.run(command, capture_output=True, encoding="utf-8", timeout=60)
    assert result.returncode == 0, result.stderr
    return result.stdout + result.stderr


@pytest.mark.integration
def test_an_update_with_unquoted_set_columns_through_a_shim_is_accepted(loaded_folder) -> None:
    # ACE sends UPDATE "schema"."table" SET Nombre=... with the SET columns unquoted (#1884).
    dao, pg, folder, schemas, env, shims = loaded_folder
    assert _run(SCRIPT, *shims, "--apply", env=env).returncode == 0
    target = f'"{schemas["Prueba_Datos"]}".tbpadre'
    marker = f"t7_marker_{secrets.token_hex(4)}"
    since = int(time.time()) - 2
    workspace = dao.Workspaces(0)
    workspace.BeginTrans()
    shim = str(folder / "Prueba_Datos.accdb")
    db = workspace.OpenDatabase(shim, False, False, f";PWD={ACCDB_PASSWORD}")
    try:
        db.Execute("UPDATE TbPadre SET Nombre = 'cambiado' WHERE IDPadre = 2", DB_FAIL_ON_ERROR)
        assert db.RecordsAffected == 1
        records = db.OpenRecordset("SELECT * FROM TbPadre WHERE IDPadre = 2", DB_OPEN_SNAPSHOT)
        assert records.Fields("Nombre").Value == "cambiado"
        records.Close()
        names = [f.Name for f in db.TableDefs("TbPadre").Fields]
    finally:
        workspace.Rollback()
        db.Close()
    with pytest.raises(Exception, match=marker):
        pg.execute(f"SELECT {marker}")
    log = _container_log_since(since)
    assert f'column "{marker}" does not exist' in log
    # Access also probes MSysConf on connect; that "relation ... does not exist" is expected.
    column_missing = re.compile(r'column "[^"]*".* does not exist')
    missing = [line for line in log.splitlines() if column_missing.search(line)]
    assert [line for line in missing if marker not in line] == []
    assert pg.execute(f"SELECT nombre FROM {target} WHERE idpadre = 2").fetchone() == ("dos",)
    # The link shows PostgreSQL's names: datasheet and export headers become lowercase.
    assert names == ["idpadre", "nombre"]


_DSN_TEXT = "host=127.0.0.1 port=25432 dbname=a2w_ensayo password=secreto user=a2w_ensayo"


def _long_catalogs(*backends: str) -> dict:
    """Backends that each own one table whose "<schema>.<table>" passes the 64 characters."""
    return {b: {LONG_TABLE: ("", "")} for b in backends}


def test_the_plan_of_two_long_name_backends_names_them_and_the_search_path() -> None:
    # #1955: the plan found this only with --apply.
    module = _module(SCRIPT, "make_shims")
    catalogs = _long_catalogs("Gestion_Brass_Datos", "Gestion_Riesgos_Datos")
    targets = module.folder_targets(catalogs, "")
    connect = module.odbc_connect(_DSN_TEXT, PG_DRIVER)
    _, problems = module.folder_plan(connect, targets)
    assert problems == [
        "problem: the search_path needs 2 schemas"
        " (gestion_brass_legacy, gestion_riesgos_legacy),"
        " and psqlODBC finds a table-only link only in the first",
        "problem: table-only links (schema.table over 64 characters) come from:"
        " Gestion_Brass_Datos (1), Gestion_Riesgos_Datos (1); split one of them out",
    ]


def test_the_plan_names_what_the_database_adds_to_a_connect_string_over_the_limit() -> None:
    module = _module(SCRIPT, "make_shims")
    catalogs = _long_catalogs("Gestion_Riesgos_Datos")
    database = "a2w_" + "x" * 40
    dsn = _DSN_TEXT.replace("a2w_ensayo password", f"{database} password")
    connect = module.odbc_connect(dsn, PG_DRIVER)
    _, problems = module.folder_plan(connect, module.folder_targets(catalogs, ""))
    length = len(connect) + len('ConnSettings={SET search_path TO "gestion_riesgos_legacy"};')
    assert length > module.MAX_CONNECT
    assert problems == [
        f"problem: the connect string of the links has {length} characters,"
        f" over the {module.MAX_CONNECT} that Access accepts",
        "problem: table-only links (schema.table over 64 characters) come from:"
        " Gestion_Riesgos_Datos (1); split one of them out",
        f"problem: the database name {database} adds {len(database)} characters to it;"
        " pass a shorter --base-datos",
    ]


def test_a_single_schema_folder_that_fits_plans_without_problems() -> None:
    module = _module(SCRIPT, "make_shims")
    catalogs = _long_catalogs("Gestion_Riesgos_Datos") | {"Otra_Datos": {"TbCorta": ("", "")}}
    targets = module.folder_targets(catalogs, "")
    assert targets == [
        ("Gestion_Riesgos_Datos", "gestion_riesgos_legacy", LONG_TABLE.lower()),
        ("Otra_Datos", "otra_legacy", "tbcorta"),
    ]
    connect, problems = module.folder_plan(module.odbc_connect(_DSN_TEXT, PG_DRIVER), targets)
    assert problems == []
    assert connect.endswith('ConnSettings={SET search_path TO "gestion_riesgos_legacy"};')


def test_the_connect_string_is_measured_with_the_database_it_is_given() -> None:
    module = _module(SCRIPT, "make_shims")
    connect = module.odbc_connect(_DSN_TEXT, PG_DRIVER, database="a2w_otra")
    other = _DSN_TEXT.replace("a2w_ensayo password", "a2w_otra password")
    assert "DATABASE=a2w_otra;" in connect
    assert connect == module.odbc_connect(other, PG_DRIVER)


# #1966: --convertir stops the link closure at the named backends.
OTRO = r"MS Access;DATABASE=C:\00repos\access2web-datos\Otro_Datos.accdb"
TERCERO = r"MS Access;DATABASE=C:\00repos\access2web-datos\Tercero_Datos.accdb"


def _chain_catalogs() -> dict:
    return {
        "App_Datos": {
            "TbA": ("", ""),
            "TbB": (OTRO, "TbB"),
            LONG_TABLE: ("", ""),
        },
        "Otro_Datos": {
            "TbB": ("", ""),
            "TbC": (TERCERO, "TbC"),
            LONG_TABLE: ("", ""),
        },
    }


def test_convertir_leaves_links_to_unconverted_backends_as_access_and_does_not_plan_them() -> None:
    module = _module(SCRIPT, "make_shims")
    pg_tables = {("app_legacy", "tba"): (True, None)}
    catalogs = {"App_Datos": _chain_catalogs()["App_Datos"], "Otro_Datos": {"TbB": ("", "")}}
    del catalogs["App_Datos"][LONG_TABLE]
    lines, problems, links = module.plan_backend(
        "App_Datos", catalogs, "", pg_tables, {"app_datos"}
    )
    assert lines == [
        "== App_Datos.accdb",
        "link: TbA -> app_legacy.tba",
        "sin convertir: Access: App_Datos.TbB -> Otro_Datos.accdb",
    ]
    assert problems == []
    assert links == [("TbA", "app_legacy", "tba", None)]
    assert module.resolve("App_Datos", "TbB", catalogs, "", None, {"app_datos"}) == (
        "access",
        "Otro_Datos",
        "",
    )


def test_the_h20_check_ignores_links_owned_by_unconverted_backends() -> None:
    module = _module(SCRIPT, "make_shims")
    catalogs = {b: {LONG_TABLE: ("", "")} for b in ("Gestion_Brass_Datos", "Gestion_Riesgos_Datos")}
    connect = module.odbc_connect(_DSN_TEXT, PG_DRIVER)
    _, problems = module.folder_plan(connect, module.folder_targets(catalogs, ""))
    assert problems and "needs 2 schemas" in problems[0]
    targets = module.folder_targets(catalogs, "", {"gestion_brass_datos"})
    assert targets == [("Gestion_Brass_Datos", "gestion_brass_legacy", LONG_TABLE.lower())]
    assert module.folder_plan(connect, targets)[1] == []


def test_convertir_closure_follows_only_the_chains_of_the_named_backends() -> None:
    module = _module(SCRIPT, "make_shims")
    catalogs = _chain_catalogs()
    # Without the option every backend of the folder counts, as before.
    assert module.closure(catalogs) == [
        "falta en la carpeta: Tercero_Datos.accdb (lo necesitan: Otro_Datos)"
    ]
    # App_Datos reaches Otro_Datos.TbB, which is local: Tercero_Datos is not needed.
    assert module.closure(catalogs, {"app_datos"}) == []
    catalogs["App_Datos"]["TbD"] = (OTRO, "TbC")
    assert module.closure(catalogs, {"app_datos"}) == [
        "falta en la carpeta: Tercero_Datos.accdb (lo necesitan: App_Datos)"
    ]


def test_without_convertir_the_full_transitive_closure_is_still_planned() -> None:
    module = _module(SCRIPT, "make_shims")
    catalogs = _chain_catalogs()
    del catalogs["Otro_Datos"]["TbC"]
    assert [b for b, _, _ in module.folder_targets(catalogs, "")] == [
        "App_Datos",
        "App_Datos",
        "App_Datos",
        "Otro_Datos",
        "Otro_Datos",
    ]
    pg_tables = {("otro_legacy", "tbb"): (True, None), ("app_legacy", "tba"): (True, None)}
    lines, _, _ = module.plan_backend("App_Datos", catalogs, "", pg_tables, None)
    assert "link: TbB -> otro_legacy.tbb" in lines
    assert not any(line.startswith("sin convertir") for line in lines)


def test_a_quarantine_table_is_not_linked_and_is_reported_as_such() -> None:
    module = _module(SCRIPT, "make_shims")
    catalogs = {"NoConformidades_Datos": {"TbA": ("", ""), "zzCUARENTENA_TbB": ("", "")}}
    assert module.resolve("NoConformidades_Datos", "zzCUARENTENA_TbB", catalogs) == (
        "quarantine",
        "NoConformidades_Datos",
        "",
    )
    pg_tables = {("noconformidades_legacy", "tba"): (True, None)}
    lines, problems, links = module.plan_backend("NoConformidades_Datos", catalogs, "", pg_tables)
    assert lines == [
        "== NoConformidades_Datos.accdb",
        "link: TbA -> noconformidades_legacy.tba",
        "cuarentena: NoConformidades_Datos.zzCUARENTENA_TbB (fuera del ensayo, sin enlace)",
    ]
    assert problems == []
    assert links == [("TbA", "noconformidades_legacy", "tba", None)]
    assert module.folder_targets(catalogs, "") == [
        ("NoConformidades_Datos", "noconformidades_legacy", "tba")
    ]
