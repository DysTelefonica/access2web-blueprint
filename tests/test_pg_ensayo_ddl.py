"""DDL generator erd.json -> <app>_legacy (scripts/pg-ensayo/erd_to_ddl.py, #1854, D92).

The fixture copies real NoConformidades_Datos tables, without data rows.
"""

import copy
import json
import os
import re
import secrets
import shutil
import subprocess
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scripts" / "pg-ensayo" / "erd_to_ddl.py"
FIXTURE = ROOT / "tests" / "fixtures" / "pg_ensayo" / "erd_nc_sample.json"
SCHEMA = '"noconformidades_legacy"'
# Real erd.json corpus, one <Backend>/erd.json per backend, outside the repository.
CORPUS = Path(os.environ["PGENSAYO_ERD_DIR"]) if os.environ.get("PGENSAYO_ERD_DIR") else None
BACKENDS = [
    "NoConformidades_Datos",
    "Expedientes_datos",
    "Gestion_Riesgos_Datos",
    "Correos_datos",
    "Lanzadera_Datos",
]
PSQL = ["wsl.exe", "-e", "docker", "exec", "-i", "a2w-pgensayo-postgres", "psql", "-p", "25432"]
PSQL += ["-U", "a2w_ensayo", "-d", "a2w_ensayo", "-v", "ON_ERROR_STOP=1", "-At"]


def _sample() -> dict:
    return json.loads(FIXTURE.read_text(encoding="utf-8"))


def _table(erd: dict, name: str) -> dict:
    return next(t for t in erd["tables"] if t["name"] == name)


def _field(name: str, type_: int, size: int = 4, default: str = "", attributes: int = 1) -> dict:
    return {
        "name": name,
        "type": type_,
        "size": size,
        "required": False,
        "allowZeroLength": False,
        "defaultValue": default,
        "validationRule": "",
        "attributes": attributes,
        "isComplex": False,
    }


def _one_table(*fields: dict) -> dict:
    table = {"name": "T", "linked": False, "connect": None, "source": "", "fields": list(fields)}
    table.update({"indexes": [], "recordCount": 0})
    return {"tables": [table], "relations": [], "queries": [], "forms": []}


def _run(erd: dict, tmp_path: Path, *args: str, backend: str = "NoConformidades_Datos"):
    path = tmp_path / "erd.json"
    path.write_text(json.dumps(erd, ensure_ascii=False), encoding="utf-8")
    command = [sys.executable, str(SCRIPT), str(path), "--backend", backend, *args]
    return subprocess.run(command, capture_output=True, encoding="utf-8", timeout=60, check=False)


def _ok(erd: dict, tmp_path: Path, *args: str, backend: str = "NoConformidades_Datos") -> str:
    result = _run(erd, tmp_path, *args, backend=backend)
    assert result.returncode == 0, result.stderr
    return result.stdout


def _psql(sql: str) -> subprocess.CompletedProcess:
    return subprocess.run(PSQL, input=sql.encode("utf-8"), capture_output=True, timeout=300)


def _container_reachable() -> bool:
    if shutil.which("wsl.exe") is None:
        return False
    try:
        return _psql("SELECT 1;").returncode == 0
    except subprocess.TimeoutExpired:
        return False


def test_default_schema_is_the_app_name_with_legacy_suffix(tmp_path: Path) -> None:
    assert "CREATE SCHEMA IF NOT EXISTS " + SCHEMA + ";" in _ok(_sample(), tmp_path)
    out = _ok(_sample(), tmp_path, backend="Correos_datos")
    assert 'CREATE SCHEMA IF NOT EXISTS "correos_legacy";' in out
    out = _ok(_sample(), tmp_path, "--schema", "nc_x_legacy")
    assert 'CREATE TABLE IF NOT EXISTS "nc_x_legacy"."tblogcache" (' in out
    assert "noconformidades_legacy" not in out


def test_linked_tables_are_not_created_and_are_listed(tmp_path: Path) -> None:
    out = _ok(_sample(), tmp_path)
    header = "-- Linked tables, not created (they belong to their own backend): "
    assert header + '"TbExpedientes"' in out
    assert "TABLE IF NOT EXISTS " + SCHEMA + '."tbexpedientes"' not in out


def test_identifiers_are_quoted_with_the_name_postgres_folds_them_to(tmp_path: Path) -> None:
    # ACE sends the SET columns of an UPDATE unquoted; PostgreSQL folds only ASCII letters.
    erd = _sample()
    _table(erd, "TbLogCache")["fields"].append(_field("Nemotécnico", 10, size=50))
    _table(erd, "TbLogCache")["fields"].append(_field("AÑO", 3, size=2))
    out = _ok(erd, tmp_path, "--collation", "none")
    assert "CREATE TABLE IF NOT EXISTS " + SCHEMA + '."tbcachencproyecto" (' in out
    assert '  "nemotécnico" varchar(50)' in out
    assert '  "aÑo" smallint' in out
    code = "\n".join(line for line in out.splitlines() if not line.startswith("--"))
    assert [q for q in re.findall(r'"([^"]*)"', code) if re.search("[A-Z]", q)] == []


@pytest.mark.parametrize("names", [("TbA", "TBA"), ("Tbx", "TbX")])
def test_two_tables_equal_after_lowercasing_exit_1_naming_them(tmp_path: Path, names) -> None:
    erd = _one_table(_field("F", 4))
    erd["tables"] = [erd["tables"][0] | {"name": n} for n in names]
    result = _run(erd, tmp_path)
    assert result.returncode == 1
    expected = f"error: tables {', '.join(sorted(names))} -> {names[0].lower()}"
    assert result.stderr.strip() == expected
    assert result.stdout == ""


def test_two_columns_equal_after_lowercasing_exit_1_naming_them(tmp_path: Path) -> None:
    result = _run(_one_table(_field("Estado", 4), _field("ESTADO", 4), _field("X", 4)), tmp_path)
    assert result.returncode == 1
    assert result.stderr.strip() == "error: columns T.Estado, T.ESTADO -> estado"
    assert result.stdout == ""


@pytest.mark.parametrize(
    ("type_", "size", "expected"),
    [
        (2, 1, "smallint"),
        (3, 2, "smallint"),
        (4, 4, "integer"),
        (5, 8, "numeric(19,4)"),
        (6, 4, "real"),
        (7, 8, "double precision"),
        (8, 8, "timestamp(0) without time zone"),
        (10, 50, "varchar(50)"),
        (10, 255, "varchar(255)"),
        (11, 0, "bytea"),
        (12, 0, "text"),
        (15, 16, "uuid"),
        (16, 8, "bigint"),
        (17, 510, "bytea"),
        (20, 17, "numeric"),
    ],
)
def test_access_types_map_to_the_versioned_postgres_type(
    tmp_path: Path, type_: int, size: int, expected: str
) -> None:
    out = _ok(_one_table(_field("F", type_, size=size)), tmp_path, "--collation", "none")
    assert '  "f" ' + expected + "\n" in out


def test_unknown_type_exits_2_naming_table_and_field(tmp_path: Path) -> None:
    result = _run(_one_table(_field("Adjuntos", 101)), tmp_path)
    assert result.returncode == 2
    assert "T.Adjuntos" in result.stderr
    assert result.stdout == ""


def test_autonumber_long_is_identity_by_default(tmp_path: Path) -> None:
    out = _ok(_sample(), tmp_path)
    assert '  "idlog" integer GENERATED BY DEFAULT AS IDENTITY,\n' in out
    result = _run(_one_table(_field("ReplicaID", 15, size=16, attributes=17)), tmp_path)
    assert result.returncode == 2
    assert "T.ReplicaID" in result.stderr


def test_indexes_become_primary_key_unique_and_plain_indexes(tmp_path: Path) -> None:
    out = _ok(_sample(), tmp_path)
    anexos = SCHEMA + '."tbncinformacionracanexos"'
    assert '  CONSTRAINT "tblogcache_primarykey" PRIMARY KEY ("idlog")\n' in out
    assert (
        'CREATE UNIQUE INDEX IF NOT EXISTS "tbncinformacionracanexos_segunda" ON '
        + anexos
        + ' ("idinformacionrac", "nombrearchivo");'
    ) in out
    log = SCHEMA + '."tblogcache"'
    assert 'CREATE INDEX IF NOT EXISTS "tblogcache_idxlogcache_fecha" ON ' + log in out
    assert 'INDEX IF NOT EXISTS "tblogcache_primarykey"' not in out


def _unique(erd: dict, name: str, *fields: str, unique: bool = True) -> dict:
    erd["tables"][0]["indexes"].append(
        {"name": name, "primary": False, "unique": unique, "fields": list(fields)}
    )
    return erd


def test_unique_text_index_also_gets_a_lower_unique_index(tmp_path: Path) -> None:
    # #1991, H31: Jet compares text without case, so a unique Access index rejects
    # "A@x" after "a@x". The plain index stays (ODBC key for tables without PK).
    erd = _unique(_one_table(_field("Correo", 10, size=100), _field("ID", 4)), "UK", "Correo", "ID")
    out = _ok(erd, tmp_path, "--collation", "none")
    table = SCHEMA + '."t"'
    assert f'CREATE UNIQUE INDEX IF NOT EXISTS "t_uk" ON {table} ("correo", "id");' in out
    assert (
        f'CREATE UNIQUE INDEX IF NOT EXISTS "t_uk_ci" ON {table} (lower("correo"), "id");'
    ) in out


@pytest.mark.parametrize("case", ["numeric-unique", "text-not-unique", "collation-ci"])
def test_no_lower_index_when_case_cannot_collide(case, tmp_path: Path) -> None:
    erd = _one_table(_field("Correo", 10, size=100), _field("ID", 4))
    if case == "numeric-unique":
        erd = _unique(erd, "UK", "ID")
    else:
        erd = _unique(erd, "UK", "Correo", unique=case == "collation-ci")
    args = ("--collation", "ci") if case == "collation-ci" else ("--collation", "none")
    out = _ok(erd, tmp_path, *args)
    assert "lower(" not in out
    assert '"t_uk_ci"' not in out


def test_long_index_names_fit_postgres_and_stay_distinct(tmp_path: Path) -> None:
    erd = _one_table(_field("IDExpediente", 4))
    erd["tables"][0]["name"] = "TbExpedientesCodigoCompras"
    names = ["TbExpedientesTbExpedientesCodigoCompras", "TbExpedientesTbExpedientesCodigoCompras2"]
    erd["tables"][0]["indexes"] = [
        {"name": n, "primary": False, "unique": False, "fields": ["IDExpediente"]} for n in names
    ]
    out = _ok(erd, tmp_path)
    emitted = re.findall(r'CREATE INDEX IF NOT EXISTS "([^"]+)"', out)
    assert len(set(emitted)) == 2
    assert all(len(n.encode("utf-8")) <= 63 for n in emitted)


def test_tables_without_primary_key_are_created_and_listed(tmp_path: Path) -> None:
    assert "without primary key" not in _ok(_sample(), tmp_path)
    erd = _sample()
    rac = _table(erd, "TbNCInformacionRAC")
    rac["indexes"] = [i for i in rac["indexes"] if not i["primary"]]
    out = _ok(erd, tmp_path)
    header = "-- Tables without primary key (not updatable through ODBC without a key): "
    assert header + '"TbNCInformacionRAC"' in out
    assert "CREATE TABLE IF NOT EXISTS " + SCHEMA + '."tbncinformacionrac" (' in out
    assert '"tbncinformacionrac_primarykey"' not in out


def test_required_fields_are_not_null(tmp_path: Path) -> None:
    out = _ok(_sample(), tmp_path)
    assert '  "idnoconformidad" integer NOT NULL,\n' in out
    assert '  "idcache" integer,\n' in out


def test_access_defaults_are_translated(tmp_path: Path) -> None:
    out = _ok(_sample(), tmp_path)
    assert '  "fechacache" timestamp(0) without time zone DEFAULT CURRENT_DATE,\n' in out
    assert '  "fechaoperacion" timestamp(0) without time zone DEFAULT LOCALTIMESTAMP(0),\n' in out
    assert '  "version" smallint DEFAULT 1,\n' in out
    assert '  "duracionms" integer DEFAULT 0,\n' in out
    assert '  "cachevalida" smallint NOT NULL DEFAULT -1,\n' in out
    assert '  "exito" smallint NOT NULL DEFAULT 0,\n' in out


@pytest.mark.parametrize(
    ("type_", "size", "access", "expected"),
    [
        (7, 8, "2", "double precision DEFAULT 2"),
        (10, 50, '"Pendiente"', "varchar(50) DEFAULT 'Pendiente'"),
        (10, 50, '"O\'Neil"', "varchar(50) DEFAULT 'O''Neil'"),
    ],
)
def test_access_literal_defaults(
    tmp_path: Path, type_: int, size: int, access: str, expected: str
) -> None:
    erd = _one_table(_field("F", type_, size=size, default=access))
    assert '  "f" ' + expected + "\n" in _ok(erd, tmp_path, "--collation", "none")


@pytest.mark.parametrize(
    ("access", "expected"),
    [("True", -1), ("Yes", -1), ("-1", -1), ("False", 0), ("No", 0), ("0", 0), ("", 0)],
)
def test_yes_no_is_smallint_not_null_with_minus_one_zero_check(
    tmp_path: Path, access: str, expected: int
) -> None:
    # Access writes integer literals (SET campo=0); a boolean column rejects them.
    out = _ok(_one_table(_field("Activo", 1, size=1, default=access)), tmp_path)
    assert f'  "activo" smallint NOT NULL DEFAULT {expected},\n' in out
    assert '  CONSTRAINT "t_activo_ck" CHECK ("activo" IN (0, -1))\n' in out
    assert "boolean" not in out
    assert "not translated" not in out


def test_yes_no_check_name_is_truncated_with_a_hash_within_63_bytes(tmp_path: Path) -> None:
    column = "MotivoCorregirDeficienciasConUnNombreMuyLargoDeAccessYMasCaracteresParaPasarElLimite"
    out = _ok(_one_table(_field(column, 1, size=1), _field("Otro", 1, size=1)), tmp_path)
    names = re.findall(r'CONSTRAINT "([^"]+)" CHECK', out)
    assert len(names) == 2
    assert len(set(names)) == 2
    assert all(len(n.encode("utf-8")) <= 63 for n in names)
    long_name = next(n for n in names if n.startswith("t_motivocorregir"))
    assert re.fullmatch(r"t_motivocorregir\w*_[0-9a-f]{8}", long_name)
    assert f'CHECK ("{column.lower()}" IN (0, -1))' in out


def test_non_boolean_column_keeps_its_mapping_and_has_no_check(tmp_path: Path) -> None:
    out = _ok(_one_table(_field("Cuenta", 3, size=2, default="5")), tmp_path)
    assert '  "cuenta" smallint DEFAULT 5\n' in out
    assert "CHECK" not in out


def test_untranslated_default_is_a_comment_and_a_warning(tmp_path: Path) -> None:
    erd = _one_table(_field("Usuario", 10, size=50, default='Environ("USERNAME")'))
    result = _run(erd, tmp_path, "--collation", "none")
    assert result.returncode == 0
    assert '-- "T"."Usuario": Access default not translated: Environ("USERNAME")' in result.stdout
    assert '  "usuario" varchar(50)\n' in result.stdout
    assert 'warning: T.Usuario: Access default not translated: Environ("USERNAME")' in (
        result.stderr
    )


def test_default_collation_is_none(tmp_path: Path) -> None:
    # PostgreSQL 16 rejects LIKE on the nondeterministic ci collation; ci stays opt-in.
    assert "COLLATE" not in _ok(_sample(), tmp_path)


def test_collation_ci_applies_to_text_columns_only(tmp_path: Path) -> None:
    out = _ok(_sample(), tmp_path, "--collation", "ci")
    assert '  "usuariocache" varchar(50) COLLATE "public"."ci",\n' in out
    assert '  "datosnc" text COLLATE "public"."ci",\n' in out
    assert '  "idcache" integer,\n' in out
    assert "COLLATE" not in _ok(_sample(), tmp_path, "--collation", "none")
    assert _run(_sample(), tmp_path, "--collation", "es").returncode == 2


def test_only_enforced_relations_between_local_tables_become_foreign_keys(tmp_path: Path) -> None:
    out = _ok(_sample(), tmp_path)
    fk = (
        "ALTER TABLE " + SCHEMA + '."tbncinformacionracanexos" ADD CONSTRAINT '
        '"fk_tbncinformacionractbncinformacionracanexos" FOREIGN KEY ("idinformacionrac") '
        "REFERENCES " + SCHEMA + '."tbncinformacionrac" ("idinformacionrac") '
        "ON UPDATE CASCADE ON DELETE CASCADE;"
    )
    assert fk in out
    assert out.count("FOREIGN KEY") == 1
    assert "-- Relation not emitted (table not local): TbNoConformidadesTbNCInformacionRAC" in out
    erd = _sample()
    erd["relations"][1]["attributes"] = 4352 | 2
    out = _ok(erd, tmp_path)
    assert "FOREIGN KEY" not in out
    assert "-- Relation not emitted (not enforced by Access): TbNCInformacionRACTb" in out


def test_output_is_deterministic_idempotent_and_confined_to_its_schema(tmp_path: Path) -> None:
    out = _ok(_sample(), tmp_path)
    reversed_erd = _sample()
    reversed_erd["tables"].reverse()
    assert _ok(reversed_erd, tmp_path) == out
    created = re.findall(r'CREATE TABLE IF NOT EXISTS "[^"]+"\."([^"]+)"', out)
    assert created == sorted(created)
    assert "DROP" not in out.upper()
    assert "search_path" not in out
    for statement in re.findall(r"^(?:CREATE|ALTER) (?:TABLE|INDEX|UNIQUE).*$", out, re.M):
        assert SCHEMA + "." in statement


@pytest.mark.parametrize("backend", BACKENDS)
def test_real_corpus_generates_without_error(tmp_path: Path, backend: str) -> None:
    if CORPUS is None or not (CORPUS / backend / "erd.json").is_file():
        pytest.skip("PGENSAYO_ERD_DIR does not hold the erd.json of " + backend)
    erd = json.loads((CORPUS / backend / "erd.json").read_text(encoding="utf-8-sig"))
    result = _run(erd, tmp_path, backend=backend)
    assert result.returncode == 0, result.stderr
    local = [t for t in erd["tables"] if not t["linked"]]
    assert result.stdout.count("CREATE TABLE IF NOT EXISTS ") == len(local)
    summary = result.stderr.strip().splitlines()[-1]
    assert summary.startswith(f"{backend}: {len(local)} tables, ")
    print(summary)


@pytest.mark.integration
def test_noconformidades_ddl_applies_twice_to_the_rehearsal_container(tmp_path: Path) -> None:
    source = CORPUS / "NoConformidades_Datos" / "erd.json" if CORPUS else None
    if source is None or not source.is_file():
        pytest.skip("PGENSAYO_ERD_DIR does not hold NoConformidades_Datos/erd.json")
    if not _container_reachable():
        pytest.skip("a2w-pgensayo-postgres is not reachable through wsl.exe docker exec")
    erd = json.loads(source.read_text(encoding="utf-8-sig"))
    schema = f"t3_check_{secrets.token_hex(4)}_legacy"
    ddl = _ok(copy.deepcopy(erd), tmp_path, "--schema", schema)
    try:
        for _ in range(2):
            applied = _psql(ddl)
            assert applied.returncode == 0, applied.stderr.decode("utf-8", "replace")
        count = _psql(
            f"SELECT count(*) FROM information_schema.tables WHERE table_schema = '{schema}';"
        )
        local = [t for t in erd["tables"] if not t["linked"]]
        assert count.stdout.decode().strip() == str(len(local))
    finally:
        _psql(f'DROP SCHEMA IF EXISTS "{schema}" CASCADE;')


def test_quarantine_tables_are_skipped_and_reported_and_the_others_are_unchanged(tmp_path) -> None:
    erd = _one_table(_field("Id", 4))
    erd["tables"].append(copy.deepcopy(erd["tables"][0]) | {"name": "zzCUARENTENA_TbHuerfana"})
    result = _run(erd, tmp_path)
    assert result.returncode == 0, result.stderr
    assert 'CREATE TABLE IF NOT EXISTS "noconformidades_legacy"."t" (' in result.stdout
    assert '"zzcuarentena_tbhuerfana"' not in result.stdout
    header = '-- Quarantine tables, out of the rehearsal: "zzCUARENTENA_TbHuerfana"'
    assert header in result.stdout
    assert "1 tables, 0 linked skipped, 1 quarantine skipped" in result.stderr
    assert "-- Quarantine tables" not in _ok(_one_table(_field("Id", 4)), tmp_path)
