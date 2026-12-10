"""Load the local tables of an Access backend into its <app>_legacy schema (#1854, D92).

The source is copied to a fresh temporary directory and only the copy is opened, read-only
(docs/07-migracion/fase-0/copia-referencia.md). The tables must already exist (erd_to_ddl.py).
Usage: scripts/pg-ensayo/README.md. Exit 1 on a row-count or value mismatch (or on U+0000 with
--strict-nul), 2 on usage or I/O errors.
"""

import argparse
import collections
import datetime
import json
import os
import shutil
import sys
import tempfile
import uuid
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
from erd_to_ddl import (  # noqa: E402
    DB_AUTO_INCR_FIELD,
    TEXT_TYPES,
    default_schema,
    local_tables,
    pg_name,
    quote,
)

ACE_DRIVER = "Microsoft Access Driver (*.mdb, *.accdb)"
DB_BOOLEAN, DB_DATE, DB_BINARY, DB_GUID, DB_VARBINARY = 1, 8, 11, 15, 17
FETCH_ROWS = 1000
NUL_SAMPLE_ROWS = 20


class UsageError(Exception):
    """Exit 2: wrong arguments, unreadable source or unreachable target."""


def convert(value, access_type: int, nuls: collections.Counter | None = None, key=None):
    """Turn a value read through the Access ODBC driver into the target column's type.

    Access text and memo may hold U+0000, which PostgreSQL text cannot: it is removed and the
    value counted in nuls[key].
    """
    if value is None:
        # Yes/No is never NULL in Access and its column is smallint NOT NULL.
        return 0 if access_type == DB_BOOLEAN else None
    if access_type in TEXT_TYPES and "\x00" in value:
        if nuls is not None:
            nuls[key] += 1
        return value.replace("\x00", "")
    if access_type == DB_BOOLEAN:
        return -1 if value else 0  # Access stores True as -1, False as 0.
    if access_type == DB_DATE:
        if isinstance(value, datetime.datetime):
            return value.replace(tzinfo=None)
        return datetime.datetime.combine(value, datetime.time())
    if access_type in (DB_BINARY, DB_VARBINARY):
        return bytes(value)
    if access_type == DB_GUID:
        try:
            return uuid.UUID(str(value).strip("{}"))
        except ValueError as error:
            raise ValueError(f"not a GUID: {value!r}") from error
    return value


def report(counts: list[tuple[str, int, int | None]]) -> tuple[list[str], int]:
    """Per-table lines, totals and the exit code; pg is None in a dry run."""
    lines, mismatches = [], []
    for table, access, pg in counts:
        lines.append(f"{table}: access {access}" + ("" if pg is None else f", pg {pg}"))
        if pg is not None and pg != access:
            mismatches.append(f"mismatch: {table}: access {access} vs pg {pg}")
    total = f"total: {len(counts)} tables, access {sum(c[1] for c in counts)}"
    if counts and all(c[2] is not None for c in counts):
        total += f", pg {sum(c[2] for c in counts)}"
    return lines + [total] + mismatches, 1 if mismatches else 0


def open_copy(source: Path, workdir: Path, password: str):
    import pyodbc

    copy = workdir / source.name
    shutil.copy2(source, copy)
    pwd = f"PWD={password};" if password else ""
    try:
        return pyodbc.connect(
            f"Driver={{{ACE_DRIVER}}};DBQ={copy};ReadOnly=1;{pwd}", readonly=True, autocommit=True
        )
    except pyodbc.Error as error:
        raise UsageError(f"cannot open the copy of {source.name}: {error.args[-1]}") from error


def access_count(access, table: str) -> int:
    return access.execute(f"SELECT COUNT(*) FROM [{table}]").fetchone()[0]


def primary_key(table: dict) -> list[str]:
    return next((i["fields"] for i in table["indexes"] if i["primary"]), [])


def check_nul_values(pg, schema: str, tables: list[dict], samples: dict) -> list[str]:
    """Compare each sampled NUL-affected value in PostgreSQL with the Access value minus U+0000."""
    keys = {t["name"]: primary_key(t) for t in tables}
    problems = []
    for (table, field), sample in sorted(samples.items()):
        target, column = f"{quote(schema)}.{quote(pg_name(table))}", quote(pg_name(field))
        for key_values, expected in sample:
            if keys[table]:
                where = " AND ".join(f"{quote(pg_name(k))} = %s" for k in keys[table])
                rows = pg.execute(f"SELECT {column} FROM {target} WHERE {where}", key_values)
                found = [r[0] for r in rows] == [expected]
            else:
                found = (
                    pg.execute(
                        f"SELECT count(*) FROM {target} WHERE {column} = %s", (expected,)
                    ).fetchone()[0]
                    > 0
                )
            if not found:
                problems.append(f"value mismatch: {table}.{field}: key {list(key_values)}")
    return problems


def load_table(access, pg, schema: str, table: dict, errors: list[str], nuls, samples) -> None:
    fields = table["fields"]
    positions = [[f["name"] for f in fields].index(name) for name in primary_key(table)]
    names = ", ".join(f"[{f['name']}]" for f in fields)
    columns = ", ".join(quote(pg_name(f["name"])) for f in fields)
    cursor = access.execute(f"SELECT {names} FROM [{table['name']}]")
    target = f"{quote(schema)}.{quote(pg_name(table['name']))}"
    pg.execute("SAVEPOINT load_table")
    try:
        with pg.cursor().copy(f"COPY {target} ({columns}) FROM STDIN") as copy:
            while rows := cursor.fetchmany(FETCH_ROWS):
                for row in rows:
                    converted, stripped = [], []
                    for field, value in zip(fields, row, strict=True):
                        key = (table["name"], field["name"])
                        before = nuls[key]
                        try:
                            converted.append(convert(value, field["type"], nuls, key))
                        except ValueError as error:
                            raise ValueError(f"{table['name']}.{field['name']}: {error}") from None
                        if nuls[key] != before and len(samples[key]) < NUL_SAMPLE_ROWS:
                            stripped.append((key, converted[-1]))
                    for key, value in stripped:
                        samples[key].append((tuple(converted[p] for p in positions), value))
                    copy.write_row(converted)
    except Exception as error:  # noqa: BLE001 - every failure is reported and the table rolled back
        pg.execute("ROLLBACK TO SAVEPOINT load_table")
        errors.append(f"error: {table['name']}: {str(error).strip()}")
        return
    for field in fields:
        if field["attributes"] & DB_AUTO_INCR_FIELD:
            column = quote(pg_name(field["name"]))
            pg.execute(
                f"SELECT setval(pg_get_serial_sequence(%s, %s), COALESCE(MAX({column}), 1),"
                f" MAX({column}) IS NOT NULL) FROM {target}",
                (target, pg_name(field["name"])),
            )


def run(args: argparse.Namespace) -> int:
    if str(args.accdb).startswith(("\\\\", "//")):
        raise UsageError(f"UNC source paths are refused: {args.accdb}")
    if not args.accdb.is_file():
        raise UsageError(f"source not found: {args.accdb}")
    dsn = os.environ.get(args.dsn_env)
    if not dsn:
        raise UsageError(f"environment variable {args.dsn_env} holds no connection string")
    try:
        erd = json.loads(args.erd.read_text(encoding="utf-8-sig"))
    except (OSError, ValueError) as error:
        raise UsageError(f"cannot read {args.erd}: {error}") from error
    tables, quarantined = local_tables(erd)
    schema = args.schema or default_schema(args.backend)

    import psycopg

    try:
        pg = psycopg.connect(dsn, connect_timeout=10)
    except psycopg.Error as error:
        raise UsageError(f"cannot connect through {args.dsn_env}: {type(error).__name__}") from None
    errors: list[str] = []
    nuls: collections.Counter = collections.Counter()
    samples: dict = collections.defaultdict(list)
    with tempfile.TemporaryDirectory(prefix="a2w-load-") as workdir, pg:
        access = open_copy(args.accdb, Path(workdir), os.environ.get(args.password_env, ""))
        try:
            existing = {
                r[0]
                for r in pg.execute(
                    "SELECT table_name FROM information_schema.tables WHERE table_schema = %s",
                    (schema,),
                )
            }
            missing = [t["name"] for t in tables if pg_name(t["name"]) not in existing]
            if missing:
                raise UsageError(f"tables missing in {schema} (apply erd_to_ddl.py): {missing}")
            counts: list[tuple[str, int, int | None]] = []
            if args.dry_run:
                counts = [(t["name"], access_count(access, t["name"]), None) for t in tables]
            else:
                pg.execute("SET LOCAL session_replication_role = replica")
                if tables:
                    targets = ", ".join(
                        f"{quote(schema)}.{quote(pg_name(t['name']))}" for t in tables
                    )
                    pg.execute(f"TRUNCATE {targets}")
                for table in tables:
                    load_table(access, pg, schema, table, errors, nuls, samples)
                errors += check_nul_values(pg, schema, tables, samples)
                for table in tables:
                    target = f"{quote(schema)}.{quote(pg_name(table['name']))}"
                    pg_rows = pg.execute(f"SELECT count(*) FROM {target}").fetchone()[0]
                    counts.append((table["name"], access_count(access, table["name"]), pg_rows))
        finally:
            access.close()
        lines, code = report(counts)
        lines += [f"cuarentena: {name} (fuera del ensayo, no se carga)" for name in quarantined]
        nul_fields = [(f"{t}.{f}", n) for (t, f), n in sorted(nuls.items())]
        if args.strict_nul:
            errors += [f"error: --strict-nul: {k} = {n} valores con NUL" for k, n in nul_fields]
        else:
            lines += [f"NUL eliminados: {k} = {n} valores" for k, n in nul_fields]
        code = 1 if errors else code
        if code or args.dry_run:
            pg.rollback()
        else:
            pg.commit()
    for line in lines:
        print(line, file=sys.stderr if line.startswith("mismatch:") else sys.stdout)
    for error in errors:
        print(error, file=sys.stderr)
    outcome = "dry run" if args.dry_run else ("rolled back" if code else "committed")
    print(f"{args.backend} -> {schema}: {outcome}", file=sys.stderr)
    return code


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("accdb", type=Path)
    parser.add_argument("--erd", type=Path, required=True)
    parser.add_argument("--backend", required=True)
    parser.add_argument("--schema")
    parser.add_argument("--dsn-env", default="PGENSAYO_DSN")
    parser.add_argument("--password-env", default="DYSFLOW_BACKEND_PASSWORD")
    parser.add_argument("--dry-run", action="store_true")
    parser.add_argument("--strict-nul", action="store_true")
    args = parser.parse_args(argv)
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    try:
        return run(args)
    except UsageError as error:
        print(f"error: {error}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
