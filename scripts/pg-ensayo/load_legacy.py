"""Load the local tables of an Access backend into its <app>_legacy schema (#1854, D92).

The source is copied to a fresh temporary directory and only the copy is opened, read-only
(docs/07-migracion/fase-0/copia-referencia.md). The tables must already exist (erd_to_ddl.py).
Usage: scripts/pg-ensayo/README.md. Exit 1 on a row-count mismatch, 2 on usage or I/O errors.
"""

import argparse
import datetime
import json
import os
import shutil
import sys
import tempfile
import uuid
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
from erd_to_ddl import DB_AUTO_INCR_FIELD, default_schema, quote  # noqa: E402

ACE_DRIVER = "Microsoft Access Driver (*.mdb, *.accdb)"
DB_BOOLEAN, DB_DATE, DB_BINARY, DB_GUID, DB_VARBINARY = 1, 8, 11, 15, 17
FETCH_ROWS = 1000


class UsageError(Exception):
    """Exit 2: wrong arguments, unreadable source or unreachable target."""


def convert(value, access_type: int):
    """Turn a value read through the Access ODBC driver into the target column's type."""
    if value is None:
        return None
    if access_type == DB_BOOLEAN:
        return bool(value)  # Access stores True as -1.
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


def load_table(access, pg, schema: str, table: dict, errors: list[str]) -> None:
    fields = table["fields"]
    names = ", ".join(f"[{f['name']}]" for f in fields)
    columns = ", ".join(quote(f["name"]) for f in fields)
    cursor = access.execute(f"SELECT {names} FROM [{table['name']}]")
    target = f"{quote(schema)}.{quote(table['name'])}"
    pg.execute("SAVEPOINT load_table")
    try:
        with pg.cursor().copy(f"COPY {target} ({columns}) FROM STDIN") as copy:
            while rows := cursor.fetchmany(FETCH_ROWS):
                for row in rows:
                    converted = []
                    for field, value in zip(fields, row, strict=True):
                        try:
                            converted.append(convert(value, field["type"]))
                        except ValueError as error:
                            raise ValueError(f"{table['name']}.{field['name']}: {error}") from None
                    copy.write_row(converted)
    except Exception as error:  # noqa: BLE001 - every failure is reported and the table rolled back
        pg.execute("ROLLBACK TO SAVEPOINT load_table")
        errors.append(f"error: {table['name']}: {str(error).strip()}")
        return
    for field in fields:
        if field["attributes"] & DB_AUTO_INCR_FIELD:
            column = quote(field["name"])
            pg.execute(
                f"SELECT setval(pg_get_serial_sequence(%s, %s), COALESCE(MAX({column}), 1),"
                f" MAX({column}) IS NOT NULL) FROM {target}",
                (target, field["name"]),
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
    tables = sorted((t for t in erd["tables"] if not t["linked"]), key=lambda t: t["name"])
    schema = args.schema or default_schema(args.backend)

    import psycopg

    try:
        pg = psycopg.connect(dsn, connect_timeout=10)
    except psycopg.Error as error:
        raise UsageError(f"cannot connect through {args.dsn_env}: {type(error).__name__}") from None
    errors: list[str] = []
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
            missing = [t["name"] for t in tables if t["name"] not in existing]
            if missing:
                raise UsageError(f"tables missing in {schema} (apply erd_to_ddl.py): {missing}")
            counts: list[tuple[str, int, int | None]] = []
            if args.dry_run:
                counts = [(t["name"], access_count(access, t["name"]), None) for t in tables]
            else:
                pg.execute("SET LOCAL session_replication_role = replica")
                if tables:
                    targets = ", ".join(f"{quote(schema)}.{quote(t['name'])}" for t in tables)
                    pg.execute(f"TRUNCATE {targets}")
                for table in tables:
                    load_table(access, pg, schema, table, errors)
                for table in tables:
                    target = f"{quote(schema)}.{quote(table['name'])}"
                    pg_rows = pg.execute(f"SELECT count(*) FROM {target}").fetchone()[0]
                    counts.append((table["name"], access_count(access, table["name"]), pg_rows))
        finally:
            access.close()
        lines, code = report(counts)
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
