"""Turn copies of Access backends into shims: every table becomes an ODBC link to PostgreSQL.

Each table keeps its name and points at the <owner>_legacy schema of the backend that owns it
(#1854, D92), without chains. Works only on a folder of copies. Usage: scripts/pg-ensayo/README.md.
Exit 1 on a missing target, a failed link or a count mismatch; 2 on usage or I/O errors.
"""

import argparse
import os
import re
import shlex
import sys
import time
from pathlib import Path, PureWindowsPath

sys.path.insert(0, str(Path(__file__).parent))
from erd_to_ddl import default_schema, quote  # noqa: E402

REFERENCE_COPY = PureWindowsPath(r"C:\00repos\access2web-datos")
SHARED_FOLDER = PureWindowsPath(r"C:\00repos\datos")
DB_ATTACH_SAVE_PWD = 131072
DB_OPEN_SNAPSHOT = 4
PG_TABLES = """
SELECT n.nspname, c.relname,
  EXISTS (SELECT 1 FROM pg_index p WHERE p.indrelid = c.oid AND p.indisprimary),
  (SELECT array_agg(a.attname ORDER BY k.ord)
     FROM unnest((SELECT u.indkey FROM pg_index u
                  WHERE u.indrelid = c.oid AND u.indisunique AND NOT u.indisprimary
                  ORDER BY u.indexrelid LIMIT 1)::int2[]) WITH ORDINALITY k(attnum, ord)
     JOIN pg_attribute a ON a.attrelid = c.oid AND a.attnum = k.attnum)
FROM pg_class c JOIN pg_namespace n ON n.oid = c.relnamespace
WHERE c.relkind IN ('r', 'p') AND n.nspname = ANY(%s)
"""


class UsageError(Exception):
    """Exit 2: refused folder, wrong arguments or unreachable target."""


def refusal(folder: str) -> str | None:
    """Why the folder is not a folder of copies, or None."""
    path = PureWindowsPath(folder)
    if folder.startswith(("\\\\", "//")) or path.drive.startswith("\\\\"):
        return f"UNC paths are refused: {folder}"
    if not path.drive:
        path = PureWindowsPath(os.path.abspath(folder))
    parts = tuple(p.lower() for p in path.parts)
    if parts[: len(REFERENCE_COPY.parts)] == tuple(p.lower() for p in REFERENCE_COPY.parts):
        return f"the reference copy is refused: {folder}"
    if parts == tuple(p.lower() for p in SHARED_FOLDER.parts):
        return f"the shared folder itself is refused, use a folder of copies: {folder}"
    return None


def odbc_value(value: str) -> str:
    if any(c in value for c in ";{}") or value != value.strip():
        return "{" + value.replace("}", "}}") + "}"
    return value


def odbc_connect(dsn: str, driver: str) -> str:
    """DSN-less psqlODBC connect string from a libpq keyword/value connection string."""
    keys = dict(item.split("=", 1) for item in shlex.split(dsn))
    pairs = [
        ("SERVER", keys.get("host", "localhost")),
        ("PORT", keys.get("port", "5432")),
        ("DATABASE", keys.get("dbname", "")),
        ("UID", keys.get("user", "")),
        ("PWD", keys.get("password", "")),
    ]
    return f"ODBC;DRIVER={{{driver}}};" + "".join(f"{k}={odbc_value(v)};" for k, v in pairs)


def mask(text: str, *secrets: str) -> str:
    text = re.sub(r"(PWD=)(\{(?:[^}]|\}\})*\}|[^;]*)", r"\1***", text, flags=re.IGNORECASE)
    for secret in secrets:
        if secret:
            text = text.replace(secret, "***")
    return text


def classify(connect: str) -> tuple[str, str]:
    """('local' | 'odbc' | 'access' | 'untouched', detail) of a TableDef's Connect."""
    if not connect:
        return "local", ""
    if connect.upper().startswith("ODBC;"):
        return "odbc", ""
    kind = connect.split(";", 1)[0]
    database = re.search(r"(?:^|;)DATABASE=([^;]*)", connect, re.IGNORECASE)
    if kind in ("", "MS Access") and database:
        target = PureWindowsPath(database.group(1))
        if target.suffix.lower() == ".accdb":
            return "access", target.name
    return "untouched", kind or "MS Access"


def _find(names, key: str) -> str | None:
    return next((n for n in names if n.lower() == key.lower()), None)


def resolve(backend: str, table: str, catalogs: dict, prefix: str = "") -> tuple[str, str, str]:
    """Follow links to the owner: ('link' | 'odbc', schema, table), ('untouched', kind, '')
    or ('problem', reason, ''). catalogs: {backend: {table: (connect, source_table)}}."""
    owner, name, seen = _find(catalogs, backend), table, set()
    while True:
        found = _find(catalogs[owner], name)
        if found is None:
            return "problem", f"{name} is not a table of {owner}.accdb", ""
        if (owner, found) in seen:
            return "problem", f"link cycle at {owner}.{found}", ""
        seen.add((owner, found))
        connect, source = catalogs[owner][found]
        kind, detail = classify(connect)
        if kind == "local":
            return "link", prefix + default_schema(owner), found
        if kind == "odbc":
            schema, _, target = source.partition(".")
            return ("odbc" if len(seen) == 1 else "link"), schema, target
        if kind == "untouched":
            if len(seen) == 1:
                return "untouched", detail, ""
            return "problem", f"{owner}.{found} links to {detail}", ""
        next_owner = _find(catalogs, PureWindowsPath(detail).stem)
        if next_owner is None:
            return "problem", f"owner backend {detail} is not in the folder", ""
        owner, name = next_owner, source


def closure(catalogs: dict) -> list[str]:
    """One line per backend file the folder's links need but the folder lacks."""
    missing: dict[str, tuple[str, set]] = {}
    for backend, tables in catalogs.items():
        for connect, _ in tables.values():
            kind, detail = classify(connect)
            if kind == "access" and _find(catalogs, PureWindowsPath(detail).stem) is None:
                missing.setdefault(detail.lower(), (detail, set()))[1].add(backend)
    return [
        f"falta en la carpeta: {name} (lo necesitan: {', '.join(sorted(needed, key=str.lower))})"
        for _, (name, needed) in sorted(missing.items())
    ]


def open_db(dao, path: Path, password: str, write: bool = False):
    return dao.OpenDatabase(str(path), write, not write, f";PWD={password}")


def read_catalog(dao, path: Path, password: str) -> dict:
    db = open_db(dao, path, password)
    try:
        return {
            t.Name: (t.Connect, t.SourceTableName)
            for t in db.TableDefs
            if not t.Name.startswith(("MSys", "~"))
        }
    finally:
        db.Close()


def plan_backend(backend: str, catalogs: dict, prefix: str, pg_tables: dict):
    """(lines, problems, links) where links are (name, schema, table, unique_columns)."""
    lines, problems, links = [f"== {backend}.accdb"], [], []
    for name in sorted(catalogs[backend], key=str.lower):
        kind, schema, table = resolve(backend, name, catalogs, prefix)
        if kind == "problem":
            problems.append(f"problem: {backend}: {name}: {schema}")
            continue
        if kind == "untouched":
            lines.append(f"untouched: {name} ({schema})")
            continue
        if (schema, table) not in pg_tables:
            problems.append(f"problem: {backend}: {name}: {schema}.{table} not in PostgreSQL")
            continue
        has_pk, unique = pg_tables[(schema, table)]
        note = "" if has_pk else (f" [pseudo-index {', '.join(unique)}]" if unique else "")
        note = note or ("" if has_pk else " [solo lectura por ODBC]")
        lines.append(f"{kind}: {name} -> {schema}.{table}{note}")
        if kind == "link":
            links.append((name, schema, table, None if has_pk else unique))
    return lines, problems, links


def apply_backend(dao, path: Path, password: str, connect: str, links: list) -> None:
    db = open_db(dao, path, password, write=True)
    try:
        replaced = {name.lower() for name, *_ in links}
        for relation in [r.Name for r in db.Relations]:
            rel = db.Relations(relation)
            if rel.Table.lower() in replaced or rel.ForeignTable.lower() in replaced:
                db.Relations.Delete(relation)
        for name, schema, table, unique in links:
            db.TableDefs.Delete(name)
            source = f"{schema}.{table}"
            db.TableDefs.Append(db.CreateTableDef(name, DB_ATTACH_SAVE_PWD, source, connect))
            indexes = db.TableDefs(name).Indexes
            if unique and not any(i.Primary or i.Unique for i in indexes):
                columns = ", ".join(f"[{c}]" for c in unique)
                db.Execute(f"CREATE UNIQUE INDEX [PrimaryKey] ON [{name}] ({columns}) WITH PRIMARY")
    finally:
        db.Close()


def compact(dao, path: Path, password: str) -> int:
    """Compact into a new file next to the backend and replace it only once that succeeded."""
    temporary = path.with_name(path.stem + ".compact-tmp.accdb")
    # An empty destination locale keeps the source's collating order and password.
    dao.CompactDatabase(str(path), str(temporary), "", 0, f";pwd={password}")
    os.replace(temporary, path)
    return path.stat().st_size


def verify_backend(dao, path: Path, password: str, pg) -> tuple[list[str], list[str]]:
    lines, mismatches = [], []
    db = open_db(dao, path, password)
    try:
        for t in db.TableDefs:
            if not t.Connect.upper().startswith("ODBC;"):
                continue
            schema, _, table = t.SourceTableName.partition(".")
            records = db.OpenRecordset(f"SELECT COUNT(*) FROM [{t.Name}]", DB_OPEN_SNAPSHOT)
            shim = records.Fields(0).Value
            records.Close()
            target = f"{quote(schema)}.{quote(table)}"
            pg_rows = pg.execute(f"SELECT count(*) FROM {target}").fetchone()[0]
            lines.append(f"verify: {path.stem}: {t.Name}: shim {shim}, pg {pg_rows}")
            if shim != pg_rows:
                mismatches.append(f"mismatch: {path.stem}: {t.Name}: shim {shim} vs pg {pg_rows}")
    finally:
        db.Close()
    return lines, mismatches


def apply_all(dao, pg, plans: list, password: str, connect: str, out: list, err: list) -> None:
    import pywintypes

    applied = {}
    for path, problems, links in plans:
        if not links:
            continue
        if problems:
            err.append(f"skipped: {path.name}: not changed, it has {len(problems)} problems")
            continue
        try:
            size = path.stat().st_size
            apply_backend(dao, path, password, connect, links)
            applied[path] = size
        except pywintypes.com_error as error:
            err.append(f"error: {path.name}: {error}")
    for path, _, _ in plans:
        try:
            lines, mismatches = verify_backend(dao, path, password, pg)
            out += lines
            err += mismatches
            if path in applied and not mismatches:
                after = compact(dao, path, password)
                out.append(f"compact: {path.name}: {applied[path]} -> {after} bytes")
        except (pywintypes.com_error, OSError) as error:
            err.append(f"error: {path.name}: {error}")


def run(args: argparse.Namespace) -> int:
    started = time.monotonic()
    reason = refusal(str(args.folder))
    if reason:
        raise UsageError(f"refused: {reason}")
    if not args.folder.is_dir():
        raise UsageError(f"folder not found: {args.folder}")
    locks = sorted(p.name for p in args.folder.glob("*.laccdb"))
    if locks:
        raise UsageError(f"refused: a backend is open ({', '.join(locks)})")
    backends = sorted(args.folder.glob("*.accdb"), key=lambda p: p.name.lower())
    if not backends:
        raise UsageError(f"no .accdb in {args.folder}")
    dsn = os.environ.get(args.dsn_env)
    if not dsn:
        raise UsageError(f"environment variable {args.dsn_env} holds no connection string")
    password = os.environ.get(args.password_env, "")
    connect = odbc_connect(dsn, args.driver)
    secrets = (password, dict(i.split("=", 1) for i in shlex.split(dsn)).get("password", ""))

    import psycopg
    import pywintypes
    import win32com.client

    dao = win32com.client.Dispatch("DAO.DBEngine.120")
    try:
        catalogs = {p.stem: read_catalog(dao, p, password) for p in backends}
        pg = psycopg.connect(dsn, connect_timeout=10, autocommit=True)
    except (pywintypes.com_error, psycopg.Error) as error:
        raise UsageError(mask(f"cannot open a backend or PostgreSQL: {error}", *secrets)) from None
    out, err, plans = [], [], []
    with pg:
        prefix = args.schema_prefix
        targets = [resolve(b, t, catalogs, prefix) for b in catalogs for t in catalogs[b]]
        schemas = sorted({s for kind, s, _ in targets if kind in ("link", "odbc")})
        pg_tables = {(r[0], r[1]): (r[2], r[3]) for r in pg.execute(PG_TABLES, (schemas,))}
        for path in backends:
            lines, problems, links = plan_backend(path.stem, catalogs, prefix, pg_tables)
            out += lines
            err += problems
            plans.append((path, problems, links))
        err += closure(catalogs)
        if args.apply:
            apply_all(dao, pg, plans, password, connect, out, err)
    for line in out:
        print(mask(line, *secrets))
    for line in err:
        print(mask(line, *secrets), file=sys.stderr)
    mode = "apply" if args.apply else "dry run"
    print(f"{mode}: {len(backends)} backends, {time.monotonic() - started:.1f} s", file=sys.stderr)
    return 1 if err else 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("folder", type=Path)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--dry-run", action="store_true", help="default: report the plan only")
    mode.add_argument("--apply", action="store_true")
    parser.add_argument("--dsn-env", default="PGENSAYO_DSN")
    parser.add_argument("--password-env", default="DYSFLOW_BACKEND_PASSWORD")
    parser.add_argument("--driver", default="PostgreSQL Unicode(x64)")
    parser.add_argument("--schema-prefix", default="")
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
