"""Turn copies of Access backends into shims: every table becomes an ODBC link to PostgreSQL.

Each table keeps its name and points at the <owner>_legacy schema of the backend that owns it
(#1854, D92), without chains. Works only on a folder of copies. Usage: scripts/pg-ensayo/README.md.
Exit 1 on a missing backend or target; 2 on usage or I/O errors.
"""

import argparse
import os
import re
import shlex
import sys
import time
from pathlib import Path, PureWindowsPath

sys.path.insert(0, str(Path(__file__).parent))
from erd_to_ddl import default_schema  # noqa: E402

REFERENCE_COPY = PureWindowsPath(r"C:\00repos\access2web-datos")
SHARED_FOLDER = PureWindowsPath(r"C:\00repos\datos")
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
    """(lines, problems) of the dry-run plan of one backend."""
    lines, problems = [f"== {backend}.accdb"], []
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
    return lines, problems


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
    out, err = [], []
    with pg:
        prefix = args.schema_prefix
        targets = [resolve(b, t, catalogs, prefix) for b in catalogs for t in catalogs[b]]
        schemas = sorted({s for kind, s, _ in targets if kind in ("link", "odbc")})
        pg_tables = {(r[0], r[1]): (r[2], r[3]) for r in pg.execute(PG_TABLES, (schemas,))}
        for path in backends:
            lines, problems = plan_backend(path.stem, catalogs, prefix, pg_tables)
            out += lines
            err += problems
        err += closure(catalogs)
    for line in out:
        print(mask(line, *secrets))
    for line in err:
        print(mask(line, *secrets), file=sys.stderr)
    print(f"dry run: {len(backends)} backends, {time.monotonic() - started:.1f} s", file=sys.stderr)
    return 1 if err else 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("folder", type=Path)
    parser.add_argument("--dry-run", action="store_true", help="default: report the plan only")
    parser.add_argument("--dsn-env", default="PGENSAYO_DSN")
    parser.add_argument("--password-env", default="DYSFLOW_BACKEND_PASSWORD")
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
