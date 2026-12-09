"""Turn copies of Access backends into shims: every table becomes an ODBC link to PostgreSQL.

Each table keeps its Access name and points at the lowercase table erd_to_ddl.py created in the
<owner>_legacy schema of the backend that owns it (#1854, D92), without chains. Works only on a
folder of copies. Usage: scripts/pg-ensayo/README.md.
Exit 1 on a missing target, a failed link or a count mismatch; 2 on usage or I/O errors.
"""

import argparse
import os
import re
import shlex
import shutil
import sys
import time
from pathlib import Path, PureWindowsPath

sys.path.insert(0, str(Path(__file__).parent))
from erd_to_ddl import default_schema, in_quarantine, pg_name, quote  # noqa: E402

REFERENCE_COPY = PureWindowsPath(r"C:\00repos\access2web-datos")
SHARED_FOLDER = PureWindowsPath(r"C:\00repos\datos")
DB_ATTACH_SAVE_PWD = 131072
DB_OPEN_SNAPSHOT = 4
# DAO rejects a longer SourceTableName with error 3001 «Argumento no válido».
MAX_SOURCE_TABLE_NAME = 64
# psqlODBC 18 completes this script's connect string with 53 more characters, and DAO rejects
# the result with «Error reservado (-7778)» when it passes 259: measured 206 accepted, 207 not.
MAX_CONNECT = 200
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


class LinkError(Exception):
    """A table of a backend could not be linked; names the table."""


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


def odbc_connect(dsn: str, driver: str, database: str | None = None) -> str:
    """DSN-less psqlODBC connect string from a libpq keyword/value connection string.

    database replaces the DSN's dbname: the connect string of the links carries the name of the
    database they will point at, which may not exist yet while the plan runs (#1955).
    """
    keys = dict(item.split("=", 1) for item in shlex.split(dsn))
    if database:
        keys["dbname"] = database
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


def source_name(schema: str, table: str) -> str:
    """SourceTableName of a link: schema-qualified unless that passes 64 characters."""
    source = f"{schema}.{table}"
    return source if len(source) <= MAX_SOURCE_TABLE_NAME else table


def folder_connect(connect: str, targets: list) -> tuple[str, list[str]]:
    """The Connect of every link in the folder, and why it cannot be used.

    A table-only SourceTableName is found through search_path. Access reuses one ODBC connection
    for links to the same server, so every link must carry the same search_path, and psqlODBC
    looks a table-only name up only in its first schema: one schema at most.
    """
    path = sorted({s for s, t in targets if source_name(s, t) == t})
    problems = []
    if len(path) > 1:
        problems.append(
            f"problem: the search_path needs {len(path)} schemas ({', '.join(path)}),"
            " and psqlODBC finds a table-only link only in the first"
        )
    if path:
        setting = "SET search_path TO " + ", ".join(quote(schema) for schema in path)
        connect += f"ConnSettings={{{setting}}};"
    if len(connect) > MAX_CONNECT:
        problems.append(
            f"problem: the connect string of the links has {len(connect)} characters,"
            f" over the {MAX_CONNECT} that Access accepts"
        )
    return connect, problems


# Every line of the plan that is about the H20 limit starts with one of these.
H20_PROBLEMS = (
    "problem: the search_path needs",
    "problem: the connect string of the links",
    "problem: table-only links",
    "problem: the database name",
)


def folder_targets(
    catalogs: dict, prefix: str, convert: set | None = None
) -> list[tuple[str, str, str]]:
    """(backend, schema, table) of every link the folder will hold, whether or not it exists yet.

    With convert (lowercase stems, #1966) only those backends hold links, and only to tables they
    or another backend of the set own.
    """
    found = []
    for backend in sorted(catalogs, key=str.lower):
        if convert is not None and backend.lower() not in convert:
            continue
        for name in sorted(catalogs[backend], key=str.lower):
            kind, schema, table = resolve(backend, name, catalogs, prefix, None, convert)
            if kind == "link":
                found.append((backend, schema, table))
    return found


def folder_plan(connect: str, targets: list[tuple[str, str, str]]) -> tuple[str, list[str]]:
    """folder_connect over the whole folder, plus what the user needs to fix an H20 problem.

    Names the backends that bring the table-only links and, when the connect string is too long,
    how many characters the database name contributes.
    """
    connect, problems = folder_connect(connect, [(s, t) for _, s, t in targets])
    if not problems:
        return connect, problems
    brought: dict[str, int] = {}
    for backend, schema, table in targets:
        if source_name(schema, table) == table:
            brought[backend] = brought.get(backend, 0) + 1
    if brought:
        names = ", ".join(f"{b} ({n})" for b, n in brought.items())
        problems.append(
            "problem: table-only links (schema.table over 64 characters) come from:"
            f" {names}; split one of them out"
        )
    database = re.search(r"DATABASE=([^;]*);", connect)
    if database and any("the connect string" in p for p in problems):
        name = database.group(1)
        problems.append(
            f"problem: the database name {name} adds {len(name)} characters to it;"
            " pass a shorter --base-datos"
        )
    return connect, problems


def path_schemas(connect: str) -> list[str]:
    """search_path schemas of a stored Connect; psqlODBC keeps ConnSettings as A6={...}."""
    found = re.search(r"search_path TO ([^}]*)", connect)
    if not found:
        return []
    return [part.strip().strip('"').replace('""', '"') for part in found.group(1).split(",")]


def odbc_target(connect: str, source: str, pg_tables: dict | None = None) -> tuple[str, str]:
    """(schema, table) of an ODBC link; a table-only source is the first match in search_path.

    Access may store a qualified SourceTableName cut at 64 characters; the table is then the
    only one of its schema that starts with what is left.
    """
    if "." in source:
        schema, _, table = source.partition(".")
        if len(source) == MAX_SOURCE_TABLE_NAME and (schema, table) not in (pg_tables or {}):
            longer = [t for s, t in (pg_tables or {}) if s == schema and t.startswith(table)]
            table = longer[0] if len(longer) == 1 else table
        return schema, table
    schemas = path_schemas(connect)
    found = [schema for schema in schemas if (schema, source) in (pg_tables or {})]
    return (found or schemas or [""])[0], source


def _find(names, key: str) -> str | None:
    return next((n for n in names if n.lower() == key.lower()), None)


def resolve(
    backend: str,
    table: str,
    catalogs: dict,
    prefix: str = "",
    pg_tables: dict | None = None,
    convert: set | None = None,
) -> tuple[str, str, str]:
    """Follow links to the owner: ('link' | 'odbc', schema, table), ('untouched', kind, '')
    or ('problem', reason, ''). catalogs: {backend: {table: (connect, source_table)}}.

    With convert (lowercase stems, #1966) a table owned by a backend outside the set is
    ('access', owner, ''): it stays an Access link.
    """
    owner, name, seen = _find(catalogs, backend), table, set()
    if in_quarantine(table):
        return "quarantine", owner, ""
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
            if convert is not None and owner.lower() not in convert:
                return "access", owner, ""
            return "link", prefix + default_schema(owner), pg_name(found)
        if kind == "odbc":
            schema, target = odbc_target(connect, source, pg_tables)
            return ("odbc" if len(seen) == 1 else "link"), schema, target
        if kind == "untouched":
            if len(seen) == 1:
                return "untouched", detail, ""
            return "problem", f"{owner}.{found} links to {detail}", ""
        next_owner = _find(catalogs, PureWindowsPath(detail).stem)
        if next_owner is None:
            return "problem", f"owner backend {detail} is not in the folder", ""
        owner, name = next_owner, source


def _chain_missing(backend: str, catalogs: dict):
    """(file name) of the first backend a chain of Access links from backend reaches and lacks."""
    for table in catalogs[backend]:
        owner, name, seen = backend, table, set()
        while (owner, name) not in seen:
            seen.add((owner, name))
            found = _find(catalogs[owner], name)
            kind, detail = classify(catalogs[owner][found][0]) if found else ("local", "")
            if kind != "access":
                break
            next_owner = _find(catalogs, PureWindowsPath(detail).stem)
            if next_owner is None:
                yield detail
                break
            owner, name = next_owner, catalogs[owner][found][1]


def closure(catalogs: dict, convert: set | None = None) -> list[str]:
    """One line per backend file the folder's links need but the folder lacks.

    With convert (lowercase stems, #1966) only the links of those backends count, followed along
    their chains: the backends they reach stay Access, so what those link to is not needed.
    """
    missing: dict[str, tuple[str, set]] = {}
    for backend, tables in catalogs.items():
        if convert is not None:
            if backend.lower() in convert:
                for detail in _chain_missing(backend, catalogs):
                    missing.setdefault(detail.lower(), (detail, set()))[1].add(backend)
            continue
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


def plan_backend(
    backend: str, catalogs: dict, prefix: str, pg_tables: dict, convert: set | None = None
):
    """(lines, problems, links) where links are (name, schema, table, unique_columns)."""
    lines, problems, links = [f"== {backend}.accdb"], [], []
    for name in sorted(catalogs[backend], key=str.lower):
        kind, schema, table = resolve(backend, name, catalogs, prefix, pg_tables, convert)
        if kind == "problem":
            problems.append(f"problem: {backend}: {name}: {schema}")
            continue
        if kind == "quarantine":
            lines.append(f"cuarentena: {backend}.{name} (fuera del ensayo, sin enlace)")
            continue
        if kind == "access":
            lines.append(f"sin convertir: Access: {backend}.{name} -> {schema}.accdb")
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
    """Convert a copy next to the backend; the backend is replaced only if every link was made."""
    working = path.with_name(path.stem + ".convert-tmp.accdb")
    shutil.copyfile(path, working)
    try:
        convert(dao, working, password, connect, links)
    except BaseException:
        working.unlink(missing_ok=True)
        raise
    os.replace(working, path)


def convert(dao, path: Path, password: str, connect: str, links: list) -> None:
    db = open_db(dao, path, password, write=True)
    try:
        replaced = {name.lower() for name, *_ in links}
        for relation in [r.Name for r in db.Relations]:
            rel = db.Relations(relation)
            if rel.Table.lower() in replaced or rel.ForeignTable.lower() in replaced:
                db.Relations.Delete(relation)
        for name, schema, table, unique in links:
            source = source_name(schema, table)
            try:
                db.TableDefs.Delete(name)
                tabledef = db.CreateTableDef(name, DB_ATTACH_SAVE_PWD, source, connect)
                db.TableDefs.Append(tabledef)
                indexes = db.TableDefs(name).Indexes
                if unique and not any(i.Primary or i.Unique for i in indexes):
                    columns = ", ".join(f"[{c}]" for c in unique)
                    db.Execute(
                        f"CREATE UNIQUE INDEX [PrimaryKey] ON [{name}] ({columns}) WITH PRIMARY"
                    )
            except Exception as error:  # noqa: BLE001 - COM errors do not name the table
                raise LinkError(f"{name} -> {schema}.{table}: {error}") from None
    finally:
        db.Close()


def compact(dao, path: Path, password: str) -> int:
    """Compact into a new file next to the backend and replace it only once that succeeded."""
    temporary = path.with_name(path.stem + ".compact-tmp.accdb")
    # An empty destination locale keeps the source's collating order and password.
    dao.CompactDatabase(str(path), str(temporary), "", 0, f";pwd={password}")
    os.replace(temporary, path)
    return path.stat().st_size


def verify_backend(dao, path: Path, password: str, pg, pg_tables: dict) -> tuple[list, list]:
    lines, mismatches = [], []
    db = open_db(dao, path, password)
    try:
        for t in db.TableDefs:
            if not t.Connect.upper().startswith("ODBC;"):
                continue
            schema, table = odbc_target(t.Connect, t.SourceTableName, pg_tables)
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


def apply_all(dao, pg, pg_tables, plans, password: str, connect: str, out: list, err: list):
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
        except (pywintypes.com_error, LinkError, OSError) as error:
            err.append(f"error: {path.name}: {error}")
    for path, _, _ in plans:
        try:
            lines, mismatches = verify_backend(dao, path, password, pg, pg_tables)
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
    connect = odbc_connect(dsn, args.driver, args.database)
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
    convert = None
    if args.convertir:
        convert = {n.lower().removesuffix(".accdb") for n in args.convertir}
        absent = sorted(convert - {p.stem.lower() for p in backends})
        if absent:
            raise UsageError(f"--convertir: not in the folder: {', '.join(absent)}")
    with pg:
        prefix = args.schema_prefix
        targets = [
            resolve(b, t, catalogs, prefix, None, convert)
            for b in catalogs
            for t in catalogs[b]
            if convert is None or b.lower() in convert
        ]
        schemas = {s for kind, s, _ in targets if kind in ("link", "odbc")}
        schemas |= {s for b in catalogs for c, _ in catalogs[b].values() for s in path_schemas(c)}
        schemas = sorted(schemas)
        pg_tables = {(r[0], r[1]): (r[2], r[3]) for r in pg.execute(PG_TABLES, (schemas,))}
        for path in backends:
            if convert is not None and path.stem.lower() not in convert:
                continue
            lines, problems, links = plan_backend(path.stem, catalogs, prefix, pg_tables, convert)
            out += lines
            err += problems
            plans.append((path, problems, links))
        err += closure(catalogs, convert)
        connect, unusable = folder_plan(connect, folder_targets(catalogs, prefix, convert))
        err += unusable
        if args.apply and unusable:
            err.append("skipped: every backend: the shared connect string is not usable")
        elif args.apply:
            apply_all(dao, pg, pg_tables, plans, password, connect, out, err)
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
    parser.add_argument(
        "--database", help="measure the connect string with this database instead of the DSN's"
    )
    parser.add_argument(
        "--convertir",
        nargs="+",
        metavar="BACKEND",
        help="convert only these backends; links to the others stay Access (#1966)",
    )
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
