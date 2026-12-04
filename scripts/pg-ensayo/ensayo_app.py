"""Build one application's rehearsal folder and its own database of legacy schemas (#1854).

Every application certifies against its own database, a2w_<app>, with the usual <owner>_legacy
schemas, so two applications that write to the same backend never mix their evidence. The steps
run the existing tools: make_shims.py (link closure and shims), erd_to_ddl.py and load_legacy.py.
Usage: scripts/pg-ensayo/README.md.
Exit 1 on a failed step, a mismatch or a password in the output; 2 on usage or I/O errors.
"""

import argparse
import os
import re
import shlex
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path, PureWindowsPath

HERE = Path(__file__).parent
sys.path.insert(0, str(HERE))
from erd_to_ddl import default_schema, quote  # noqa: E402
from make_shims import H20_PROBLEMS, mask, refusal  # noqa: E402

DSN_ENV, PASSWORD_ENV = "PGENSAYO_DSN", "DYSFLOW_BACKEND_PASSWORD"
SECRET_FILE_ENV, SECRET_PASSWORD_KEY, SECRET_PORT_KEY = (
    "PGENSAYO_SECRET_FILE",
    "PGENSAYO_PASSWORD",
    "PGENSAYO_PORT",
)
DEFAULT_HOST, DEFAULT_PORT, DEFAULT_USER = "127.0.0.1", "25432", "a2w_ensayo"
MAX_ROUNDS = 10
STEP_TIMEOUT = 3600
MISSING = re.compile(r"^falta en la carpeta: (.+?) \(lo necesitan:", re.MULTILINE)
OTHER_SESSIONS = """
SELECT pid, coalesce(nullif(application_name, ''), '?'), coalesce(host(client_addr), 'local')
FROM pg_stat_activity
WHERE datname = current_database() AND backend_type = 'client backend'
  AND pid <> pg_backend_pid()
ORDER BY pid
"""
MAX_ROUNDS = 10
STEP_TIMEOUT = 3600
MISSING = re.compile(r"^falta en la carpeta: (.+?) \(lo necesitan:", re.MULTILINE)
OTHER_SESSIONS = """
SELECT pid, coalesce(nullif(application_name, ''), '?'), coalesce(host(client_addr), 'local')
FROM pg_stat_activity
WHERE datname = current_database() AND backend_type = 'client backend'
  AND pid <> pg_backend_pid()
ORDER BY pid
"""


class UsageError(Exception):
    """Exit 2: refused folder, wrong arguments, incomplete reference copy or unreachable target."""


def database_for(app: str, base_datos: str | None = None) -> str:
    database = "a2w_" + app.lower() if base_datos is None else base_datos
    if not re.fullmatch(r"[a-z0-9_]{1,63}", database):
        hint = "" if base_datos is not None else "; pass --base-datos"
        raise UsageError(f"the database must be ASCII [a-z0-9_]{{1,63}}: {database!r}{hint}")
    return database


def dsn_for(dsn: str, database: str) -> str:
    """The libpq connection string with only dbname changed.

    No psycopg import: the unit tests run in CI without it.
    """
    keys = dict(item.split("=", 1) for item in shlex.split(dsn))
    keys["dbname"] = database
    return " ".join(f"{key}={quote_value(value)}" for key, value in keys.items())


def quote_value(value: str) -> str:
    """A libpq keyword value, quoted when it holds spaces, quotes or backslashes."""
    if value and not any(c in value for c in " '\\"):
        return value
    return "'" + value.replace("\\", "\\\\").replace("'", "\\'") + "'"


def secret_file_for(environ) -> Path:
    """pgensayo.env: PGENSAYO_SECRET_FILE, else the one ensayo.sh writes in the user profile."""
    explicit = environ.get(SECRET_FILE_ENV)
    if explicit:
        return Path(explicit)
    return Path(environ.get("USERPROFILE") or Path.home()) / ".a2w" / "pgensayo.env"


def resolve_dsn(environ) -> str:
    """PGENSAYO_DSN if set; otherwise the rehearsal connection built from pgensayo.env.

    Errors name the variable, the file and the key, never a value.
    """
    dsn = environ.get(DSN_ENV)
    if dsn:
        return dsn
    path = secret_file_for(environ)
    if not path.is_file():
        raise UsageError(
            f"environment variable {DSN_ENV} holds no connection string and {path} does not exist"
        )
    values = {}
    for line in path.read_text(encoding="utf-8").splitlines():
        key, sep, value = line.strip().partition("=")
        if sep and not key.startswith("#"):
            values[key.strip()] = value.strip().strip('"')
    password = values.get(SECRET_PASSWORD_KEY)
    if not password:
        raise UsageError(
            f"environment variable {DSN_ENV} is unset and {path} holds no {SECRET_PASSWORD_KEY}"
        )
    keys = {
        "host": DEFAULT_HOST,
        "port": values.get(SECRET_PORT_KEY) or DEFAULT_PORT,
        "dbname": DEFAULT_USER,
        "user": DEFAULT_USER,
        "password": password,
    }
    return " ".join(f"{key}={quote_value(value)}" for key, value in keys.items())


def ensure_database(pg, database: str) -> None:
    query = "SELECT 1 FROM pg_database WHERE datname = %s"
    if pg.execute(query, (database,)).fetchone() is None:
        pg.execute(f"CREATE DATABASE {quote(database)}")


def within(path: Path, root: Path) -> bool:
    parts = [p.lower() for p in PureWindowsPath(os.path.abspath(path)).parts]
    top = [p.lower() for p in PureWindowsPath(os.path.abspath(root)).parts]
    return parts[: len(top)] == top


def backends_in(folder: Path) -> list[str]:
    return sorted((p.stem for p in folder.iterdir() if p.suffix.lower() == ".accdb"), key=str.lower)


def copy_backends(reference: Path, folder: Path, names: list[str]) -> None:
    """Copy each named backend from the reference copy; one open there (.laccdb) is refused."""
    found = {p.stem.lower(): p for p in reference.iterdir() if p.suffix.lower() == ".accdb"}
    stems = [n[: -len(".accdb")] if n.lower().endswith(".accdb") else n for n in names]
    absent = [f"{s}.accdb" for s in stems if s.lower() not in found]
    if absent:
        raise UsageError(f"not in the reference copy {reference}: {', '.join(absent)}")
    for stem in stems:
        source = found[stem.lower()]
        if source.with_suffix(".laccdb").exists():
            raise UsageError(f"refused: {source.name} is open in the reference copy")
        shutil.copy2(source, folder / source.name)


def close_links(folder: Path, reference: Path, plan, rounds: int = MAX_ROUNDS) -> str:
    """Copy every backend the folder's links need until make_shims.py's plan names none.

    plan(folder) returns (exit code, stdout, stderr) of a make_shims.py dry run. Returns the
    stderr of the last plan.
    """
    missing: list[str] = []
    for _ in range(rounds):
        code, _, err = plan(folder)
        if code == 2:
            raise UsageError(f"make_shims.py plan: {err.strip()}")
        missing = MISSING.findall(err)
        if not missing:
            return err
        copy_backends(reference, folder, missing)
    raise UsageError(f"link closure not reached in {rounds} rounds: {', '.join(missing)}")


def refuse_shared_database(pg) -> None:
    """--recargar drops schemas: refused while any other client is connected to the database.

    The database belongs to one application, so a session in another database never counts.
    """
    sessions = [f"pid {pid} ({app}, {addr})" for pid, app, addr in pg.execute(OTHER_SESSIONS)]
    if sessions:
        raise UsageError(
            "refused: --recargar drops schemas and other clients are connected to the database: "
            + ", ".join(sessions)
        )


def summarize(steps: list, secrets: tuple) -> tuple[list[str], list[str]]:
    """Summary lines and problems of the captured steps, (name, exit code, stdout, stderr)."""
    lines, problems, read_only = [], [], {}
    for name, code, out, err in steps:
        if any(secret and secret in out + err for secret in secrets):
            problems.append(f"secret: {name}: the output holds a password")
        if code:
            problems.append(f"failed: {name}: exit {code}")
            problems += [f"  {x}" for x in err.splitlines() if x and "mismatch:" not in x]
        problems += [f"{name}: {line}" for line in (out + err).splitlines() if "mismatch:" in line]
        if name.startswith("load "):
            lines += [f"rows: {name[5:]}: {line}" for line in out.splitlines() if "total:" in line]
        backend = ""
        for line in out.splitlines() if name == "make_shims --apply" else []:
            if line.startswith("== "):
                backend = line[3:].removesuffix(".accdb")
            elif line.startswith("verify:"):
                lines.append(line)
            elif line.startswith("sin convertir:"):
                lines.append(line)
            elif line.endswith("[solo lectura por ODBC]"):
                read_only.setdefault(backend, []).append(line.split(": ", 1)[1].split(" -> ")[0])
    lines += [f"solo lectura: {b}: {', '.join(tables)}" for b, tables in read_only.items()]
    return [mask(line, *secrets) for line in lines], [mask(p, *secrets) for p in problems]


def tool(script: str, *args: str, dsn: str | None = None) -> subprocess.CompletedProcess:
    """Run a sibling script; dsn replaces PGENSAYO_DSN for it."""
    env = dict(os.environ) | ({DSN_ENV: dsn} if dsn else {})
    return subprocess.run(
        [sys.executable, str(HERE / script), *args],
        capture_output=True,
        encoding="utf-8",
        timeout=STEP_TIMEOUT,
        check=False,
        env=env,
    )


def stems(names: list[str]) -> list[str]:
    return [n[: -len(".accdb")] if n.lower().endswith(".accdb") else n for n in names]


def planner(dsn: str, database: str | None = None, convertir: list[str] | None = None):
    """make_shims.py dry run on a folder, with the same DSN as the other steps (#1944).

    database is the one the links will point at: the plan measures the connect string with its
    name while it connects through dsn (#1955). convertir limits the shims to those backends and
    leaves the links to the rest as Access (#1966).
    """
    extra = ("--database", database) if database else ()
    if convertir:
        extra += ("--convertir", *stems(convertir))

    def plan(folder: Path) -> tuple[int, str, str]:
        result = tool("make_shims.py", str(folder), *extra, dsn=dsn)
        return result.returncode, result.stdout, result.stderr

    return plan


def rehearse(pg, args, folder: Path, dsn: str, names: list[str], secrets: tuple) -> list:
    """Steps 1-4 on a real folder; returns the captured steps."""
    if args.recargar:
        refuse_shared_database(pg)
    folder.mkdir(parents=True, exist_ok=True)
    solo = stems(args.backends) if args.solo_backends else None
    copy_backends(args.referencia, folder, names)
    close_links(folder, args.referencia, planner(dsn, convertir=solo))
    named = {s.lower() for s in solo or []}
    schemas = {b: default_schema(b) for b in backends_in(folder) if not solo or b.lower() in named}
    erds = {b: args.erd_dir / b / "erd.json" for b in schemas}
    absent = [str(path) for path in erds.values() if not path.is_file()]
    if absent:
        raise UsageError(f"erd.json not found (scripts/dysflow-erd/extract-erd.ps1): {absent}")
    query = "SELECT nspname FROM pg_namespace WHERE nspname = ANY(%s)"
    taken = [row[0] for row in pg.execute(query, (list(schemas.values()),))]
    if taken and not args.recargar:
        raise UsageError(f"refused: the schemas already exist, use --recargar: {taken}")
    print(f"folder: {folder}")
    print("schemas: " + ", ".join(f"{b} -> {s}" for b, s in schemas.items()))
    steps, ddls = [], {}
    for backend, schema in schemas.items():
        result = tool("erd_to_ddl.py", str(erds[backend]), "--backend", backend, "--schema", schema)
        steps.append((f"erd_to_ddl {backend}", result.returncode, "", result.stderr))
        ddls[backend] = result.stdout
        if result.returncode:
            return steps
    for backend, schema in schemas.items():
        pg.execute(f"DROP SCHEMA IF EXISTS {quote(schema)} CASCADE")
        pg.execute(ddls[backend])
    for backend, schema in schemas.items():
        accdb = str(folder / f"{backend}.accdb")
        load = ["--erd", str(erds[backend]), "--backend", backend, "--schema", schema]
        result = tool("load_legacy.py", accdb, *load, dsn=dsn)
        steps.append((f"load {backend}", result.returncode, result.stdout, result.stderr))
    if any(code for _, code, _, _ in steps):
        return steps
    apply = ["--apply", *(["--convertir", *solo] if solo else [])]
    result = tool("make_shims.py", str(folder), *apply, dsn=dsn)
    steps.append(("make_shims --apply", result.returncode, result.stdout, result.stderr))
    return steps


def run(args: argparse.Namespace) -> int:
    if not re.fullmatch(r"[A-Za-z0-9_-]+", args.app):
        raise UsageError(f"the application must be a plain folder name: {args.app!r}")
    database = database_for(args.app, args.base_datos)
    folder = args.carpeta_base / f"{args.app}-pg"
    reason = refusal(str(folder))
    if not reason and str(args.referencia).startswith(("\\\\", "//")):
        reason = f"UNC paths are refused: {args.referencia}"
    if not reason and within(folder, args.referencia):
        reason = f"the folder is inside the reference copy: {folder}"
    if reason:
        raise UsageError(f"refused: {reason}")
    if folder.exists() and not (args.recargar or args.dry_run):
        raise UsageError(f"refused: {folder} exists, use --recargar")
    locks = sorted(p.name for p in folder.glob("*.laccdb")) if folder.is_dir() else []
    if locks:
        raise UsageError(f"refused: a backend is open ({', '.join(locks)})")
    if args.erd_dir is None and not args.dry_run:
        raise UsageError("--erd-dir is required")
    dsn = resolve_dsn(os.environ)
    keys = dict(item.split("=", 1) for item in shlex.split(dsn) if "=" in item)
    secrets = (os.environ.get(PASSWORD_ENV, ""), keys.get("password", ""))
    names = list(args.backends) + (backends_in(folder) if folder.is_dir() else [])
    if args.dry_run:
        with tempfile.TemporaryDirectory(prefix="a2w-ensayo-app-") as scratch:
            copy_backends(args.referencia, Path(scratch), names)
            # The application database may not exist yet: plan against the base one.
            solo = stems(args.backends) if args.solo_backends else None
            plan = planner(dsn, database, solo) if solo else planner(dsn, database)
            shown = []

            def recording(folder: Path) -> tuple[int, str, str]:
                result = plan(folder)
                shown[:] = [x for x in result[1].splitlines() if x.startswith("sin convertir:")]
                return result

            err = close_links(Path(scratch), args.referencia, recording)
            backends = backends_in(Path(scratch))
            if solo:
                backends = [b for b in backends if b.lower() in {s.lower() for s in solo}]
        limit = [line for line in err.splitlines() if line.startswith(H20_PROBLEMS)]
        if limit:
            for line in limit:
                print(mask(line, *secrets), file=sys.stderr)
            print(f"{args.app}: problems, database {database}", file=sys.stderr)
            return 1
        print(f"folder: {folder}")
        for backend in backends:
            print(f"plan: {backend} -> {database}.{default_schema(backend)}")
        for line in shown if args.solo_backends else []:
            print(mask(line, *secrets))
        return 0

    import psycopg

    app_dsn = dsn_for(dsn, database)
    try:
        with psycopg.connect(dsn, autocommit=True, connect_timeout=10) as server:
            ensure_database(server, database)
        pg = psycopg.connect(app_dsn, autocommit=True, connect_timeout=10)
    except psycopg.Error as error:
        raise UsageError(f"cannot connect through {DSN_ENV}: {type(error).__name__}") from None
    with pg:
        steps = rehearse(pg, args, folder, app_dsn, names, secrets)
    lines, problems = summarize(steps, secrets)
    for line in lines:
        print(line)
    for problem in problems:
        print(problem, file=sys.stderr)
    print(f"{args.app}: {'problems' if problems else 'ok'}, database {database}", file=sys.stderr)
    return 1 if problems else 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("app")
    parser.add_argument("--backends", nargs="+", required=True)
    parser.add_argument("--base-datos")
    parser.add_argument("--referencia", type=Path, default=Path(r"C:\00repos\access2web-datos"))
    parser.add_argument("--erd-dir", type=Path)
    parser.add_argument("--carpeta-base", type=Path, default=Path(r"C:\00repos\datos"))
    parser.add_argument("--recargar", action="store_true")
    parser.add_argument("--dry-run", action="store_true")
    parser.add_argument(
        "--solo-backends",
        action="store_true",
        help="convert only the --backends; the rest the closure needs stays Access (#1966)",
    )
    args = parser.parse_args(argv)
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    try:
        return run(args)
    except UsageError as error:
        print(f"error: {mask(str(error))}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
