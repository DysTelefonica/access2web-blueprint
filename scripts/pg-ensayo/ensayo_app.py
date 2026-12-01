"""Build one application's rehearsal folder and its own prefixed copy of the schemas (#1854).

Every application certifies against <prefix><owner>_legacy, so two applications that write to the
same backend never mix their evidence. The steps run the existing tools: make_shims.py (link
closure and shims), erd_to_ddl.py and load_legacy.py. Usage: scripts/pg-ensayo/README.md.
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
from erd_to_ddl import MAX_IDENTIFIER_BYTES, default_schema, quote  # noqa: E402
from make_shims import mask, refusal  # noqa: E402

DSN_ENV, PASSWORD_ENV = "PGENSAYO_DSN", "DYSFLOW_BACKEND_PASSWORD"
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


def prefix_for(app: str, prefijo: str | None = None) -> str:
    prefix = app.lower() + "_" if prefijo is None else prefijo
    if not re.fullmatch(r"[a-z0-9_]+", prefix):
        hint = "" if prefijo is not None else "; pass --prefijo"
        raise UsageError(f"the schema prefix must be ASCII [a-z0-9_]: {prefix!r}{hint}")
    return prefix


def schema_for(prefix: str, backend: str) -> str:
    schema = prefix + default_schema(backend)
    if len(schema.encode("utf-8")) > MAX_IDENTIFIER_BYTES:
        raise UsageError(f"schema name over {MAX_IDENTIFIER_BYTES} bytes: {schema}")
    return schema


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


def close_links(folder: Path, reference: Path, plan, rounds: int = MAX_ROUNDS) -> None:
    """Copy every backend the folder's links need until make_shims.py's plan names none.

    plan(folder) returns (exit code, stdout, stderr) of a make_shims.py dry run.
    """
    missing: list[str] = []
    for _ in range(rounds):
        code, _, err = plan(folder)
        if code == 2:
            raise UsageError(f"make_shims.py plan: {err.strip()}")
        missing = MISSING.findall(err)
        if not missing:
            return
        copy_backends(reference, folder, missing)
    raise UsageError(f"link closure not reached in {rounds} rounds: {', '.join(missing)}")


def refuse_shared_database(pg) -> None:
    """--recargar drops schemas: refused while any other client is connected to the database.

    pg_stat_activity does not say which schemas a session uses, so any other client counts.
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
            elif line.endswith("[solo lectura por ODBC]"):
                read_only.setdefault(backend, []).append(line.split(": ", 1)[1].split(" -> ")[0])
    lines += [f"solo lectura: {b}: {', '.join(tables)}" for b, tables in read_only.items()]
    return [mask(line, *secrets) for line in lines], [mask(p, *secrets) for p in problems]


def tool(script: str, *args: str) -> subprocess.CompletedProcess:
    return subprocess.run(
        [sys.executable, str(HERE / script), *args],
        capture_output=True,
        encoding="utf-8",
        timeout=STEP_TIMEOUT,
        check=False,
    )


def plan(folder: Path) -> tuple[int, str, str]:
    result = tool("make_shims.py", str(folder))
    return result.returncode, result.stdout, result.stderr


def rehearse(pg, args, folder: Path, prefix: str, names: list[str], secrets: tuple) -> list:
    """Steps 1-4 on a real folder; returns the captured steps."""
    if args.recargar:
        refuse_shared_database(pg)
    folder.mkdir(parents=True, exist_ok=True)
    copy_backends(args.referencia, folder, names)
    close_links(folder, args.referencia, plan)
    schemas = {b: schema_for(prefix, b) for b in backends_in(folder)}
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
        result = tool("load_legacy.py", accdb, *load)
        steps.append((f"load {backend}", result.returncode, result.stdout, result.stderr))
    if any(code for _, code, _, _ in steps):
        return steps
    result = tool("make_shims.py", str(folder), "--apply", "--schema-prefix", prefix)
    steps.append(("make_shims --apply", result.returncode, result.stdout, result.stderr))
    return steps


def run(args: argparse.Namespace) -> int:
    if not re.fullmatch(r"[A-Za-z0-9_-]+", args.app):
        raise UsageError(f"the application must be a plain folder name: {args.app!r}")
    prefix = prefix_for(args.app, args.prefijo)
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
    dsn = os.environ.get(DSN_ENV)
    if not dsn:
        raise UsageError(f"environment variable {DSN_ENV} holds no connection string")
    keys = dict(item.split("=", 1) for item in shlex.split(dsn) if "=" in item)
    secrets = (os.environ.get(PASSWORD_ENV, ""), keys.get("password", ""))
    names = list(args.backends) + (backends_in(folder) if folder.is_dir() else [])
    if args.dry_run:
        with tempfile.TemporaryDirectory(prefix="a2w-ensayo-app-") as scratch:
            copy_backends(args.referencia, Path(scratch), names)
            close_links(Path(scratch), args.referencia, plan)
            backends = backends_in(Path(scratch))
        print(f"folder: {folder}")
        for backend in backends:
            print(f"plan: {backend} -> {schema_for(prefix, backend)}")
        return 0

    import psycopg

    try:
        pg = psycopg.connect(dsn, autocommit=True, connect_timeout=10)
    except psycopg.Error as error:
        raise UsageError(f"cannot connect through {DSN_ENV}: {type(error).__name__}") from None
    with pg:
        steps = rehearse(pg, args, folder, prefix, names, secrets)
    lines, problems = summarize(steps, secrets)
    for line in lines:
        print(line)
    for problem in problems:
        print(problem, file=sys.stderr)
    print(f"{args.app}: {'problems' if problems else 'ok'}, prefix {prefix}", file=sys.stderr)
    return 1 if problems else 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("app")
    parser.add_argument("--backends", nargs="+", required=True)
    parser.add_argument("--prefijo")
    parser.add_argument("--referencia", type=Path, default=Path(r"C:\00repos\access2web-datos"))
    parser.add_argument("--erd-dir", type=Path)
    parser.add_argument("--carpeta-base", type=Path, default=Path(r"C:\00repos\datos"))
    parser.add_argument("--recargar", action="store_true")
    parser.add_argument("--dry-run", action="store_true")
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
