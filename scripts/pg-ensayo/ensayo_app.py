"""Build one application's rehearsal folder and its own prefixed copy of the schemas (#1854).

Every application certifies against <prefix><owner>_legacy, so two applications that write to the
same backend never mix their evidence. The steps run the existing tools: make_shims.py (link
closure and shims), erd_to_ddl.py and load_legacy.py. Usage: scripts/pg-ensayo/README.md.
"""

import re
import shutil
import sys
from pathlib import Path

HERE = Path(__file__).parent
sys.path.insert(0, str(HERE))
from erd_to_ddl import MAX_IDENTIFIER_BYTES, default_schema  # noqa: E402
from make_shims import mask  # noqa: E402

MAX_ROUNDS = 10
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
