#!/usr/bin/env python3
# ci-pattern asset — ensayo nocturno de migraciones (DysTelefonica/team-skills#2044, pieza 4)
"""Ensaya las migraciones pendientes de main sobre el último volcado, en un contenedor efímero.

Pasos, siempre en este orden:

1. Arranca un PostgreSQL efímero (``docker run -d --name <container>``).
2. Espera a que acepte conexiones (``pg_isready``).
3. Restaura el último volcado (``--dump``, SQL plano) con ``psql -v ON_ERROR_STOP=1``.
4. Lee las migraciones ya aplicadas (``--registry-sql``) y cuenta las filas de cada
   ``--count-table``.
5. Aplica, en orden, las migraciones de ``--migrations-dir`` que no estén aplicadas.
6. Comprueba el healthz (``--healthz-cmd``, en el host, con ``REHEARSAL_CONTAINER``
   en el entorno) y vuelve a contar: una tabla con menos filas es hallazgo.
7. Borra el contenedor (``docker rm -f``), pase lo que pase.

Escribe la evidencia en ``--out`` (JSON: veredicto, migraciones aplicadas, recuentos
y hallazgos), que el deploy adjunta a su evidencia (``deploy-evidence``).

Un placeholder ``NNN_`` (#2044, pieza 1) en el directorio es entrada inválida: en
main ya debe llevar número. Exit codes: 0 ensayo limpio · 1 hallazgos (una
migración falla, el healthz falla o se pierden filas) · 2 entrada inválida o
infraestructura (sin volcado, docker o la restauración fallan).
"""
from __future__ import annotations

import argparse
import contextlib
import json
import os
import subprocess
import sys
import time
from collections.abc import Callable
from pathlib import Path

PLACEHOLDER_PREFIX = "NNN_"
DB_USER = "postgres"
READY_ATTEMPTS = 30

Runner = Callable[..., tuple[int, str]]


# Rutas dentro del contenedor efímero, no del host.
CONTAINER_DUMP = "/tmp/dump.sql"  # noqa: S108 - ruta del contenedor efímero
CONTAINER_MIGRATION = "/tmp/migracion.sql"  # noqa: S108 - ruta del contenedor efímero


MSG_COUNT = "no se pudo contar una tabla"
MSG_RUN = "docker run falla"
MSG_READY = "PostgreSQL no acepta conexiones"
MSG_RESTORE = "la restauración del volcado falla"
MSG_REGISTRY = "no se pudo leer el registro de migraciones"


class InfraError(RuntimeError):
    """La infraestructura del ensayo falla: exit 2, no es un hallazgo de las migraciones."""

    def __init__(self, step: str, detail: str = "") -> None:
        super().__init__(f"{step}: {detail.strip()}" if detail.strip() else step)


def run_command(cmd: list[str], stdin_path: str | None = None) -> tuple[int, str]:
    """Ejecuta ``cmd`` (argv fijo, sin shell salvo el healthz declarado) y devuelve (rc, salida)."""
    with (Path(stdin_path).open("rb") if stdin_path else contextlib.nullcontext()) as stdin:
        proc = subprocess.run(cmd, stdin=stdin, capture_output=True, check=False)  # noqa: S603
    out = (proc.stdout + proc.stderr).decode("utf-8", errors="replace")
    return proc.returncode, out


def _psql(container: str, sql: str) -> list[str]:
    return ["docker", "exec", container, "psql", "-U", DB_USER, "-v", "ON_ERROR_STOP=1",
            "-tAc", sql]


def _psql_file(container: str, path: str) -> list[str]:
    return ["docker", "exec", container, "psql", "-U", DB_USER, "-v", "ON_ERROR_STOP=1",
            "-f", path]


def _counts(run: Runner, container: str, tables: list[str]) -> dict[str, int]:
    counts = {}
    for table in tables:
        sql = f'SELECT count(*) FROM "{table}"'  # noqa: S608 - identificador declarado por el consumer, entre comillas
        rc, out = run(_psql(container, sql))
        if rc != 0 or not out.strip().isdigit():
            raise InfraError(MSG_COUNT, f"{table}: {out}")
        counts[table] = int(out.strip())
    return counts


def _start(run: Runner, args: argparse.Namespace) -> None:
    rc, out = run(["docker", "run", "-d", "--name", args.container,
                   "-e", "POSTGRES_HOST_AUTH_METHOD=trust", args.image])
    if rc != 0:
        raise InfraError(MSG_RUN, out)
    for _ in range(READY_ATTEMPTS):
        if run(["docker", "exec", args.container, "pg_isready", "-U", DB_USER])[0] == 0:
            return
        time.sleep(args.ready_wait)
    raise InfraError(MSG_READY)


def _restore(run: Runner, args: argparse.Namespace) -> list[str]:
    for cmd in (["docker", "cp", str(args.dump), f"{args.container}:{CONTAINER_DUMP}"],
                _psql_file(args.container, CONTAINER_DUMP)):
        rc, out = run(cmd)
        if rc != 0:
            raise InfraError(MSG_RESTORE, out)
    rc, out = run(_psql(args.container, args.registry_sql))
    if rc != 0:
        raise InfraError(MSG_REGISTRY, out)
    return [line.strip() for line in out.splitlines() if line.strip()]


def _migrate(run: Runner, args: argparse.Namespace, pending: list[Path]) -> tuple[list[str], str]:
    applied: list[str] = []
    for path in pending:
        for cmd in (["docker", "cp", str(path), f"{args.container}:{CONTAINER_MIGRATION}"],
                    _psql_file(args.container, CONTAINER_MIGRATION)):
            rc, out = run(cmd)
            if rc != 0:
                return applied, f"{path.name}: la migración falla: {out.strip()}"
        applied.append(path.name)
    return applied, ""


def rehearse(args: argparse.Namespace, files: list[Path], run: Runner) -> dict:
    """Ejecuta el ensayo y devuelve la evidencia; el contenedor se borra siempre."""
    evidence: dict = {"verdict": "ok", "applied": [], "counts_before": {},
                      "counts_after": {}, "findings": []}
    try:
        _start(run, args)
        done = set(_restore(run, args))
        evidence["counts_before"] = _counts(run, args.container, args.count_table)
        pending = [f for f in files if f.name not in done]
        evidence["applied"], failure = _migrate(run, args, pending)
        if failure:
            evidence["findings"].append(failure)
        else:
            env_cmd = ["sh", "-c", f"REHEARSAL_CONTAINER={args.container} {args.healthz_cmd}"]
            if run(env_cmd)[0] != 0:
                evidence["findings"].append(f"healthz falla tras las migraciones: {args.healthz_cmd}")
            evidence["counts_after"] = _counts(run, args.container, args.count_table)
            evidence["findings"] += [
                f"{t}: {evidence['counts_before'][t]} -> {n} filas (se pierden filas)"
                for t, n in evidence["counts_after"].items() if n < evidence["counts_before"][t]]
        if evidence["findings"]:
            evidence["verdict"] = "fail"
    except InfraError as exc:
        evidence["verdict"] = "error"
        evidence["findings"].append(str(exc))
    finally:
        run(["docker", "rm", "-f", args.container])
    return evidence


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--dump", type=Path, required=True)
    parser.add_argument("--migrations-dir", type=Path, required=True)
    parser.add_argument("--pattern", default="*.sql")
    parser.add_argument("--registry-sql", required=True,
                        help="SQL que lista, una por fila, las migraciones ya aplicadas")
    parser.add_argument("--count-table", action="append", default=[])
    parser.add_argument("--healthz-cmd", required=True)
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("--image", default="postgres:16")
    parser.add_argument("--container", default=f"ensayo-migraciones-{os.getpid()}")
    parser.add_argument("--ready-wait", type=float, default=1.0)
    return parser


def _pin_output_encoding() -> None:
    """Pin stdout/stderr to UTF-8: la salida no debe depender del locale."""
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")


def main(argv: list[str] | None = None, runner: Runner | None = None) -> int:
    _pin_output_encoding()
    args = _parser().parse_args(argv)
    if not args.dump.is_file() or not args.migrations_dir.is_dir():
        print(f"migrations-rehearsal: falta el volcado ({args.dump}) o el directorio "
              f"de migraciones ({args.migrations_dir})", file=sys.stderr)
        return 2
    files = sorted(args.migrations_dir.glob(args.pattern))
    placeholders = [f.name for f in files if f.name.startswith(PLACEHOLDER_PREFIX)]
    if placeholders:
        print(f"migrations-rehearsal: placeholder sin número en main: {', '.join(placeholders)} "
              f"(el paso de fusión debe renombrarlo, HR-57)", file=sys.stderr)
        return 2
    evidence = rehearse(args, files, runner or run_command)
    args.out.write_text(json.dumps(evidence, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    for finding in evidence["findings"]:
        print(f"migrations-rehearsal: {finding}", file=sys.stderr)
    print(f"migrations-rehearsal: {evidence['verdict']} ({len(evidence['applied'])} aplicadas)")
    return {"ok": 0, "fail": 1}.get(evidence["verdict"], 2)


if __name__ == "__main__":
    sys.exit(main())
