#!/usr/bin/env python3
# ci-pattern asset — asigna el numero de las migraciones nuevas al fusionar (#2044)
"""Renombra las migraciones nuevas sin numero (`NNN_<slug>.sql`) al siguiente
numero libre, antes del commit de fusion.

Por que (#2044): hoy el numero se fija al escribir la migracion y el gate
exige que vaya despues del maximo de main. Con PR largas eso obliga a
renumerar una y otra vez (el 9 de diciembre se renumeraron nueve PR y el
094 chocó tres veces). Con este paso, quien escribe la migracion la deja
como `NNN_<slug>.sql` y el numero se asigna al fusionar, cuando ya se sabe
que numero libre hay. El gate `check_migrations_immutable.py` acepta el
placeholder en la PR y lo rechaza en main: si un `NNN_` llega a la base,
este paso no corrio.

Uso (el paso de fusion del consumer lo llama antes de fusionar):

    python3 assign_migration_number.py --repo <repo> [--migrations-dir migrations]
                                       [--base origin/main] [--dry-run]

Parametros:

- ``--repo``: raiz del consumer (default: el directorio actual).
- ``--migrations-dir``: directorio de migraciones relativo a la raiz (default
  ``migrations``).
- ``--pattern``: patron de ficheros de migracion (default ``*.sql``).
- ``--base``: ref desde el que se mide el numero ya usado (default
  ``origin/main``): la rama base del PR, sobre la que se asigna el numero.
- ``--dry-run``: imprime el renombrado sin tocar el arbol.

Exit codes:

- 0: renombrado hecho (o nada que renombrar).
- 1: el destino ya existe (no se pisa una migracion) o el placeholder no se
  puede renombrar.
- 2: entrada invalida (repo ausente, base no resuelta, directorio de
  migraciones inexistente).
"""
from __future__ import annotations

import argparse
import fnmatch
import re
import shutil
import subprocess
import sys
from pathlib import Path

PLACEHOLDER_PREFIX = "NNN"
PREFIX_RE = re.compile(r"^(\d+)[_-]")
MIGRATIONS_DIR = "migrations"
PATTERN = "*.sql"
BASE = "origin/main"


class GitFailedError(Exception):
    """git fallo: el detalle ya se imprimio por stderr, el mensaje va fuera."""


def git_binary() -> str:
    """La ruta ABSOLUTA de git: un path parcial no vale (S607)."""
    found = shutil.which("git")
    if not found:
        print("assign_migration_number: git no esta en el PATH", file=sys.stderr)
        raise GitFailedError()
    return found


def run_git(repo: Path, *args: str) -> str:
    """Ejecuta git en ``repo`` y devuelve stdout. Si git falla, el detalle
    sale por stderr y se levanta ``GitFailedError`` (sin mensaje: el detalle
    ya esta impreso)."""
    proc = subprocess.run(  # noqa: S603 - argv fijo, sin shell
        [git_binary(), "-C", str(repo), *args],
        capture_output=True, text=True, check=False,
    )
    if proc.returncode != 0:
        print(
            f"assign_migration_number: git {' '.join(args)} fallo "
            f"(rc={proc.returncode}): {proc.stderr.strip()}",
            file=sys.stderr,
        )
        raise GitFailedError()
    return proc.stdout


def list_migrations(repo: Path, migrations_dir: str, pattern: str, ref: str) -> list[str]:
    """Rutas (relativas a la raiz del repo) de las migraciones de un ref."""
    out = run_git(repo, "ls-tree", "-r", ref, "--", migrations_dir)
    paths = []
    for line in out.splitlines():
        if "\t" not in line:
            continue
        rel = line.split("\t", 1)[1]
        if not rel:
            continue
        if fnmatch.fnmatch(Path(rel).name, pattern):
            paths.append(rel)
    return sorted(paths)


def is_placeholder(rel: str) -> bool:
    return Path(rel).name.startswith(f"{PLACEHOLDER_PREFIX}_")


def numeric_prefix(rel: str) -> int | None:
    m = PREFIX_RE.match(Path(rel).name)
    return int(m.group(1)) if m else None


def next_free_numbers(base_paths: list[str], count: int) -> list[int]:
    """Los `count` numeros libres siguientes a lo ya usado en la base.

    El primero es el siguiente al maximo de la base; si ese hueco esta
    ocupado por un duplicado historico, se salta al siguiente libre."""
    used = {p for p in (numeric_prefix(rel) for rel in base_paths) if p is not None}
    highest = max(used) if used else 0
    numbers: list[int] = []
    candidate = highest + 1
    while len(numbers) < count:
        if candidate not in used:
            numbers.append(candidate)
        candidate += 1
    return numbers


def _pin_output_encoding() -> None:
    """Pin stdout/stderr to UTF-8: la salida no debe depender del locale."""
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")


def main(argv: list[str]) -> int:
    _pin_output_encoding()
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--repo", default=".")
    ap.add_argument("--migrations-dir", default=MIGRATIONS_DIR)
    ap.add_argument("--pattern", default=PATTERN)
    ap.add_argument("--base", default=BASE)
    ap.add_argument("--dry-run", action="store_true")
    args = ap.parse_args(argv)

    repo = Path(args.repo).resolve()
    if not repo.is_dir():
        print(f"assign_migration_number: repo inexistente: {repo}", file=sys.stderr)
        return 2
    try:
        return _assign(args, repo)
    except GitFailedError:
        return 2


def _assign(args: argparse.Namespace, repo: Path) -> int:
    try:
        run_git(repo, "rev-parse", "--verify", args.base)
    except GitFailedError:
        print(f"assign_migration_number: base no resuelta: {args.base}",
              file=sys.stderr)
        return 2

    head_paths = list_migrations(repo, args.migrations_dir, args.pattern, "HEAD")
    base_paths = list_migrations(repo, args.migrations_dir, args.pattern, args.base)
    placeholders = [rel for rel in head_paths if is_placeholder(rel)]
    if not placeholders:
        print("assign_migration_number: no hay migraciones con numero sin asignar")
        return 0

    numbers = next_free_numbers(base_paths, len(placeholders))
    plan = []
    for rel, number in zip(placeholders, numbers, strict=True):
        new_rel = re.sub(
            rf"^{PLACEHOLDER_PREFIX}_", f"{number:03d}_", Path(rel).name)
        new_rel = str(Path(rel).parent / new_rel)
        plan.append((rel, new_rel))

    # El destino no puede existir: renombrar sobre una migracion viva seria
    # perderla.
    for old_rel, new_rel in plan:
        target = repo / new_rel
        if target.exists():
            print(
                f"assign_migration_number: el destino ya existe: {new_rel} "
                f"(no se renombra {old_rel})",
                file=sys.stderr,
            )
            return 1

    for old_rel, new_rel in plan:
        if args.dry_run:
            print(f"assign_migration_number: {old_rel} -> {new_rel} (ensayo)")
            continue
        run_git(repo, "mv", old_rel, new_rel)
        print(f"assign_migration_number: {old_rel} -> {new_rel}")
    if args.dry_run:
        print("assign_migration_number: ensayo; no se renombro nada")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
