#!/usr/bin/env python3
# check_deps_chain.py — el manifiesto y su lock cuentan lo mismo (HR-76, #1181)
"""La cadena de dependencias: el manifiesto que declara lo que se instala y el
lock que lo fija tienen que moverse juntos.

- Un PR que cambia un manifiesto de dependencias (el que declara
  ``[project].dependencies``, ``[project].optional-dependencies`` o
  ``dependency-groups``) y **no** cambia cada lock que resuelve lo que el bump
  cambia es rojo: nombra el manifiesto, el lock que falta y el comando que lo
  regenera. Un lock cuyo contenido resuelto no cambia (un bump solo de dev no
  altera el lock de runtime) cuenta como sincronizado (#1848). Con la copia base
  del repo (``--base-repo``) el gate compara las secciones; sin ella, cada lock
  del manifiesto debe moverse.
- Un repo sin lock, o un manifiesto que no declara dependencias, no da falso
  positivo: el gate avisa y sale 0.
- Un manifiesto ilegible es rojo (fail-closed, HR-3): un lock que no se puede
  medir no es un lock que se puede declarar conforme.

Por qué: Dependabot actualiza el manifiesto y no el lock, así que el patron de
la cadena se rompe en el PR que cambia el manifiesto sin regenerar el lock. El
CI instala el lock (``pip install --require-hashes -r app/requirements-dev.lock``)
y la imagen del PR se construye desde el manifiesto: con el lock atras, el CI
instala una version y la imagen lleva otra (``DysTelefonica/access2web-blueprint#1058``:
al subir SQLAlchemy a 2.1.6, que dejo de traer ``greenlet``, la imagen murio al
arrancar y ``e2e-smoke`` dio rojo).

Stdlib exclusivamente y sin red: solo ejecuta ``uv export --frozen`` sobre el
``uv.lock`` local (#1951) y nunca ``git``; recibe la lista de ficheros cambiados
del PR y lee el arbol.
"""

from __future__ import annotations

import re
import shlex
import shutil
import subprocess
import sys
import tempfile
import tomllib
from pathlib import Path

# #1755: la HR y la ruta del gate; cada mensaje de error o hallazgo las cita.
GATE_HR = "HR-76"
GATE_RUTA = "assets/deps-chain/check_deps_chain.py"


def _cita(mensaje):
    """#1755: antepone la HR y la ruta del gate a un mensaje de error o hallazgo."""
    prefijo = f"[{GATE_HR} {GATE_RUTA}]"
    texto = str(mensaje)
    return texto if texto.startswith(prefijo) else f"{prefijo} {texto}"


#: Nombres de lock que dependen del manifiesto de su mismo directorio.
LOCK_NAMES = ("uv.lock", "requirements*.lock", "poetry.lock")

#: Comando canonico para re-resolver el lock de un directorio.
RELOCK_COMMAND = "uv lock --project <dir>"

#: Comando base de exportacion de un lock (#1848): sin grupo de desarrollo ni cabecera.
EXPORT_COMMAND = ("uv export --project <dir> --frozen --no-emit-project "
                  "--format requirements-txt --no-annotate --no-header")
#: El lock de desarrollo exporta el extra `dev`; el de runtime excluye el grupo `dev`.
DEV_EXPORT_FLAG = "--extra dev"
RUNTIME_EXPORT_FLAG = "--no-dev"


class ManifestUnreadableError(RuntimeError):
    """El manifiesto no se puede leer o no es TOML valido: fallo cerrado (HR-3).

    El mensaje lo compone la clase (TRY003): quien lanza dice QUE no se pudo
    leer y por que, no el texto entero.
    """

    def __init__(self, path: str, cause: object) -> None:
        super().__init__(f"{path}: {cause}")


class ChangedFilesUnreadableError(RuntimeError):
    """La lista de ficheros cambiados del PR no se puede leer: fallo cerrado (HR-3)."""

    def __init__(self, path: str, cause: object) -> None:
        super().__init__(f"no se puede leer la lista de ficheros cambiados ({path}): {cause}")


def declares_dependencies(manifest: Path) -> bool:
    """True cuando el manifiesto declara dependencias que instalar.

    Un ``pyproject.toml`` que solo lleva configuracion de herramientas (el caso
    del manifiesto raiz de un consumer) no es un manifiesto de dependencias: no
    tiene lock y por tanto no genera hallazgo.
    """
    try:
        data = tomllib.loads(manifest.read_text(encoding="utf-8"))
    except (OSError, UnicodeDecodeError, tomllib.TOMLDecodeError) as exc:
        raise ManifestUnreadableError(str(manifest), exc) from exc
    project = data.get("project")
    project = project if isinstance(project, dict) else {}
    return bool(project.get("dependencies") or project.get("optional-dependencies")
                or data.get("dependency-groups"))


def locks_of(manifest: Path) -> list[Path]:
    """Los locks que dependen del manifiesto: los de su mismo directorio."""
    directory = manifest.parent
    found: list[Path] = []
    for name in LOCK_NAMES:
        if "*" in name:
            for entry in sorted(directory.glob(name)):
                if entry.is_file():
                    found.append(entry)
        else:
            candidate = directory / name
            if candidate.is_file():
                found.append(candidate)
    return found


def read_changed_files(path: Path) -> list[str]:
    """Los ficheros cambiados del PR, uno por linea (los da el workflow)."""
    try:
        text = path.read_text(encoding="utf-8")
    except (OSError, UnicodeDecodeError) as exc:
        raise ChangedFilesUnreadableError(str(path), exc) from exc
    return [line.strip() for line in text.splitlines() if line.strip()]


def manifests_of(repo: Path) -> list[Path]:
    """Los manifiestos de dependencias del repo, ordenados por ruta."""
    found: list[Path] = []
    for path in sorted(repo.rglob("pyproject.toml")):
        if any(part in (".venv", "node_modules", ".git") for part in path.parts):
            continue
        found.append(path)
    return found


def _changed_manifests(repo: Path, changed_files: list[str]) -> list[Path]:
    """Los manifiestos de dependencias que el PR cambia."""
    changed = {Path(item).as_posix() for item in changed_files}
    out: list[Path] = []
    for manifest in manifests_of(repo):
        if manifest.relative_to(repo).as_posix() not in changed:
            continue
        if declares_dependencies(manifest):
            out.append(manifest)
    return out


def header_export_command(lock: Path) -> str | None:
    """#1848: el comando de exportación que escribe la cabecera de un lock de `uv export`.

    `uv` anota en la cabecera (`#    uv export ...`) el comando que generó el lock;
    ese comando es el que lo regenera, sin adivinar por el nombre del fichero.
    """
    try:
        head = lock.read_text(encoding="utf-8", errors="replace").splitlines()[:40]
    except OSError:
        return None
    for line in head:
        text = line.lstrip("#").strip()
        if text.startswith("uv export "):
            return text
    return None


def lock_scope(lock: Path) -> frozenset[str] | None:
    """Las secciones del manifiesto que resuelve un lock; None si no se puede saber.

    `runtime` es `[project].dependencies`; `extra:X` y `group:X` son los extras y
    grupos de dependencias que exporta. Un lock de `uv export` declara sus flags en
    la cabecera; sin cabecera, un lock sin `dev` en el nombre es de runtime. Un lock
    de `uv` o de `poetry` resuelve todo: None.
    """
    if not (lock.name.startswith("requirements") and lock.name.endswith(".lock")):
        return None
    command = header_export_command(lock)
    if command is None:
        return None if "dev" in lock.name else frozenset({"runtime"})
    tokens = shlex.split(command)
    if any(tok in ("--all-extras", "--all-groups") or tok.startswith("--only") for tok in tokens):
        return None
    scope = {"runtime"}
    if "--no-dev" not in tokens:
        scope.add("group:dev")
    for index, tok in enumerate(tokens):
        value = tokens[index + 1] if index + 1 < len(tokens) else ""
        if tok == "--extra" and value:
            scope.add(f"extra:{value}")
        elif tok == "--group" and value:
            scope.add(f"group:{value}")
    return frozenset(scope)


def _deps_sections(data: dict) -> dict[str, object]:
    """Las secciones de dependencias de un manifiesto, por nombre de sección."""
    project = data.get("project")
    project = project if isinstance(project, dict) else {}
    sections: dict[str, object] = {"runtime": project.get("dependencies") or []}
    for name, value in (project.get("optional-dependencies") or {}).items():
        sections[f"extra:{name}"] = value
    for name, value in (data.get("dependency-groups") or {}).items():
        sections[f"group:{name}"] = value
    return sections


def _load_manifest(path: Path) -> dict:
    try:
        return tomllib.loads(path.read_text(encoding="utf-8"))
    except (OSError, UnicodeDecodeError, tomllib.TOMLDecodeError) as exc:
        raise ManifestUnreadableError(str(path), exc) from exc


def changed_sections(repo: Path, manifest: Path, base_repo: Path | None) -> set[str] | None:
    """Las secciones de dependencias que el bump cambia; None si no se puede saber.

    None (cualquier lock del manifiesto obliga, como antes) cuando no hay copia base
    o el manifiesto no existía en la base (#1848, regla de fallo cerrado).
    """
    if base_repo is None:
        return None
    base_file = base_repo / manifest.relative_to(repo)
    if not base_file.is_file():
        return None
    before = _deps_sections(_load_manifest(base_file))
    after = _deps_sections(_load_manifest(manifest))
    return {name for name in set(before) | set(after) if before.get(name) != after.get(name)}


def must_move(lock: Path, sections: set[str] | None) -> bool:
    """¿Este lock debe cambiar en el diff con el bump? (#1848, parte 2).

    Sin secciones conocidas, sí. Con ellas, solo si el bump cambia algo que el lock
    resuelve; un lock de runtime no cambia con un bump solo de dev.
    """
    if sections is None:
        return True
    if not sections:
        return False
    scope = lock_scope(lock)
    return True if scope is None else bool(scope & sections)


def regeneration_command(repo: Path, lock: Path, directory: str) -> str:
    """El comando que regenera ESE lock (#1693, #1848): cada tipo de lock tiene el suyo.

    Un `requirements*.lock` usa el comando de su cabecera; sin cabecera, un lock
    de desarrollo (`dev` en el nombre) exporta el extra `dev` y el resto excluye
    el grupo `dev`. Un lock de runtime nunca sale con las dependencias de desarrollo.
    """
    relative = lock.relative_to(repo).as_posix()
    if lock.name == "uv.lock":
        return RELOCK_COMMAND.replace("<dir>", directory)
    if lock.name.startswith("requirements") and lock.name.endswith(".lock"):
        command = header_export_command(lock)
        if command is None:
            flag = DEV_EXPORT_FLAG if "dev" in lock.name else RUNTIME_EXPORT_FLAG
            command = f"{EXPORT_COMMAND.replace('<dir>', directory)} {flag}"
        if "--output-file" not in command:
            command += f" --output-file {relative}"
        return command
    return f"cd {directory} && poetry lock"


def check(repo: Path, changed_files: list[str], base_repo: Path | None = None) -> list[str]:
    """Hallazgos de la cadena manifiesto ↔ lock. Vacío cuando todo cuadra.

    Cuando el manifiesto cambia, CADA lock de su directorio tiene que cambiar con
    él (#1693): uno solo no basta, porque el CI instala el lock que no se movió. El
    hallazgo nombra cada lock que falta y el comando que lo regenera.

    Un manifiesto sin lock a su lado no es un hallazgo: el gate no puede exigir
    una coherencia que el consumer no ha declarado (ver :func:`notes`).
    """
    out: list[str] = []
    for manifest in _changed_manifests(repo, changed_files):
        locks = locks_of(manifest)
        if not locks:
            continue
        relative = manifest.relative_to(repo).as_posix()
        directory = manifest.parent.relative_to(repo).as_posix()
        sections = changed_sections(repo, manifest, base_repo)
        missing = [lock for lock in locks
                   if lock.relative_to(repo).as_posix() not in changed_files
                   and must_move(lock, sections)]
        if not missing:
            continue
        missing_names = ", ".join(lock.relative_to(repo).as_posix() for lock in missing)
        commands = " y ".join(regeneration_command(repo, lock, directory) for lock in missing)
        out.append(
            f"HR-76: el manifiesto '{relative}' cambio y no cambian todos sus locks; faltan "
            f"({missing_names}): el CI instala el lock y la imagen se construye desde el "
            f"manifiesto, asi que el bump no se aplicaria en el lock que no se movio. "
            f"Regenere cada lock que falta: {commands}")
    return out


#: Mensaje literal cuando falta `uv` (HR-76); en `enforce` es una medición imposible (exit 2).
MISSING_UV_MESSAGE = "falta uv: no se comprueba la sincronía entre locks (HR-76)"
_PIN = re.compile(r"^([A-Za-z0-9][A-Za-z0-9_.\-]*(?:\[[^\]]*\])?)==([^\s;\\]+)", re.MULTILINE)


class UvMissingError(RuntimeError):
    """`uv` no está en el PATH: el gate no puede medir la sincronía entre locks."""

    def __init__(self) -> None:
        super().__init__(MISSING_UV_MESSAGE)


class ExportFailedError(RuntimeError):
    """`uv export` falla con uv presente: medición rota (fail-closed, HR-3), exit 2 en ambos modos."""

    def __init__(self, lock: str, cause: object) -> None:
        super().__init__(f"HR-3: no se puede exportar '{lock}' con uv, la sincronía no se mide: {cause}")


class LockUnreadableError(RuntimeError):
    """Un `requirements*.lock` derivado no se puede leer: no hay medición (HR-3, exit 2)."""

    def __init__(self, lock: str, cause: object) -> None:
        super().__init__(f"HR-3: no se puede leer '{lock}', la sincronía no se mide: {cause}")


def _pins(text: str) -> dict[str, str]:
    """Los `paquete==versión` de un requirements, por nombre normalizado."""
    return {name.lower().replace("_", "-"): version for name, version in _PIN.findall(text)}


def _export_flag(lock: Path) -> str:
    """El flag de exportación de un lock derivado: su cabecera manda, y sin ella, el nombre (#1848)."""
    command = header_export_command(lock)
    if command is None:
        return DEV_EXPORT_FLAG if "dev" in lock.name else RUNTIME_EXPORT_FLAG
    return RUNTIME_EXPORT_FLAG if "--no-dev" in shlex.split(command) else DEV_EXPORT_FLAG


#: Opciones comunes de exportación de un lock derivado (#1848): sin proyecto ni salida.
BASE_EXPORT_OPTIONS = ["--frozen", "--no-emit-project", "--format", "requirements-txt",
                       "--no-annotate", "--no-header"]


def _without_options(tokens: list[str], names: tuple[str, ...]) -> list[str]:
    """Quita las opciones `names` con su valor (`--x v` o `--x=v`) de una lista de argumentos."""
    out: list[str] = []
    skip = False
    for token in tokens:
        if skip:
            skip = False
        elif token.split("=", 1)[0] in names:
            skip = "=" not in token
        else:
            out.append(token)
    return out


def _export_argv(uv: str, directory: Path, lock: Path) -> list[str]:
    """El `uv export` de un lock derivado: su cabecera manda (#1848); sin ella, el flag por nombre.

    `--project` va absoluto porque uv corre en un directorio temporal: un repo
    relativo como `--repo .` no se resuelve desde ahí (#1955).
    """
    command = header_export_command(lock)
    if command is None:
        tokens = BASE_EXPORT_OPTIONS + _export_flag(lock).split()
    else:
        tokens = shlex.split(command)[2:]
    tokens = _without_options(tokens, ("--project", "--output-file", "--output"))
    return [uv, "export", "--project", str(directory.resolve()), *tokens]


def _export_uv_lock(uv: str, directory: Path, lock: Path, relative: str) -> dict[str, str]:
    """Exporta el `uv.lock` del directorio con el comando del lock derivado y devuelve sus pines."""
    with tempfile.TemporaryDirectory() as scratch:
        result = subprocess.run(  # noqa: S603 - argv fijo, sin shell
            _export_argv(uv, directory, lock), capture_output=True, text=True, check=False, cwd=scratch)
    if result.returncode != 0:
        raise ExportFailedError(relative, (result.stderr or "").strip() or f"exit {result.returncode}")
    return _pins(result.stdout)


def _lock_sync_directories(repo: Path, changed_files: list[str]) -> list[Path]:
    """Directorios cuyo `uv.lock` o `requirements*.lock` cambia y que tienen `uv.lock` y derivados."""
    changed = {Path(item).as_posix() for item in changed_files}
    found: list[Path] = []
    for uv_lock in sorted(repo.rglob("uv.lock")):
        directory = uv_lock.parent
        if any(part in (".venv", "node_modules", ".git") for part in directory.parts):
            continue
        derived = [lock for lock in locks_of(directory / "pyproject.toml") if lock.name != "uv.lock"
                   and lock.name.startswith("requirements")]
        names = {lock.relative_to(repo).as_posix() for lock in derived}
        names.add(uv_lock.relative_to(repo).as_posix())
        if derived and names & changed:
            found.append(directory)
    return found


def check_lock_sync(repo: Path, changed_files: list[str]) -> list[str]:
    """#1951: hallazgos de `requirements*.lock` que ya no coinciden con el `uv.lock` de su directorio.

    Lanza :class:`UvMissingError` sin `uv` y :class:`ExportFailedError` si el export falla.
    """
    directories = _lock_sync_directories(repo, changed_files)
    if not directories:
        return []
    uv = shutil.which("uv")
    if uv is None:
        raise UvMissingError
    out: list[str] = []
    for directory in directories:
        dir_name = directory.relative_to(repo).as_posix()
        uv_relative = (directory / "uv.lock").relative_to(repo).as_posix()
        for lock in locks_of(directory / "pyproject.toml"):
            if lock.name == "uv.lock" or not lock.name.startswith("requirements"):
                continue
            relative = lock.relative_to(repo).as_posix()
            expected = _export_uv_lock(uv, directory, lock, uv_relative)
            try:
                actual = _pins(lock.read_text(encoding="utf-8", errors="replace"))
            except OSError as exc:
                raise LockUnreadableError(relative, exc) from exc
            for package in sorted(set(expected) | set(actual)):
                if expected.get(package) != actual.get(package):
                    out.append(
                        f"HR-76: '{relative}' no coincide con '{uv_relative}': {package} "
                        f"{actual.get(package, 'ausente')} en el lock derivado y "
                        f"{expected.get(package, 'ausente')} en uv.lock. "
                        f"Regenere: {regeneration_command(repo, lock, dir_name)}")
    return out


def notes(repo: Path, changed_files: list[str]) -> list[str]:
    """Avisos: lo que el gate no puede medir (un manifiesto sin lock)."""
    out: list[str] = []
    for manifest in _changed_manifests(repo, changed_files):
        if not locks_of(manifest):
            relative = manifest.relative_to(repo).as_posix()
            out.append(f"AVISO: el manifiesto '{relative}' declara dependencias y no tiene "
                       f"lock a su lado ({', '.join(LOCK_NAMES)}): la cadena no se mide")
    return out


def _pin_output_encoding() -> None:
    """Pin stdout/stderr to UTF-8.

    Python saca la codificacion de la plataforma, asi que el mismo gate
    emite bytes distintos en un puesto Windows (cp1252) y en un runner Linux
    (utf-8), y un caracter que no se puede codificar revienta la escritura.
    """
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")


def main(argv: list[str] | None = None) -> int:
    import argparse

    _pin_output_encoding()
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--repo", default=".", help="raiz del repositorio")
    parser.add_argument("--changed-files", required=True,
                        help="fichero con los caminos cambiados del PR, uno por linea")
    parser.add_argument("--base-repo", default=None,
                        help="copia del repo base: sin ella, cada lock del manifiesto debe moverse")
    parser.add_argument("--mode", choices=("warn", "enforce"), default="warn",
                        help="warn (por defecto): el desfase entre locks avisa y sale 0; "
                             "enforce: sale 1 (#1951)")
    args = parser.parse_args(argv)
    try:
        changed = read_changed_files(Path(args.changed_files))
        repo = Path(args.repo)
        base = Path(args.base_repo) if args.base_repo else None
        findings = check(repo, changed, base)
        for item in notes(repo, changed):
            print(_cita(item), file=sys.stderr)
    except (ManifestUnreadableError, ChangedFilesUnreadableError) as exc:
        print(_cita(f"HR-76: {exc}"), file=sys.stderr)
        return 1
    for item in findings:
        print(_cita(item), file=sys.stderr)
    try:
        drift = check_lock_sync(repo, changed)
    except UvMissingError as exc:
        print(_cita(str(exc)), file=sys.stderr)
        return 2 if args.mode == "enforce" else (1 if findings else 0)
    except (ExportFailedError, LockUnreadableError) as exc:
        print(_cita(str(exc)), file=sys.stderr)
        return 2
    prefix = "aviso: " if args.mode == "warn" else ""
    for item in drift:
        print(_cita(f"{prefix}{item}"), file=sys.stderr)
    return 1 if findings or (drift and args.mode == "enforce") else 0


if __name__ == "__main__":
    raise SystemExit(main())
