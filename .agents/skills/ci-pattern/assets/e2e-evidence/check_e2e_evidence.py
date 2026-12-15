#!/usr/bin/env python3
# ci-pattern asset — e2e-evidence gate (DysTelefonica/team-skills#425)
"""Gate de evidencia e2e para PRs con cambio de UI.

Regla: toda PR que toque una superficie de UI anade o actualiza al
menos un flujo e2e de navegador, que entra por la navegacion real
del consumer. La exencion es explicita y esta justificada en el
cuerpo de la PR (seccion dedicada).

Un flujo e2e que ya existe cubre la ruta si lo declara (#2060): una linea
``e2e-covers: <path o glob>`` en un flujo del ``--e2e-dir`` que casa con
``--e2e-pattern`` (en la cabeza de la PR) cubre los paths de UI que casan con
ese glob. Si todos los paths de UI cambiados estan cubiertos asi, la PR no
necesita flujo nuevo. La declaracion es explicita y vive en el flujo, junto al
test que ejercita la ruta: el gate no adivina que URL sirve cada fichero.

Parametros del consumer:

- ``--ui-glob <patron>``: glob que matchea los paths de UI del consumer
  (default: ``app/**``, ``web/**``, ``src/**``, ``pages/**``,
  ``components/**``, ``views/**``, ``templates/**``). Repetirlo reemplaza
  la lista default.
- ``P59_e2e_ui_globs`` en el ``ci-pattern.yaml`` de la raíz del consumer: la
  misma lista, declarada en su contrato (fase 0, 0.6; la UI de cadete vive en
  ``www/**``). ``--ui-glob`` manda sobre ella; sin el fichero o sin la clave
  rigen los defaults. Un valor que no es una lista de cadenas es exit 2.
- ``--non-ui-prefix <prefix>``: prefix de paths que NO son UI
  (default: ``.atl/,.codegraph/,.github/,.pi/,docs/,git-hooks/,migration/,odd/,openspec/,scripts/,skills/,tests/,.dockerignore,.env.example,.gitignore,AGENTS.md,CHANGELOG.md,CODEOWNERS,CONTRIBUTING.md,README.md,SECURITY.md,pyproject.toml,uv.lock,Dockerfile,docker-compose.yml,Makefile``). Repetirlo reemplaza la lista default.
- ``--e2e-dir <path>``: directorio de flujos e2e relativo a la raiz
  (default: ``tests/e2e_ci``).
- ``--e2e-pattern <glob>``: patron de ficheros de flujo e2e (default:
  ``*.spec.{ts,js,py}``); admite UN grupo ``{a,b,c}`` que se expande.
- ``--exemption-section <string>``: seccion del cuerpo de la PR donde
  se documenta la exencion (default: ``## Exención e2e``). La busqueda
  es case-insensitive y tilde-tolerant: ``Exencion e2e`` y
  ``Exención e2e`` casan como equivalentes (Refs #528, discrepancia 3
  del inventario).
- ``--advise`` (#1786): UI sin e2e y sin exencion avisa por stderr y sale 0
  en vez de 1, como ``advise`` en las comprobaciones de pr-contract. Sin la
  bandera la regla bloquea. Las entradas invalidas siguen saliendo 2.

Exit codes:

- 0: limpio (sin UI, o UI con e2e, o UI con exencion justificada), o UI sin
  e2e con ``--advise`` (el aviso va por stderr).
- 1: hallazgos (UI sin e2e y sin exencion).
- 2: entrada invalida (PR body ausente, globs malformados, git falla).
"""
from __future__ import annotations

import argparse
import fnmatch
import importlib.util
import re
import subprocess
import sys
import unicodedata
from pathlib import Path

# #1755: la HR y la ruta del gate; cada mensaje de error o hallazgo las cita.
GATE_HR = "HR-58"
GATE_RUTA = "assets/e2e-evidence/check_e2e_evidence.py"


def _cita(mensaje):
    """#1755: antepone la HR y la ruta del gate a un mensaje de error o hallazgo."""
    prefijo = f"[{GATE_HR} {GATE_RUTA}]"
    texto = str(mensaje)
    return texto if texto.startswith(prefijo) else f"{prefijo} {texto}"


# Lector estructural del canon, importado por ruta (sin PyYAML), el mismo que
# usa el gate de imágenes para leer el ci-pattern.yaml del consumer.
_WP_PATH = Path(__file__).resolve().parents[1] / "workflow-policy" / "check_workflow_policy.py"
_spec = importlib.util.spec_from_file_location("check_workflow_policy", _WP_PATH)
WP = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(WP)

UI_GLOBS_PARAM = "P59_e2e_ui_globs"


class ParamsError(ValueError):
    """El ``ci-pattern.yaml`` del consumer no se puede leer o declara mal P59.

    Los mensajes viven en la clase y no en el ``raise`` (TRY003)."""

    UNREADABLE = "ci-pattern.yaml ilegible ({path}): {detail}"
    NOT_A_MAP = "se esperaba un mapa"
    BAD_GLOBS = UI_GLOBS_PARAM + " debe ser una lista no vacía de globs ({path})"

    def __init__(self, template: str, path: Path, detail: object = "") -> None:
        super().__init__(template.format(path=path, detail=detail))


def consumer_ui_globs(repo: Path) -> list[str] | None:
    """Los globs de UI del contrato del consumer, o ``None`` si no los declara."""
    path = repo / "ci-pattern.yaml"
    if not path.is_file():
        return None
    try:
        lines = WP.read_lines(path.read_text(encoding="utf-8"))
        doc, index = WP.parse_node(lines, 0, lines[0].indent) if lines else ({}, 0)
    except (WP.InvalidInput, OSError, UnicodeDecodeError) as exc:
        raise ParamsError(ParamsError.UNREADABLE, path, exc) from exc
    if index < len(lines) or not isinstance(doc, dict):
        raise ParamsError(ParamsError.UNREADABLE, path, ParamsError.NOT_A_MAP)
    if UI_GLOBS_PARAM not in doc:
        return None
    globs = doc[UI_GLOBS_PARAM]
    if not isinstance(globs, list) or not globs \
            or not all(isinstance(g, str) and g.strip() for g in globs):
        raise ParamsError(ParamsError.BAD_GLOBS, path)
    return globs


DEFAULT_UI_GLOBS = ["app/**", "web/**", "src/**", "pages/**",
                    "components/**", "views/**", "templates/**"]

DEFAULT_NON_UI = [
    ".atl/", ".codegraph/", ".github/", ".pi/", "docs/", "git-hooks/",
    "migration/", "odd/", "openspec/", "scripts/", "skills/", "tests/",
    ".dockerignore", ".env.example", ".gitignore", "AGENTS.md",
    "CHANGELOG.md", "CODEOWNERS", "CONTRIBUTING.md", "README.md",
    "SECURITY.md", "pyproject.toml", "uv.lock", "Dockerfile",
    "docker-compose.yml", "Makefile",
]


def run_git(repo: Path, *args: str) -> str:
    proc = subprocess.run(
        ["git", "-C", str(repo), *args],
        # Salida en UTF-8 sea cual sea el locale (#1601).
        capture_output=True, encoding="utf-8", errors="replace", check=False,
    )
    if proc.returncode != 0:
        raise RuntimeError(
            f"git {' '.join(args)} fallo (rc={proc.returncode}): {proc.stderr.strip()}"
        )
    return proc.stdout


def list_changed_paths(repo: Path, base: str, head: str) -> list[str]:
    """Lista los paths cambiados entre base y head."""
    out = run_git(repo, "diff", "--name-only", f"{base}..{head}")
    return [line.strip() for line in out.splitlines() if line.strip()]


def expand_pattern(pattern: str) -> list[str]:
    """Expande un patron con un grupo ``{a,b,c}`` en la lista de patrones
    concretos que fnmatch si entiende (fnmatch no expande llamas)."""
    m = re.search(r"\{([^{}]*)\}", pattern)
    if not m:
        return [pattern]
    head, tail = pattern[:m.start()], pattern[m.end():]
    expanded = []
    for alt in m.group(1).split(","):
        expanded.extend(expand_pattern(head + alt + tail))
    return expanded


def list_added_e2e_paths(repo: Path, base: str, head: str,
                        e2e_dir: str, pattern: str) -> list[str]:
    """Lista los paths de flujos e2e anadidos o modificados entre base y
    head (la invariante admite actualizar un flujo existente)."""
    out = run_git(repo, "diff", "--name-only", "--diff-filter=AM",
                  f"{base}..{head}", "--", e2e_dir)
    patterns = expand_pattern(pattern)
    added = []
    for line in out.splitlines():
        if not line.strip():
            continue
        if any(fnmatch.fnmatch(Path(line).name, p) for p in patterns):
            added.append(line.strip())
    return added


COVERS_RX = re.compile(r"e2e-covers:\s*(\S+)")


def existing_e2e_coverage(repo: Path, head: str, e2e_dir: str,
                          pattern: str) -> dict[str, list[str]]:
    """Globs ``e2e-covers:`` declarados por cada flujo e2e de ``head`` (#2060)."""
    out = run_git(repo, "ls-tree", "-r", "--name-only", head, "--", e2e_dir)
    patterns = expand_pattern(pattern)
    coverage: dict[str, list[str]] = {}
    for line in out.splitlines():
        path = line.strip()
        if not path or not any(fnmatch.fnmatch(Path(path).name, p) for p in patterns):
            continue
        globs = COVERS_RX.findall(run_git(repo, "show", f"{head}:{path}"))
        if globs:
            coverage[path] = globs
    return coverage


def uncovered_paths(ui_changes: list[str],
                    coverage: dict[str, list[str]]) -> tuple[list[str], list[str]]:
    """(paths de UI sin cubrir, flujos existentes que cubren alguno)."""
    flows: set[str] = set()
    missing = []
    for path in ui_changes:
        hits = [flow for flow, globs in coverage.items()
                if any(fnmatch.fnmatch(path, g) for g in globs)]
        if hits:
            flows.update(hits)
        else:
            missing.append(path)
    return missing, sorted(flows)


def is_ui_path(path: str, ui_globs: list[str],
               non_ui_prefixes: list[str]) -> bool:
    """True si el path matchea un glob de UI Y no es un path no-UI."""
    # Excluir paths no-UI primero.
    for prefix in non_ui_prefixes:
        if prefix.endswith("/") and path.startswith(prefix):
            return False
        if not prefix.endswith("/") and (path == prefix or path.startswith(prefix + "/")):
            return False
    # Verificar si matchea un glob de UI.
    for glob in ui_globs:
        if fnmatch.fnmatch(path, glob):
            return True
    return False


def _normalize_header(s: str) -> str:
    """Devuelve una forma diacritic-insensitive de ``s``.

    Castellano peninsular prescribe «Exención» con tilde sobre la «o».
    La busqueda de la seccion de exencion es tilde-tolerant para que
    un consumer que documente la seccion como ``## Exencion e2e``
    (sin tilde, grafia heredada) siga casando con el default
    ``## Exención e2e`` y un consumer que use la grafia castellana
    propia tambien, sin necesidad de configurar ``--exemption-section``
    (Refs #528, discrepancia 3 del inventario).
    """
    nfkd = unicodedata.normalize("NFKD", s)
    return "".join(c for c in nfkd if not unicodedata.combining(c))


def has_exemption_section(body: str, section: str) -> bool:
    """True si el cuerpo de la PR tiene la seccion de exencion con
    contenido no vacio. La busqueda es case-insensitive y tilde-
    tolerant: ``## Exencion e2e`` y ``## Exención e2e`` se aceptan
    como equivalentes (Refs #528, discrepancia 3 del inventario).
    """
    lines = body.splitlines()
    in_section = False
    target = _normalize_header(section).lower()
    for line in lines:
        stripped = line.strip()
        lowered = stripped.lower()
        normalized = _normalize_header(lowered)
        if normalized == target or normalized.startswith(target + " "):
            in_section = True
            # El resto de la linea despues del titulo.
            after = stripped[len(section):].strip()
            if after:
                return True
            continue
        if in_section:
            if stripped.startswith("#"):
                # Nueva seccion: la exencion estaba vacia.
                return False
            if stripped and not stripped.startswith("#"):
                return True
    return False


def _pin_output_encoding() -> None:
    """Pin stdout/stderr to UTF-8: la salida no debe depender del locale."""
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")


def _missing_e2e(ui_count: int, args: argparse.Namespace, missing: list[str]) -> int:
    """UI sin flujo e2e ni exención: rojo (1); con `--advise` (#1786), aviso por stderr y 0."""
    detail = (
        f"{ui_count} paths de UI cambiados, sin flujo e2e "
        f"anadido en {args.e2e_dir} y sin seccion de exencion "
        f"'{args.exemption_section}' en el cuerpo de la PR; sin cubrir: "
        f"{', '.join(missing)} (un flujo existente que ya los ejercita los cubre "
        f"con una linea 'e2e-covers: <path o glob>', #2060)"
    )
    if args.advise:
        print(f"AVISO (advise, no bloquea): {detail}", file=sys.stderr)  # sin-cita: aviso
        return 0
    print(_cita(f"FAIL: {detail}"), file=sys.stderr)
    return 1


def _ui_verdict(repo: Path, ui_changes: list[str], args: argparse.Namespace) -> int:
    """Veredicto de una PR con UI: flujo nuevo, flujo existente que la cubre o exención."""
    # UI cambio: verificar si hay flujo e2e anadido.
    try:
        added_e2e = list_added_e2e_paths(
            repo, args.base, args.head, args.e2e_dir, args.e2e_pattern)
    except RuntimeError as exc:
        print(_cita(f"FAIL: {exc}"), file=sys.stderr)
        return 2

    if added_e2e:
        print(
            f"OK: {len(ui_changes)} paths de UI cambiados, "
            f"{len(added_e2e)} flujo(s) e2e anadido(s) en {args.e2e_dir}"
        )  # sin-cita: informativo
        return 0

    # #2060: un flujo existente que declara la ruta la cubre.
    try:
        missing, flows = uncovered_paths(ui_changes, existing_e2e_coverage(
            repo, args.head, args.e2e_dir, args.e2e_pattern))
    except RuntimeError as exc:
        print(_cita(f"FAIL: {exc}"), file=sys.stderr)
        return 2
    if not missing:
        print(
            f"OK: {len(ui_changes)} paths de UI cambiados, cubiertos por "
            f"flujo(s) e2e existente(s): {', '.join(flows)}"
        )  # sin-cita: informativo
        return 0

    # Sin flujo e2e: verificar exencion.
    if args.pr_body_file:
        body_path = Path(args.pr_body_file)
        if not body_path.is_file():
            print(_cita(f"FAIL: cuerpo de la PR ausente: {args.pr_body_file}"),
                  file=sys.stderr)
            return 2
        body = body_path.read_text(encoding="utf-8")
        if has_exemption_section(body, args.exemption_section):
            print(
                f"OK: {len(ui_changes)} paths de UI cambiados, sin e2e, "
                f"con seccion de exencion '{args.exemption_section}'"
            )  # sin-cita: informativo
            return 0
    return _missing_e2e(len(ui_changes), args, missing)



def main(argv: list[str]) -> int:
    _pin_output_encoding()
    parser = argparse.ArgumentParser(
        description="E2E-evidence gate (#425)",
    )
    parser.add_argument("--repo", default=".")
    parser.add_argument("--base", required=True,
                        help="Ref base de la comparacion")
    parser.add_argument("--head", default="HEAD",
                        help="Ref head de la comparacion (default: HEAD)")
    parser.add_argument("--ui-glob", action="append", default=None,
                        help="Glob de paths de UI; reemplaza los defaults, "
                             "puede repetirse")
    parser.add_argument("--non-ui-prefix", action="append", default=None,
                        help="Prefix no-UI; reemplaza la lista blanca "
                             "default, puede repetirse")
    parser.add_argument("--e2e-dir", default="tests/e2e_ci")
    parser.add_argument("--e2e-pattern", default="*.spec.{ts,js,py}")
    parser.add_argument("--pr-body-file", default=None,
                        help="Path al fichero con el cuerpo de la PR "
                             "(para verificar la seccion de exencion)")
    parser.add_argument("--exemption-section", default="## Exención e2e")
    parser.add_argument("--advise", action="store_true",
                        help="Avisa por stderr en vez de bloquear: sale 0 con UI sin e2e (#1786).")
    args = parser.parse_args(argv)

    repo = Path(args.repo).resolve()
    if not (repo / ".git").exists() and not (repo / ".git").is_file():
        print(_cita(f"FAIL: {repo} no es un repo git"), file=sys.stderr)
        return 2

    try:
        ui_globs = args.ui_glob or consumer_ui_globs(repo) or DEFAULT_UI_GLOBS
    except ParamsError as exc:
        print(_cita(f"FAIL: {exc}"), file=sys.stderr)
        return 2
    non_ui_prefixes = args.non_ui_prefix or DEFAULT_NON_UI

    try:
        changed = list_changed_paths(repo, args.base, args.head)
    except RuntimeError as exc:
        print(_cita(f"FAIL: {exc}"), file=sys.stderr)
        return 2

    ui_changes = [p for p in changed
                  if is_ui_path(p, ui_globs, non_ui_prefixes)]

    if not ui_changes:
        print(
            f"OK: {len(changed)} paths cambiados, ninguno es UI; "
            f"e2e-evidence no aplica"
        )  # sin-cita: informativo
        return 0

    return _ui_verdict(repo, ui_changes, args)

if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
