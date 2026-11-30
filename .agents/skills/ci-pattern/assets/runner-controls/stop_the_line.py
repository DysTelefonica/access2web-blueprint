#!/usr/bin/env python3
"""stop_the_line.py: parada de línea del merge gobernado (#1627).

Regla, la misma en todo repo (decisión fijada en #1627):
- ROJO = hay al menos una issue ABIERTA con la etiqueta de rojo nocturno
  (`prerelease:night-red`; `--label` la cambia) Y la última ejecución COMPLETADA de la
  nocturna en la rama por defecto no es `success`. Cuenta la ejecución `schedule`. Un
  `workflow_dispatch` cuenta solo si `--dispatch-marker <texto>` está fijado y el
  `display_title` del run (su `run-name`) lo contiene (#1702); sin marcador, ningún
  dispatch cuenta. Una en curso se omite en favor de la última completada.
- Sin señal (ninguna issue etiquetada) el gate PASA. Con issue etiquetada, un workflow
  nocturno inexistente (404) RETIENE (exit 2) nombrando el workflow y `--nightly-workflow`.
- Con rojo, un PR pasa solo si enlaza una de esas issues del MISMO repositorio.
- Todas las lecturas van a la rama por defecto del repo, nunca a la base del PR: un PR de
  cadena hacia una rama de feature se juzga con la noche de main.
- Perfil pre-release (`.github/prerelease.json` con `enabled: true`, en la rama por
  defecto): una lectura fallida o una nocturna sin ejecución completada RETIENE (exit 2).
  Sin perfil, la nocturna ausente o sin ejecuciones completadas PASA.
- Cualquier lectura de issues o de enlaces que falle RETIENE (fallo cerrado).
  Todo mensaje de retención da el comando para relanzar la nocturna.
- Segunda señal, independiente de la nocturna (#1708): mientras haya una issue ABIERTA con
  la etiqueta `prerelease:main-red` (`main_red_label`), un PR pasa solo si enlaza una de
  esas issues del MISMO repositorio. Sin issue abierta, la señal pasa. Ambas señales se
  evalúan; cualquiera puede bloquear. Se activa por defecto: no necesita ningún flag.
- El consumer puede apagar cada señal por separado desde su `host-contract.json` (#1784):
  la clave `stop_the_line` con un miembro booleano por señal (`night_red_enabled`,
  `main_red_enabled`). Una señal apagada no se consulta (no se lee su etiqueta) ni bloquea;
  el merge gobernado lo dice por `stderr`. Sin la clave, o sin un miembro, la señal sigue
  activa: el comportamiento de hoy.

Solo lee: no escribe nada en GitHub.
"""

import base64
import binascii
import json
from collections.abc import Callable
from dataclasses import dataclass
from typing import NoReturn
from urllib.parse import quote

from check_push_compliance import FailClosedError
from github_rest import GitHubApiError, get_json

NIGHT_RED_LABEL = "prerelease:night-red"
MAIN_RED_LABEL = "prerelease:main-red"
PROFILE_PATH = ".github/prerelease.json"
NIGHT_EVENTS = ("schedule", "workflow_dispatch")
RUNS_PER_PAGE = 100
# #4481: paginas que se recorren como mucho al buscar la nocturna mas reciente.
MAX_RUNS_PAGES = 20
ISSUES_PER_PAGE = 100
HTTP_NOT_FOUND = 404
MIN_SCHEMA_VERSION = 1
SUCCESS = "success"


@dataclass(frozen=True)
class Target:
    """Lo que el gate necesita saber del PR y de la nocturna."""

    repo: str
    pr: int
    nightly_workflow: str
    label: str = NIGHT_RED_LABEL
    dispatch_marker: str | None = None
    main_red_label: str = MAIN_RED_LABEL
    night_red_enabled: bool = True
    main_red_enabled: bool = True
    night_actor: str | None = None
    schedule_counts: bool = True


class GitHubReader:
    """Lector de producción: solo GET por la API REST."""

    def default_branch(self, repo):
        return get_json(f"repos/{repo}")["default_branch"]

    def contents(self, repo, path, ref):
        return get_json(f"repos/{repo}/contents/{path}?ref={quote(ref, safe='')}")

    def workflow_runs(self, repo, workflow, branch, event, page=1):
        """Ejecuciones del workflow nocturno, en la pagina `page`.

        Sin filtro de estado en la consulta: el de la API puede esconder una
        ejecucion completada (la relanzada del 19-11-04:07Z de APAP_WEB no
        aparecia con `status=completed` aunque su estado fuera «completed»,
        #4481). El estado se filtra aqui, leyendo cada ejecucion.
        """
        return get_json(
            f"repos/{repo}/actions/workflows/{quote(workflow, safe='')}/runs"
            f"?branch={quote(branch, safe='')}&event={quote(event, safe='')}"
            f"&per_page={RUNS_PER_PAGE}&page={page}")

    def open_issues(self, repo, label):
        return get_json(
            f"repos/{repo}/issues?labels={quote(label, safe='')}"
            f"&state=open&per_page={ISSUES_PER_PAGE}"
        )


def redispatch_command(target, branch):
    """Comando oficial para volver a lanzar la nocturna en la rama por defecto."""
    return f"gh workflow run {target.nightly_workflow} --repo {target.repo} --ref {branch}"


def unblock_hint(target, branch) -> str:
    """Comando de relanzamiento y la condición para que cuente (coherente con el marcador, #1702)."""
    command = f"`{redispatch_command(target, branch)}`"
    if target.dispatch_marker is None:
        if not target.schedule_counts:
            return (f"{command} (ningún dispatch cuenta: sin --dispatch-marker y con la "
                    f"ejecución programada desactivada no hay noche)")
        return (f"{command} (un dispatch sin --dispatch-marker no cuenta: solo cuenta la "
                f"ejecución programada)")
    if target.night_actor is not None:
        return (f"{command} (cuenta solo si su run-name contiene «{target.dispatch_marker}» "
                f"y su actor es «{target.night_actor}»)")
    return (f"{command} (cuenta solo si su run-name contiene «{target.dispatch_marker}»)")


def _hold(message: str) -> NoReturn:
    """Retiene el merge (exit 2): el mensaje ya incluye el desbloqueo."""
    raise FailClosedError(message)


def _hold_with_unblock(target, branch, reason) -> NoReturn:
    message = (f"no se puede leer el estado de la nocturna ({reason}); el merge falla "
               f"cerrado. Desbloqueo: {unblock_hint(target, branch)}")
    _hold(message)


def _read(call, what, target, branch):
    """Lee con `call`; un fallo de GitHub retiene con el comando de desbloqueo."""
    try:
        return call()
    except GitHubApiError as exc:
        _hold_with_unblock(target, branch, f"{what}: {exc}")


def _decode_profile(document, target, branch) -> bool:
    """Valida lo que el gate necesita del perfil y devuelve `enabled`."""
    try:
        raw = base64.b64decode(document["content"]).decode("utf-8-sig")
        declaration = json.loads(raw)
    except (KeyError, TypeError, ValueError, binascii.Error) as exc:
        _hold_with_unblock(target, branch, f"{PROFILE_PATH} no se puede leer: {exc}")
    if not isinstance(declaration, dict) or not isinstance(declaration.get("enabled"), bool):
        _hold_with_unblock(target, branch, f"{PROFILE_PATH}: `enabled` debe ser booleano")
    version = declaration.get("schema_version", MIN_SCHEMA_VERSION)
    if isinstance(version, bool) or not isinstance(version, int) or version < MIN_SCHEMA_VERSION:
        _hold_with_unblock(target, branch, f"{PROFILE_PATH}: `schema_version` no válido")
    return declaration["enabled"]


def profile_enabled(reader, target, branch) -> bool:
    """True si el perfil está activo en la rama por defecto. Ausente (404) es perfil apagado."""
    try:
        document = reader.contents(target.repo, PROFILE_PATH, branch)
    except GitHubApiError as exc:
        if exc.status == HTTP_NOT_FOUND:
            return False
        _hold_with_unblock(target, branch, f"{PROFILE_PATH}: {exc}")
    return _decode_profile(document, target, branch)


def _actor_login(run) -> str | None:
    """Login del `triggering_actor` del run (objeto `{login}` o texto); None si no se puede leer."""
    actor = run.get("triggering_actor")
    login = actor.get("login") if isinstance(actor, dict) else actor
    return login if isinstance(login, str) and login else None


def _same_actor(expected: str, run) -> bool:
    """True si el `triggering_actor` del run es exactamente `expected` (login completo, sin mayúsculas)."""
    login = _actor_login(run)
    # (#1805 A) un login no tiene espacios: un valor con espacios alrededor se normaliza.
    return login is not None and login.casefold() == expected.strip().casefold()


def _unreadable_actor_hold(target, branch, event, run) -> None:
    """#1728 (verificacion): con --night-actor, un dispatch con marcador cuyo actor no se lee retiene.

    Descartarlo en silencio dejaria pasar una noche roja; contarlo sin saber el actor
    seria inventar quien la lanzo. Fail closed: se retiene con el desbloqueo.
    """
    # (#1805 B) un run verde sin actor legible no puede esconder una noche roja: no retiene.
    if (event == "workflow_dispatch" and target.night_actor is not None
            and target.dispatch_marker in str(run.get("display_title") or "")
            and _actor_login(run) is None and run.get("conclusion") != "success"):
        _hold_with_unblock(target, branch, f"el actor de la ejecución {run.get('html_url') or 'sin URL'} "
                           "no se puede leer (triggering_actor): no se sabe si cuenta como la noche")


def _counts(target, event, run) -> bool:
    """Si la ejecución cuenta como la noche (#1702, #1728).

    Un `schedule` cuenta según `schedule_counts`; un `workflow_dispatch` solo con el marcador
    en su título y, si hay `night_actor`, lanzado por ese actor exacto.
    """
    if event == "schedule":
        return target.schedule_counts
    if target.dispatch_marker not in str(run.get("display_title") or ""):
        return False
    return target.night_actor is None or _same_actor(target.night_actor, run)


def _runs_page(reader, target, branch, event, page):
    """(ejecuciones, total) de una pagina del listado nocturno.

    El total es None si la API no lo informa; el estado de cada ejecucion se
    filtra aqui, no en la consulta (#4481).
    """
    try:
        data = reader.workflow_runs(target.repo, target.nightly_workflow, branch, event, page)
    except GitHubApiError as exc:
        if exc.status == HTTP_NOT_FOUND:
            _hold(f"el workflow nocturno «{target.nightly_workflow}» no existe en {target.repo} "
                  "(404): indique el suyo con --nightly-workflow")
        _hold_with_unblock(target, branch, f"ejecuciones de {target.nightly_workflow}: {exc}")
    runs = data.get("workflow_runs") if isinstance(data, dict) else None
    if not isinstance(runs, list):
        _hold_with_unblock(target, branch, "la respuesta de ejecuciones no es una lista")
    count = data.get("total_count") if isinstance(data, dict) else None
    return runs, (count if isinstance(count, int) and not isinstance(count, bool) else None)


def _counting_run(target, branch, event, run):
    """(created_at, ejecucion) si la ejecucion esta completada y cuenta; None si no."""
    if not (isinstance(run, dict) and run.get("event") == event
            and run.get("status") == "completed"):
        return None
    _unreadable_actor_hold(target, branch, event, run)  # #1805 B: el hold va antes del conteo
    if not _counts(target, event, run):
        return None
    return str(run.get("created_at") or ""), run


def _last_page(runs, seen, total):
    """True si no hace falta pedir otra pagina del listado."""
    if not runs:
        return True
    if total is not None:
        return seen >= total
    return len(runs) < RUNS_PER_PAGE


def _newest_completed(reader, target, branch, event):
    """(created_at, ejecucion) de la mas reciente completada que cuenta; None si no hay.

    Se recorren las paginas que hagan falta y se compara por `created_at`: la API
    no garantiza el orden del listado, y una ejecucion mas reciente puede quedar
    en una pagina posterior (#4481).
    """
    if event == "workflow_dispatch" and target.dispatch_marker is None:
        return None
    best = None
    seen = 0
    total = None
    for page in range(1, MAX_RUNS_PAGES + 1):
        runs, count = _runs_page(reader, target, branch, event, page)
        if count is not None:
            total = count
        for run in runs:
            candidate = _counting_run(target, branch, event, run)
            if candidate is not None and (best is None or candidate[0] > best[0]):
                best = candidate
        seen += len(runs)
        if _last_page(runs, seen, total):
            break
    return best


def latest_completed_night(reader, target, branch):
    """(conclusión, URL) de la ejecución completada más reciente de cualquier evento nocturno.

    Se pregunta por evento y se recorren las páginas: una página sin filtro podría
    esconder la nocturna tras muchas ejecuciones de push, y entre las que cuentan
    gana la más reciente por `created_at` (#4481).
    """
    # #1728: sin schedule_counts no se pregunta por `schedule` (la API ni se consulta).
    events = [event for event in NIGHT_EVENTS if event != "schedule" or target.schedule_counts]
    rows = [row for row in (_newest_completed(reader, target, branch, event)
                            for event in events) if row is not None]
    if not rows:
        return None
    run = max(rows, key=lambda row: row[0])[1]
    return str(run.get("conclusion") or "sin conclusión"), run.get("html_url") or "sin URL"


def red_issue_numbers(reader, target, branch) -> list[int]:
    """Números de las issues abiertas con la etiqueta de rojo (sin pull requests)."""
    items = _read(lambda: reader.open_issues(target.repo, target.label),
                  f"issues con la etiqueta {target.label}", target, branch)
    if not isinstance(items, list):
        _hold_with_unblock(target, branch, f"el listado de issues {target.label} no es una lista")
    return sorted(
        item["number"] for item in items
        if isinstance(item, dict) and "pull_request" not in item and isinstance(item.get("number"), int)
    )


def _default_branch(reader, target) -> str:
    branch = _read(lambda: reader.default_branch(target.repo), "la rama por defecto",
                   target, "main")
    if not isinstance(branch, str) or not branch:
        _hold_with_unblock(target, "main", "el repo no informa su rama por defecto")
    return branch


def main_red_issue_numbers(reader, target) -> list[int]:
    """Números de las issues abiertas con la etiqueta de main en rojo (sin pull requests).

    Un fallo de lectura retiene (exit 2); el desbloqueo es relanzar el merge cuando la API responda.
    """
    try:
        items = reader.open_issues(target.repo, target.main_red_label)
    except GitHubApiError as exc:
        reason = f"no se pueden leer las issues {target.main_red_label} ({exc})"
        _hold(f"{reason}; falla cerrado. Vuelva a lanzar el merge cuando GitHub responda")
    if not isinstance(items, list):
        reason = f"el listado de issues {target.main_red_label} no es una lista"
        _hold(f"{reason}; falla cerrado. Vuelva a lanzar el merge cuando GitHub responda")
    return sorted(
        item["number"] for item in items
        if isinstance(item, dict) and "pull_request" not in item and isinstance(item.get("number"), int)
    )


def _night_findings(target, reader, branch, profile, linked_refs) -> list[str]:
    """Hallazgos de la señal nocturna (#1627); lista vacía = pasa."""
    issues = red_issue_numbers(reader, target, branch)
    if not issues:
        return []
    night = latest_completed_night(reader, target, branch)
    if night is None:
        if profile:
            _hold_with_unblock(target, branch, f"no hay ejecución completada de {target.nightly_workflow}")
        return []
    conclusion, url = night
    if conclusion == SUCCESS:
        return []
    repo = target.repo.lower()
    if any(name.lower() == repo and number in issues for name, number in linked_refs()):
        return []
    listing = ", ".join(f"#{number}" for number in issues)
    message = (
        f"parada de línea: la ejecución nocturna de {target.nightly_workflow} en {branch} "
        f"terminó «{conclusion}» ({url}). El PR #{target.pr} no enlaza ninguna issue abierta "
        f"por ese rojo (etiqueta {target.label}: {listing}) del repositorio {target.repo}. "
        f"Arregle el rojo antes de fusionar. Desbloqueo: {unblock_hint(target, branch)}"
    )
    return [message]


def _main_red_findings(target, reader, linked_refs) -> list[str]:
    """Hallazgos de la señal main-red (#1708); lista vacía = pasa. Solo se mira el enlace si hay rojo."""
    numbers = main_red_issue_numbers(reader, target)
    if not numbers:
        return []
    repo = target.repo.lower()
    if any(name.lower() == repo and number in numbers for name, number in linked_refs()):
        return []
    listing = ", ".join(f"#{number}" for number in numbers)
    message = (
        f"parada de línea: main está en rojo tras un merge: hay issues abiertas con la etiqueta "
        f"{target.main_red_label} ({listing}) del repositorio {target.repo}, y el PR #{target.pr} "
        f"no enlaza ninguna. Desbloqueo: arregle main en el PR que enlaza #{numbers[0]}; "
        f"el siguiente run verde de main la cierra."
    )
    return [message]


def evaluate(target: Target, reader, linked_refs: Callable[[], list[tuple[str, int]]]) -> list[str]:
    """Hallazgos del gate para el PR; lista vacía = pasa.

    Dos señales, ambas evaluadas (#1627, #1708): la nocturna y la de main en rojo.
    `linked_refs` devuelve pares (repositorio, número) de las issues que el PR enlaza; se
    llama solo cuando alguna señal está en rojo.

    Una señal apagada por el consumer (#1784) no se consulta ni bloquea: su etiqueta no se
    lee. La rama apagada se salta entera, con la lectura que solo ella necesitaba.
    """
    findings: list[str] = []
    if target.night_red_enabled:
        branch = _default_branch(reader, target)
        profile = profile_enabled(reader, target, branch)
        findings += _night_findings(target, reader, branch, profile, linked_refs)
    if target.main_red_enabled:
        findings += _main_red_findings(target, reader, linked_refs)
    return findings
