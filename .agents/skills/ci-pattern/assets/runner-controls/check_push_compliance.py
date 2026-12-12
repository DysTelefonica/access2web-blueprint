#!/usr/bin/env python3
# ci-pattern asset — post-push compliance detective (DysTelefonica/team-skills#303)
"""Detective post-push: audita cada push a una rama protegida por contrato.

El contrato declara `protected_branches` y `required_checks`; para cada
commit del evento `push` la API debe mostrar un PR mergeado y los checks
requeridos en verde sobre la cabeza de ese PR. Con la clave opt-in
`governed_path` el detective exige además que el merge haya llegado por
el camino gobernado (#909): el fusionador en la lista de actores o la
firma del commit de merge. Con `governed_path.propagation_branches` (#1873)
se declara además la TERCERA ruta: la PR que la ronda de propagacion
fusiona, cuya cabeza es una rama de bot declarada y cuya base es una rama
protegida por el contrato. Una violación abre una issue
de incidente con la evidencia (SHA, autor, checks) y sale con 1; un push
conforme sale con 0. Entorno insalvable falla cerrado con 2 (HR-3): nunca
verde sin medición. Runner-enforced (HR-34): sin protección de rama este
detective es el control que actúa y deja evidencia.

Ventana de settle (#1019): un push llega segundos después del merge y el check
requerido suele ser el rollup final de un DAG, así que la API todavía no lo ha
publicado. `missing` y `pending` son el CI en marcha, no un incumplimiento: se
espera `--poll-seconds` hasta `--wait-seconds` (por defecto 900 s). El workflow
del consumer debe declarar `timeout-minutes` mayor que `--wait-seconds`; si el
techo se agota sin veredicto, el estado es indeterminado y falla cerrado sin
abrir incidente.
"""
# #1019: las anotaciones se difieren. `settled_verdict` anota `push: PushAudit`
# y se define antes que la clase: con evaluacion eager (Python < 3.14, el que
# corre el CI) eso es un NameError al importar, y como check_governed_merge
# importa este modulo, tumbaba tambien la suite del gate pre-merge.
from __future__ import annotations

import argparse
import json
import re
import sys
import time
from dataclasses import dataclass
from pathlib import Path
from typing import NoReturn
from urllib.parse import urlencode

from github_rest import MAX_PAGES, GitHubApiError, call, get_json

# #1755: la HR y la ruta del gate; cada mensaje de error o hallazgo las cita.
GATE_HR = "HR-34"
GATE_RUTA = "assets/runner-controls/check_push_compliance.py"


def _cita(mensaje):
    """#1755: antepone la HR y la ruta del gate a un mensaje de error o hallazgo."""
    prefijo = f"[{GATE_HR} {GATE_RUTA}]"
    texto = str(mensaje)
    return texto if texto.startswith(prefijo) else f"{prefijo} {texto}"


SHA_RE = re.compile(r"^[0-9a-f]{40}$")

# #1873 v2 (coord 20261204T143954Z-11168): la ruta 3 de #1927 solo vale si el PR trae exclusivamente
# payload del catálogo (classify_propagation) y ninguno de sus ficheros (ni por `filename` ni por
# `previous_filename`) cae bajo los assets del propio detective. Eso lo mide esta función.
PR_FILES_PER_PAGE = 100
DETECTIVE_ASSETS = ".agents/skills/ci-pattern/assets/"


def _is_detective_asset(path: object) -> bool:
    """¿La ruta cae bajo los assets del detective? (seguimiento de #1873).

    Normaliza antes de comparar: separadores, `./`, `..` y barras dobles, y no distingue mayúsculas.
    Cuenta también la ruta exacta sin barra final (el propio directorio)."""
    if not isinstance(path, str):
        return False
    parts: list[str] = []
    for seg in path.replace("\\", "/").split("/"):
        if seg in ("", "."):
            continue
        if seg == "..":
            if parts:
                parts.pop()
            continue
        parts.append(seg)
    normal = "/".join(parts).casefold()
    prefix = DETECTIVE_ASSETS.rstrip("/").casefold()
    return normal == prefix or normal.startswith(prefix + "/")

# #1019: un check que la API aun no ha publicado, o que aun no ha terminado, no
# es un incumplimiento: es el CI en marcha. Son los mismos dos veredictos que el
# gate pre-merge marca como esperables (`check_governed_merge.WAITABLE`).
WAITABLE = (": missing", ": pending")
# Fase 0, 0.4: el maximo de la API; las paginas se siguen hasta total_count.
CHECK_RUNS_PER_PAGE = 100
# El check requerido suele ser el rollup final de un DAG: en APAP_WEB tardo hasta
# 13 min desde el merge (#1019). El techo cubre esa observacion; el workflow del
# consumer debe declarar `timeout-minutes` mayor que el (ver SKILL.md).
DEFAULT_WAIT, DEFAULT_POLL = 900.0, 30.0


class FailClosedError(Exception):
    """A condition the detective refuses to interpret; maps to exit 2."""


def fail(message: str, cause: BaseException | None = None) -> NoReturn:
    """Eleva la condición de fallo cerrado; el mensaje lo fija quien la detecta."""
    raise FailClosedError(message) from cause


def load_json(path: str, what: str) -> object:
    try:
        return json.loads(Path(path).read_text(encoding="utf-8"))
    except OSError as exc:
        fail(f"unreadable {what} '{path}': {exc}", exc)
    except json.JSONDecodeError as exc:
        fail(f"{what} '{path}' is not valid JSON: {exc}", exc)


def gh_json(path: str) -> object:
    try:
        return get_json(path)
    except GitHubApiError as exc:
        fail(f"GitHub API {path} failed (fail closed): {exc}", exc)


def gh_open_incident(repo: str, title: str, body: str, labels: list[str] | None = None) -> str:
    # Sin reintento del POST (#1592): el POST crea la issue; repetido tras un 5xx que sí se aplicó,
    # abriría dos incidentes. #1932 (revisión): la API IGNORA `labels` sin error si el token no puede
    # ponerlas, así que se leen las labels de la respuesta. Si falta alguna, se pide
    # POST /issues/{n}/labels. Si eso también falla, sale 2 nombrando la URL del incidente sin prioridad.
    wanted = labels or [DEFAULT_INCIDENT_LABEL]
    try:
        text, _ = call("POST", f"repos/{repo}/issues", {"title": title, "body": body, "labels": wanted})
    except GitHubApiError as exc:
        fail(f"the incident issue could not be opened (fail closed): {exc}", exc)
    try:
        data = json.loads(text)
    except json.JSONDecodeError as exc:
        fail(f"the incident issue response is not valid JSON: {exc}", exc)
    url = data.get("html_url") if isinstance(data, dict) else None
    if not isinstance(url, str) or not url:
        fail("the incident issue response carries no html_url")
    number = data.get("number")
    applied = {item.get("name") for item in data.get("labels") or [] if isinstance(item, dict)}
    missing = [name for name in wanted if name not in applied]
    if not missing:
        return url
    if not isinstance(number, int):
        fail(f"incidente {url} abierto sin prioridad ({', '.join(missing)}): no hay número para etiquetarlo")
    try:
        call("POST", f"repos/{repo}/issues/{number}/labels", {"labels": missing})
    except GitHubApiError as exc:
        fail(f"incidente {url} abierto sin prioridad ({', '.join(missing)}): la etiqueta no se pudo "
             f"añadir, fallo cerrado: {exc}", exc)
    return url


def audit_identity(event: dict) -> tuple[str, str]:
    """OWNER/REPO y rama del evento; un evento sin forma es duda (HR-3)."""
    if not isinstance(event.get("ref"), str) or not event["ref"].startswith("refs/heads/"):
        fail("event has no 'refs/heads/' ref to audit")
    repo = event.get("repository")
    if not isinstance(repo, dict) or not isinstance(repo.get("full_name"), str) \
            or repo["full_name"].count("/") != 1:
        fail("event has no OWNER/REPO 'repository.full_name'")
    return repo["full_name"], event["ref"][len("refs/heads/"):]


def push_range(event: dict) -> tuple[str, str]:
    """#933: rango `before...after` de un push o de un `workflow_dispatch` (en `inputs`).

    Un dispatch no trae `before`/`after` de nivel superior: el lanzador los declara en
    `inputs`. Sin ellos el rango no es auditable y el detective falla cerrado (HR-3).
    """
    source = event.get("inputs", event)
    if not isinstance(source, dict):
        fail("workflow_dispatch 'inputs' must be an object carrying 'before' and 'after'")
    before, after = source.get("before"), source.get("after")
    if not isinstance(before, str) or not SHA_RE.match(before) \
            or not isinstance(after, str) or not SHA_RE.match(after):
        fail("event 'before'/'after' are not 40-char commit ids")
    return before, after


def audit_event(event: dict) -> tuple[str, list[dict]]:
    repo_name, _ = audit_identity(event)
    before, after = push_range(event)
    if before == "0" * 40:
        fail("before of zeros (new branch): the pushed range is not auditable")
    if event.get("deleted") is True:
        return repo_name, []  # el borrado lo trata el control de force-push
    if "inputs" in event:
        # #933: un dispatch no trae la lista de commits; audit() la completa con compare_commits.
        return repo_name, [{"id": after}]
    commits = event.get("commits")
    if not isinstance(commits, list):
        fail("event has no 'commits' list to audit")
    head = event.get("head_commit")
    if isinstance(head, dict) and isinstance(head.get("id"), str) and all(
            c.get("id") != head["id"] for c in commits if isinstance(c, dict)):
        commits = commits + [head]
    if not commits:
        fail("empty pushed range: no commits to audit")
    audited: list[dict] = []
    for commit in commits:
        if not isinstance(commit, dict) or not isinstance(commit.get("id"), str) \
                or not SHA_RE.match(commit["id"]):
            fail("a pushed commit carries no 40-char id")
        if all(c["id"] != commit["id"] for c in audited):
            audited.append(commit)
    return repo_name, audited


def protected_branches(contract: dict, default_branch: object) -> list[str]:
    declared = contract.get("protected_branches")
    if declared is None:
        return [default_branch] if isinstance(default_branch, str) and default_branch else []
    if not isinstance(declared, list) or not declared or any(
            not isinstance(name, str) or not name for name in declared):
        fail("contract 'protected_branches' must be a non-empty list of branch names")
    return declared


def required_checks(contract: dict) -> list[str]:
    entries = contract.get("required_checks", [])
    if not isinstance(entries, list):
        fail("contract 'required_checks' must be a list")
    names: list[str] = []
    for entry in entries:
        if not isinstance(entry, dict) or not isinstance(entry.get("name"), str) \
                or not entry["name"]:
            fail("every contract required check needs a non-empty 'name'")
        if entry["name"] not in names:
            names.append(entry["name"])
    return names


def tracker_branch(contract: dict) -> str | None:
    """#333 (regla 7): con `tracker_branch` declarado, lo que llega a una rama
    protegida tiene que venir del PR del tracker (modelo «rama de feature con PR
    tracker en borrador»). Sin declaración el control no cambia: una cadena
    apilada hacia main no necesita tracker, y exigirlo sin declararlo
    inventaria una regla que el contrato no pide."""
    value = contract.get("tracker_branch")
    if value is None:
        return None
    if not isinstance(value, str) or not value.strip():
        fail("contract 'tracker_branch' must be a non-empty string")
    return value.strip()


def governed_path_config(contract: dict, protected: list[str] | None = None) -> dict | None:
    """Clave opt-in `governed_path` del contrato del host (#909).

    Sin declaración (o con `enabled: false`) el detective no cambia: un
    repo que no declara el camino gobernado no paga un control que no
    pidió. Con `enabled: true`, un PR mergeado en una rama protegida
    cumple si su FUSIONADOR está en `actors` o si el commit de merge
    habla la firma gobernada; si no, es una violación. Un contrato
    inservible falla cerrado (HR-3): duda, nunca verde.

    Las dos rutas no valen lo mismo: la del actor es la FUERTE (la
    plataforma firma `merged_by` y nadie lo edita desde la interfaz) y la
    del mensaje es la DEBIL (quien mergea por la web puede escribir el
    título del commit de merge y hacer pasar su merge por gobernado). Este
    control detecta un bypass ACCIDENTAL, no uno deliberado: quien quiera
    engañarlo tiene la ruta débil a mano. Para que el camino gobernado sea
    el único con valor, declara en `actors` los fusionadores legítimos y
    lee `merge_marker` como corroboración, no como prueba.

    `propagation_branches` (#1873) declara la lista de ramas de bot cuya
    PR llega a una rama protegida por la RONDA de propagacion: es una
    tercera ruta, y solo relaja el camino gobernado, no el resto del
    detective (los checks exigidos se siguen midiendo igual). Sin la
    clave, o con la lista vacía, el detective se comporta como antes."""
    cfg = contract.get("governed_path")
    if cfg is None:
        return None
    if not isinstance(cfg, dict):
        fail("contract 'governed_path' must be an object")
    enabled = cfg.get("enabled", False)
    if not isinstance(enabled, bool):
        fail("contract 'governed_path.enabled' must be a boolean")
    if not enabled:
        return None
    actors = cfg.get("actors")
    if not isinstance(actors, list) or not actors or any(
            not isinstance(actor, str) or not actor.strip() for actor in actors):
        fail("contract 'governed_path.actors' must be a non-empty list of non-empty strings")
    marker_source = cfg.get("merge_marker", r"^Merge PR #\d+ \(governed merge\)$")
    if not isinstance(marker_source, str):
        fail("contract 'governed_path.merge_marker' must be a string")
    try:
        marker = re.compile(marker_source)
    except re.error as exc:
        fail(f"contract 'governed_path.merge_marker' is not a valid regex: {exc}", exc)
    propagation = cfg.get("propagation_branches", [])
    if not isinstance(propagation, list) or any(
            not isinstance(branch, str) or not branch.strip() for branch in propagation):
        fail("contract 'governed_path.propagation_branches' must be a list of non-empty strings")
    return {"actors": list(actors), "marker": marker,
            "propagation_branches": [branch.strip() for branch in propagation],
            "protected_branches": list(protected or [])}


def propagation_path(cfg: dict, pull: dict, repo: str) -> bool:
    """¿Esta PR llega por la ronda de propagacion? (#1873)

    La ronda de propagacion es quien fusiona su PR (fusion inmediata si la
    base no exige checks; `--auto` si los exige), y lo firma la cuenta con la
    que corre la ronda: ni el actor declarado ni la firma del commit de
    merge. Sin esta ruta, cada ronda abria un incidente en el consumer
    (cadete#1398 y cadete#1410).

    Son DOS condiciones y hacen falta las dos:
    - la CABEZA de la PR es una rama de bot declarada en el contrato;
    - la BASE de la PR es una rama protegida por el contrato.

    La rama de la cabeza tiene que estar en el MISMO repositorio que el push:
    un fork con una rama de ese nombre no es la propagacion.

    El ACTOR no es una condicion: la ronda corre con la cuenta del
    administrador de la sesion, que fusiona otras cosas; exigirlo no cerraria
    ninguna puerta y abriria otra. Lo que se exige es la rama que declara el
    contrato.

    Lo que no se puede resolver NO vale: falta la cabeza, la base o el commit
    de merge, la respuesta es NO. La duda no es un verde (HR-3).
    """
    branches = cfg.get("propagation_branches") or []
    if not branches:
        return False
    head = pull.get("head")
    base = pull.get("base")
    if not isinstance(head, dict) or not isinstance(base, dict):
        return False
    head_ref = head.get("ref")
    base_ref = base.get("ref")
    if not isinstance(head_ref, str) or head_ref not in branches:
        return False
    if not isinstance(base_ref, str) or base_ref not in cfg["protected_branches"]:
        return False
    head_repo = head.get("repo")
    head_repo_name = head_repo.get("full_name") if isinstance(head_repo, dict) else None
    if head_repo_name != repo:
        return False
    sha = pull.get("merge_commit_sha")
    return isinstance(sha, str) and bool(SHA_RE.match(sha))


def pull_files(repo: str, number: object, cap: int) -> list[dict]:
    """Todas las páginas de los ficheros del PR, página a página (#1873 v2).

    La API trunca la lista en `cap` ficheros: llegar a ese techo, agotar las páginas sin una corta,
    o una página con otra forma, deja el PR sin verificar y falla cerrado (exit 2, HR-3)."""
    files: list[dict] = []
    for page in range(1, cap // PR_FILES_PER_PAGE + 1):
        data = gh_json(f"repos/{repo}/pulls/{number}/files?per_page={PR_FILES_PER_PAGE}&page={page}")
        if not isinstance(data, list) or any(
                not isinstance(item, dict) or not isinstance(item.get("filename"), str)
                or not isinstance(item.get("status"), str) for item in data):
            fail(f"PR #{number} file list (page {page}) is not the API shape")
        files += data
        if len(data) < PR_FILES_PER_PAGE:
            return files
    fail(f"PR #{number} lists {cap} files or more: the API truncates and the payload cannot be verified")


def round_payload_problem(repo: str, pull: dict) -> str | None:
    """None si el PR es solo payload y no toca los assets del detective; si no, el motivo (#1873 v2).

    Lee la lista completa y falla cerrado si no se puede leer. El motivo se nombra en el incidente."""
    number = pull.get("number")
    sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "propagation-scope"))
    try:
        import classify_propagation as scope
    except ImportError as exc:
        fail(f"PR #{number}: the payload classifier is not vendored next to this asset: {exc}", exc)
    files = pull_files(repo, number, scope.MAX_FILES)
    if not files:
        return "its file list is empty"
    exact = (*scope.EXACT_ALWAYS, "AGENTS.md")
    for item in files:
        paths = [item.get("filename"), item.get("previous_filename")]
        if any(_is_detective_asset(path) for path in paths):
            return f"it touches the detective assets ({item.get('filename')})"
        if not scope.is_payload_file(item, exact):
            return f"it carries a file outside the payload ({item.get('filename')})"
    return None


def check_governed_path(cfg: dict, pull: dict, repo: str) -> list[str]:
    """Verificar que el merge llegó por el camino gobernado.

    El fusionador se lee del DETALLE del PR (`GET /repos/{repo}/pulls/{n}`
    -> `merged_by`): la lista de PRs de un commit trae `user.login`, que
    es el AUTOR del PR, no quien lo fusionó. La ruta del actor se resuelve
    antes que la del mensaje: cuando el fusionador está en la lista, no
    se hace la llamada extra al commit de merge.

    Antes que las dos, la TERCERA ruta (#1873): la PR de la ronda de
    propagacion, que no cumple ninguna de las otras dos porque la firma su
    merge la cuenta de la ronda y su actor no es el del camino gobernado."""
    number = pull.get("number")
    if propagation_path(cfg, pull, repo):
        # ruta 3 (#1927), endurecida (#1873 v2): además, todo el payload y nada de los assets del detective.
        problem = round_payload_problem(repo, pull)
        if problem is None:
            return []  # ruta 3: la ronda de propagacion
        return [f"PR #{number} comes from a propagation branch but {problem}: "
                "the merge is outside the governed path (#1873 v2, HR-94)"]
    merged_by = pull.get("merged_by")
    login = merged_by.get("login") if isinstance(merged_by, dict) else None
    actors = cfg["actors"]
    if isinstance(login, str) and login in actors:
        return []  # ruta 1: el fusionador está en la lista de actores
    sha = pull.get("merge_commit_sha")
    if not isinstance(sha, str) or not SHA_RE.match(sha):
        return [f"PR #{number} merged by '{login or 'unknown'}' is outside the governed path "
                f"(actors: {', '.join(actors)}) and carries no merge commit to read the marker"]
    commit = gh_json(f"repos/{repo}/commits/{sha}")
    message = ""
    if isinstance(commit, dict) and isinstance(commit.get("commit"), dict):
        raw = commit["commit"].get("message")
        message = raw if isinstance(raw, str) else ""
    first_line = message.split("\n", 1)[0]
    if cfg["marker"].match(first_line):
        return []  # ruta 2: el commit de merge habla el idioma gobernado
    return [f"PR #{number} merged by '{login or 'unknown'}' is outside the governed path "
            f"(actors: {', '.join(actors)}; merge commit first line: "
            f"'{first_line or '<empty>'}')"]


def check_tree_integrity(repo: str, detail: dict, commit_sha: str) -> list[str]:
    """Invariante de integridad de arbol (#426 safe-merge, #928).

    Se comprueba solo si `commit_sha` es el `merge_commit_sha` del PR y la base
    en el momento del merge (primer padre de ese commit) es ancestro del head,
    es decir, `compare base...head` sale `ahead` o `identical`. En ese caso el
    arbol del commit de merge debe ser el arbol del head revieweado.

    No se comprueba en estos casos (no son violaciones):
    - commits intermedios de la PR: su arbol nunca es el del head;
    - main avanzo desde la ultima actualizacion de la rama: el compare sale
      `diverged` o `behind` y el arbol del merge difiere legitimamente del head;
    - rebase-merge (LIMITACION CONOCIDA): `merge_commit_sha` es el ultimo commit
      rebasado y su primer padre es el rebasado anterior, no la base. El compare
      sale `diverged` y el chequeo no aplica, aunque haya drift. Queda fijado por
      `test_limitation_rebase_merge_drift_is_not_detected`.

    Datos ausentes o de forma inesperada no bloquean (fall-open), como antes.
    """
    head_sha = detail["head"]["sha"]
    if commit_sha != detail.get("merge_commit_sha"):
        return []
    merge = gh_json(f"repos/{repo}/commits/{commit_sha}")
    base = _first_parent(merge)
    if base is None:
        return []
    comparison = gh_json(f"repos/{repo}/compare/{base}...{head_sha}")
    if not isinstance(comparison, dict) or comparison.get("status") not in ("ahead", "identical"):
        return []
    merge_tree = commit_tree_sha(merge)
    head_tree = commit_tree_sha(gh_json(f"repos/{repo}/commits/{head_sha}"))
    if merge_tree is None or head_tree is None or merge_tree == head_tree:
        return []
    return [
        f"arbol de PR #{head_tree[:12]} vs merge {commit_sha[:7]}: difieren en el arbol; "
        "esto indica que el arbol mergeado no es identico al arbol revieweado. "
        "Verifique que se uso safe-merge (#426)."
    ]


def _first_parent(commit: object) -> str | None:
    """Primer padre de un commit de la API (la base en un merge commit)."""
    parents = commit.get("parents") if isinstance(commit, dict) else None
    if not isinstance(parents, list) or not parents or not isinstance(parents[0], dict):
        return None
    sha = parents[0].get("sha")
    return sha if isinstance(sha, str) and SHA_RE.match(sha) else None


def commit_tree_sha(commit: object) -> str | None:
    """Arbol de un commit de la API: la forma real es commit.tree.sha (#928).

    Lector COMPARTIDO (#1265): lo usan el detective post-push
    (``check_tree_integrity``) y el merge gobernado
    (``check_governed_merge``), para que no haya dos implementaciones de «el
    arbol de un commit». ``None`` cuando la forma no vale: el que llama decide
    si eso es duda (el detective falla abierto) o fallo cerrado (el veredicto
    del merge, que nunca informa de una coincidencia que no ha medido).
    """
    tree = ((commit.get("commit") or {}).get("tree") or {}).get("sha") if isinstance(commit, dict) else None
    return tree if isinstance(tree, str) and SHA_RE.match(tree) else None


def fetch_check_runs(repo: str, pr_number: object, head_sha: str) -> list:
    """Todas las check-runs (filter=latest) del commit, pagina a pagina.

    Lector COMPARTIDO del veredicto (fase 0, 0.4): antes se leia solo la
    primera pagina (per_page=100), y en un commit con mas check-runs el
    requerido podia quedar fuera y salir `missing`. La API legada de commit
    statuses se ignora a proposito (#326). Una forma inesperada falla cerrado.
    """
    runs: list = []
    for page in range(1, MAX_PAGES + 1):
        data = gh_json(f"repos/{repo}/commits/{head_sha}/check-runs"
                       f"?filter=latest&per_page={CHECK_RUNS_PER_PAGE}&page={page}")
        if not isinstance(data, dict) or not isinstance(data.get("check_runs"), list):
            fail(f"check-runs for PR #{pr_number} is not the API object shape")
        runs += data["check_runs"]
        total = data.get("total_count")
        if len(data["check_runs"]) < CHECK_RUNS_PER_PAGE or (isinstance(total, int) and len(runs) >= total):
            return runs
    fail(f"check-runs for PR #{pr_number} exceed {MAX_PAGES} pages; refusing to continue")


def check_verdict(repo: str, pr_number: object, head_sha: str, required: list[str],
                  runs: list | None = None) -> list[str]:
    # Un check requerido ausente se reporta missing y bloquea: el sesgo es a
    # FALSO POSITIVO, nunca a falso verde (#326). `runs` deja al que llama
    # reutilizar la lectura que ya hizo.
    if runs is None:
        runs = fetch_check_runs(repo, pr_number, head_sha)
    latest = _latest_by_name(runs)
    verdicts = []
    for name in required:
        run = latest.get(name)
        if run is None:
            verdicts.append(f'required check "{name}": missing')
            continue
        conclusion = run.get("conclusion")
        if run.get("status") == "completed" and conclusion == "success":
            continue
        verdict = f'required check "{name}": {conclusion or "pending"}'
        # #1019: una conclusion terminal es un hecho consumado y es la evidencia:
        # citarla para que la incidencia nombre el run y el job, no solo la palabra.
        url = run.get("html_url")
        if run.get("status") == "completed" and isinstance(url, str) and url:
            verdict = f"{verdict} [{url}]"
        verdicts.append(verdict)
    return verdicts


def _latest_by_name(runs: list) -> dict:
    """Check-run que decide cada nombre: el mas reciente, salvo un ``cancelled`` con gemelo (#1591).

    Dos runs del mismo workflow sobre el mismo SHA compiten por ``concurrency``
    y uno sale ``cancelled``: eso no es un veredicto del SHA, es el run que
    perdio la carrera. Si el nombre tiene otro check-run no cancelado, decide
    el mas reciente de esos (verde, rojo o aun en curso, que se espera). Un
    ``cancelled`` sin gemelo sigue decidiendo y bloquea.
    """
    by_name: dict = {}
    for run in runs:
        if isinstance(run, dict) and isinstance(run.get("name"), str):
            by_name.setdefault(run["name"], []).append(run)
    latest = {}
    for name, candidates in by_name.items():
        live = [run for run in candidates if run.get("conclusion") != "cancelled"]
        latest[name] = max(live or candidates, key=lambda run: run.get("id", 0))
    return latest


def _is_waitable(finding: str) -> bool:
    """El hallazgo dice que el CI aun no publico o no termino el check (#1019)."""
    return finding.endswith(WAITABLE)


def settled_verdict(push: PushAudit, repo: str, pr_number: object,
                    head_sha: str, required: list[str]) -> list[str]:
    """Veredicto de los checks requeridos, esperando (acotado) a los aun no publicados.

    Un push a una rama protegida llega segundos despues del merge, y el check
    requerido es el rollup final de un DAG: a esa altura la API todavia no lo ha
    publicado. Juzgarlo `missing` acusa un incumplimiento que solo esta en marcha,
    y el falso positivo es deterministico, no una carrera (#1019; medido en
    ardelperal/APAP_WEB#2280, donde el rollup quedo verde 13 min despues). Se
    reintenta cada `--poll-seconds` hasta `--wait-seconds` mientras TODOS los
    hallazgos sean esperables; una conclusion terminal no se espera.

    Agotado el techo con el check sin publicar, el estado es duda (HR-3), no una
    infraccion: falla cerrado y NO abre incidente, porque acusar seria repetir el
    defecto que este gate corrige.
    """
    deadline = time.monotonic() + push.wait_seconds
    while True:
        findings = check_verdict(repo, pr_number, head_sha, required)
        pending = [item for item in findings if _is_waitable(item)]
        if not pending or len(pending) != len(findings) or time.monotonic() >= deadline:
            break
        print(f"waiting for required checks: {'; '.join(pending)}", file=sys.stderr)  # sin-cita: informativo
        time.sleep(min(push.poll_seconds, max(0.0, deadline - time.monotonic())))
    if findings and all(_is_waitable(item) for item in findings):
        fail(f"PR #{pr_number} (head {head_sha}): tras {push.wait_seconds:.0f}s el CI no publico "
             f"ni termino {'; '.join(findings)} — estado INDETERMINADO, no incumplimiento: el "
             f"techo no cubrio el rollup. Sube --wait-seconds y el `timeout-minutes` del "
             f"workflow por encima del (ver SKILL.md)")
    return findings


def compare_range(repo: str, before: str, after: str) -> list[dict]:
    """Rango completo según el compare (la API devuelve hasta 250; #326)."""
    compare = gh_json(f"repos/{repo}/compare/{before}...{after}")
    if not isinstance(compare, dict) or not isinstance(compare.get("total_commits"), int):
        fail(f"compare for {before}...{after} is not the API compare shape")
    range_commits = compare.get("commits")
    if not isinstance(range_commits, list):
        fail("the compare response has no 'commits' list to audit")
    # El payload de un push trae como maximo 20 commits (#326): el
    # rango completo se audita con la lista 'commits' del compare
    # (la API devuelve hasta 250). Solo un total que SUPERA lo que
    # el compare devuelve deja el rango sin auditar entero: duda,
    # exit 2 (HR-3) — un payload corto ya auditable no es un rojo.
    if compare["total_commits"] > len(range_commits):
        fail(
            f"the compare reports {compare['total_commits']} commits but returned "
            f"{len(range_commits)}: the pushed range exceeds what the API returns "
            "and cannot be audited in full")
    commits = []
    for entry in range_commits:
        sha = entry.get("sha") if isinstance(entry, dict) else None
        raw = entry.get("commit") if isinstance(entry, dict) else None
        commit = raw if isinstance(raw, dict) else {}
        author = commit.get("author") if isinstance(commit.get("author"), dict) else {}
        if not isinstance(sha, str) or not SHA_RE.match(sha):
            fail("the compare returned a commit without a 40-char sha")
        commits.append({"id": sha, "author": {"name": author.get("name")}})
    return commits


def compare_commits(event: dict, repo: str) -> list[dict]:
    """Rango completo del push según el compare (la API devuelve hasta 250; #326)."""
    before, after = push_range(event)
    return compare_range(repo, before, after)


def associated_pulls(repo: str, sha: str) -> list[dict]:
    """PRs asociadas a un commit; la API devuelve una lista JSON."""
    prs = gh_json(f"repos/{repo}/commits/{sha}/pulls")
    if not isinstance(prs, list):
        fail(f"pulls for commit {sha} is not a JSON array")
    return [pull for pull in prs if isinstance(pull, dict)]


def pull_detail(repo: str, number: object) -> dict:
    """Detalle de una PR con la forma que exige el detective."""
    detail = gh_json(f"repos/{repo}/pulls/{number}")
    if not isinstance(detail, dict) or not isinstance(detail.get("head"), dict) \
            or not isinstance(detail["head"].get("sha"), str):
        fail(f"PR #{number} detail is not the API pull shape")
    return detail


def listed_pulls(repo: str, branch: str) -> list[dict]:
    """PRs cerradas con la rama como base; la API devuelve una lista JSON."""
    query = urlencode({"state": "closed", "base": branch, "per_page": 100,
                       "sort": "updated", "direction": "desc"})
    pulls = gh_json(f"repos/{repo}/pulls?{query}")
    if not isinstance(pulls, list):
        fail(f"pulls listing for {repo} is not a JSON array")
    return [pull for pull in pulls if isinstance(pull, dict)]


def pull_covers_push(pull: dict, branch: str, after: str) -> bool:
    """La PR esta fusionada en la rama y su merge commit o head es la punta."""
    if not (pull.get("merged") or pull.get("merged_at")):
        return False
    base = pull.get("base")
    head = pull.get("head")
    head_sha = head.get("sha") if isinstance(head, dict) else None
    if not isinstance(base, dict) or base.get("ref") != branch:
        return False
    return pull.get("merge_commit_sha") == after or head_sha == after


def merged_push_pulls(repo: str, branch: str, after: str) -> list[dict]:
    """PRs fusionadas en la rama cuyo merge commit o head es la punta del push."""
    candidates = [pull for pull in associated_pulls(repo, after)
                  if pull_covers_push(pull, branch, after)]
    if candidates:
        return candidates
    return [pull for pull in listed_pulls(repo, branch)
            if pull_covers_push(pull, branch, after)]


def merge_coverage(repo: str, branch: str, after: str) -> tuple[set[str], list[dict]]:
    """Commits de base..merge cubiertos por la PR que fusionó la punta del push."""
    covered = set()
    covering = []
    for pull in merged_push_pulls(repo, branch, after):
        number = pull.get("number")
        detail = pull_detail(repo, number)
        base = detail.get("base")
        head = detail.get("head")
        base_sha = base.get("sha") if isinstance(base, dict) else None
        head_sha = head.get("sha") if isinstance(head, dict) else None
        merge_commit_sha = detail.get("merge_commit_sha")
        merge_sha = merge_commit_sha
        if not isinstance(merge_sha, str) or not SHA_RE.match(merge_sha):
            merge_sha = head_sha
        if not isinstance(merge_sha, str) or not SHA_RE.match(merge_sha):
            fail(f"PR #{number} does not expose a valid base..merge range")
        if not isinstance(base_sha, str) or not SHA_RE.match(base_sha):
            # El primer padre del commit de merge es la base efectiva; sirve
            # cuando el detalle de la PR no trae `base.sha`.
            if isinstance(merge_commit_sha, str) and SHA_RE.match(merge_commit_sha):
                base_sha = _first_parent(gh_json(f"repos/{repo}/commits/{merge_commit_sha}"))
            if not isinstance(base_sha, str) or not SHA_RE.match(base_sha):
                fail(f"PR #{number} does not expose a valid base..merge range")
        if detail.get("merge_commit_sha") != after and head_sha != after:
            fail(f"PR #{number} does not match the pushed commit")
        covered.update(commit["id"] for commit in compare_range(repo, base_sha, merge_sha))
        covering.append(pull)
    return covered, covering


@dataclass(frozen=True)
class PushAudit:
    """Contexto fijo de la auditoría de un push: lo que no cambia de un commit a otro."""

    repo: str
    branch: str
    event: dict
    after: str
    tracker: str | None
    required: list[str]
    governed: dict | None
    seen_prs: set
    covered: set[str]
    covering_pulls: tuple[dict, ...]
    wait_seconds: float
    poll_seconds: float


def commit_findings(push: PushAudit, commit: dict) -> list[str]:
    repo, branch, event, tracker, required, governed, seen_prs = (
        push.repo, push.branch, push.event, push.tracker, push.required,
        push.governed, push.seen_prs)
    author = commit.get("author") if isinstance(commit.get("author"), dict) else {}
    author_name = author.get("name") or event.get("pusher", {}).get("name") or "unknown author"
    if commit["id"] in push.covered and commit["id"] != push.after:
        return []
    prs = associated_pulls(repo, commit["id"])
    known = {pull.get("number") for pull in prs}
    prs += [pull for pull in push.covering_pulls if pull.get("number") not in known]
    merged = [p for p in prs if p.get("merged") or p.get("merged_at")]
    into_branch = [p for p in merged
                   if isinstance(p.get("base"), dict) and p["base"].get("ref") == branch]
    if not into_branch:
        reason = ("no merged PR into "
                  f"{branch} (merged elsewhere does not cover this push)"
                  if merged else "no merged PR associated (push outside the governed merge path)")
        return [f"commit {commit['id']} — author: {author_name}\n  reason: {reason}"]
    if tracker is not None:
        heads = sorted({p["head"]["ref"] for p in into_branch
                        if isinstance(p.get("head"), dict)
                        and isinstance(p["head"].get("ref"), str)})
        if tracker not in heads:
            return [
                f"commit {commit['id']} — author: {author_name}\n"
                f"  reason: el contrato declara tracker_branch '{tracker}' y ningún PR "
                f"mergeado en {branch} tiene esa rama como cabeza "
                f"(cabezas: {heads or 'desconocidas'}) — lo que llega a una rama "
                "protegida tiene que venir del PR del tracker (#333, regla 7)"]
    findings: list[str] = []
    for pull in into_branch:
        number = pull.get("number")
        # #928: el commit de merge puede llegar despues de que un commit intermedio
        # haya consumido el PR; entonces solo se audita el arbol del merge.
        is_merge = pull.get("merge_commit_sha") == commit["id"]
        if number in seen_prs and not is_merge:
            continue
        first = number not in seen_prs
        seen_prs.add(number)
        detail = pull_detail(repo, number)
        # El fusionador sale del DETALLE del PR: `pull["user"]["login"]` (la
        # lista de PRs de un commit) es el AUTOR del PR, no quien lo fusionó.
        merged_by = detail.get("merged_by")
        login = merged_by.get("login") if isinstance(merged_by, dict) else None
        author_login = (pull.get("user") or {}).get("login") or "unknown"
        verdicts = settled_verdict(push, repo, number, detail["head"]["sha"], required) if first else []
        # Verificacion del arbol: solo para el commit de merge (ver check_tree_integrity).
        verdicts += check_tree_integrity(repo, detail, commit["id"])
        if governed is not None and first:
            verdicts += check_governed_path(governed, detail, repo)
        if verdicts:
            evidence = "\n".join(f"  {line}" for line in verdicts)
            findings.append(f"commit {commit['id']} — author: {author_name} — PR #{number} "
                            f"merged by {login or 'unknown'} (PR author: {author_login}; "
                            f"head {detail['head']['sha']})\n{evidence}")
    return findings


DEFAULT_INCIDENT_LABEL = "priority:p0"


def incident_labels(contract: dict) -> list[str]:
    """#1932: la etiqueta de prioridad del incidente. La declara el consumer en `governed_path.incident_labels`;
    sin ella, `priority:p0`."""
    cfg = contract.get("governed_path") if isinstance(contract, dict) else None
    declared = cfg.get("incident_labels") if isinstance(cfg, dict) else None
    if declared is None:
        return [DEFAULT_INCIDENT_LABEL]
    if not isinstance(declared, list) or not declared or any(
            not isinstance(name, str) or not name.strip() for name in declared):
        fail("contract 'governed_path.incident_labels' must be a non-empty list of non-empty strings")
    return [name.strip() for name in declared]


def incident_report(event: dict, branch: str, commits: list[dict],
                    findings: list[str]) -> tuple[str, str]:
    before, after = push_range(event)  # #933: un dispatch no trae before/after de primer nivel
    title = f"[P0] incident: push compliance violation on '{branch}' ({commits[0]['id'][:7]})"
    body = ("Post-push detective (`check_push_compliance`), rama protegida por contrato: "
            f"{branch}\n\npusher: {event.get('pusher', {}).get('name', 'unknown')}\n"
            f"rango: {before}..{after}\n\n"
            + "\n\n".join(findings)
            + "\n\nTodo cambio entra en main mediante PR con checks verdes; verifique el origen "
              "y cierre este incidente con su post-mortem (HR-21).\n\n"
            + f"<!-- incident-sha: {commits[0]['id']} -->")
    return title, body


def find_violations(event: dict, contract: dict, wait_seconds: float,
                    poll_seconds: float) -> tuple[str, str, list[dict], list[str]] | None:
    """Audita el push del evento contra el contrato. Devuelve (repo, rama, commits, hallazgos), o None si
    la rama no está protegida por el contrato. Lo comparten el detective y el auditor de respaldo (#1940)."""
    # #361: la proteccion del contrato decide ANTES del rango. Un push que CREA
    # una rama no gobernada no tiene rango que auditar; una rama protegida
    # creada de cero sigue siendo duda (HR-3), y eso lo resuelve audit_event.
    _, branch = audit_identity(event)
    default_branch = event.get("repository", {}).get("default_branch")
    protected = protected_branches(contract, default_branch)
    if branch not in protected:
        return None
    repo, commits = audit_event(event)
    if commits:
        commits = compare_commits(event, repo)
    required = required_checks(contract)
    tracker = tracker_branch(contract)
    governed = governed_path_config(contract, protected)
    findings: list[str] = []
    _, after = push_range(event)
    covered, covering = merge_coverage(repo, branch, after)
    push = PushAudit(repo, branch, event, after, tracker, required, governed, set(),
                     covered, tuple(covering), wait_seconds, poll_seconds)
    for commit in commits:
        findings += commit_findings(push, commit)
    return repo, branch, commits, findings


def audit(args: argparse.Namespace) -> int:
    event = load_json(args.event, "event")
    contract = load_json(args.contract, "contract")
    if not isinstance(event, dict) or not isinstance(contract, dict):
        fail("event and contract must be JSON objects")
    result = find_violations(event, contract, args.wait_seconds, args.poll_seconds)
    if result is None:
        _, branch = audit_identity(event)
        print(f"SKIP: branch '{branch}' is not protected by contract; nothing to audit")  # sin-cita: informativo
        return 0
    repo, branch, commits, findings = result
    if not findings:
        print(f"OK: {len(commits)} pushed commit(s) on '{branch}' "
              "carry a merged PR and green checks")  # sin-cita: informativo
        return 0
    title, body = incident_report(event, branch, commits, findings)
    url = gh_open_incident(repo, title, body, incident_labels(contract))
    for finding in findings:
        print(_cita(f"  VIOLATION  {finding.splitlines()[0]}"))
    print(f"INCIDENT ISSUE: {url}")  # sin-cita: informativo
    return 1


def _pin_output_encoding() -> None:
    """Pin stdout/stderr to UTF-8: la salida no debe depender del locale."""
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")


def main() -> int:
    _pin_output_encoding()
    parser = argparse.ArgumentParser(description="post-push detective vs the host contract")
    parser.add_argument("--event", required=True)
    parser.add_argument("--contract", required=True)
    parser.add_argument("--wait-seconds", type=float, default=DEFAULT_WAIT,
                        help="how long to wait for a required check the CI has not published yet")
    parser.add_argument("--poll-seconds", type=float, default=DEFAULT_POLL,
                        help="seconds between re-reads of the required checks")
    args = parser.parse_args()
    try:
        if args.wait_seconds < 0:
            fail("--wait-seconds must be zero or more")
        if args.poll_seconds <= 0:
            fail("--poll-seconds must be positive")
        code = audit(args)
    except FailClosedError as exc:
        print(_cita(f"fail-closed: {exc}"), file=sys.stderr)
        return 2
    return code


if __name__ == "__main__":
    sys.exit(main())
