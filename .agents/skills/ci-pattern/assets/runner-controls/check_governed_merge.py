#!/usr/bin/env python3
# ci-pattern asset — governed merge (DysTelefonica/team-skills#303)
"""Merge gobernado: el unico camino de merge sobre una rama protegida.

El workflow que corre en el runner propio invoca este asset con el numero
de PR; verifica el contrato antes de fusionar: los ``required_checks`` del
contrato en verde sobre la cabeza del PR y ``Closes #N`` solo en el punta de
cadena (un PR
``chain:partial`` lo lleva en la violacion). La violacion nombra la linea
exacta del cuerpo y, en un commit, el SHA y la linea del mensaje que rompen la
regla de la cadena (#1758): GitHub cierra la issue con una palabra de cierre del
cuerpo O de un mensaje de commit, asi que un eslabon que la lleve la cierra al
fusionar. Un check requerido que aun no
existe o no ha terminado se espera hasta ``--wait-seconds`` (#787). El tamano
no se repite aqui: lo mide ``pr-size`` (excluye lo vendorizado), y ``required``
ya lo incluye; ``--max-lines`` se acepta e ignora por compatibilidad. Si algo falta no fusiona y
devuelve 1 con el hallazgo; el entorno insalvable falla cerrado con 2
(HR-3). Con todo en verde fusiona por la API con la identidad del bot que
ejecuta el workflow, cierra las issues enlazadas por palabras de cierre y devuelve 0.
El merge con ``GITHUB_TOKEN`` no dispara el cierre implicito de GitHub (0 de 13, #800):
el cierre es explicito, exige ``issues: write`` y, si falla con el merge ya hecho,
devuelve 3 («fusionado, issue sin cerrar»), nunca el 2. Si ambos lados cambiaron
el mismo fichero de ``.github/workflows/``, un PR atrasado se bloquea siempre (1):
``GITHUB_TOKEN`` no tiene el permiso ``workflows`` (#783). Fuera de ese caso, el
atraso respecto de la base solo bloquea con ``merge_freshness: "required"`` en el
contrato (#787), o si el contrato no declara ``post_merge_dispatch`` ni
``post_merge_verify``: el CI corre una vez, en la PR, y la red de seguridad es el
CI post-merge (#1397). Los workflows de ``post_merge_verify`` verifican el arbol
integrado y solo se despachan si la PR iba atrasada (#1440).
Un hijo de cadena que lleva commits de una PR abierta mas vieja se bloquea (1)
nombrando al padre; si el listado o un compare fallan, falla cerrado (2, #1597).
Tras el merge, el job mide el arbol integrado y publica el veredicto (#1265):
compara el arbol del commit de merge con el del head verificado (leidos de
``commit.tree.sha``, con el lector compartido del detective post-push) y lo
escribe en stdout y en ``$GITHUB_STEP_SUMMARY``. Arboles iguales: 0. Arboles
distintos: 5 con ``merge_freshness: "required"`` (el merge no se deshace; el rojo
dice que el arbol integrado no es el que reviso el CI); sin ella, 0, y el
veredicto dice que lo verifica el CI post-merge de la base (#1397). Si la medicion no se puede hacer, falla cerrado con 2
nombrando la causa: un commit ilegible nunca se reporta como coincidencia.
Esa medicion no interrumpe el trabajo posterior al merge (#1279): si falla, el
resumen dice ``not measured: <causa>``, el cierre de las issues enlazadas y el
dispatch post-merge se ejecutan igual, y el 2 sale al final con la causa.
La operacion completa, con los codigos de salida y que hacer con el rojo, esta
en ``references/integrated-tree-evidence.md`` (raiz del skill).
Runner-enforced (HR-34); lo que no pase
por aqui lo detecta el detective post-push. Solo stdlib; cada
llamada a ``gh api`` lleva timeout.
"""
import argparse
import base64
import json
import os
import re
import sys
import time
from pathlib import Path
from typing import NamedTuple
from urllib.parse import quote, urlencode

from advisory_checks import (  # noqa: E402
    AdvisoryContractError,
    advisory_patterns,
    split_runs,
)
from check_push_compliance import (
    SHA_RE,
    FailClosedError,
    check_verdict,
    commit_tree_sha,
    fail,
    fetch_check_runs,
    gh_json,
    load_json,
    protected_branches,
    required_checks,
)
from github_rest import MAX_PAGES, GitHubApiError, call, call_con_reintento, get_json
from stop_the_line import MAIN_RED_LABEL, NIGHT_RED_LABEL, GitHubReader, Target
from stop_the_line import evaluate as stop_the_line_evaluate
from workflow_overlap import WORKFLOWS_DIR, shared_workflow_files

# #1793: la forma de `stop_the_line` vive en un modulo compartido con el gate de
# deriva del host, para que los dos gates no puedan divergir.
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from stop_the_line_contract import StopTheLine, StopTheLineShapeError  # noqa: E402
from stop_the_line_contract import stop_the_line_switch as parse_stop_the_line  # noqa: E402

# #1755: la HR y la ruta del gate; cada mensaje de error o hallazgo las cita.
GATE_HR = "HR-34"
GATE_RUTA = "assets/runner-controls/check_governed_merge.py"


def _cita(mensaje):
    """#1755: antepone la HR y la ruta del gate a un mensaje de error o hallazgo."""
    prefijo = f"[{GATE_HR} {GATE_RUTA}]"
    texto = str(mensaje)
    return texto if texto.startswith(prefijo) else f"{prefijo} {texto}"


# Las nueve palabras de cierre de GitHub (close, closes, closed, fix, fixes,
# fixed, resolve, resolves, resolved) seguidas de su referencia `#N`: sin la
# referencia no hay cierre, y una prosa como «fixes 2 flaky tests» no lo es (#1758).
CLOSING = re.compile(r"\b(?:close[sd]?|fix(?:e[sd])?|resolve[sd]?)\s+#(\d+)", re.IGNORECASE)
# La regla de la cadena en tres lineas (#1758): el eslabon lleva `Refs #N` en el
# cuerpo y en los commits; la punta contra la rama por defecto lleva `Closes #N`.
CHAIN_LABEL = "chain:partial"
FORBIDDEN = 403
RACE_CLOSED = 422  # PATCH devolvio 422 = carrera con el cierre auto por `Closes` (#835)
WAITABLE = (": missing", ": pending")  # el CI aun no publico o no termino; un fallo no se espera
DEFAULT_WAIT, DEFAULT_POLL = 300.0, 10.0
# #1792: la cabeza esperada es un sha de 40 hex, como los que devuelve la API.
EXPECTED_SHA_RX = re.compile(r"[0-9a-f]{40}")
POST_DISPATCH_FAILED = 4  # merged, post-dispatch failed (no rollback, #817)
# #1265: merged, the integrated tree is NOT the tree CI reviewed (no rollback).
INTEGRATED_TREE_DRIFT = 5
# #1265: el texto del veredicto. Va al resumen del job y al log; el drift se
# dice con un NOT explicito para que nadie lo lea como un match.
VERDICT_MATCH = "the integrated tree is the tree CI reviewed"
VERDICT_DRIFT = "the integrated tree is NOT the tree CI reviewed"
# #1397: con la frescura apagada el drift es la base que avanzo; no es rojo.
VERDICT_BASE_MOVED = ("the integrated tree includes base commits the PR did not carry; "
                      "the post-merge CI on '{base}' verifies it")
# #1397: el CI corre una vez, en la PR; exigir la base al dia es opcion del consumer.
FRESHNESS_KEY = "merge_freshness"
FRESHNESS_OFF, FRESHNESS_REQUIRED = "off", "required"
# #1784: el consumer apaga cada señal de la parada de línea desde su contrato; la
# clave y sus miembros viven en el modulo compartido (#1793), no aqui.
# #1440: workflows que verifican el arbol integrado; solo se despachan si la PR iba atrasada.
DISPATCH_KEY, VERIFY_KEY = "post_merge_dispatch", "post_merge_verify"
# #1279: como se dice que la medicion no se pudo hacer. Va al resumen del job
# con la causa al lado: el resumen no afirma una coincidencia que no se midio.
NOT_MEASURED = "not measured"
# #1597: que hacer con un hijo que lleva commits de un padre abierto (nunca solo "rebase", HR-54).
PARENT_ACTION = ("merge or close the parent first, or rebuild the child branch from the base "
                 "without the parent's commits")
COMPARE_PAGE = 100
WORKFLOWS_HINT = ("the token lacks the 'workflows' permission, which GITHUB_TOKEN cannot "
                  "have: GitHub refuses a merge that creates new workflow-file content; "
                  "update the PR branch onto its base or merge it as the maintainer")


def gh_merge(repo: str, number: object, sha: str) -> str:
    # El sha verificado viaja con el merge: si el head cambia entre la
    # comprobación y el PUT, la API responde 409 y el fallo es cerrado (2) —
    # nunca se fusiona una cabeza que nadie verificó (TOCTOU).
    # #1592: el PUT con `sha` es idempotente y reintenta un 5xx con backoff.
    # Si el primero llegó a fusionar, el reintento recibe un 4xx y falla
    # cerrado: nunca fusiona otra cabeza.
    try:
        text, _ = call_con_reintento("PUT", f"repos/{repo}/pulls/{number}/merge",
                                     {"commit_title": f"Merge PR #{number} (governed merge)", "sha": sha})
    except GitHubApiError as exc:
        hint = f" ({WORKFLOWS_HINT})" if exc.status == FORBIDDEN and "workflow" in str(exc).lower() else ""
        fail(f"the merge call failed (fail closed): {exc}{hint}", exc)
    try:
        data = json.loads(text)
    except json.JSONDecodeError as exc:
        fail(f"the merge API returned no valid JSON body: {exc}", exc)
    if not isinstance(data, dict) or data.get("merged") is not True \
            or not isinstance(data.get("sha"), str):
        fail(f"the merge response does not report a merged PR: {text.strip()!r}")
    return data["sha"]


class MergedNotClosedError(Exception):
    """The merge happened but a linked issue could not be listed or closed (exit 3).

    Each subclass owns its message template; raise sites pass data only.
    """

    template = "merged, linked issue not closed"

    def __init__(self, *details: object) -> None:
        super().__init__(self.template.format(*details))


class IssueListFailedError(MergedNotClosedError):
    template = "could not list the issues linked to PR #{0}: {1}"


class IssuesNotClosedError(MergedNotClosedError):
    template = "linked issue(s) not closed: {0}"


class PostDispatchFailedError(Exception):
    """Al menos un workflow de ``post_merge_dispatch`` respondio 4xx/5xx (exit 4).

    El merge ya esta hecho; no se deshace. El caller termina el job en rojo y
    nombra el workflow que fallo. La superficie de errores coincide con
    ``MergedNotClosedError`` (post-merge, sin rollback) pero con causa distinta:
    este deja el merge intacto y la issue intacta; solo el disparo falla.
    """

    template = "post-merge dispatch failed for {0}: {1}"

    def __init__(self, label: str, reason: str) -> None:
        super().__init__(self.template.format(label, reason))


CLOSE_QUERY = ("query($owner:String!,$name:String!,$pr:Int!){repository(owner:$owner,name:$name)"
               "{pullRequest(number:$pr){closingIssuesReferences(first:50){nodes{number state "
               "repository{nameWithOwner}}}}}}")
ISSUES_HINT = "the workflow needs 'issues: write' to close issues with GITHUB_TOKEN"


def linked_issues(repo: str, number: object) -> list[dict]:
    """Issues que GitHub enlaza al PR por palabras de cierre (su propia interpretacion)."""
    owner, name = repo.split("/")
    variables = {"owner": owner, "name": name, "pr": int(number)}
    try:
        # #1592: la consulta GraphQL solo lee; reintenta como una lectura.
        text, _ = call_con_reintento("POST", "graphql", {"query": CLOSE_QUERY, "variables": variables})
        data = json.loads(text)
        nodes = data["data"]["repository"]["pullRequest"]["closingIssuesReferences"]["nodes"]
    except (GitHubApiError, json.JSONDecodeError, KeyError, TypeError) as exc:
        raise IssueListFailedError(number, exc) from exc
    return [node for node in nodes if isinstance(node, dict)]


def default_branch(repo: str, pull: dict) -> str | None:
    named = (pull["base"].get("repo") or {}).get("default_branch")
    if isinstance(named, str):
        return named
    data = gh_json(f"repos/{repo}")
    value = data.get("default_branch") if isinstance(data, dict) else None
    return value if isinstance(value, str) else None


def close_linked_issues(repo: str, pull: dict, number: object, sha: str) -> None:
    """Cierra (completed) las issues abiertas de este repo que el PR enlaza con palabras de cierre.

    Solo si la base es la rama por defecto, como GitHub. Una issue ya cerrada o de otro
    repo se deja; el fallo de cada una se acumula y se informa junto al resto (exit 3).

    #835: cuando ``PATCH /repos/{owner}/{repo}/issues/{n}`` devuelve 422, el
    caso típico no es de permisos (la pista «issues: write» era engañosa) sino
    una carrera con el cierre automático de GitHub por la palabra Closes del
    propio PR mergeado. Se relee la issue y, si ya está cerrada, se trata
    como éxito. Un re-read fallido o que devuelve ``state == "open"`` se
    mantiene como fallo pendiente (exit 3) para no tragarnos defectos reales.

    #1486: un intermedio de cadena (``chain:partial``) no cierra nada. GitHub
    puede conservar en ``closingIssuesReferences`` un «Closes #N» ya borrado
    del cuerpo (cadete #1065 cerro #826); solo la punta cierra la issue.
    """
    if any(isinstance(label, dict) and label.get("name") == "chain:partial"
           for label in pull.get("labels") or []):
        print(f"NOT CLOSED: PR #{number} is a chain intermediate (chain:partial): "
              "only the chain tip closes its issues")  # sin-cita: informativo
        return
    if pull["base"]["ref"] != default_branch(repo, pull):
        return
    pending = []
    for node in linked_issues(repo, number):
        issue = node.get("number")
        same_repo = ((node.get("repository") or {}).get("nameWithOwner") or "").lower() == repo.lower()
        if not same_repo or node.get("state") != "OPEN" or not isinstance(issue, int):
            continue
        raced_already_closed = False
        try:
            # #1592: cerrar es idempotente; reintenta un 5xx.
            call_con_reintento("PATCH", f"repos/{repo}/issues/{issue}",
                               {"state": "closed", "state_reason": "completed"})
        except GitHubApiError as exc:
            if exc.status == RACE_CLOSED and _issue_now_closed(repo, issue):
                raced_already_closed = True
            else:
                pending.append(f"#{issue} ({exc}; {ISSUES_HINT})")
                continue
        if raced_already_closed:
            print(f"CLOSED: #{issue} (raced; already closed by GitHub's Closes auto-close, #835)")  # sin-cita: informativo
        else:
            print(f"CLOSED: #{issue} (linked by PR #{number})")  # sin-cita: informativo
        try:
            # Sin reintento (#1592): el POST crea el comentario; repetido tras
            # un 5xx que sí se aplicó, lo duplicaría.
            call("POST", f"repos/{repo}/issues/{issue}/comments",
                 {"body": f"Closed by PR #{number} (merge {sha})."})
        except GitHubApiError as exc:
            print(f"WARNING: closed #{issue} but could not comment: {exc}", file=sys.stderr)  # sin-cita: aviso
    if pending:
        raise IssuesNotClosedError(", ".join(pending))


def _issue_now_closed(repo: str, issue: int) -> bool:
    """#835: tras un PATCH 422, re-lee la issue. ``True`` si la API la da cerrada.

    Un error del GET o un cuerpo inválido se interpreta conservadoramente como
    «sigue abierta»: preferimos un exit 3 falso a tragarnos un PATCH que no
    diagnosticamos. El caller ya tiene el 422 original en el log si el re-read
    también falla.
    """
    try:
        text, _ = call_con_reintento("GET", f"repos/{repo}/issues/{issue}", {})
    except GitHubApiError:
        return False
    try:
        data = json.loads(text)
    except json.JSONDecodeError:
        return False
    return isinstance(data, dict) and data.get("state") == "closed"


# #817: post-merge dispatch (workflow_dispatch rebinds the post-merge run
# set when `GITHUB_TOKEN` suppresses push). The contract may declare
# ``post_merge_dispatch`` as a list of workflow file basenames. Each name
# must exist in the repo and the workflow YAML must declare
# ``workflow_dispatch``; otherwise the dispatch 404s and the run loses
# coverage. Validation runs pre-merge (block); firing runs post-merge
# (any 4xx/5xx is exit 4 with the name, the merge is NOT rolled back).


def _workflow_basename(path: str) -> str:
    """The contract key of a workflow: its file name without extension.

    ``post_merge_dispatch`` in the host-contract names workflows the way the
    catalog does (``deploy``, ``push-compliance``, ``runner-merge``), so the
    listing is normalised to that form to match a contract entry against a
    workflow. This is NOT the identifier the dispatch endpoint accepts: that one
    is the file name with its extension, or the numeric id (#1086).
    """
    base = path.rsplit("/", 1)[-1]
    for suffix in (".yml", ".yaml"):
        if base.endswith(suffix):
            return base[: -len(suffix)]
    return base


def _workflow_dispatch_id(path: str) -> str:
    """The identifier the dispatch endpoint accepts: the workflow FILE NAME (#1086).

    ``POST /repos/{repo}/actions/workflows/{workflow_id}/dispatches`` resolves
    ``workflow_id`` as the workflow file name (``ci.yml``), its path
    (``.github/workflows/ci.yml``) or its numeric id. The basename without the
    extension is not a workflow: the endpoint answers 404, the post-merge
    detective never fires, and the merge stays unaudited (#1086).

    The id is read from the workflows listing, so a ``.yaml`` workflow is
    dispatched as ``deploy.yaml`` and not as a guessed ``.yml``.
    """
    return path.rsplit("/", 1)[-1]


def declares_workflow_dispatch(yaml_text: str) -> bool:
    """Detecta ``workflow_dispatch`` como trigger en un workflow YAML de Actions.

    Suficiente para un gate de validacion previo al merge: escanea el YAML
    linea por linea buscando el bloque ``on:`` a nivel superior (columna 0)
    y confirma que ``workflow_dispatch`` aparece como subclave. No es un
    parser YAML completo — la forma que el catalogo asume (clave ``on:`` a
    columna 0 con sub-claves a dos espacios, con o sin ``push`` /
    ``pull_request`` u otras) es determinista. Si algun workflow del
    consumer adopta flow style (``on: {workflow_dispatch:}``), se reemplaza
    por un parser real sin cambiar el contrato.
    """
    in_on = False
    for line in yaml_text.splitlines():
        if not line or line.startswith("#"):
            continue
        if line.startswith((" ", "\t")):
            if in_on and line.strip().startswith("workflow_dispatch"):
                return True
            continue
        if line.startswith(("on:", "on :")):
            in_on = True
            continue
        in_on = False
    return False


# #933: sangrias de la forma del catalogo: ``on:`` a columna 0, ``workflow_dispatch:`` a
# dos espacios, ``inputs:`` a cuatro.
_DISPATCH_INDENT = 2
_INPUTS_INDENT = 4


def dispatch_input_keys(yaml_text: str) -> set[str]:
    """#933: claves declaradas bajo ``on: workflow_dispatch: inputs:``.

    Mismo escaneo determinista que ``declares_workflow_dispatch``: ``on:`` a columna 0,
    ``workflow_dispatch:`` a dos espacios, ``inputs:`` a cuatro y las claves a la
    indentacion de la primera. Sin ``inputs:`` devuelve un conjunto vacio.
    """
    keys: set[str] = set()
    in_on = in_dispatch = in_inputs = False
    key_indent = None
    for line in yaml_text.splitlines():
        if not line.strip() or line.lstrip().startswith("#"):
            continue
        indent = len(line) - len(line.lstrip())
        stripped = line.strip()
        if indent == 0:
            in_on = line.startswith(("on:", "on :"))
            in_dispatch = in_inputs = False
            continue
        if not in_on:
            continue
        if indent == _DISPATCH_INDENT:
            in_dispatch, in_inputs = stripped.startswith("workflow_dispatch"), False
            continue
        if not in_dispatch:
            continue
        if indent == _INPUTS_INDENT:
            in_inputs, key_indent = stripped.startswith("inputs:"), None
            continue
        if in_inputs and stripped.endswith(":"):
            key_indent = indent if key_indent is None else key_indent
            if indent == key_indent:
                keys.add(stripped[:-1])
    return keys


def _range_inputs(name: str, yaml_text: str) -> tuple[str | None, bool]:
    """#933: ``before`` y ``after`` van juntos o no van; uno solo deja el rango a medias."""
    range_inputs = dispatch_input_keys(yaml_text) & {"before", "after"}
    if len(range_inputs) == 1:
        only = next(iter(range_inputs))
        return (f"workflow '{name}' declares only the input '{only}' under workflow_dispatch: "
                "the dispatch range needs both 'before' and 'after' (#933)"), False
    return None, range_inputs == {"before", "after"}


# #1440: un job requerido de ``post_merge_verify`` tiene que correr en el dispatch. Regla
# conservadora: si su ``if:`` de job filtra por ``github.event_name``, tiene que nombrar
# ``workflow_dispatch`` y no negarlo; si no filtra por evento, se acepta. #1454: tambien
# se acepta si una disyuncion de nivel superior es solo un filtro de evento que admite el
# dispatch (``!= '<otro evento>'`` o ``== 'workflow_dispatch'``), porque entonces el
# ``if:`` entero es verdadero en el dispatch.
_EVENT_NAME = "github.event_name"
_DISPATCH_EVENT = "workflow_dispatch"
_NEGATES_DISPATCH = re.compile(
    r"!=\s*['\"]workflow_dispatch['\"]"          # github.event_name != 'workflow_dispatch'
    r"|['\"]workflow_dispatch['\"]\s*!="          # 'workflow_dispatch' != github.event_name
    r"|!\s*\w*\s*\([^)]*workflow_dispatch")       # !(... 'workflow_dispatch') / !contains(...)
_TRAILING_COMMENT = re.compile(r"\s+#.*$")
_EVENT_OPERAND = r"github\.event_name"
# GitHub solo admite literales entre comillas simples.
_LITERAL = r"'(\w+)'"
_EVENT_TEST = re.compile(
    rf"^(?:{_EVENT_OPERAND}\s*(==|!=)\s*{_LITERAL}|{_LITERAL}\s*(==|!=)\s*{_EVENT_OPERAND})$")
_BLOCK_INDICATOR = re.compile(r"^[>|][-+]?\s+")
POLICY_PATH = ".github/required-jobs-policy.json"


def _indent(line: str) -> int:
    return len(line) - len(line.lstrip())


def _jobs_lines(yaml_text: str) -> list[str]:
    """Las lineas con contenido bajo ``jobs:`` (columna 0), sin comentarios ni blancos."""
    lines: list[str] = []
    in_jobs = False
    for line in yaml_text.splitlines():
        if not line.strip() or line.lstrip().startswith("#"):
            continue
        if _indent(line) == 0:
            in_jobs = line.startswith("jobs:")
        elif in_jobs:
            lines.append(_TRAILING_COMMENT.sub("", line.rstrip()))
    return lines


def _job_conditions(yaml_text: str) -> dict[str, str]:
    """#1440: el ``if:`` de cada job, con sus lineas de bloque (``>-``, ``|``).

    Las sangrias se leen del fichero: la del job es la de la primera clave bajo
    ``jobs:`` y la de sus claves, la de la primera linea mas sangrada de ese job.
    Un ``if:`` de un step (mas sangrado) no es el del job. El nombre del job se
    devuelve sin comillas.
    """
    lines = _jobs_lines(yaml_text)
    job_indent = _indent(lines[0]) if lines else 0
    conditions: dict[str, str] = {}
    job, key_indent, collecting = "", 0, False
    for line in lines:
        indent, stripped = _indent(line), line.strip()
        if collecting and indent > key_indent:
            conditions[job] += " " + stripped
            continue
        collecting = False
        if indent == job_indent:
            job, key_indent = stripped.rstrip(":").strip("'\""), 0
        elif indent > job_indent:
            key_indent = key_indent or indent
            if indent == key_indent and stripped.startswith("if:"):
                conditions[job], collecting = stripped[len("if:"):].strip(), True
    return conditions


def _bare_expression(condition: str) -> str:
    """El ``if:`` sin indicador de bloque (``>-``) ni envoltorio ``${{ }}``."""
    text = _BLOCK_INDICATOR.sub("", condition.strip()).strip()
    if text.startswith("${{") and text.endswith("}}"):
        text = text[3:-2].strip()
    return text


def _top_level_disjuncts(expression: str) -> list[str]:
    """Los operandos de ``||`` fuera de parentesis y de literales."""
    parts, depth, quote, start = [], 0, "", 0
    index = 0
    while index < len(expression):
        char = expression[index]
        if quote:
            quote = "" if char == quote else quote
        elif char in "'\"":
            quote = char
        elif char == "(":
            depth += 1
        elif char == ")":
            depth -= 1
        elif depth == 0 and expression.startswith("||", index):
            parts.append(expression[start:index].strip())
            start, index = index + 2, index + 2
            continue
        index += 1
    parts.append(expression[start:].strip())
    return parts


def _admits_dispatch(term: str) -> bool:
    """#1454: el operando es solo un filtro de evento verdadero en ``workflow_dispatch``."""
    match = _EVENT_TEST.match(term)
    if match is None:
        return False
    operator = match.group(1) or match.group(4)
    # GitHub compara cadenas sin distinguir mayusculas (verificador #1454, B1).
    is_dispatch = (match.group(2) or match.group(3)).lower() == _DISPATCH_EVENT
    return not is_dispatch if operator == "!=" else is_dispatch


def _skips_dispatch(condition: str) -> bool:
    """Un ``if:`` que filtra por evento sin admitir ``workflow_dispatch`` lo salta."""
    if _EVENT_NAME not in condition:
        return False
    terms = _top_level_disjuncts(_bare_expression(condition))
    # Un operando vacio es una expresion que GitHub rechaza: no se lee como filtro.
    if all(terms) and any(_admits_dispatch(term) for term in terms):
        return False
    return _DISPATCH_EVENT not in condition or bool(_NEGATES_DISPATCH.search(condition))


def dispatch_skipped_jobs(yaml_text: str, required_jobs: frozenset[str]) -> list[str]:
    """#1440: jobs de ``required_jobs`` cuyo ``if:`` los salta en ``workflow_dispatch``."""
    return [job for job, condition in _job_conditions(yaml_text).items()
            if job in required_jobs and _skips_dispatch(condition)]


def _verify_finding(name: str, yaml_text: str, required_jobs: frozenset[str],
                    key: str = VERIFY_KEY) -> str | None:
    """#1440: un workflow de ``key`` tiene que correr sus jobs requeridos (dispatch: #1568)."""
    skipped = dispatch_skipped_jobs(yaml_text, required_jobs)
    if not skipped:
        return None
    step = "verification" if key == VERIFY_KEY else "dispatch"
    return (f"{key} workflow '{name}' skips the required job '{skipped[0]}' on "
            f"workflow_dispatch: the post-merge {step} would not run it (#1440); "
            f"skipped jobs: {skipped}; a job-level 'if:' that filters on github.event_name "
            "must admit 'workflow_dispatch'")


def _dispatch_accepted_skips(policy: dict, base: str) -> frozenset[str]:
    """#1454: los saltos que la politica acepta en ``workflow_dispatch``; mal formados = 2."""
    events = policy.get("events", {})
    spec = events.get(_DISPATCH_EVENT, {}) if isinstance(events, dict) else None
    skips = spec.get("accepted_skips", []) if isinstance(spec, dict) else None
    if not isinstance(skips, list) or not all(isinstance(j, str) and j for j in skips):
        fail(f"{POLICY_PATH} on '{base}': events.{_DISPATCH_EVENT}.accepted_skips must be a "
             "list of job names (#1454)")
    return frozenset(skips)


def required_jobs_policy(repo: str, base: str) -> frozenset[str]:
    """#1440: los jobs requeridos que tienen que correr en el dispatch; ilegible = 2.

    Es el mismo fichero que lee ``check_required_jobs.py``. Se lee por la API de
    contenidos, como los workflows, y solo si hay ``post_merge_verify`` o un workflow
    de ``post_merge_dispatch`` que aloja el agregador (#1568). Los saltos
    que el consumer acepta en ``workflow_dispatch`` (``events.workflow_dispatch
    .accepted_skips``, la lista que ya respeta el agregador) no cuentan (#1454).
    """
    try:
        contents = get_json(f"repos/{repo}/contents/{POLICY_PATH}?ref={base}")
        policy = json.loads(base64.b64decode(contents["content"]).decode("utf-8"))
        jobs = policy["required_jobs"]
    except (GitHubApiError, TypeError, KeyError, ValueError) as exc:
        fail(f"could not read required_jobs from {POLICY_PATH} on '{base}' to validate "
             f"the post-merge workflows (fail closed, #1440): {exc!r}")
    if not isinstance(jobs, list) or not jobs or not all(isinstance(j, str) and j for j in jobs):
        fail(f"{POLICY_PATH} on '{base}': required_jobs must be a non-empty list of "
             "non-empty strings (#1440)")
    demanded = frozenset(jobs) - _dispatch_accepted_skips(policy, base)
    if not demanded:
        fail(f"{POLICY_PATH} on '{base}': events.{_DISPATCH_EVENT}.accepted_skips leaves no "
             "required job to run on the post-merge verification (#1454)")
    return demanded


AGGREGATOR_SCRIPT = "check_required_jobs.py"
_SHELL_TOKEN = re.compile(r"[^\s|;&()]+")


def _job_bodies(yaml_text: str) -> list[list[str]]:
    """Las lineas de cada job bajo ``jobs:``, con la sangria de job de ``_job_conditions``."""
    lines = _jobs_lines(yaml_text)
    job_indent = _indent(lines[0]) if lines else 0
    bodies: list[list[str]] = []
    for line in lines:
        if _indent(line) == job_indent:
            bodies.append([])
        elif bodies:
            bodies[-1].append(line)
    return bodies


def _key_values(body: list[str], key: str) -> list[str]:
    """El valor de cada ``key:`` del cuerpo (tambien ``- key:``) y sus lineas mas sangradas."""
    values: list[str] = []
    for index, line in enumerate(body):
        stripped = line.strip().removeprefix("- ").lstrip()
        if not stripped.startswith(f"{key}:"):
            continue
        block = [stripped[len(key) + 1:].strip()]
        for rest in body[index + 1:]:
            if _indent(rest) <= _indent(line):
                break
            block.append(rest.strip())
        values.append(" ".join(block))
    return values


def _runs_aggregator(command: str) -> bool:
    """``python``/``python3`` (con sus flags) cuyo script tiene basename ``AGGREGATOR_SCRIPT``."""
    tokens = [token.strip("'\"") for token in _SHELL_TOKEN.findall(command)]
    for index, token in enumerate(tokens):
        if token.replace("\\", "/").rsplit("/", 1)[-1] not in ("python", "python3"):
            continue
        script = next((rest for rest in tokens[index + 1:] if not rest.startswith("-")), "")
        if script.replace("\\", "/").rsplit("/", 1)[-1] == AGGREGATOR_SCRIPT:
            return True
    return False


def hosts_required_aggregator(yaml_text: str) -> bool:
    """#1568: algun job del workflow es el agregador canonico de ``assets/required-jobs``.

    Lo es el job que declara ``needs:`` no vacio (``[ ]``, ``[]``, ``''`` y ``needs:`` sin
    valor ni lista son vacios), pasa ``toJSON(needs)`` y en un ``run:``
    invoca ``python``/``python3`` sobre un script de basename ``check_required_jobs.py``.
    Un ``echo`` del nombre, un ``check_required_jobs.py.bak`` o el clasificador sin
    ``needs`` (``--ui-changed`` en un ``deploy.yml``) no lo son. Decidirlo no exige leer
    la politica, que solo se lee si este workflow la necesita. Un agregador vendorizado
    con otro nombre no se detecta; el gate lo avisa con un WARNING en el merge.
    """
    return any(
        any(value.strip("[]'\" ") for value in _key_values(body, "needs"))
        and any("toJSON(needs)" in line for line in body)
        and any(_runs_aggregator(run) for run in _key_values(body, "run"))
        for body in _job_bodies(yaml_text))


class RequiredJobs:
    """#1440, #1568: los jobs requeridos, leidos una sola vez y solo si un workflow los mide.

    Todo ``post_merge_verify`` los mide; de ``post_merge_dispatch``, solo el workflow
    que aloja el agregador (``hosts``). Un consumer que solo despacha detectores no
    necesita la politica.
    """

    def __init__(self, repo: str, base: str) -> None:
        self._repo, self._base = repo, base
        self._jobs: frozenset[str] | None = None
        self.hosts: list[str] = []

    def __call__(self) -> frozenset[str]:
        if self._jobs is None:
            self._jobs = required_jobs_policy(self._repo, self._base)
        return self._jobs

    def measures(self, name: str, yaml_text: str, key: str) -> bool:
        if key == VERIFY_KEY:
            return True
        if not hosts_required_aggregator(yaml_text):
            return False
        self.hosts.append(name)
        return True


def _dispatchable_inputs(name: str, yaml_text: str, key: str,
                        required_jobs: RequiredJobs | None) -> tuple[str | None, bool]:
    """El rango del dispatch (#933) y que no salte jobs requeridos (#1440, #1568)."""
    finding = (_verify_finding(name, yaml_text, required_jobs(), key)
               if required_jobs is not None and required_jobs.measures(name, yaml_text, key)
               else None)
    return (finding, False) if finding is not None else _range_inputs(name, yaml_text)


def _validate_one_workflow(repo: str, name: str, by_basename: dict[str, str],
                           key: str = "post_merge_dispatch",
                           required_jobs: RequiredJobs | None = None) -> tuple[str | None, bool]:
    """Valida un nombre declarado en ``post_merge_dispatch`` o en ``post_merge_verify``.

    Devuelve ``(hallazgo, con_rango)``. El hallazgo es ``None`` cuando el workflow
    declara ``on: workflow_dispatch:``; en otro caso es el texto que el caller añade
    a la lista de hallazgos. ``con_rango`` indica que el workflow declara ``before`` y
    ``after`` como entradas (#933) y recibe el rango en el dispatch. Las verificaciones
    viven aquí para que el motor de ``validate_post_merge_dispatch`` quede por debajo
    del umbral de C901/PLR0912 del ratchet shrink-only de ruff extendido (#817).
    Un workflow de ``post_merge_verify``, o de ``post_merge_dispatch`` que aloja el
    agregador, ademas no puede saltar jobs requeridos en el dispatch (#1440, #1568).
    """
    path = by_basename.get(name)
    if not isinstance(path, str):
        return (f"{key} entry '{name}' is not a workflow in this repo "
                f"(available: {sorted(by_basename)})"), False
    try:
        contents = get_json(f"repos/{repo}/contents/{path}")
    except GitHubApiError as exc:
        return (f"could not read the workflow '{name}' to validate workflow_dispatch: "
                f"{exc}"), False
    if (not isinstance(contents, dict) or contents.get("encoding") != "base64"
            or not isinstance(contents.get("content"), str)):
        return (f"workflow '{name}' returned an unexpected contents shape; the file may "
                "have been removed between the listing and the read"), False
    try:
        yaml_text = base64.b64decode(contents["content"]).decode("utf-8")
    except (ValueError, UnicodeDecodeError) as exc:
        return f"workflow '{name}' body is not valid base64/utf-8: {exc}", False
    if not declares_workflow_dispatch(yaml_text):
        return (f"workflow '{name}' does not declare 'workflow_dispatch': the dispatch "
                "step would 404; add 'on: workflow_dispatch:' to its YAML before listing "
                f"it in {key} (#817)"), False
    return _dispatchable_inputs(name, yaml_text, key, required_jobs)


WORKFLOWS_PER_PAGE = 100  # el maximo que acepta el listado; el defecto (30) da falsos negativos (#966)
WORKFLOWS_SHAPE = 'an object {"total_count": N, "workflows": [...]}, not a bare list'


class WorkflowsListingError(Exception):
    """El listado de workflows no sirve para validar ``post_merge_dispatch`` (#966).

    El mensaje nombra la forma que espera el gate para que el operador sepa que
    corregir. Lo captura ``validate_post_merge_dispatch`` y se vuelve un hallazgo
    que bloquea el merge (exit 1), igual que un fallo de la llamada.
    """

    template = "the workflows listing could not be read: {0}"

    def __init__(self, *details: object) -> None:
        super().__init__(self.template.format(*details))


class WorkflowsListingShapeError(WorkflowsListingError):
    template = "workflows listing is not the API shape ({0}): expected {1} (#966)"


class WorkflowsListingTooLongError(WorkflowsListingError):
    template = ("the workflows listing of '{0}' exceeds {1} pages ({2} workflows); "
                "refusing to continue")


def list_workflows(repo: str) -> list[object]:
    """Workflows del repo, todas las paginas y con la forma real de la API (#966).

    ``GET repos/{repo}/actions/workflows`` responde un objeto ``{"total_count": N,
    "workflows": [...]}``, no una lista; exigir la lista bloqueaba con
    ``workflows listing is not the API shape: dict`` todo consumer con
    ``post_merge_dispatch`` declarado. Pide ``per_page=100`` y sigue con ``page``
    mientras la pagina venga llena, asi un repo con mas de 30 workflows no da un
    falso «no existe». Sin la clave ``workflows``, o con un valor que no sea
    lista, falla cerrado (HR-3) nombrando la forma esperada.
    """
    listed: list[object] = []
    for page in range(1, MAX_PAGES + 1):
        data = get_json(f"repos/{repo}/actions/workflows?per_page={WORKFLOWS_PER_PAGE}&page={page}")
        items = data.get("workflows") if isinstance(data, dict) else None
        if not isinstance(items, list):
            raise WorkflowsListingShapeError(type(data).__name__, WORKFLOWS_SHAPE)
        listed += items
        if len(items) < WORKFLOWS_PER_PAGE:
            return listed
    raise WorkflowsListingTooLongError(repo, MAX_PAGES, MAX_PAGES * WORKFLOWS_PER_PAGE)


class DispatchTarget(NamedTuple):
    """What to dispatch for one validated ``post_merge_dispatch`` entry (#1086)."""

    #: The identifier the API accepts: the workflow file name (``ci.yml``).
    dispatch_id: str
    #: Whether the workflow declares the ``before``/``after`` range inputs (#933).
    with_range: bool


def validate_post_merge_dispatch(repo: str, names: list[str], key: str = "post_merge_dispatch",
                                  required_jobs: RequiredJobs | None = None,
                                  ) -> tuple[dict[str, DispatchTarget], list[str]]:
    """Each name in ``names`` must exist as a workflow in this repo and declare
    ``workflow_dispatch``. Returns ``(resolved, findings)``; non-empty
    ``findings`` blocks the merge (exit 1, no API call is fired).

    ``resolved`` maps each contract entry to the target to dispatch: the
    identifier the API accepts (the workflow FILE NAME, ``ci.yml``; #1086) and
    whether it takes the ``before``/``after`` range inputs (#933). Order matches
    ``sorted(set(names))`` so the listing is stable across rounds even when the user
    reorders the contract. ``key`` names the contract list in the findings: the same
    validation serves ``post_merge_verify`` (#1440).
    """
    findings: list[str] = []
    if len(names) != len(set(names)):
        findings.append(
            f"{key} has duplicates ({sorted(set(names))}); each entry must "
            "appear once in the contract")
    seen = sorted(set(names))
    try:
        workflows = list_workflows(repo)
    except (GitHubApiError, WorkflowsListingError) as exc:
        return {}, [f"could not list the workflows to validate {key}: {exc}"]
    by_basename: dict[str, str] = {}
    for item in workflows:
        if not isinstance(item, dict):
            continue
        path = item.get("path")
        if isinstance(path, str):
            by_basename[_workflow_basename(path)] = path
    resolved: dict[str, DispatchTarget] = {}
    for name in seen:
        finding, with_range = _validate_one_workflow(repo, name, by_basename, key,
                                                     required_jobs)
        if finding is not None:
            findings.append(finding)
            continue
        resolved[name] = DispatchTarget(_workflow_dispatch_id(by_basename[name]), with_range)
    return resolved, findings


def base_tip(repo: str, branch: str) -> str:
    """#933: punta de la rama base ANTES del merge; es el ``before`` del rango auditado.

    Se lee antes de fusionar: si no se puede leer o no es un SHA, el merge no sale (HR-34).
    """
    try:
        ref = get_json(f"repos/{repo}/git/ref/heads/{branch}")
    except GitHubApiError as exc:
        fail(f"could not read the tip of '{branch}' for the dispatch range (fail closed): {exc}", exc)
    obj = ref.get("object") if isinstance(ref, dict) else None
    sha = obj.get("sha") if isinstance(obj, dict) else None
    if not isinstance(sha, str) or not SHA_RE.match(sha):
        fail(f"the tip of '{branch}' is not a 40-char commit id: the dispatch range is not computable")
    return sha


def run_post_merge_dispatch(repo: str, items: dict[str, DispatchTarget], branch: str,
                            after: str, before: str | None) -> None:
    """Fire ``gh workflow run`` for each validated workflow on the base branch.

    Cada llamada es ``POST /repos/{repo}/actions/workflows/{workflow_id}/dispatches``
    con ``workflow_id`` = el **nombre del fichero** del workflow (``ci.yml``): el
    endpoint no reconoce el basename sin extension y responde 404, con lo que el
    detective post-merge no dispara nunca (#1086). El cuerpo es ``{"ref": branch}``:
    esa API solo acepta una rama o una etiqueta
    en ``ref`` y responde 422 a un SHA (#933), asi que el commit fusionado viaja
    solo en ``inputs.after`` para los workflows que declaran el rango. Un 2xx es
    exito (la API responde 204 sin
    cuerpo); los 4xx/5xx se acumulan y se reportan juntos al final para que
    el usuario vea el veredicto de cada entrada en una sola vuelta, no una
    a una. El merge NO se deshace en ninguno de esos fallos.
    """
    failures: list[str] = []
    for name, target in items.items():
        body: dict = {"ref": branch}
        if target.with_range:
            # #933: el detective audita `before...after`; el dispatch lo declara en `inputs`.
            body["inputs"] = {"before": before, "after": after}
        try:
            # Sin reintento (#1592): repetido tras un 5xx que sí se aplicó, lanzaría dos runs.
            call("POST", f"repos/{repo}/actions/workflows/{target.dispatch_id}/dispatches", body)
        except GitHubApiError as exc:
            failures.append(f"{name} ({exc})")
            continue
        print(f"DISPATCHED: {name} on {branch} (after {after})")  # sin-cita: informativo
    if failures:
        raise PostDispatchFailedError("workflows", "; ".join(failures))


def is_pull_shape(pull: object) -> bool:
    return (isinstance(pull, dict) and isinstance(pull.get("head"), dict)
            and isinstance(pull["head"].get("sha"), str) and isinstance(pull.get("labels"), list)
            and isinstance(pull.get("base"), dict) and isinstance(pull["base"].get("ref"), str)
            and isinstance(pull.get("additions"), int) and isinstance(pull.get("deletions"), int))


def compare(repo: str, left: str, right: str) -> dict:
    """Respuesta del compare de la API, validada en forma (`files` y `behind_by`)."""
    data = gh_json(f"repos/{repo}/compare/{left}...{right}")
    files = data.get("files") if isinstance(data, dict) else None
    if not isinstance(files, list) or not all(
            isinstance(item, dict) and isinstance(item.get("filename"), str) for item in files):
        fail(f"compare {left}...{right} is not the API compare shape")
    return data


def paths_of(data: dict) -> set[str]:
    return {name for item in data["files"] for name in (item["filename"], item.get("previous_filename"))
            if isinstance(name, str)}


def merge_freshness(contract: dict) -> str:
    """``merge_freshness`` del contrato: ausente = ``off`` (#1397); otro valor falla cerrado."""
    value = contract.get(FRESHNESS_KEY, FRESHNESS_OFF)
    if value not in (FRESHNESS_OFF, FRESHNESS_REQUIRED) or not isinstance(value, str):
        fail(f"{FRESHNESS_KEY} must be '{FRESHNESS_OFF}' or '{FRESHNESS_REQUIRED}', "
             f"got {value!r}")
    return value


def stop_the_line_switch(contract: dict) -> StopTheLine:
    """``stop_the_line`` del contrato: qué señales de la parada de línea se apagan (#1784).

    La forma la valida el modulo compartido (#1793), el mismo que usa el gate de
    deriva del host; aqui la forma rota se traduce al exit 2 del merge gobernado.
    """
    try:
        return parse_stop_the_line(contract)
    except StopTheLineShapeError as exc:
        fail(str(exc))


def announce_stop_the_line(args: argparse.Namespace, switch: StopTheLine) -> None:
    """Una línea por stderr por cada señal apagada (#1784).

    El aviso dice qué se dejara de consultar, para que el operador sepa que el rojo
    que ve en el repo no para el merge porque su consumer lo apago a proposito.
    """
    for label, enabled in ((args.label, switch.night_red_enabled),
                            (getattr(args, "main_red_label", MAIN_RED_LABEL),
                             switch.main_red_enabled)):
        if not enabled:
            print(_cita(f"stop-the-line: la señal «{label}» está apagada en el host-contract; "
                  "no se consulta esa etiqueta ni bloquea el merge"), file=sys.stderr)


def freshness_reason(contract: dict, dispatch_names: list[str],
                     verify_names: list[str] | None = None) -> str | None:
    """Por que un PR atrasado no se fusiona, o None si el atraso se acepta (#1397).

    El CI corre una vez, en la PR: un PR atrasado se fusiona y el arbol
    integrado lo verifica el CI post-merge despachado. El atraso bloquea si el
    consumer lo pide (su deploy compara el arbol fusionado con el revisado,
    #426) o si no hay CI post-merge que verifique el arbol fusionado: ni
    ``post_merge_dispatch`` ni ``post_merge_verify`` (#1440).
    """
    if merge_freshness(contract) == FRESHNESS_REQUIRED:
        return f"the contract sets {FRESHNESS_KEY} to '{FRESHNESS_REQUIRED}'"
    if not dispatch_names and not verify_names:
        return "the contract declares no post_merge_dispatch to verify it after the merge"
    return None


def freshness_findings(args: argparse.Namespace, pull: dict,
                       reason: str | None) -> tuple[list[str], int]:
    """Hallazgos de una rama atrasada respecto de su base, y cuantos commits va atrasada.

    El atraso es el dato que decide si se despacha ``post_merge_verify`` (#1440):
    se devuelve para no leer el compare dos veces.

    Si ambos lados cambiaron el mismo workflow, el merge crearia contenido de
    workflow nuevo y GITHUB_TOKEN no puede (sin permiso `workflows`, #783):
    GitHub respondería 403 al PUT. Se bloquea siempre: es un limite de la
    plataforma. El resto del atraso solo bloquea con `reason` (#787, #1397).
    """
    base, head = pull["base"]["ref"], pull["head"]["sha"]
    ahead = compare(args.repo, base, head)
    behind = ahead.get("behind_by")
    if not isinstance(behind, int) or isinstance(behind, bool) or behind < 0:
        fail(f"compare {base}...{head} has no valid 'behind_by'")
    if behind == 0:
        return [], 0
    ahead_paths = paths_of(ahead)
    # Sin workflows en la rama no hay solape posible: no se gasta el compare de la base.
    touches_workflows = any(name.startswith(WORKFLOWS_DIR) for name in ahead_paths)
    shared = (shared_workflow_files(ahead_paths, paths_of(compare(args.repo, head, base)))
              if touches_workflows else [])
    action = f"update the PR branch onto '{base}', let CI go green and run the governed merge again"
    if shared:
        return [f"PR #{args.pr} and '{base}' both changed {', '.join(shared)}: merging would create "
                "new workflow content, which the workflow token cannot do (no 'workflows' permission); "
                + action], behind
    if reason is None:
        return [], behind
    return [f"PR #{args.pr} is behind '{base}' by {behind} commit(s): the merged tree would differ "
            f"from the tree CI reviewed and {reason}; " + action], behind


def open_pulls(repo: str) -> list[dict]:
    """PRs abiertas de cualquier base, paginadas y con reintento; un fallo es cerrado (#1597)."""
    pulls = gh_json(f"repos/{repo}/pulls?{urlencode({'state': 'open', 'per_page': 100})}")
    if not isinstance(pulls, list) or not all(
            isinstance(item, dict) and isinstance(item.get("number"), int)
            and isinstance(item.get("head"), dict) and SHA_RE.fullmatch(str(item["head"].get("sha")))
            and isinstance(item.get("base"), dict) and isinstance(item["base"].get("ref"), str)
            for item in pulls):
        fail("the open pulls listing is not the API pulls shape")
    return pulls


def fork_point(repo: str, number: int, other: str, head: str) -> tuple[int, str]:
    """``ahead_by`` y ``merge_base_commit.sha`` de ``compare/{other}...{head}`` (#1597).

    Solo lee esos dos campos: pide una pagina de un commit. Un fallo nombra la otra PR.
    """
    path = f"repos/{repo}/compare/{other}...{head}?per_page=1"
    try:
        data = get_json(path)
    except GitHubApiError as exc:
        fail(f"the compare with open PR #{number} failed (fail closed): {path}: {exc}", exc)
    ahead = data.get("ahead_by") if isinstance(data, dict) else None
    fork = data.get("merge_base_commit") if isinstance(data, dict) else None
    sha = fork.get("sha") if isinstance(fork, dict) else None
    if (not isinstance(ahead, int) or isinstance(ahead, bool) or ahead < 0
            or not isinstance(sha, str) or not SHA_RE.fullmatch(sha)):
        fail(f"open PR #{number}: compare {other}...{head} has no valid 'ahead_by' and 'merge_base_commit'")
    return ahead, sha


def commits_ahead(repo: str, base: str, head: str) -> set[str]:
    """Shas alcanzables desde ``head`` y no desde ``base`` (compare paginado, #1597).

    Una lista que no llega a ``total_commits`` no dice que commits lleva el hijo:
    falla cerrado.
    """
    shas: set[str] = set()
    total = 0
    for page in range(1, MAX_PAGES + 1):
        data = gh_json(f"repos/{repo}/compare/{base}...{head}?per_page={COMPARE_PAGE}&page={page}")
        total = data.get("total_commits") if isinstance(data, dict) else None
        commits = data.get("commits") if isinstance(data, dict) else None
        if not isinstance(total, int) or not isinstance(commits, list) or not all(
                isinstance(item, dict) and isinstance(item.get("sha"), str) for item in commits):
            fail(f"compare {base}...{head} has no valid 'commits' and 'total_commits'")
        known = len(shas)
        shas.update(item["sha"] for item in commits)
        if len(shas) >= total or len(shas) == known:
            break
    if len(shas) < total:
        fail(f"compare {base}...{head} lists {len(shas)} of {total} commits: "
             "cannot tell whether it carries an open PR's commits")
    return shas


def unmerged_parent_findings(args: argparse.Namespace, pull: dict) -> list[str]:
    """PRs abiertas mas viejas cuyos commits lleva el hijo fuera de la base (#1597).

    Un commit es de la PR mas vieja: solo una de numero menor puede ser el padre.
    No cuentan los descendientes declarados (su base es la rama del hijo en este
    repo) ni una PR con la cabeza del hijo. Si la cabeza de la otra es un commit
    del hijo, bloquea sin compare; si no, bloquea cuando el hijo se separa de ella
    (``merge_base_commit``) en un commit suyo: el padre que avanzo. ``ahead_by``
    0 es que el hijo esta contenido en la otra.
    """
    base, head = pull["base"]["ref"], pull["head"]["sha"]
    repo = pull["head"].get("repo") if isinstance(pull["head"].get("repo"), dict) else {}
    own = pull["head"].get("ref") if repo.get("full_name") == args.repo else None
    others = [item for item in open_pulls(args.repo) if item["number"] < int(args.pr)
              and item["head"]["sha"] != head and item["base"]["ref"] != own]
    if not others:
        return []
    mine = commits_ahead(args.repo, base, head)
    findings = []
    for item in others:
        other = item["head"]["sha"]
        if other not in mine:
            ahead, fork = fork_point(args.repo, item["number"], other, head)
            if not ahead or fork not in mine:
                continue
        findings.append(f"PR #{args.pr} carries the commits of open PR #{item['number']} "
                        f"(head {other[:12]}), not yet merged into '{base}': " + PARENT_ACTION)
    return findings


def base_changed_after(repo: str, number: object, runs: list) -> str | None:
    """Cuando cambio la base de la PR por ultima vez, si fue despues de todos sus runs (#1495).

    Redirigir la base dispara `edited`, que el CI no escucha: la cabeza no tiene
    ningun run contra la base actual. Sin timeline legible se devuelve None y
    queda la pista de siempre: el gate bloquea igual, solo cambia el consejo.
    """
    try:
        events = get_json(f"repos/{repo}/issues/{number}/timeline?per_page=100")
    except (GitHubApiError, json.JSONDecodeError):
        return None
    if not isinstance(events, list):
        return None
    changes = [event["created_at"] for event in events
               if isinstance(event, dict) and event.get("event") == "base_ref_changed"
               and isinstance(event.get("created_at"), str)]
    started = [run.get("started_at") for run in runs if isinstance(run.get("started_at"), str)]
    if not changes or not started or max(changes) <= max(started):
        return None
    return max(changes)


def absent_from_completed_run(findings: list[str], runs: list, sha: str,
                              repo: str = "", number: object = None) -> list[str]:
    """Un `missing` que ya no va a aparecer deja de ser esperable (fase 0, 0.4).

    Si el commit tiene check-runs y todos han terminado, el requerido que falta
    no se va a publicar: suele ser un run relanzado solo en sus jobs fallidos,
    que no vuelve a correr el rollup (cadete#992). Esperar el techo solo
    retrasaba el mismo `missing`; se dice que hay que relanzar el run entero.
    Si la base cambio despues de esos runs, relanzarlos no sirve (#1495).
    """
    if not runs or any(not isinstance(run, dict) or run.get("status") != "completed" for run in runs):
        return findings
    if not any(item.endswith(": missing") for item in findings):
        return findings
    changed = base_changed_after(repo, number, runs) if repo else None
    if changed is not None:
        hint = (f"no check run of {sha[:12]} started after the PR's base was changed ({changed}), "
                "and a base change does not start CI: push an empty commit "
                "(never a merge of the base, HR-13), then merge again")
    else:
        hint = (f"every check run of {sha[:12]} is completed, so it will not appear: "
                "re-run the whole workflow run (not only its failed jobs) and merge again")
    return [f"{item}; {hint}" if item.endswith(": missing") else item for item in findings]


PULL_REQUEST_EVENT = "pull_request"
# #1773: los checks de PR los publican los dos eventos de PR; `pr-gate` y `pr-contract`
# corren en `pull_request_target`. Un `workflow_dispatch` o un `push` siguen fuera (#1713).
PULL_REQUEST_EVENTS = (PULL_REQUEST_EVENT, "pull_request_target")
RUN_LIST_PER_PAGE = 100


def pull_request_suite_ids(repo: str, sha: str) -> set[int]:
    """Ids de check suite de las ejecuciones de los eventos de PR sobre `sha` (#1713, #1773).

    El `required` que cuenta es el del run del PR (`pull_request` o `pull_request_target`),
    no el de un `workflow_dispatch` posterior sobre el mismo SHA. Un fallo de lectura falla
    cerrado (HR-3).
    """
    suites: set[int] = set()
    for event in PULL_REQUEST_EVENTS:
        suites |= _event_suite_ids(repo, sha, event)
    return suites


def _event_suite_ids(repo: str, sha: str, event: str) -> set[int]:
    """Ids de check suite de las ejecuciones de `event` sobre `sha`, pagina a pagina."""
    suites: set[int] = set()
    for page in range(1, MAX_PAGES + 1):
        try:
            data = get_json(f"repos/{repo}/actions/runs?head_sha={quote(sha, safe='')}"
                            f"&event={event}&per_page={RUN_LIST_PER_PAGE}&page={page}")
        except GitHubApiError as exc:
            reason = f"could not read the workflow runs of {sha[:12]} ({exc})"
            fail(f"{reason}; falla cerrado: the required check cannot be attributed to its event")
        runs = data.get("workflow_runs") if isinstance(data, dict) else None
        if not isinstance(runs, list):
            reason = f"the workflow runs of {sha[:12]} are not a list"
            fail(f"{reason}; falla cerrado")
        suites.update(run["check_suite_id"] for run in runs
                      if isinstance(run, dict) and isinstance(run.get("check_suite_id"), int))
        if len(runs) < RUN_LIST_PER_PAGE:
            return suites
    message = f"the workflow runs of {sha[:12]} exceed {MAX_PAGES} pages; refusing to continue"
    raise FailClosedError(message)


def suite_id_of(run: dict) -> int | None:
    suite = run.get("check_suite")
    return suite.get("id") if isinstance(suite, dict) and isinstance(suite.get("id"), int) else None


def pull_request_check_runs(repo: str, sha: str, runs: list) -> list:
    """Check-runs del evento `pull_request` (#1713); un run sin suite conocida se mantiene como hoy.

    Un check-run de otra check suite (p. ej. un `workflow_dispatch` sobre el mismo SHA) no entra
    en el veredicto: no puede bloquear un PR cuyo run de `pull_request` está verde, ni desbloquear
    uno cuyo run de `pull_request` está rojo.
    """
    if not any(suite_id_of(run) is not None for run in runs if isinstance(run, dict)):
        return runs
    suites = pull_request_suite_ids(repo, sha)
    return [run for run in runs
            if not isinstance(run, dict) or suite_id_of(run) is None or suite_id_of(run) in suites]


def verdict_findings(args: argparse.Namespace, sha: str, required: list[str],
                    advisory: tuple[str, ...] = ()) -> list[str]:
    """Veredicto de los checks requeridos, esperando (acotado) a los que aun no existen.

    Un merge lanzado antes de que el CI publique `required` no es un contrato
    incumplido, es una carrera (#787): se reintenta cada `--poll-seconds` hasta
    `--wait-seconds`. Un check en fallo, o cualquier otro hallazgo, no se espera.

    #1762: los checks que el consumer declara advisory no cuentan para este juicio:
    un espejo en rojo (o con `startup_failure`) no puede tapar un `required` que
    falta, ni alargar la espera. Un check requerido nunca queda tapado por un
    patron advisory."""
    deadline = time.monotonic() + args.wait_seconds
    while True:
        runs = pull_request_check_runs(args.repo, sha, fetch_check_runs(args.repo, args.pr, sha))
        blocking, _ignored = split_runs(runs, advisory, required=required)
        findings = absent_from_completed_run(check_verdict(args.repo, args.pr, sha, required, runs),
                                             blocking, sha, args.repo, args.pr)
        waiting = [item for item in findings if item.endswith(WAITABLE)]
        if not waiting or len(waiting) != len(findings) or time.monotonic() >= deadline:
            return findings
        print(f"waiting for required checks: {'; '.join(waiting)}", file=sys.stderr)  # sin-cita: informativo
        time.sleep(min(args.poll_seconds, max(0.0, deadline - time.monotonic())))


def _linked_refs_or_fail(args: argparse.Namespace) -> list[tuple[str, int]]:
    """Pares (repositorio, número) de las issues enlazadas; un fallo de lectura falla cerrado."""
    try:
        return [(issue["repository"]["nameWithOwner"], int(issue["number"]))
                for issue in linked_issues(args.repo, args.pr)]
    except IssueListFailedError as exc:
        message = f"no se pueden leer las issues enlazadas ({exc}); falla cerrado"
        raise FailClosedError(message) from exc


def _stop_the_line_findings(args: argparse.Namespace, contract: dict) -> list[str]:
    """Gate de parada de línea (#1627): solo lee; el rojo nocturno exige una issue enlazada."""
    switch = stop_the_line_switch(contract)
    # Un marcador vacío cuenta como ausente: "" está en cualquier título y dejaría contar todo dispatch (#1702).
    target = Target(repo=args.repo, pr=args.pr, nightly_workflow=args.nightly_workflow,
                    label=args.label, dispatch_marker=args.dispatch_marker or None,
                    main_red_label=getattr(args, "main_red_label", MAIN_RED_LABEL),
                    night_red_enabled=switch.night_red_enabled,
                    main_red_enabled=switch.main_red_enabled,
                    night_actor=getattr(args, "night_actor", None) or None,
                    schedule_counts=not getattr(args, "no_night_schedule", False))
    return stop_the_line_evaluate(target, GitHubReader(), lambda: _linked_refs_or_fail(args))


def closing_matches(text: str) -> list[tuple[int, str]]:
    """(linea, texto) de cada palabra de cierre con su issue (#1758).

    La palabra y su referencia pueden quedar en lineas distintas (GitHub las
    lee en el texto entero); la linea nombrada es la de la palabra. La
    referencia lleva su `#`: sin ella GitHub no cierra nada, y una prosa como
    «fixes 2 flaky tests» no es un cierre (#1758).
    """
    return [(text.count("\n", 0, match.start()) + 1, " ".join(match.group(0).split()))
            for match in CLOSING.finditer(text)]


def _commit_message(item: object) -> tuple[str, str] | None:
    """(sha, mensaje) de un commit del compare, o None si no trae mensaje.

    Del commit del compare el gate solo necesita el sha (lo usa
    `commits_ahead`); lo que se juzga aqui es el mensaje. Un commit sin mensaje
    legible no se juzga: no se bloquea un eslabon por un commit que no se puede
    leer (#1758).
    """
    sha = item.get("sha") if isinstance(item, dict) else None
    commit = item.get("commit") if isinstance(item, dict) else None
    message = commit.get("message") if isinstance(commit, dict) else None
    if not isinstance(sha, str) or not isinstance(message, str):
        return None
    return sha, message


def _compare_page(repo: str, base: str, head: str, page: int) -> tuple[list, int | None]:
    """Una pagina del compare: (commits, total_commits); el total es None si no viene."""
    data = gh_json(f"repos/{repo}/compare/{base}...{head}?per_page={COMPARE_PAGE}&page={page}")
    if not isinstance(data, dict):
        fail(f"the compare {base}...{head} is not an object (fail closed)")
    commits = data.get("commits")
    if commits is None:
        commits = []
    elif not isinstance(commits, list):
        fail(f"the compare {base}...{head} has no valid 'commits' (fail closed)")
    count = data.get("total_commits")
    if count is not None and (not isinstance(count, int) or isinstance(count, bool)):
        fail(f"the compare {base}...{head} has no valid 'total_commits' (fail closed)")
    return commits, count


def pr_commits(repo: str, base: str, head: str) -> list[tuple[str, str]]:
    """Los commits que la PR lleva por delante de `base`: (sha, mensaje).

    Se leen del compare `base...head`, no del listado de commits de la PR: ese
    listado trae tambien los commits que la rama recibio de la base (un `main`
    fusionado en medio) y un eslabon no responde por los commits de `main`,
    que pueden traer la palabra de cierre de otra punta de cadena (#1758).

    El compare trae `commits` y `total_commits`: un payload sin la clave
    `commits` no trae nada que juzgar, uno que la trae mal formada falla
    cerrado (HR-3) y un commit sin mensaje legible no se juzga.
    """
    listed: list[tuple[str, str]] = []
    seen = 0
    total: int | None = None
    known = 0
    for page in range(1, MAX_PAGES + 1):
        commits, count = _compare_page(repo, base, head, page)
        for item in commits:
            entry = _commit_message(item)
            if entry is not None:
                listed.append(entry)
        seen += len(commits)
        if count is not None:
            total = count
        if total is not None and seen >= total:
            break
        if len(commits) < COMPARE_PAGE or seen == known:
            break
        known = seen
    if total is not None and seen < total:
        fail(f"the compare {base}...{head} lists {seen} of {total} commits (fail closed)")
    return listed


def chain_closing_findings(args: argparse.Namespace, pull: dict) -> list[str]:
    """Hallazgos de la regla de la cadena en un eslabon (#1758).

    El eslabon (`chain:partial`) lleva `Refs #N` en el cuerpo y en los commits;
    la punta contra la rama por defecto lleva `Closes #N`. El hallazgo nombra la
    linea exacta y, en un commit, su SHA: sin eso el worker busca a ciegas
    (APAP #4201: un commit con la palabra de cierre obligo a rehacer #4231).
    """
    findings = []
    body = pull.get("body") if isinstance(pull.get("body"), str) else ""
    for line, hit in closing_matches(body):
        findings.append(f"Closes in an intermediate PR: only the chain tip may carry "
                        f"closing words (body line {line}: «{hit}»)")
    head = (pull.get("head") or {}).get("sha") if isinstance(pull.get("head"), dict) else None
    base = default_branch(args.repo, pull) or str((pull.get("base") or {}).get("ref") or "")
    if not isinstance(head, str) or not head or not base:
        fail(f"PR #{args.pr} has no readable head or base to judge the chain rule "
             "(fail closed)")
    for sha, message in pr_commits(args.repo, base, head):
        subject = message.splitlines()[0].strip() if message.strip() else ""
        for line, hit in closing_matches(message):
            findings.append(f"Closes in an intermediate PR: only the chain tip may carry "
                            f"closing words (commit {sha[:12]}, line {line} of the "
                            f"message: «{hit}»; subject: {subject})")
    return findings


# #1971: gancho opcional de solape de workflows. Por defecto inerte; `host-contract`
# `workflow_file_overlap: true` niega la fusion si otra PR abierta de la base toca el mismo
# fichero de `.github/workflows/`. Lectura incompleta o valor no booleano: fallo cerrado (HR-3).
OVERLAP_KEY = "workflow_file_overlap"
PAGE_SIZE = 100
OVERLAP_MAX_PAGES = 30


def workflow_file_overlap_enabled(contract: dict) -> bool:
    """El valor del campo: ausente es false; cualquier valor que no sea booleano falla cerrado."""
    if OVERLAP_KEY not in contract:
        return False
    value = contract[OVERLAP_KEY]
    if not isinstance(value, bool):
        fail(f"host-contract: '{OVERLAP_KEY}' must be true or false (got {value!r}); "
             "the workflow overlap gate fails closed on an invalid value (HR-3)")
    return value


def pr_workflow_files(repo: str, number: object) -> set[str]:
    """Ficheros de `.github/workflows/` de un PR, paginados, con el origen de un renombrado (#1971).

    Un renombrado toca el fichero de origen y el de destino: se cuentan los dos.
    Una pagina llena sin fin es fallo cerrado.
    """
    names: set[str] = set()
    for page in range(1, OVERLAP_MAX_PAGES + 1):
        data = gh_json(f"repos/{repo}/pulls/{number}/files?per_page={PAGE_SIZE}&page={page}")
        if not isinstance(data, list) or not all(
                isinstance(item, dict) and isinstance(item.get("filename"), str) for item in data):
            fail(f"the files of PR #{number} are not the API files shape")
        if not data:  # la pagina vacia cierra el listado: una pagina corta no es necesariamente la ultima
            return names
        for item in data:
            for key in ("filename", "previous_filename"):
                name = item.get(key)
                if isinstance(name, str) and name.startswith(WORKFLOWS_DIR):
                    names.add(name)
    fail(f"PR #{number} has more than {OVERLAP_MAX_PAGES * PAGE_SIZE} changed files: its workflow files "
         "cannot be read completely, which fails closed")
    return names


def _age_key(pr: dict, number: object) -> tuple[str, int]:
    """Orden de la regla (#1971, como pr-gate de APAP_WEB): la creada antes gana; empate, el numero menor."""
    created = pr.get("created_at")
    if not isinstance(created, str) or not isinstance(number, int):
        fail(f"PR #{number} has no created_at: the overlap order cannot be decided (HR-3)")
    return created, number


def workflow_file_overlap_findings(args: argparse.Namespace, pull: dict) -> list[str]:
    """Regla del dueño (#1971): como máximo una PR abierta por fichero de workflow.

    Un borrador ni bloquea ni queda bloqueado mientras lo es. Entre PRs no borrador gana la mas
    antigua: la mas nueva queda bloqueada y el mensaje nombra a la que va primero.
    """
    base = pull["base"]["ref"]
    mine = pr_workflow_files(args.repo, args.pr)
    if not mine:
        return []
    my_key = _age_key(pull, pull.get("number"))
    findings = []
    for other in open_pulls(args.repo):
        number = other.get("number")
        if str(number) == str(args.pr) or other["base"]["ref"] != base or other.get("draft") is True:
            continue
        if _age_key(other, number) > my_key:
            continue  # la mas nueva no bloquea a la mas antigua
        for name in sorted(mine & pr_workflow_files(args.repo, number)):
            findings.append(f"PR #{args.pr} (newer) and PR #{number} (older, both open against '{base}') "
                            f"change {name}: at most one open PR per .github/workflows file (owner rule: "
                            "«como máximo una PR abierta por fichero de workflow; la segunda se encadena "
                            f"sobre la primera»); merge PR #{number} first, then update PR #{args.pr} onto "
                            "the base and run the governed merge again")
    return findings


def gate_findings(args: argparse.Namespace, pull: dict, contract: dict,
                  required: list[str], stale_reason: str | None) -> tuple[list[str], int]:
    """Hallazgos del gate y el atraso de la PR (0 si no se llego a medir, #1440)."""
    labels = {label.get("name") for label in pull["labels"]
              if isinstance(label, dict) and isinstance(label.get("name"), str)}
    findings = []
    if pull.get("state") != "open":
        findings.append(f"PR #{args.pr} is not open (state: {pull.get('state')!r})")
    if pull.get("draft") is True:
        findings.append(f"PR #{args.pr} is a draft: the governed path merges ready PRs only")
    findings += verdict_findings(args, pull["head"]["sha"], required, advisory_patterns(contract))
    if CHAIN_LABEL in labels:
        findings += chain_closing_findings(args, pull)
    base_ref = pull["base"]["ref"]
    if base_ref not in protected_branches(contract, None) and "chain:partial" not in labels:
        findings.append(f"PR #{args.pr} targets '{base_ref}': not a branch protected by the "
                        "contract and the PR is not a chain intermediate (chain:partial)")
    if not findings:  # #1627: parada de línea del perfil pre-release (falla cerrado)
        findings = _stop_the_line_findings(args, contract)
    if not findings:  # #1597: la consulta de padres solo cuando nada mas bloquea
        findings = unmerged_parent_findings(args, pull)
    if not findings and workflow_file_overlap_enabled(contract):  # #1971: gancho opcional
        findings = workflow_file_overlap_findings(args, pull)
    if findings:
        return findings, 0
    return freshness_findings(args, pull, stale_reason)


def _validate_night_args(args: argparse.Namespace) -> None:
    """#1728 (verificacion): la configuracion de la noche se rechaza si no puede ser verdad.

    Sin `--dispatch-marker` ningun dispatch cuenta: `--night-actor` no tendria efecto y
    `--no-night-schedule` dejaria la senal nocturna sin forma de ponerse en rojo. Un
    actor vacio es una configuracion rota, no la ausencia de actor. Fail closed (HR-3).
    """
    night_actor = getattr(args, "night_actor", None)
    if night_actor is not None and not night_actor.strip():
        fail("--night-actor must be a non-empty login (omit it to count any dispatch with the marker)")
    night_option = night_actor is not None or getattr(args, "no_night_schedule", False)
    if night_option and not args.dispatch_marker:
        fail("--night-actor and --no-night-schedule need --dispatch-marker: without it no dispatch "
             "counts, so the nightly signal could never turn red")


def announce_night_schedule(args: argparse.Namespace) -> None:
    """#1805 C: con --no-night-schedule el gate lo dice en stderr; el veredicto no cambia."""
    if getattr(args, "no_night_schedule", False):
        print(_cita("stop-the-line: --no-night-schedule: las ejecuciones programadas (schedule) "
              "no cuentan como noche"), file=sys.stderr)


def _validate_cli_args(args: argparse.Namespace) -> None:
    """Rechaza argumentos CLI mal formados antes de cualquier llamada a red (fail closed, HR-3).

    Cada guard sale con ``fail`` (exit 2) y nunca vuelve: el caller no
    distingue entre ramas y el caller no decide si abortar; el caller
    solo llama a este helper, que aborta por sí mismo. La separación
    mantiene la API del generador de C901/PLR0912 dentro del umbral del
    ratchet shrink-only (#817).
    """
    _validate_night_args(args)
    if args.repo.count("/") != 1:
        fail("--repo must be OWNER/REPO and --pr a positive number")
    if not args.pr.isdigit() or int(args.pr) < 1:
        fail("--repo must be OWNER/REPO and --pr a positive number")
    if args.wait_seconds < 0:
        fail("--wait-seconds must be zero or more and --poll-seconds positive")
    if args.poll_seconds <= 0:
        fail("--wait-seconds must be zero or more and --poll-seconds positive")
    # #1792: `--esperada` es un sha de 40 hex. El formato se comprueba aqui,
    # antes de cualquier llamada de red (fail closed, HR-3): un valor mal
    # formado no puede compararse con ninguna cabeza.
    esperada = getattr(args, "esperada", None)
    if esperada is not None and not EXPECTED_SHA_RX.fullmatch(esperada):
        fail("--esperada must be a 40-character hex sha (got: "
             f"'{esperada}')")


def _resolve_post_merge_dispatch_names(contract: dict) -> list[str]:
    """Resuelve ``contract["post_merge_dispatch"]`` en una lista de basenames.

    Ausente o lista vacía: warning a stderr y return ``[]``. Lista mal
    tipada: fail closed. Lista no vacía: valida que cada item sea una
    cadena no vacía y devuelve los nombres. La lista validada vive en
    ``.github/host-contract.json::post_merge_dispatch`` del consumer
    y cada nombre debe existir en el repo y declarar ``on:
    workflow_dispatch:`` (esa verificación vive en
    ``validate_post_merge_dispatch``).
    """
    raw = contract.get("post_merge_dispatch")
    if isinstance(raw, list):
        if not raw:
            print("WARNING: post_merge_dispatch is an empty list; post-merge dispatch "
                  "skipped (#817).", file=sys.stderr)  # sin-cita: aviso
            return []
        return _workflow_names(raw, DISPATCH_KEY)
    if "post_merge_dispatch" in contract:
        fail("post_merge_dispatch must be a list of non-empty strings when declared")
    print("WARNING: post_merge_dispatch is not declared; post-merge dispatch "
          "skipped (#817, "
          "https://github.com/DysTelefonica/team-skills/issues/817).",
          file=sys.stderr)  # sin-cita: aviso
    return []


def _workflow_names(raw: list, key: str) -> list[str]:
    """Los basenames de una lista del contrato; un item que no sea cadena no vacia falla cerrado."""
    if not all(isinstance(item, str) and item for item in raw):
        fail(f"{key} must be a list of non-empty strings")
    return [item for item in raw if isinstance(item, str)]


def _resolve_post_merge_verify_names(contract: dict) -> list[str]:
    """``contract["post_merge_verify"]`` (#1440): ausente o vacia es ``[]``, sin warning.

    Es opcional: un consumer que no la declara sigue con ``post_merge_dispatch``
    como hoy. Mal tipada falla cerrado (2) antes de cualquier llamada a la API.
    """
    raw = contract.get(VERIFY_KEY, [])
    if not isinstance(raw, list):
        fail(f"{VERIFY_KEY} must be a list of non-empty strings")
    return _workflow_names(raw, VERIFY_KEY)


def _validate_post_merge_lists(repo: str, base: str, dispatch_names: list[str],
                               verify_names: list[str]) -> tuple[dict[str, DispatchTarget], dict[str, DispatchTarget],
                                          list[str]]:
    """Valida las dos listas antes del merge; un workflow no puede estar en las dos (#1440)."""
    findings = [f"'{name}' is in both {DISPATCH_KEY} and {VERIFY_KEY}: a detector is "
                f"dispatched after every merge, a verification only when the PR was behind"
                for name in sorted(set(dispatch_names) & set(verify_names))]
    resolved: dict[str, DispatchTarget] = {}
    verify: dict[str, DispatchTarget] = {}
    # #1568: en post_merge_dispatch solo el workflow del agregador lee y aplica la politica.
    required = RequiredJobs(repo, base)
    if dispatch_names:
        resolved, more = validate_post_merge_dispatch(repo, dispatch_names, DISPATCH_KEY,
                                                      required)
        findings += more
        if not required.hosts:
            print(f"WARNING: no {DISPATCH_KEY} workflow hosts the required-jobs aggregator "
                  f"({AGGREGATOR_SCRIPT}); the #1440 required-job check does not apply to "
                  f"{sorted(set(dispatch_names))} (#1568)")  # sin-cita: aviso
    if verify_names:
        required()
        verify, more = validate_post_merge_dispatch(repo, verify_names, VERIFY_KEY, required)
        findings += more
    return resolved, verify, findings





def read_commit_tree(repo: str, sha: str) -> str:
    """Arbol de un commit por la API; falla cerrado si la forma no vale (#1265).

    Lee ``commit.tree.sha`` (la forma real de la API, #928) con el lector
    compartido de ``check_push_compliance``: una sola implementacion de «el
    arbol de un commit». Si la API falla, ``gh_json`` ya falla cerrado; si la
    forma no trae el arbol, tambien: un commit ilegible nunca se reporta como
    coincidencia.
    """
    commit = gh_json(f"repos/{repo}/commits/{sha}")
    tree = commit_tree_sha(commit)
    if tree is None:
        fail(f"the commit {sha} does not expose 'commit.tree.sha': the integrated tree "
             "cannot be measured (fail closed)")
    return tree


def _verdict_text(drift: bool, base_ref: str | None) -> str:
    """El veredicto: coincide, NO coincide (rojo) o la base avanzo (``base_ref``, #1397)."""
    if not drift:
        return VERDICT_MATCH
    return VERDICT_DRIFT if base_ref is None else VERDICT_BASE_MOVED.format(base=base_ref)


def _verdict_summary(merge_sha: str, merge_tree: str, head_sha: str, head_tree: str,
                     verdict: str) -> str:
    """El veredicto en markdown para el resumen del job (#1265)."""
    return ("## Integrated tree evidence\n"
            "\n"
            f"- merge commit: `{merge_sha}`\n"
            f"- merge tree: `{merge_tree}`\n"
            f"- verified head: `{head_sha}`\n"
            f"- head tree: `{head_tree}`\n"
            f"- verdict: {verdict}\n")


def _not_measured_summary(cause: str) -> str:
    """El resumen del job cuando la medicion no se pudo hacer (#1279).

    Publica la causa en vez de callarse: el resumen no afirma que el arbol
    coincide —no se ha medido— pero dice por que no se pudo medir.
    """
    return ("## Integrated tree evidence\n"
            "\n"
            f"- verdict: {NOT_MEASURED}: {cause}\n")


def _write_step_summary(text: str) -> None:
    """Publica el veredicto en ``$GITHUB_STEP_SUMMARY`` (#1265).

    Sin la variable (corridas locales, tests) el veredicto queda solo en
    stdout: no es un fallo. Con la variable definida, si la escritura falla el
    job falla cerrado (2): no se puede afirmar que se publico la evidencia.
    """
    path = os.environ.get("GITHUB_STEP_SUMMARY")
    if not path:
        return
    try:
        with Path(path).open("a", encoding="utf-8") as handle:
            handle.write(text)
    except OSError as exc:
        fail(f"the integrated-tree verdict could not be written to GITHUB_STEP_SUMMARY: {exc}",
             exc)


def _publish_not_measured(cause: str) -> None:
    """Publica la causa de una medicion fallida (#1279).

    Si ni esta escritura puede, no hay mas que hacer: la causa queda en
    stdout y el job sale en rojo al final. Esto nunca interrumpe el trabajo
    post-merge.
    """
    try:
        _write_step_summary(_not_measured_summary(cause))
    except FailClosedError as exc:
        print(_cita(f"INTEGRATED TREE: the cause could not be published to the job summary: {exc}"),
              file=sys.stderr)


def integrated_tree_verdict(repo: str, merge_sha: str, head_sha: str,
                            moved_base: str | None) -> tuple[bool, str | None]:
    """Mide el arbol integrado y publica lo que pueda; devuelve (drift, causa).

    Con ``moved_base`` (frescura apagada, #1397) un drift es la base que avanzo:
    el veredicto lo dice, nombra la rama cuyo CI post-merge lo verifica, y el
    drift devuelto es False (no pone el job en rojo).

    La causa no es None cuando la medicion no se pudo hacer o su veredicto no
    se pudo publicar. Esta funcion NO falla cerrado: el merge ya esta hecho
    (#1265) y un fallo de medicion no puede impedir cerrar las issues ni
    despachar los workflows post-merge (#1279). El job sale en rojo al final,
    con 2, nombrando la causa.

    Se mide INMEDIATAMENTE despues del merge: la evidencia se publica aunque
    un paso posterior (cerrar la issue, despachar) falle. Compara ARBOLES y no
    commits: con la base contenida en el head, merge, squash y rebase dan el
    mismo arbol, asi que el control no depende del metodo de merge por defecto
    del host.

    El veredicto nombra los dos commits y los dos arboles: lo que se lee en el
    log es la misma evidencia que queda en el resumen del job. No se crea ni
    muta ningun check-run: nada en la cabeza del PR parece una segunda
    evaluacion del mismo trabajo.
    """
    try:
        merge_tree = read_commit_tree(repo, merge_sha)
        head_tree = read_commit_tree(repo, head_sha)
    except FailClosedError as exc:
        cause = str(exc)
        print(_cita(f"INTEGRATED TREE: {NOT_MEASURED}: {cause}"))
        _publish_not_measured(cause)
        return False, cause
    drift = merge_tree != head_tree
    verdict = _verdict_text(drift, moved_base)
    print(f"INTEGRATED TREE: merge commit {merge_sha} tree {merge_tree} | "
          f"verified head {head_sha} tree {head_tree} | verdict: {verdict}")  # sin-cita: informativo
    red = drift and moved_base is None
    try:
        _write_step_summary(_verdict_summary(merge_sha, merge_tree, head_sha, head_tree, verdict))
    except FailClosedError as exc:
        return red, str(exc)
    return red, None


def _verdict_code(drift: bool, measure_error: str | None) -> int:
    """El codigo final tras el cierre y el dispatch: 2, 5 o 0 (#1279).

    La precedencia es 3 (cierre fallido) y 4 (dispatch fallido), que se
    devuelven antes de llegar aqui; despues 2 por medicion no hecha y
    despues 5 por drift. Un fallo de medicion no puede esconder un drift
    que ya se midio: el veredicto queda en la linea de stdout.
    """
    if measure_error is not None:
        print(_cita(f"MERGED but the integrated tree was not measured: {measure_error}"), file=sys.stderr)
        return 2
    if drift:
        print(_cita("MERGED but not the tested tree: the integrated tree is NOT the tree CI reviewed"),
              file=sys.stderr)
        return INTEGRATED_TREE_DRIFT
    return 0


def _with_verification(resolved: dict[str, DispatchTarget], verify: dict[str, DispatchTarget],
                       behind: int, base: str) -> dict[str, DispatchTarget]:
    """Los workflows a despachar: los detectores siempre, la verificacion si iba atrasada.

    #1440: si la PR iba al dia, el arbol integrado es el que verifico su CI y la
    verificacion post-merge no aporta nada; se dice en el log y no se lanza.
    """
    if behind > 0:
        return {**resolved, **verify}
    for name in verify:
        print(f"NOT DISPATCHED: {name} ({VERIFY_KEY}): the PR was up to date with '{base}', "
              "so the integrated tree is the tree CI verified (#1440)")  # sin-cita: informativo
    return resolved


def _merge_close_and_dispatch(args: argparse.Namespace, pull: dict, contract: dict,
                              required: list[str], dispatch_names: list[str]) -> int:
    """Gate -> merge -> evidencia del arbol -> close -> post-merge dispatch.

    Devuelve el código de salida: 1 (gate bloquea), 2 (fail closed o
    medición no hecha, #1279), 3
    (close failed), 4 (dispatch failed), 5 (el arbol integrado no es el del
    head verificado, #1265) o 0 (success). El merge ya
    hecho no se deshace en ninguno de los caminos 2, 3, 4 y 5 (idempotencia
    hacia atrás, HR-34). Un fallo de la medición del arbol no salta el cierre
    ni el dispatch: la causa se guarda y se devuelve al final (#1279).
    ``post_merge_verify`` se despacha solo si la PR iba atrasada (#1440).
    """
    verify_names = _resolve_post_merge_verify_names(contract)
    stale_reason = freshness_reason(contract, dispatch_names, verify_names)
    findings, behind = gate_findings(args, pull, contract, required, stale_reason)
    resolved, verify, list_findings = _validate_post_merge_lists(
        args.repo, pull["base"]["ref"], dispatch_names, verify_names)
    findings += list_findings
    if findings:
        for finding in findings:
            print(_cita(f"  BLOCKED  {finding}"))
        print(_cita(f"VERDICT: PR #{args.pr} not merged: contract not satisfied"))
        return 1
    resolved = _with_verification(resolved, verify, behind, pull["base"]["ref"])
    # #933: el `before` del rango es la punta de la base antes del merge. Solo
    # se lee si algun workflow lo recibe: `DispatchTarget` es una tupla y
    # `any(resolved.values())` seria siempre cierto (#1086).
    before = (base_tip(args.repo, pull["base"]["ref"])
              if any(target.with_range for target in resolved.values()) else None)
    # #1792: la cabeza que se fusiona es la verificada: la esperada si el gate
    # la recibio (ya comprobada contra el head del PR), la del PR si no.
    head_sha = getattr(args, "esperada", None) or pull["head"]["sha"]
    sha = gh_merge(args.repo, args.pr, head_sha)
    print(f"MERGED: PR #{args.pr} merged by the governed path as {sha}")  # sin-cita: informativo
    # #1265: el veredicto del arbol integrado se mide y se publica INMEDIATAMENTE
    # despues del merge, antes de cerrar y antes del dispatch: la evidencia sale
    # aunque un paso posterior falle.
    # #1279: un fallo de la medicion no interrumpe ese trabajo: la causa se
    # guarda y se devuelve al final, con 2. El merge ya esta hecho.
    # #1397: sin frescura exigida, la base que avanzo no es rojo; la verifica el CI post-merge.
    moved_base = pull["base"]["ref"] if stale_reason is None else None
    drift, measure_error = integrated_tree_verdict(args.repo, sha, pull["head"]["sha"], moved_base)
    try:
        close_linked_issues(args.repo, pull, args.pr, sha)
    except (MergedNotClosedError, FailClosedError) as exc:
        print(_cita(f"MERGED but not closed: {exc}"), file=sys.stderr)
        return 3
    # #817: post-merge dispatch via workflow_dispatch (que ``GITHUB_TOKEN``
    # sí dispara). Cada workflow validado se lanza sobre la rama base; el SHA
    # fusionado viaja en ``inputs.after`` para los que declaran el rango (#933).
    if resolved:
        try:
            run_post_merge_dispatch(args.repo, resolved, pull["base"]["ref"], sha, before)
        except PostDispatchFailedError as exc:
            print(_cita(f"MERGED but not dispatched: {exc}"), file=sys.stderr)
            return POST_DISPATCH_FAILED
    return _verdict_code(drift, measure_error)


def run(args: argparse.Namespace) -> int:
    """Punta de la cadena (#817): orquesta validación + merge + close + dispatch.

    La orquestación se delega a ``_merge_close_and_dispatch``; ``run()`` se
    queda en 2 ramas (load contract + is_pull_shape) para mantenerse por
    debajo del umbral del ratchet shrink-only de ruff extendido (C901/PLR0912).
    """
    _validate_cli_args(args)
    contract = load_json(args.contract, "contract")
    if not isinstance(contract, dict):
        fail("contract must be a JSON object")
    try:
        advisory_patterns(contract)
    except AdvisoryContractError as exc:
        fail(f"the advisory_checks declaration of the host contract is not valid: {exc}")
    required = required_checks(contract)
    dispatch_names = _resolve_post_merge_dispatch_names(contract)
    _resolve_post_merge_verify_names(contract)  # #1440: mal tipada falla cerrado antes de la API
    merge_freshness(contract)  # #1397: un valor desconocido falla cerrado antes de la API
    workflow_file_overlap_enabled(contract)  # #1971: valor invalido falla cerrado antes de la API
    # #1784: una declaración malformada falla cerrado antes de la API; el aviso sale
    # siempre, aunque otra puerta bloquee antes (el operador ve qué señales se apagaron).
    announce_stop_the_line(args, stop_the_line_switch(contract))
    announce_night_schedule(args)
    pull = gh_json(f"repos/{args.repo}/pulls/{args.pr}")
    if not is_pull_shape(pull):
        fail(f"PR #{args.pr} is not the API pull shape")
    # #1792: la cabeza esperada es la que el operador verifico antes de lanzar
    # el merge. Si el PR ya no esta en esa cabeza, el merge se para aqui: sin
    # evaluar la politica, sin leer la base y sin PUT (TOCTOU cerrado por el
    # cliente, no solo por el 409 de la API).
    _check_expected_head(args, pull)
    return _merge_close_and_dispatch(args, pull, contract, required, dispatch_names)


def _check_expected_head(args: argparse.Namespace, pull: dict) -> None:
    """Falla cerrado si la cabeza del PR no es la esperada (#1792).

    Sin `--esperada` no hay nada que comprobar y el gate sigue igual. Con ella,
    la comparacion es exacta: el PR va a esa cabeza o el merge no sale.
    """
    esperada = getattr(args, "esperada", None)
    if not esperada:
        return
    head = pull["head"]["sha"]
    if head != esperada:
        fail(f"PR #{args.pr} is at head {head}, not the expected {esperada}; "
             "nothing was merged (the verified head moved)")


def _pin_output_encoding() -> None:
    """Pin stdout/stderr to UTF-8: la salida no debe depender del locale."""
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")


def main() -> int:
    _pin_output_encoding()
    parser = argparse.ArgumentParser(description="governed merge vs the host contract")
    parser.add_argument("--repo", required=True, help="OWNER/REPO")
    parser.add_argument("--pr", required=True, help="pull request number")
    parser.add_argument("--contract", required=True)
    parser.add_argument("--max-lines", type=int, default=None,
                        help="deprecated and ignored: pr-size owns the review budget (#787)")
    parser.add_argument("--wait-seconds", type=float, default=DEFAULT_WAIT,
                        help="how long to wait for required checks not yet published")
    parser.add_argument("--poll-seconds", type=float, default=DEFAULT_POLL)
    parser.add_argument("--nightly-workflow", default="tests.yml",
                        help="workflow de la ejecución nocturna (rojo: parada de línea); si no existe, retiene con exit 2")
    parser.add_argument("--label", default=NIGHT_RED_LABEL,
                        help="etiqueta de las issues abiertas por un rojo nocturno")
    parser.add_argument("--main-red-label", default=MAIN_RED_LABEL,
                        help="etiqueta de las issues abiertas por un main en rojo tras un merge (#1708); "
                             "un PR que no las enlaza se bloquea")
    parser.add_argument("--dispatch-marker", default=None,
                        help="texto que el display_title de un workflow_dispatch debe contener para contar como "
                             "noche (p. ej. suite=full); sin él, ningún dispatch cuenta")
    parser.add_argument("--esperada", default=None,
                        help="sha de 40 hex de la cabeza verificada (#1792); si el PR no esta en esa "
                             "cabeza, el gate falla cerrado sin fusionar")
    parser.add_argument("--night-actor", default=None,
                        help="login que debe haber lanzado el workflow_dispatch para que cuente como "
                             "noche (p. ej. dys-orquestador[bot]); sin él, basta el marcador")
    parser.add_argument("--no-night-schedule", action="store_true",
                        help="las ejecuciones schedule no cuentan como noche (consumers que lanzan "
                             "la noche desde un timer y no tienen cron nocturno)")
    args = parser.parse_args()
    try:
        code = run(args)
    except FailClosedError as exc:
        print(_cita(f"fail-closed: {exc}"), file=sys.stderr)
        return 2
    return code


if __name__ == "__main__":
    sys.exit(main())
