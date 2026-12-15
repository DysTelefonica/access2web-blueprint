#!/usr/bin/env python3
"""Gate de contrato de PR y commits (#193): HR-6/7/8/14/31/84/88. Sin procesos.

La API solo se consulta en modo vivo (#938): etiquetas, cuerpo y, para HR-84,
la identidad de los autores de los commits (#1433).

El gate no ejecuta `git`: el workflow genera los datos del rango y se los pasa
por fichero (`--changed-files`, `--numstat-file`, `--commits-file`,
`--tracked-files`, `--diff-file`), de modo que un consumer lo copia byte a byte sin hallazgos
de S603/S607 (DysTelefonica/team-skills#753). Un fichero necesario que falta
sale 2 (HR-3)."""

import argparse
import fnmatch
import importlib.util
import json
import os
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path

# Fuente única del presupuesto (#931): la regla A1 la comparte con pr-size.
# A1 es el único check de tamaño en CI (#1396): pr-size es medida local.
# Las exclusiones (lockfiles, `odd/tasks/*.md` de #1611, generados) viven allí.
# Exención de Dependabot (#1726): su título lo genera GitHub; es la misma
# exención que el gate de rama concede a sus ramas.
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "dependabot"))
from dependabot import is_dependabot_pr  # noqa: E402

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "budget"))
from vendored_budget import (  # noqa: E402
    VENDORED_ROOTS,
    budget_lines,
    generated_patterns,
    parse_origins,
    vendored_lines,
)

# #1755: la HR y la ruta del gate; cada mensaje de error o hallazgo las cita.
GATE_HR = "HR-54.1"
GATE_RUTA = "assets/pr-contract/check_pr_contract.py"


def _cita(mensaje):
    """#1755: antepone la HR y la ruta del gate a un mensaje de error o hallazgo."""
    prefijo = f"[{GATE_HR} {GATE_RUTA}]"
    texto = str(mensaje)
    return texto if texto.startswith(prefijo) else f"{prefijo} {texto}"


MIN_MERGE_PARENTS = 2


class EventFileMissingError(FileNotFoundError):
    def __init__(self, path):
        super().__init__(f"payload del evento ausente: {path}")


class PullRequestMissingError(TypeError):
    def __init__(self):
        super().__init__("el payload no contiene `pull_request`.")


class PolicyFileMissingError(FileNotFoundError):
    def __init__(self, path):
        super().__init__(f"política ausente: {path}")


class ChecksConfigError(ValueError):
    """`checks` declarado pero inválido: falla cerrado (exit 2)."""


class ChecksNotObjectError(ChecksConfigError, TypeError):
    def __init__(self):
        super().__init__("`checks` debe ser un objeto {comprobación: true|false}")


class UnknownChecksError(ChecksConfigError):
    def __init__(self, names, valid):
        super().__init__(
            f"`checks` nombra comprobaciones desconocidas: {', '.join(names)} "
            f"(válidas: {', '.join(valid)})")


class NonBooleanChecksError(ChecksConfigError, TypeError):
    def __init__(self, names):
        super().__init__(f"`checks` exige true, false o \"advise\"; no lo son: {', '.join(names)}")


class NoActiveChecksError(ChecksConfigError):
    def __init__(self):
        super().__init__("`checks` apaga todas las comprobaciones: ninguna activa")


class DocsEvidenceConfigError(ValueError):
    """`docs_evidence` declarado pero inválido: falla cerrado (exit 2)."""

    def __init__(self):
        super().__init__(
            "docs_evidence necesita 'pages' (lista de {page, covers}) y 'checklists' (objeto)")


# #938: el gate lee `labels` y `body` por API en vivo. Sin token o con la API
# caída, no se vuelve al payload del evento: se sale 2 (HR-3) con un motivo
# explícito. La llamada al API se delega a `runner-controls/github_rest.py`
# (cliente REST compartido del catálogo), que se carga por ruta con el
# mismo patrón que `check_docs_architecture` (consumers con pin y
# vendorizados lo encuentran igual).

OBSOLETE_NOTE = "payload obsoleto tras ediciones/re-runs del job"
_PAYLOAD_INCOMPLETE_MSG = "payload sin owner/repo o número"
_LABELS_NOT_LIST_MSG = "labels no es lista"
_PULL_NOT_OBJECT_MSG = "pull no es objeto"


def _load_github_rest():
    """Carga `runner-controls/github_rest.py` por ruta. Fail-closed (#938)."""
    rest_path = Path(__file__).resolve().parent.parent / "runner-controls" / "github_rest.py"
    if not rest_path.is_file():
        return None
    spec = importlib.util.spec_from_file_location(
        "pr_contract_github_rest", str(rest_path))
    if spec is None or spec.loader is None:
        return None
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)
    return module


_GITHUB_REST = _load_github_rest()
if _GITHUB_REST is None:
    print(_cita("ERROR: runner-controls/github_rest.py no esta en el catalogo "
          "(HR-3 fail-closed)."), file=sys.stderr)
    sys.exit(2)


def load_event(path):
    p = Path(path)
    if not p.is_file():
        raise EventFileMissingError(path)
    data = json.loads(p.read_text(encoding="utf-8"))
    pr = data.get("pull_request")
    if not isinstance(pr, dict):
        raise PullRequestMissingError
    return data, pr

def load_policy(path):
    p = Path(path)
    if not p.is_file():
        raise PolicyFileMissingError(path)
    return json.loads(p.read_text(encoding="utf-8"))


def fetch_pr_live(data, pr):
    """Lee labels y body actuales por API; fail-closed si no se puede.

    Delega a `runner-controls/github_rest.py` (cliente REST compartido del
    catálogo): valida el esquema, lee el token, paginata, lanza
    `GitHubApiError` en cualquier fallo. Las plantillas de error viven
    como constantes de módulo para no disparar TRY003 en el call site."""
    repo_full_name = (data.get("repository") or {}).get("full_name")
    number = pr.get("number")
    if not isinstance(repo_full_name, str) or not repo_full_name or \
            not isinstance(number, int):
        raise _GITHUB_REST.GitHubApiError(_PAYLOAD_INCOMPLETE_MSG)
    live_labels = _GITHUB_REST.get_json(
        f"/repos/{repo_full_name}/issues/{number}/labels")
    pull = _GITHUB_REST.get_json(
        f"/repos/{repo_full_name}/pulls/{number}")
    if not isinstance(live_labels, list):
        raise _GITHUB_REST.GitHubApiError(_LABELS_NOT_LIST_MSG)
    if not isinstance(pull, dict):
        raise _GITHUB_REST.GitHubApiError(_PULL_NOT_OBJECT_MSG)
    labels = [{"name": str(item.get("name", ""))} for item in live_labels
              if isinstance(item, dict)]
    # El título llega tal cual: si la API no lo trae, `None` significa «no se
    # mide», no «el PR no tiene título».
    return labels, pull.get("body") or "", pull.get("title")


def _same_file(a, b):
    """`a` y `b` nombran el mismo fichero (rutas resueltas)."""
    try:
        return Path(a).resolve() == Path(b).resolve()
    except (OSError, RuntimeError):
        return False


def use_live_api(event_file, pr, env):
    """#938/#996: ¿juzgar etiquetas y cuerpo vivos por API en vez de los del payload?

    El payload de un `pull_request` queda congelado al abrir el PR: un PR que se etiqueta
    después falla HR-6 aunque la etiqueta ya esté puesta cuando el job corre. Por eso:

    - `PR_CONTRACT_USE_LIVE_API=0`: opt-out explícito, siempre el payload.
    - `PR_CONTRACT_USE_LIVE_API=1`: siempre por API (sin token es fallo cerrado).
    - Sin la variable: por API si se juzga el evento real de Actions (`--event-file` es
      `GITHUB_EVENT_PATH`), el payload es de un `pull_request` y hay token. Los scripts
      locales, el propagador y la suite de parity pasan su propio fichero de evento y no
      cambian. Con la API caída o rechazada el gate falla cerrado (exit 2).
    """
    flag = env.get("PR_CONTRACT_USE_LIVE_API")
    if flag == "0":
        return False
    if flag == "1":
        return True
    actions_event = env.get("GITHUB_EVENT_PATH")
    has_token = bool(env.get("GITHUB_TOKEN") or env.get("GH_TOKEN"))
    return bool(actions_event and has_token and pr and _same_file(event_file, actions_event))


def read_data_file(path):
    """Texto de un fichero de datos del rango; ausente o ilegible: FileNotFoundError."""
    return Path(path).read_text(encoding="utf-8")


CHECK_NAMES = ("closes", "chain_context", "issue_links", "closure_tests",
               "docs_evidence", "budget", "commits", "ai_disclosure",
               "commit_identity", "deleted_tests", "pr_title")

#: Tipos convencionales del título de una PR (#1726, decisión del propietario del
#: 2026-11-16): el vocabulario del gate de rama y el de los commits (HR-14).
PR_TITLE_TYPES = ("build", "chore", "ci", "docs", "feat", "fix", "perf",
                   "refactor", "revert", "style", "test")

#: El vocabulario de los hosts no es el de los títulos: `type:feature` es `feat` y
#: `type:bug` es `fix`. Sin esta equivalencia, avisaría toda PR de la flota.
PR_TITLE_LABEL_ALIASES = {"feature": "feat", "bug": "fix"}

PR_TITLE_RX = re.compile(
    r"^(?P<type>" + "|".join(PR_TITLE_TYPES) + r")(?:\([^)]+\))?!?: \S")


def pr_title_type(title):
    """Tipo convencional del título de la PR; `None` si el título no lo es."""
    if not isinstance(title, str):
        return None
    match = PR_TITLE_RX.match(title.strip())
    return match.group("type") if match else None


def check_pr_title(pr, findings, advisories):
    """HR-93 (#1726): el tipo de la PR sale de su título convencional.

    Un título convencional válido basta para el merge; uno que no lo es bloquea
    con el motivo nombrado; y si una etiqueta lo contradice, manda el título."""
    title = pr.get("title")
    if is_dependabot_pr((pr.get("user") or {}).get("login"),
                        (pr.get("head") or {}).get("ref")):
        # El título de un PR de Dependabot lo genera GitHub («Bump ...»).
        print("PR-CONTRACT: HR-93 no se mide: el PR es de Dependabot y su título "
              "lo genera GitHub.", file=sys.stderr)  # sin-cita: aviso de otra HR, no bloquea
        return None
    ptype = pr_title_type(title)
    if ptype is None:
        if title is None:
            # Sin título no hay nada que medir (payload local): se dice y no se
            # bloquea, como HR-88 con su `--diff-file`.
            print("PR-CONTRACT: HR-93 no se mide: el payload no trae el título del PR.",
                  file=sys.stderr)  # sin-cita: aviso de otra HR, no bloquea
            return None
        if not title.strip():
            findings.append("HR-93: el PR no tiene título: el tipo de la PR sale "
                            "de su título convencional.")
            return None
        findings.append(
            f"HR-93: el título del PR no es convencional: «{title}». El tipo de la PR "
            f"sale del título (decisión del propietario, 2026-11-16): debe empezar por "
            f"«<tipo>: » o «<tipo>(<ámbito>): » con tipo en "
            f"{', '.join(PR_TITLE_TYPES)}.")
        return None
    for label in pr.get("labels", []):
        name = label.get("name") if isinstance(label, dict) else None
        if not isinstance(name, str) or not name.startswith("type:"):
            continue
        family = PR_TITLE_LABEL_ALIASES.get(name.split(":", 1)[1], name.split(":", 1)[1])
        if family != ptype:
            advisories.append(
                f"HR-93: la etiqueta {name} contradice el título «{title}» (tipo {ptype}); "
                "manda el título: la etiqueta `type:*` es opcional y no la exige el contrato.")
    return ptype

# #1113: comprobaciones que #1093 (R1/R2) retiraron del gate. `labels` estuvo
# en CHECK_NAMES hasta 938754363; `required_labels` era su campo de politica
# (nunca una clave de `checks`, pero una politica puede anidarla ahi). Una
# politica de consumer que las siga declarando (APAP_WEB, cadete) no puede
# romper el gate: se ignoran como no-op y avisan de una linea. Una clave que
# NUNCA existio sigue siendo un error de configuracion (exit 2): la deteccion
# de erratas no se pierde.
RETIRED_CHECK_NAMES = ("labels", "required_labels")
# #1786: valor de checks que corre la comprobación y solo avisa.
ADVISE = "advise"


def active_checks(policy):
    """#735: comprobaciones activas. Sin `checks` lo están todas; con `checks`,
    una ausente está activa y `false` la apaga. Valor inválido o ninguna
    activa: ChecksConfigError (HR-3, un gate sin nada que comprobar no da OK).

    #1113: una clave retirada se ignora como no-op y avisa en stderr; una clave
    que nunca existió sigue errorizando (exit 2)."""
    config = policy.get("checks")
    if config is None:
        return set(CHECK_NAMES)
    if not isinstance(config, dict):
        raise ChecksNotObjectError
    unknown = sorted(set(config) - set(CHECK_NAMES))
    retired = [name for name in unknown if name in RETIRED_CHECK_NAMES]
    if retired:
        print(_cita("PR-CONTRACT: comprobación retirada, se ignora; "
              f"quítala de la política: {', '.join(retired)}"), file=sys.stderr)
    typos = [name for name in unknown if name not in RETIRED_CHECK_NAMES]
    if typos:
        raise UnknownChecksError(typos, CHECK_NAMES)
    bad = sorted(name for name, value in config.items()
                 if name not in RETIRED_CHECK_NAMES and not isinstance(value, bool)
                 and value != ADVISE)
    if bad:
        raise NonBooleanChecksError(bad)
    active = {name for name in CHECK_NAMES if config.get(name, True)}
    # HR-84 (#1433) no cuenta: sin la API viva no mide nada, y un gate que solo
    # la tiene a ella daría OK sin comprobar nada en local (HR-3).
    # HR-88 (#1509) tampoco: sin `--diff-file` no mide nada.
    if not active - {"commit_identity", "deleted_tests"}:
        raise NoActiveChecksError
    return active


def advise_checks(policy):
    """#1786: nombres de `checks` con el valor `"advise"`: corren y solo avisan."""
    config = policy.get("checks")
    if not isinstance(config, dict):
        return set()
    return {name for name, value in config.items() if value == ADVISE}


def _sinks(policy, verdict):
    """#1786: name -> (lista de bloqueo, lista de aviso). Un control en `advise`
    escribe en ambas listas `verdict.advised`: corre y se imprime por stderr, pero
    no cambia el exit code."""
    advised = advise_checks(policy)
    return {
        name: (verdict.advised, verdict.advised) if name in advised
        else (verdict.findings, verdict.advisories)
        for name in CHECK_NAMES
    }


def _anchor_exists(text, anchor):
    slugs = {re.sub(r"[^\w\- ]", "", m.group(1)).strip().lower().replace(" ", "-")
             for m in re.finditer(r"^#{1,6}\s+(.*?)\s*#*$", text, re.M)}
    return anchor.lower() in slugs


def _required_checklists(ptype, label_types, checklists):
    """Claves de checklist que el PR debe enlazar (HR-93): las de su tipo."""
    keys = [f"type:{ptype}"] if ptype else []
    keys += [f"type:{label}" for label, title in PR_TITLE_LABEL_ALIASES.items()
             if title == ptype]
    for key in keys:
        if key in checklists:
            return {key}
    return {key for key in label_types if key in checklists}


def check_docs_evidence(pr, repo, files, policy, advisories):
    """#710 (HR-64): un PR que toca codigo cubierto por una pagina del mapa toca
    la pagina o lleva la seccion «Documentacion» no vacia (`files`: ficheros del
    rango, uno por elemento); las checklists por
    tipo de cambio existen y el cuerpo enlaza la de su tipo. Activacion por
    DECLARACION `docs_evidence` en la politica: sin ella avisa y no falla.
    #1093 R1 (decision del dueno, 2026-10-23): HR-64 es AVISO, no bloqueo: sus
    hallazgos van a `advisories` y no cambian el exit code."""
    config = policy.get("docs_evidence")
    if config is None:
        print("HR-64: docs_evidence no declarado en la politica; la evidencia de "
              "documentacion por PR todavia no se exige.", file=sys.stderr)  # sin-cita: aviso de otra HR, no bloquea
        return
    pages = config.get("pages") if isinstance(config, dict) else None
    checklists = config.get("checklists", {}) if isinstance(config, dict) else None
    if not isinstance(pages, list) or not pages or not isinstance(checklists, dict) \
            or not all(isinstance(p, dict) and p.get("page") and p.get("covers") for p in pages):
        raise DocsEvidenceConfigError
    reason = re.sub(r"<!--.*?-->", "", section_body(pr.get("body"), "Documentación"), flags=re.S).strip()
    for entry in pages:
        touched = [f for f in files if any(fnmatch.fnmatch(f, g) for g in entry["covers"])]
        if touched and entry["page"] not in files and not reason:
            advisories.append(
                f"HR-64: el PR toca {', '.join(touched)}, cubierto por {entry['page']}, y ni "
                "cambia la pagina ni lleva la seccion «Documentación» con el motivo.")
    body = pr.get("body") or ""
    label_types = {label["name"] for label in pr.get("labels", [])}
    required = _required_checklists(pr_title_type(pr.get("title")), label_types,
                                     checklists)
    for label, link in sorted(checklists.items()):
        path, _, anchor = link.partition("#")
        target = Path(repo) / path
        if not target.is_file() or (anchor and not _anchor_exists(target.read_text(encoding="utf-8"), anchor)):
            advisories.append(f"HR-64: la checklist de {label} apunta a {link} y no existe.")
        elif label in required and link not in body:
            advisories.append(f"HR-64: el cuerpo del PR ({label}) no enlaza su checklist {link}.")


# HR-7 (#1059): el gate decia «tiene o no tiene una palabra de cierre», no
# «cuáles». Un PR punta que declara `Closes #1056` y que ademas nombra
# `Closes #1035` al citar un ejemplo pasaba igual, y GitHub cerraba LAS DOS al
# mergearse: pasó con la PR 1058 de este repo, que habria cerrado la issue 1035
# —la que tenia trabajo pendiente— al mergearse. Cerrar varias issues en un PR
# punta es legitimo, asi que el veredicto NO cambia: lo que se agrega es la lista
# por `stderr`, para que la segunda issue se vea antes del merge. Con
# `chain:partial` el hallazgo de HR-7 no se toca: ahi la palabra de cierre ya es
# el aviso. La lista sale solo si hay MAS DE UNA issue, que es el caso
# sorprendente; un PR normal no paga ruido. Las nueve palabras clave son las de
# GitHub y las mismas que lee el mensaje de los commits (#1056).
# SAME. La clave `closes` es la de los avisos (HR-7); esta lista es solo
# visibilidad por `stderr`, asi que no toca el codigo de salida y ningun
# consumer se pone rojo por ella.
GITHUB_CLOSING_RX = re.compile(
    r"\b(?:close[sd]?|fix(?:e[sd])?|resolve[sd]?)\s*:?\s+#(\d+)", re.IGNORECASE)


def check_closes(pr, base, default_branch, policy, advisories):
    """HR-7: la palabra de cierre del cuerpo.

    #1172 (decision del dueno, 2026-10-24; auditoria #1093): HR-7 es AVISO, no
    bloqueo — sus hallazgos van a `advisories` y no cambian el exit code. La
    regla sigue viva y visible: la punta de cadena lleva `Closes #<issue>`, los
    intermedios `Refs #<issue>`, y el enlace a una issue del repo lo sigue
    exigiendo `issue-spec` (regla del dueno).
    """
    body = pr.get("body") or ""
    pattern = policy.get("closes_pattern", "Closes|Fixes|Resolves")
    requires = policy.get("chain_tip_requires_closes", True)
    chain_label = policy.get("chain_partial_label", "chain:partial")
    labels = {item["name"] for item in pr.get("labels", [])}
    rx = re.compile(rf"\b(?:{pattern})\s+#\d+", re.IGNORECASE)
    refs_rx = re.compile(r"\bRefs\s+#\d+", re.IGNORECASE)
    is_tip = base == default_branch
    has_closes = bool(rx.search(body))
    has_refs = bool(refs_rx.search(body))
    is_partial = chain_label in labels

    if is_partial:
        # Cadena apilada: Refs obligatorio, Closes prohibido.
        if not has_refs:
            advisories.append(
                "HR-7: el PR con etiqueta chain:partial debe llevar 'Refs #<issue>' "
                "en el cuerpo (la issue la cierra el PR punta de cadena)."
            )
        if has_closes:
            # cadete#1031: la palabra de cierre puede estar en cualquier parte
            # del cuerpo (un `follow-up: … closes #N` en Chain Context), y GitHub
            # cierra la issue igual al fusionar. Se cita la línea: el merge
            # gobernado la bloquea, y la CI tiene que decirlo antes (HR-86).
            lines = "; ".join(repr(line.strip()) for line in body.splitlines() if rx.search(line))
            advisories.append(
                "HR-7: el PR con etiqueta chain:partial no debe llevar "
                "'Closes #<issue>'; solo el PR punta de cadena la cierra. "
                f"El merge gobernado lo bloquea. Línea(s): {lines}."
            )
    elif is_tip and requires and not has_closes:
        advisories.append(
            "HR-7: el PR punta de cadena debe llevar 'Closes #<issue>' en el cuerpo."
        )
    elif not is_tip and has_closes:
        advisories.append(
            "HR-7: solo el PR punta de cadena lleva 'Closes #<issue>'; "
            "los PR encadenados intermedios no deben cerrar la issue."
        )
    # HR-7 (#1059): la lista, sin cambiar el veredicto. Con `chain:partial` ya
    # hay aviso por la palabra de cierre, asi que la nota solo aporta en el
    # punta, y solo cuando el cuerpo apuna a mas de una issue.
    targets = sorted(set(GITHUB_CLOSING_RX.findall(body)), key=int)
    if len(targets) > 1 and not is_partial:
        print(
            f"HR-7 AVISO: el cuerpo cierra {len(targets)} issues "
            f"({', '.join('#' + num for num in targets)}); GitHub las cerrara todas "
            f"al mergearse. Si solo debe cerrar una, quita de las demas la palabra "
            f"de cierre.",
            file=sys.stderr)  # sin-cita: aviso


# HR-7 (#1613): GitHub cierra la issue que sigue a la palabra de cierre en
# cualquier parte del cuerpo e ignora la negación que la precede: APAP_WEB#4075
# cerró #4039 con «It does not close #4039». Cada mención es un AVISO, porque una
# negación no se detecta de forma fiable. Si el mismo número lleva además
# `Refs #N`, el cuerpo se contradice y es un HALLAZGO que cita la línea
# (team-skills#1614 cerró #1592 con «the last one closes #1592»): solo compara
# números, no interpreta la frase.
CLOSING_MENTION_RX = re.compile(
    r"\b(?:close[sd]?|fix(?:e[sd])?|resolve[sd]?)\s*:?\s+"
    r"(?:https?://github\.com/(?P<url>[\w.-]+/[\w.-]+)/issues/"
    r"|(?P<repo>[\w.-]+/[\w.-]+)#|#)(?P<num>\d+)\b", re.IGNORECASE)


# HR-7 (#1816): la línea que describe la punta de la cadena
# (`... ──> cadete#1380 (Closes #1376)`) lleva la referencia del PR punta justo
# antes de la palabra de cierre, y ese número no es el de la issue cerrada.
TIP_BEFORE_CLOSING_RX = re.compile(r"#(?P<pr>\d+)[\s(]*$")
# La línea tiene que ser una línea de cadena (el separador del diagrama o la
# marca `chain:partial`), no prosa cualquiera: «see #13 closes #12» no nombra
# ninguna punta y su texto no cambia.
CHAIN_LINE_RX = re.compile(r"──>|chain:partial")


def check_closing_mentions(pr, data, findings, advisories):
    """HR-7 (#1613): avisa de cada issue que el cuerpo cierra; bloquea `Refs #N` + cierre de #N."""
    body = pr.get("body") or ""
    current = ((data.get("repository") or {}).get("full_name") or "").lower()
    refs = set(REFS_NUMBER_RX.findall(body))
    seen = set()
    for raw in body.splitlines():
        line = raw.strip()
        for match in CLOSING_MENTION_RX.finditer(line):
            owner_repo, num = match.group("url") or match.group("repo"), match.group("num")
            target = f"{owner_repo}#{num}" if owner_repo else f"#{num}"
            if target in seen:
                continue
            seen.add(target)
            own = not owner_repo or owner_repo.lower() == current
            if own and num in refs:
                tip = TIP_BEFORE_CLOSING_RX.search(line[:match.start()])
                if tip and tip.group("pr") != num and CHAIN_LINE_RX.search(line):
                    findings.append(
                        f"HR-7: el cuerpo dice `Refs #{num}` y la línea «{line}» cerraría "
                        f"#{num} al fusionar este PR: es contradictorio. La línea describe "
                        f"la punta de la cadena (el PR #{tip.group('pr')}), así que la "
                        "palabra de cierre está de más: quítela de esa línea y describa la "
                        "punta sin ella (por ejemplo `PR-N (la punta)`; la punta cierra la "
                        "issue en su propio cuerpo). "
                        f"Quitar el `Refs #{num}` no es opción: el eslabón lo necesita.")
                    continue
                findings.append(
                    f"HR-7: el cuerpo dice `Refs #{num}` y la línea «{line}» cierra #{num} "
                    "al fusionar el PR: es contradictorio. Quite la palabra de cierre o el "
                    f"`Refs #{num}`.")
            else:
                advisories.append(
                    f"HR-7: la línea «{line}» cierra {target} al fusionar el PR. GitHub "
                    "ignora la negación delante de la palabra de cierre; si no debe "
                    f"cerrarla, escriba `Refs {target}`.")

def size_exception_applied(pr, policy):
    """A1: la excepción de presupuesto la aplica solo el mantenedor cuando
    partir el PR rompería `main`. El gate verifica que la etiqueta
    `size:exception` está aplicada; la procedencia (mantenedor y motivo)
    vive en el cuerpo del PR bajo `## Excepción de tamaño` y la aplica un
    humano en GitHub, no este gate.

    Devuelve True si la etiqueta está aplicada, False en caso contrario.
    """
    label_name = policy.get("size_exception_label", "size:exception")
    labels = {item.get("name") for item in pr.get("labels", []) if isinstance(item, dict)}
    return label_name in labels


@dataclass(frozen=True)
class BudgetFigure:
    """La cifra que A1 mide y de qué parte es árbol vendorizado (#1133).

    `lines` son las líneas que cuentan para el presupuesto; `vendored` son las
    que caen bajo una raíz vendorizada (las que el mapa de origenes excluye) y
    `origins_supplied` dice si el gate recibió ese mapa. Los tres van juntos
    porque el hallazgo necesita los dos datos a la vez: sin el mapa, el árbol
    vendorizado cuenta hacia dentro del presupuesto (#931).
    """
    lines: int
    vendored: int = 0
    origins_supplied: bool = False


def check_budget(pr, figure, policy, findings):
    """A1: el presupuesto es 400 (adiciones + eliminaciones del PR, sin
    exclusiones). Si el diff lo supera, la única vía válida es la
    etiqueta `size:exception` aplicada por el coordinador del proyecto; el campo
    `size-exception-reason:` del cuerpo está retirado.

    Sin el mapa de orígenes (--origins-file) el árbol vendorizado cuenta
    hacia dentro del presupuesto (#931). Entonces el hallazgo nombra cuántas de
    esas líneas son vendorizadas y cómo pasar el mapa: sin ese dato, quien lee
    el fallo ve «527 > 400» y no sabe que sus 527 líneas son el catálogo que
    le trajo el canon (#1133).
    """
    budget = policy.get("review_budget_lines", 400)
    label_name = policy.get("size_exception_label", "size:exception")
    if figure.lines <= budget:
        return
    if not size_exception_applied(pr, policy):
        message = (
            f"A1: el diff supera el presupuesto ({figure.lines} > {budget}) y "
            f"no lleva la etiqueta '{label_name}' aplicada por el coordinador. "
            "Encadene PRs o pida al coordinador del proyecto la etiqueta tras responder las "
            "4 preguntas de '## Excepción de tamaño' en el cuerpo."
        )
        if figure.vendored and not figure.origins_supplied:
            roots = ", ".join(VENDORED_ROOTS)
            message += (
                f" Ojo: {figure.vendored} de esas líneas son del árbol vendorizado "
                f"({roots}), que NO cuenta para el presupuesto (#931): "
                "este gate no recibió el mapa de orígenes (--origins-file) y por "
                "eso las cuenta todas. Genere el mapa con "
                "assets/bin/origins_file.py y páselo con --origins-file (plantilla "
                "canónica: assets/templates/.github/workflows/pr-contract.yml.tmpl)."
            )
        findings.append(message)

# #944: los patrones de atribución de IA se aplicaban con `re.search(pat, msg,
# re.IGNORECASE)`, sin límite de palabra ni ancla, así que una palabra que
# CONTIENE el patrón disparaba el hallazgo: el marcador de «generado con» casa
# dentro de «regenerated with» (la redacción natural de un commit que describe
# una regeneración) y el guion hace lo mismo con el de co-autoría tras un `No-`
# o un `hand-`. El límite va en el PATRÓN, compilado una vez, y no en cada
# cadena: así la lista que declara cada consumer queda cubierta sin tocar su
# política. Se exige que la marca NO esté pegada a un carácter de palabra ni a
# un guion; el resto (inicio de línea, espacio, puntuación, emoji previo) sigue
# dando hallazgo, que es lo que cazan los trailers reales. Solo límite izquierdo:
# los tres patrones por defecto acaban en `:` o en letra, y un `\b` final
# dejaría de cazarlos. Los tres marcadores se listan en
# `pr-contract.policy.example.json`, no aquí: citarlos en el código los arrastra
# a los mensajes de commit, que es lo que este gate mide.
AI_ATTR_BOUNDARY = r"(?<![\w-])"
INLINE_FLAGS_RX = re.compile(r"^\(\?[aiLmsux]+\)")

def compile_ai_attribution(patterns):
    """Compila los patrones de `ai_attribution_patterns` exigiendo el límite
    izquierdo de #944. El cuerpo va en un grupo no capturante para que una
    alternancia del patrón (`a|b`) reciba el límite en las dos ramas, y un
    prefijo de flags en línea (`(?i)…`) se conserva delante porque Python exige
    los flags globales al principio de la expresión."""
    compiled = []
    for pat in patterns:
        m = INLINE_FLAGS_RX.match(pat)
        head, body = (pat[:m.end()], pat[m.end():]) if m else ("", pat)
        compiled.append(re.compile(f"{head}{AI_ATTR_BOUNDARY}(?:{body})", re.IGNORECASE))
    return compiled

def check_commits(messages, policy, findings):
    pattern = policy.get("conventional_commit_pattern",
                         r"^(feat|fix|docs|chore|ci|test|perf|refactor|revert|build|style)(\([^)]+\))?!?: ")
    ai_patterns = compile_ai_attribution(
        policy.get("ai_attribution_patterns",
                   ["Co-Authored-By:", "Generated-by:", "Generated with"]))
    # %P delante: un commit de merge no tiene asunto conventional —la regla
    # mide los commits de trabajo— y la disciplina de cadenas obliga a
    # sincronizar con `git merge origin/main` en vez de rebase (#333).
    for block in messages.split("---COMMIT-END---"):
        msg = block.strip()
        if not msg:
            continue
        parents, _, message = msg.partition("\n")
        subject = message.split("\n", 1)[0].strip()
        if len(parents.split()) < MIN_MERGE_PARENTS and not re.match(pattern, subject):
            findings.append(f"HR-14: commit no convencional: '{subject[:80]}'.")
        for pat in ai_patterns:
            if pat.search(msg):
                findings.append(f"HR-14: atribución de IA detectada en commit '{subject[:80]}'.")
                break


# HR-84 (#1433): HR-14 mide el TEXTO del commit; un agente que firma con una
# identidad propia (`pi-agent <pi-agent@local>`) lo pasaba entero y el commit
# quedaba sin persona detrás en GitHub. La identidad se mide por la API de
# commits de la PR: `author` es null cuando GitHub no vincula el autor a
# ninguna cuenta. Avisa por defecto (`advise`); bloquea con `mode: enforce`,
# que cada consumer declara cuando ya no le quedan PR abiertas con commits así
# y tiene sus bots en `allowed_bots`. Los merges no se juzgan, como en HR-14.
IDENTITY_MODES = ("advise", "enforce")
IDENTITY_PAGE_SIZE = 100
IDENTITY_MAX_PAGES = 3  # la API corta en 250 los commits de una PR
IDENTITY_FIX = (
    "Configure la identidad con `git config user.name` y `git config user.email` "
    "(un correo verificado de la cuenta o su dirección noreply de GitHub) y revise "
    "`GIT_AUTHOR_*`/`GIT_COMMITTER_*` en el entorno del agente. Un bot legítimo se "
    "declara en `commit_identity.allowed_bots` de la política.")
IDENTITY_ADVISE_NOTE = " Hoy avisa; bloqueará cuando la política declare `commit_identity.mode: enforce`."
_COMMITS_NOT_LIST_MSG = "HR-84: el listado de commits de la PR no es una lista"
_IDENTITY_NOT_OBJECT = "tiene que ser un objeto"
_IDENTITY_BOTS_NOT_LIST = "`allowed_bots` tiene que ser una lista de nombres o correos"


class CommitIdentityConfigError(ValueError):
    """`commit_identity` de la política mal formado (HR-3, exit 2)."""

    def __init__(self, detail):
        super().__init__(f"política `commit_identity` inválida: {detail}")


def identity_policy(policy):
    """(modo, identidades permitidas en minúsculas) de `commit_identity`."""
    config = policy.get("commit_identity", {})
    if not isinstance(config, dict):
        raise CommitIdentityConfigError(_IDENTITY_NOT_OBJECT)
    mode = config.get("mode", "advise")
    if mode not in IDENTITY_MODES:
        detail = f"`mode` es {mode!r}; vale {' o '.join(IDENTITY_MODES)}"
        raise CommitIdentityConfigError(detail)
    bots = config.get("allowed_bots", [])
    if not isinstance(bots, list) or not all(isinstance(b, str) and b.strip() for b in bots):
        raise CommitIdentityConfigError(_IDENTITY_BOTS_NOT_LIST)
    return mode, {b.strip().lower() for b in bots}


def fetch_pr_commits(data, pr):
    """Commits de la PR por API, página a página: `github_rest` solo pagina `/pulls`."""
    repo_full_name = (data.get("repository") or {}).get("full_name")
    number = pr.get("number")
    if not isinstance(repo_full_name, str) or not repo_full_name or \
            not isinstance(number, int):
        raise _GITHUB_REST.GitHubApiError(_PAYLOAD_INCOMPLETE_MSG)
    commits = []
    for page in range(1, IDENTITY_MAX_PAGES + 1):
        chunk = _GITHUB_REST.get_json(
            f"/repos/{repo_full_name}/pulls/{number}/commits"
            f"?per_page={IDENTITY_PAGE_SIZE}&page={page}")
        if not isinstance(chunk, list):
            raise _GITHUB_REST.GitHubApiError(_COMMITS_NOT_LIST_MSG)
        commits += chunk
        if len(chunk) < IDENTITY_PAGE_SIZE:
            break
    else:
        print(f"PR-CONTRACT: HR-84 mide solo los primeros {len(commits)} commits: la "
              "API no devuelve más de 250 por PR.", file=sys.stderr)  # sin-cita: aviso de otra HR, no bloquea
    return commits


def check_commit_identity(commits, identity, findings, advisories):
    """HR-84: cada commit de trabajo tiene un autor vinculado a una cuenta."""
    mode, allowed = identity
    sink = findings if mode == "enforce" else advisories
    note = "" if mode == "enforce" else IDENTITY_ADVISE_NOTE
    for item in commits:
        if not isinstance(item, dict):
            continue
        if len(item.get("parents") or []) >= MIN_MERGE_PARENTS:
            continue
        account = item.get("author")
        if isinstance(account, dict) and account.get("login"):
            continue
        author = (item.get("commit") or {}).get("author") or {}
        name, email = str(author.get("name", "")), str(author.get("email", ""))
        if name.lower() in allowed or email.lower() in allowed:
            continue
        sha = str(item.get("sha", ""))[:8] or "?"
        sink.append(f"HR-84: el commit {sha} tiene como autor «{name} <{email}>», "
                    f"que GitHub no vincula a ninguna cuenta. {IDENTITY_FIX}{note}")

# HR-7 (#1056): GitHub cierra una issue por el CUERPO del PR y también por los
# MENSAJES de commit, y HR-7 solo miraba el cuerpo. Un PR con `chain:partial`
# cuyo commit dice «(Closes #N)» cerraba su issue al mergearse con la cadena
# abierta: el PR 1050 cerró la issue 1035 con la fricción (c) pendiente —el
# timeline la registra cerrada por `commit_id: 27d6817d`, cinco segundos después
# del merge, y hubo que reabrirla— y el PR 1037 cerró la 1033 a medias. Se lee el
# MISMO texto que juzga HR-14, que el workflow genera con merge-base desde
# #1013: ni una llamada nueva a la API ni git dentro del gate. Las nueve palabras
# clave son las de GitHub, sin distinguir mayúsculas; un «close» sin «#N» no
# cierra nada y no dispara el hallazgo. La definición vive arriba, en
# `GITHUB_CLOSING_RX` (#1059): el cuerpo y los commits de un PR se riegan con la
# misma lista, porque es la misma lista de GitHub.


def check_closing_in_commits(messages, pr, policy, advisories):
    """HR-7 sobre los mensajes de commit: el intermedio no cierra la issue.

    Sin la etiqueta de intermedio no hace nada: en el PR punta `Closes #N` en el
    commit es exactamente lo que HR-7 pide. El aviso nombra el commit por su
    subject —el dato del rango es `%P%n%B`, sin SHA— y propone `Refs #N` con el
    número que el propio commit cita.
    #1172 (decision del dueno, 2026-10-24; auditoria #1093): es AVISO, no
    bloqueo: sus hallazgos van a `advisories` y no cambian el exit code.
    """
    label = policy.get("chain_partial_label", "chain:partial")
    if label not in {item["name"] for item in pr.get("labels", [])}:
        return
    for block in messages.split("---COMMIT-END---"):
        # El bloque es `%P` (parents) + `%B` (mensaje); el cierre se busca en el
        # mensaje entero porque GitHub también lee el cuerpo del commit.
        message = block.strip().partition("\n")[2]
        match = GITHUB_CLOSING_RX.search(message)
        if not match:
            continue
        subject = message.split("\n", 1)[0].strip()
        advisories.append(
            f"HR-7: el commit «{subject}» del PR con «{label}» lleva «{match.group(0)}»: "
            f"GitHub cierra la issue con los mensajes de commit, no solo con el cuerpo "
            f"del PR. Escriba `Refs #{match.group(1)}` en el mensaje del commit; el "
            f"cierre lo pone el PR punta de cadena (HR-7).")

CLOSES_RX = re.compile(r"\b(?:Closes|Fixes|Resolves)\s+#\d+", re.IGNORECASE)
# #334 (HR-53): el cierre se demuestra con una LISTA ESTRUCTURADA de entradas
# `ruta/al/fichero_de_test.ext` o `ruta::nombre_de_caso`. El formato libre
# dejaba pasar prosa —«test assert» da el token `assert`, presente en
# cualquier fichero de test— y a la vez producía falsos «no existe» con «test
# cubre». La ruta debe estar versionada (git ls-files) y el caso, DEFINIDO en
# ese fichero, no solo aparecer como subcadena. Un directorio de primer nivel
# puede empezar por punto (`.agents/...`) porque es una ruta relativa válida.
CLOSURE_ENTRY_RX = re.compile(
    r"`(\.?[A-Za-z0-9_][A-Za-z0-9_./-]*\.[A-Za-z0-9]+(?:::[A-Za-z_][A-Za-z0-9_]*)?)`")
TEST_FILE_RX = re.compile(
    r"(?:^|/)(?:tests?|__tests__|spec)/|(?:^|/)test_[^/]+$|_test\.[a-z]+$", re.IGNORECASE)
# Definiciones admitidas del caso, por ecosistema. `\b` y el nombre exacto: la
# subcadena no vale.
CASE_DEF_PATTERNS = (
    r"\bdef\s+{name}\b",                       # Python
    r"\bfunction\s+{name}\b",                  # JS/PHP
    r"\bfunc\s+{name}\b",                      # Go
    r"\b(?:it|test)\s*\(\s*['\"]{name}['\"]",  # JS/TS (Jest, Mocha)
)
DEFAULT_CLOSURE_HEADING = "Tests que prueban el cierre"
# #911: la forma «no aplica» — un cierre SIN test declara, con un encabezado
# estable, la evidencia que cubre el cierre. La evidencia es una ruta
# versionada en git (un documento, un ADR, un registro); no tiene que ser un
# fichero de test. Sin exención por etiqueta: la etiqueta la pone el autor del
# PR y no es una evidencia.
DEFAULT_CLOSURE_NOT_APPLICABLE_HEADING = "No aplica"
# #918: «No aplica» solo vale si TODOS los ficheros cambiados no son ejecutables.
# La política puede declarar `closure_not_applicable_paths`; un workflow o un
# script no entra por defecto. Patrones con `**` (cualquier profundidad) y `*`.
DEFAULT_NOT_APPLICABLE_PATHS = (
    "**/*.md", "docs/**", ".github/ISSUE_TEMPLATE/**", ".github/PULL_REQUEST_TEMPLATE.md")


@dataclass(frozen=True)
class ClosureData:
    """Lo que la comprobación de cierre necesita del repo y del rango (#918).

    `changed` es None si no llegó `--changed-files`: «No aplica» falla cerrado."""
    repo: Path
    tracked: frozenset
    changed: tuple | None
    not_applicable_paths: tuple


def section_body(body, heading):
    """Cuerpo de una sección del PR, por su encabezado (#334).

    Devuelve el texto entre el encabezado ``#... <heading>`` y el siguiente
    encabezado de nivel igual o superior, o ``""`` si la sección no existe.
    El encabezado se compara sin distinguir mayúsculas y sin espacios de
    sobra. Este es el parser COMPARTIDO de secciones del cuerpo: la
    disciplina de cadenas (#333) lo reutiliza para su bloque Chain Context,
    de modo que no haya dos parsers que puedan divergir.
    """
    if not isinstance(body, str) or not body.strip():
        return ""
    target = re.compile(r"^(#{1,6})\s*" + re.escape(heading.strip()) + r"\s*$",
                        re.IGNORECASE)
    lines = body.splitlines()
    start = level = None
    for index, line in enumerate(lines):
        matched = target.match(line.strip())
        if matched:
            start, level = index + 1, len(matched.group(1))
            break
    if start is None:
        return ""
    out = []
    for line in lines[start:]:
        following = re.match(r"^(#{1,6})\s+\S", line.strip())
        if following and len(following.group(1)) <= level:
            break
        out.append(line)
    return "\n".join(out).strip()


def closure_entries(text):
    """Entradas estructuradas de la sección: `ruta` o `ruta::caso`."""
    return CLOSURE_ENTRY_RX.findall(text)


def case_is_defined(repo, rel, case):
    """El caso está DEFINIDO en el fichero (no basta con que la cadena
    aparezca). Se lee solo ese fichero: nada de recorrer el árbol."""
    try:
        text = (Path(repo) / rel).read_text(encoding="utf-8", errors="ignore")
    except OSError:
        return False
    return any(re.search(pattern.format(name=re.escape(case)), text)
               for pattern in CASE_DEF_PATTERNS)


def glob_matches(rel, pattern):
    """Ruta contra un patrón: `**/` cualquier profundidad, `**` cualquier resto, `*` sin barra."""
    regex, i = "", 0
    while i < len(pattern):
        if pattern.startswith("**/", i):
            regex, i = regex + "(?:.*/)?", i + 3
        elif pattern.startswith("**", i):
            regex, i = regex + ".*", i + 2
        elif pattern[i] == "*":
            regex, i = regex + "[^/]*", i + 1
        else:
            regex, i = regex + re.escape(pattern[i]), i + 1
    return re.fullmatch(regex, rel) is not None


def not_applicable_scope_findings(data, heading, marker):
    """#918: «No aplica» solo vale si el PR no cambia nada ejecutable. Sin lista
    de cambios no se puede comprobar: falla cerrado."""
    if data.changed is None:
        return [f"HR-53: la sección '{heading}' declara '{marker}' y el gate no recibió "
                "la lista de ficheros cambiados (--changed-files): sin ella no puede "
                "comprobar que el cambio no es ejecutable."]
    if not data.changed:
        return [f"HR-53: la sección '{heading}' declara '{marker}' y el PR no cambia "
                "ningún fichero."]
    executable = [rel for rel in data.changed
                  if not any(glob_matches(rel, pat) for pat in data.not_applicable_paths)]
    if not executable:
        return []
    listed = ", ".join(f"`{rel}`" for rel in executable)
    return [f"HR-53: la sección '{heading}' declara '{marker}' y el PR cambia ficheros "
            f"ejecutables ({listed}): «{marker}» solo vale para documentación. Añada un "
            "test que pruebe el cambio y nómbrelo en la sección."]


def not_applicable_findings(data, heading, marker, evidence_text):
    """#911: la sección HR-53 declara «No aplica» y nombra la evidencia del
    cierre. La evidencia es una ruta versionada en git; no tiene que ser un
    fichero de test. Sin evidencia, la declaración no cierra nada. #918: y el
    cambio no puede ser ejecutable."""
    scope = not_applicable_scope_findings(data, heading, marker)
    if scope:
        return scope
    repo, tracked = data.repo, data.tracked
    entries = closure_entries(evidence_text)
    if not entries:
        return [
            f"HR-53: la sección '{heading}' declara '{marker}' y no nombra la "
            "evidencia del cierre: escriba la ruta del fichero que lo cubre, en el "
            "formato `ruta/al/fichero.ext`."]
    problems = []
    for entry in entries:
        rel, _, case = entry.partition("::")
        if rel not in tracked:
            problems.append(f"`{entry}` (la evidencia del cierre no está versionada en git)")
            continue
        if case and not case_is_defined(repo, rel, case):
            problems.append(f"`{entry}` (el caso '{case}' no está definido en {rel})")
    if problems:
        return [
            f"HR-53: la sección '{heading}' declara '{marker}' y la evidencia del "
            "cierre no prueba nada: " + "; ".join(problems) + "."]
    return []


def missing_section_finding(body, heading, marker):
    """#334/#911: el hallazgo cuando no hay sección HR-53 dentro del cuerpo."""
    if section_body(body, marker):
        return (f"HR-53: la declaración '{marker}' debe ir dentro de la sección "
                f"'{heading}'.")
    return (f"HR-53: el PR lleva 'Closes #<issue>' y no tiene la sección "
            f"'{heading}': el cierre lo demuestra el test que prueba el "
            "comportamiento, no el merge.")


def check_closure_tests(pr, data, policy, advisories):
    """#334 (HR-53): un PR que cierra una issue nombra el test que demuestra
    el comportamiento corregido, en formato estructurado y con el test
    existiendo de verdad (`tracked`: rutas de `git ls-files`). Un «debería estar arreglado» no cierra nada.
    #911: si el cierre no tiene test, la sección declara «No aplica» y nombra la
    evidencia del cierre (una ruta versionada); la etiqueta no exonera nada.
    #1093 R1 (decision del dueno, 2026-10-23): HR-53 es AVISO, no bloqueo: sus
    hallazgos van a `advisories` y no cambian el exit code."""
    body = pr.get("body") or ""
    if not CLOSES_RX.search(body):
        return
    heading = policy.get("closure_tests_heading", DEFAULT_CLOSURE_HEADING)
    marker = policy.get("closure_not_applicable_heading",
                        DEFAULT_CLOSURE_NOT_APPLICABLE_HEADING)
    text = section_body(body, heading)
    marker_text = section_body(text, marker) if text else ""
    if not text:
        advisories.append(missing_section_finding(body, heading, marker))
        return
    if marker_text:
        advisories.extend(not_applicable_findings(data, heading, marker, marker_text))
        return
    if section_body(body, marker):
        advisories.append(
            f"HR-53: la declaración '{marker}' debe ir dentro de la sección "
            f"'{heading}'.")
        return
    entries = closure_entries(text)
    if not entries:
        advisories.append(
            f"HR-53: la sección '{heading}' no tiene ninguna entrada en el "
            "formato `ruta/al/fichero_de_test.ext` o `ruta::nombre_de_caso`: "
            "la prosa no nombra un test.")
        return
    advisories.extend(structured_test_findings(data.repo, data.tracked, entries, heading))


def structured_test_findings(repo, tracked, entries, heading):
    """HR-53: cada entrada `ruta` o `ruta::caso` es un test versionado que existe."""
    problems = []
    for entry in entries:
        rel, _, case = entry.partition("::")
        if not TEST_FILE_RX.search(rel):
            problems.append(f"`{entry}` (no es un fichero de test)")
            continue
        if rel not in tracked:
            problems.append(f"`{entry}` (la ruta no está versionada en git)")
            continue
        if case and not case_is_defined(repo, rel, case):
            problems.append(f"`{entry}` (el caso '{case}' no está definido en {rel})")
    if not problems:
        return []
    return [f"HR-53: la sección '{heading}' nombra test(s) que no prueban nada: "
            + "; ".join(problems) + "."]


# #333: la sección Chain Context describe un PR con `chain:partial` y la punta de
# una cadena (base == rama por defecto). Sus campos son DATO y el gate los
# verifica: base contra baseRefName, posición y presupuesto con forma N/M, y
# exactamente un 📍 marcando el PR actual. #1093 R3: los hallazgos son AVISOS,
# no bloquean; la sección sigue en la plantilla como ayuda, sin forma obligatoria.
CHAIN_CONTEXT_HEADING = "Chain Context"
CHAIN_FIELDS = ("chain", "position", "base", "depends-on", "follow-up",
                "starts-at", "ends-with", "review-budget")
CHAIN_FIELD_RX = re.compile(r"^\s*-\s*([a-z][a-z0-9-]*)\s*:\s*(.*\S)\s*$", re.MULTILINE)
PAIR_RX = re.compile(r"^\d+\s*/\s*\d+$")
CHAIN_MARKER = "📍"
# #333 (auditoría de #352): el ENLACE de la issue es `Closes|Fixes|Resolves|Refs
# owner/repo#N`. Una mención informativa del cuerpo —citar una issue de Cadete
# como antecedente, por ejemplo— no es un enlace y no se juzga.
FOREIGN_LINK_RX = re.compile(
    r"\b(?:Closes|Fixes|Resolves|Refs)\s+([A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+)#(\d+)",
    re.IGNORECASE)


def chain_fields(text):
    """Campos `- nombre: valor` de la sección Chain Context."""
    return {m.group(1): m.group(2).strip() for m in CHAIN_FIELD_RX.finditer(text)}


def check_chain_context(pr, base, default_branch, policy, advisories):
    """#333: la cadena se declara como dato, no se reconstruye a mano. #1093 R3:
    cada desvío es un aviso (`advisories`), no un hallazgo que tumbe el PR."""
    body = pr.get("body") or ""
    labels = {item["name"] for item in pr.get("labels", [])}
    chain_label = policy.get("chain_partial_label", "chain:partial")
    if chain_label not in labels and base != default_branch:
        return  # ni forma parte de una cadena ni es su punta
    heading = policy.get("chain_context_heading", CHAIN_CONTEXT_HEADING)
    text = section_body(body, heading)
    if not text:
        advisories.append(
            f"HR-54: falta la sección '{heading}': un PR con '{chain_label}' y la punta "
            "de una cadena suelen declarar posición, base, dependencias y presupuesto, "
            "y marcar el PR actual con un 📍 (aviso, no bloquea).")
        return
    fields = chain_fields(text)
    missing = [name for name in CHAIN_FIELDS if not fields.get(name)]
    if missing:
        advisories.append(
            f"HR-54: la sección '{heading}' no declara: {', '.join(missing)} "
            f"(campos sugeridos: {', '.join(CHAIN_FIELDS)}).")
    declared_base = fields.get("base", "")
    if declared_base and declared_base != base:
        advisories.append(
            f"HR-54: 'base' declara {declared_base!r} y el PR se abre contra {base!r}: "
            "conviene alinearlo con baseRefName.")
    for name in ("position", "review-budget"):
        value = fields.get(name, "")
        if value and not PAIR_RX.match(value):
            advisories.append(
                f"HR-54: '{name}' debería tener la forma N/M (p. ej. 2/4) y declara {value!r}.")
    markers = text.count(CHAIN_MARKER)
    if markers != 1:
        advisories.append(
            f"HR-54: el diagrama de '{heading}' marca el PR actual con exactamente un "
            f"📍 y tiene {markers}.")


# #1190: cadena nueva. La punta declara `- chain: <id>` en su Chain Context y
# lista en `Closes` cada issue que sus eslabones (mismo id) referencian con `Refs`.
# Solo avisa (HR-7, #1172): el autor escribe la lista; el gate solo señala lo que falta.
CHAIN_ID_FIELD = "chain"
CHAIN_PULLS_PATH = "/repos/{repo}/pulls?state=all&per_page=100"
CHAIN_LISTING_MSG = "listado de PR no es una lista"
REFS_NUMBER_RX = re.compile(r"\bRefs\s+#(\d+)", re.IGNORECASE)


def _chain_id(body, heading):
    return chain_fields(section_body(body or "", heading)).get(CHAIN_ID_FIELD, "")


def chain_closes_findings(tip_body, siblings, policy):
    """Avisos de la punta de una cadena nueva: `Refs` de sus eslabones que no lleva en `Closes`.

    `siblings` son PR de la misma cadena (mismo `chain:`); los que no coinciden se ignoran.
    Una cadena sin `chain:` en la punta no es nueva y no se mide.
    """
    heading = policy.get("chain_context_heading", CHAIN_CONTEXT_HEADING)
    chain_id = _chain_id(tip_body, heading)
    if not chain_id:
        return []
    refs = set()
    for sibling in siblings:
        if _chain_id(sibling.get("body"), heading) == chain_id:
            refs.update(REFS_NUMBER_RX.findall(sibling.get("body") or ""))
    closes = set(GITHUB_CLOSING_RX.findall(tip_body or ""))
    missing = sorted(refs - closes, key=int)
    if not missing:
        return []
    return [
        f"HR-7: los eslabones de la cadena '{chain_id}' referencian "
        f"{', '.join('#' + num for num in missing)} y la punta no lo cierra con Closes; "
        "añádalo a la lista de Closes del cuerpo o quítelo del alcance de la cadena."]


def check_chain_closes(pr, data, policy, advisories, fetch=None):
    """#1190: lee las PR de la cadena por API y añade los avisos de `chain_closes_findings`.

    Sin token no hay API y el chequeo se omite. Un fallo de la API es un aviso, no un
    bloqueo. Lee las 100 PR más recientes: una cadena más antigua no se mide completa.
    """
    heading = policy.get("chain_context_heading", CHAIN_CONTEXT_HEADING)
    body = pr.get("body") or ""
    chain_id = _chain_id(body, heading)
    if not chain_id:
        return
    if not (os.environ.get("GH_TOKEN") or os.environ.get("GITHUB_TOKEN")):
        return
    repo = (data.get("repository") or {}).get("full_name") or ""
    number = pr.get("number")
    fetch = fetch or fetch_chain_siblings
    try:
        siblings = fetch(repo, number)
    except _GITHUB_REST.GitHubApiError:
        # El texto de la excepción lleva un id de petición que cambia en cada llamada: no va al aviso.
        advisories.append(
            f"HR-7: no se pudo leer la cadena '{chain_id}' por API; aviso, no bloquea.")
        return
    advisories.extend(chain_closes_findings(body, siblings, policy))


def fetch_chain_siblings(repo, number):
    """PR del mismo repo sin la punta (`number`), leídas por API; el cliente pagina el listado."""
    listing = _GITHUB_REST.get_json(CHAIN_PULLS_PATH.format(repo=repo))
    if not isinstance(listing, list):
        raise _GITHUB_REST.GitHubApiError(CHAIN_LISTING_MSG)
    return [p for p in listing if isinstance(p, dict) and p.get("number") != number]


# #876: la asistencia de IA se declara en el CUERPO del PR; los commits no llevan
# atribución (HR-14). Vacía o solo con el comentario de la plantilla no cuenta.
AI_DISCLOSURE_HEADING = "Asistencia de IA"
AI_DISCLOSURE_TEXT_RX = re.compile(r"[^\W\d_]")  # al menos una letra


def check_ai_disclosure(pr, advisories):
    """#876: el cuerpo del PR declara la asistencia de IA en su sección. Ausente,
    vacía o solo con comentarios HTML avisa; «ninguna» o una descripción pasan.
    #1093 R9: es un aviso, no un bloqueo: la sección la sigue poniendo el agente."""
    text = re.sub(r"<!--.*?-->", "", section_body(pr.get("body"), AI_DISCLOSURE_HEADING),
                  flags=re.S).strip()
    if not AI_DISCLOSURE_TEXT_RX.search(text):
        advisories.append(
            f"HR-14: falta la sección '{AI_DISCLOSURE_HEADING}' en el cuerpo del PR, o está "
            "vacía: escriba «ninguna» o la herramienta de IA y la parte que ayudó. La "
            "declaración va en el PR, no en los commits.")


# HR-88 (#1509, ardelperal/APAP_WEB#3440): por cada `def test_` que el diff de la PR
# (`--diff-file`) borra sin reaparecer en otro test, si el módulo que probaba sigue en
# la cabeza con el símbolo usado y lo importa un fichero que no es de test, avisa con
# `::warning::` salvo sección «Cobertura movida» no vacía. Nunca bloquea.
DEFAULT_MOVED_COVERAGE_HEADING = "Cobertura movida"
TEST_DEF_RX = re.compile(r"^(\s*)(?:async\s+)?def\s+(test_\w+)\s*\(")
IMPORT_FROM_RX = re.compile(r"^\s*from\s+(\.*[\w.]*)\s+import\s+(.+)$")
IMPORT_RX = re.compile(r"^\s*import\s+(.+)$")
HUNK_BREAK = None


def parse_unified_diff(text):
    """{fichero: (líneas borradas, líneas añadidas)} de un `git diff -U0`.

    Las líneas borradas de cada hunk se separan con `HUNK_BREAK` para que el cuerpo
    de un test no se junte con el del hunk siguiente."""
    files, current, in_hunk, old_path = {}, None, False, None
    for line in text.splitlines():
        if line.startswith("diff --git "):
            current, in_hunk, old_path = None, False, None
        elif not in_hunk and line.startswith("--- "):
            old_path = line[4:].strip()
        elif not in_hunk and line.startswith("+++ "):
            new_path = line[4:].strip()
            path = new_path if old_path in (None, "/dev/null") else old_path
            current = files.setdefault(path.split("/", 1)[1] if "/" in path else path, ([], []))
        elif line.startswith("@@") and current is not None:
            in_hunk = True
            current[0].append(HUNK_BREAK)
        elif in_hunk and current is not None and line[:1] in ("-", "+"):
            current[0 if line[0] == "-" else 1].append(line[1:])
    return files


def deleted_test_bodies(removed):
    """{test: líneas de su cuerpo} de los `def test_` que aparecen entre las borradas."""
    tests, name, indent = {}, None, ""
    for line in removed:
        if line is HUNK_BREAK:
            name = None
            continue
        match = TEST_DEF_RX.match(line)
        if match:
            indent, name = match.group(1), match.group(2)
            tests[name] = []
        elif name and line.strip() and len(line) - len(line.lstrip()) <= len(indent):
            name = None
        elif name:
            tests[name].append(line)
    return tests


def _logical_import_lines(lines):
    """Une las importaciones entre paréntesis en una sola línea."""
    out, pending = [], ""
    for line in lines:
        if line is HUNK_BREAK:
            pending = ""
            continue
        if pending:
            pending += " " + line.strip()
            if ")" in line:
                out.append(pending)
                pending = ""
        elif ("import" in line and "(" in line and ")" not in line):
            pending = line.strip()
        else:
            out.append(line)
    return out


def _resolve_relative(module, test_path):
    dots = len(module) - len(module.lstrip("."))
    if not dots:
        return module
    package = test_path.split("/")[:-1]
    package = package[:len(package) - (dots - 1)] if dots > 1 else package
    rest = module[dots:]
    return ".".join([*package, rest] if rest else package)


def _alias(parts, default):
    """`x as y` liga `y`; sin `as`, el nombre por defecto."""
    return parts[-1] if parts[-2:-1] == ["as"] else default


def import_bindings(lines, test_path):
    """[(nombre ligado, módulo con puntos, símbolo o None)] de las importaciones."""
    bindings = []
    for line in _logical_import_lines(lines):
        match = IMPORT_FROM_RX.match(line)
        if match:
            module = _resolve_relative(match.group(1), test_path)
            for item in match.group(2).replace("(", " ").replace(")", " ").split(","):
                parts = item.split()
                if parts and parts[0] != "*":
                    bound = _alias(parts, parts[0])
                    bindings.append((bound, module, parts[0]))
            continue
        match = IMPORT_RX.match(line)
        if match:
            for item in match.group(1).split(","):
                parts = item.split()
                if parts:
                    bound = _alias(parts, parts[0].split(".")[0])
                    bindings.append((bound, parts[0], None))
    return bindings


def module_path(module, tracked):
    """Ruta versionada del módulo (`a.b` → `a/b.py` o `a/b/__init__.py`, también bajo `src/`)."""
    if not module:
        return None
    base = module.replace(".", "/")
    for candidate in (f"{base}.py", f"{base}/__init__.py"):
        if candidate in tracked:
            return candidate
        nested = sorted(rel for rel in tracked if rel.endswith("/" + candidate))
        if nested:
            return nested[0]
    return None


class _HeadTree:
    """Lectura perezosa del árbol de la cabeza: el gate no ejecuta git."""

    def __init__(self, repo, tracked):
        self.repo, self.tracked, self._cache = Path(repo), tracked, {}

    def text(self, rel):
        if rel not in self._cache:
            try:
                self._cache[rel] = (self.repo / rel).read_text(encoding="utf-8", errors="ignore")
            except OSError:
                self._cache[rel] = ""
        return self._cache[rel]

    def referrer(self, module, path):
        """Primer fichero Python versionado, sin ser de test, que importa el módulo."""
        leaf = module.rsplit(".", 1)[-1]
        dotted = re.compile(rf"(?<![\w.]){re.escape(module)}(?![\w])")
        relative = re.compile(
            rf"^\s*(?:from\s+\.+(?:[\w.]*\.)?{re.escape(leaf)}\s+import\b"
            rf"|from\s+\.+[\w.]*\s+import\s+.*\b{re.escape(leaf)}\b)", re.M)
        for rel in sorted(self.tracked):
            if rel == path or not rel.endswith(".py") or TEST_FILE_RX.search(rel):
                continue
            text = self.text(rel)
            if dotted.search(text) or relative.search(text):
                return rel
        return None


def _targets(body, bindings, tree):
    """Módulos versionados que el test probaba: [(módulo, ruta, símbolos usados)]."""
    local = []
    for bound, module, symbol in bindings:
        path = module_path(module, tree.tracked)
        submodule = module_path(f"{module}.{symbol}", tree.tracked) if symbol else None
        if submodule:
            module, path, symbol = f"{module}.{symbol}", submodule, None
        if path and not TEST_FILE_RX.search(path):
            local.append((bound, module, path, symbol))
    text = "\n".join(body)
    used = [item for item in local if re.search(rf"\b{re.escape(item[0])}\b", text)]
    targets = {}
    for _bound, module, path, symbol in used or local:
        targets.setdefault((module, path), set())
        if symbol and used:
            targets[(module, path)].add(symbol)
    return [(module, path, symbols) for (module, path), symbols in sorted(targets.items())]


def deleted_tests_findings(diff_text, tree):
    """HR-88: (test, módulo, fichero que lo referencia) por cada test borrado de código en uso."""
    files = parse_unified_diff(diff_text)
    added = {match.group(2) for _removed, adds in files.values() for line in adds
             if (match := TEST_DEF_RX.match(line))}
    findings = []
    for rel, (removed, _adds) in sorted(files.items()):
        if not rel.endswith(".py") or not TEST_FILE_RX.search(rel):
            continue
        head = tree.text(rel) if rel in tree.tracked else ""
        bindings = import_bindings([*head.splitlines(), HUNK_BREAK, *removed], rel)
        for name, body in deleted_test_bodies(removed).items():
            if name in added or re.search(rf"\bdef\s+{name}\b", head):
                continue
            for module, path, symbols in _targets(body, bindings, tree):
                source = tree.text(path)
                if symbols and not any(re.search(rf"\b{re.escape(s)}\b", source) for s in symbols):
                    continue
                referrer = tree.referrer(module, path)
                if referrer:
                    findings.append((f"{rel}::{name}", module, referrer))
    return findings


def check_deleted_tests(pr, diff_text, tree, policy, warnings):
    """HR-88 (#1509): aviso `::warning::` por test borrado de un módulo en uso.

    Sin bloqueo: la sección «Cobertura movida» no vacía del cuerpo lo silencia."""
    heading = policy.get("moved_coverage_heading", DEFAULT_MOVED_COVERAGE_HEADING)
    reason = re.sub(r"<!--.*?-->", "", section_body(pr.get("body"), heading), flags=re.S)
    if AI_DISCLOSURE_TEXT_RX.search(reason):
        return
    for test, module, referrer in deleted_tests_findings(diff_text, tree):
        warnings.append(
            f"HR-88: la PR borra `{test}` y el módulo `{module}` que probaba sigue en uso "
            f"(lo importa `{referrer}`). Diga en la sección «{heading}» del cuerpo dónde "
            "está ahora esa cobertura (aviso, no bloquea).")


def check_issue_links(pr, data, findings):
    """#333: el enlace de la issue no enlaza una issue de otro repositorio; una
    mención informativa del cuerpo no es un enlace. Cerrar y referenciar el
    mismo número no es un fallo aquí ni en issue-spec: el aviso que añadió #787 lo retiró `47f74411` (Refs #840)."""
    body = pr.get("body") or ""
    current = (data.get("repository") or {}).get("full_name") or ""
    for owner_repo, number in sorted(set(FOREIGN_LINK_RX.findall(body))):
        if owner_repo != current:
            findings.append(
                f"HR-54: enlace a una issue de otro repositorio "
                f"({owner_repo}#{number}): el enlace apunta al repositorio del PR.")


@dataclass
class Verdict:
    """Lo que el gate acumula: `findings` bloquean, `advisories` avisan.

    #1786: `advised` son los hallazgos de un control en `advise`: salen por
    stderr y no cambian el exit code.

    #1172: un mismo objeto lleva las dos listas, para que las comprobaciones
    que assinan a una de ellas no crezcan en argumentos (PLR0913).
    """

    findings: list = field(default_factory=list)
    advisories: list = field(default_factory=list)
    advised: list = field(default_factory=list)
    warnings: list = field(default_factory=list)  # HR-88 (#1509): `::warning::`


def _pin_output_encoding() -> None:
    """Pin stdout/stderr to UTF-8: la salida no debe depender del locale."""
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")


# Cada comprobación activa que lee el rango git exige su fichero de datos; la
# ausencia sale 2 (HR-3), nunca pasa en silencio.
DATA_FLAGS = (
    ("closure_tests", "tracked_files", "--tracked-files"),
    ("docs_evidence", "changed_files", "--changed-files"),
    ("budget", "numstat_file", "--numstat-file"),
    ("commits", "commits_file", "--commits-file"),
)


def _load_inputs(args):
    """Evento y política; (data, pr, policy, error). `error` es el mensaje de salida 2."""
    try:
        data, pr = load_event(args.event_file)
    except (FileNotFoundError, ValueError, TypeError) as exc:
        return None, None, None, str(exc)
    except json.JSONDecodeError as exc:
        return None, None, None, f"payload JSON inválido: {exc}"
    try:
        policy = load_policy(args.policy_file)
    except (FileNotFoundError, json.JSONDecodeError) as exc:
        return None, None, None, f"política ilegible: {exc}"
    return data, pr, policy, None


def _load_range_data(args, active):
    """Textos de los ficheros del rango que las comprobaciones activas necesitan."""
    texts = {}
    if getattr(args, "changed_files", None) and "docs_evidence" not in active:
        try:
            texts["changed_files"] = read_data_file(args.changed_files)
        except OSError as exc:
            return None, f"--changed-files ilegible: {exc}"
    for check, attr, flag in DATA_FLAGS:
        if check not in active:
            continue
        path = getattr(args, attr)
        if not path:
            return None, f"la comprobación '{check}' está activa y falta {flag} (el gate no ejecuta git)."
        try:
            texts[attr] = read_data_file(path)
        except OSError as exc:
            return None, f"{flag} ilegible: {exc}"
    if "budget" in active:
        error = _load_budget_extras(args, texts)
        if error:
            return None, error
    if "deleted_tests" in active:
        _load_deleted_tests_data(args, texts)
    return texts, None


#: Ficheros opcionales de A1: el mapa de orígenes (#931) y el `.gitattributes` de la base (#1440).
BUDGET_EXTRAS = (("origins_file", "--origins-file"), ("gitattributes_file", "--gitattributes-file"))


def _load_budget_extras(args, texts):
    """Lee los ficheros opcionales de A1 que se pasaron; devuelve el error o ``None``."""
    for attr, flag in BUDGET_EXTRAS:
        path = getattr(args, attr, None)
        if not path:
            continue
        try:
            texts[attr] = read_data_file(path)
        except (OSError, UnicodeDecodeError) as exc:
            return f"{flag} ilegible: {exc}"
    return None


# HR-94 (#1924): una afirmación de decisión del dueño («aceptado por el dueño», «decisión
# del dueño», «owner accepted»…) lleva en la misma línea un enlace al registro: número de
# PR o issue, URL de GitHub o id de coord. «pendiente del dueño» nunca se bloquea. Bloquea
# siempre, también con Dependabot. No cuentan los comentarios HTML ni los bloques con ```.
OWNER_CLAIM_RX = re.compile(
    r"\b(?:acept|aprob|decid)\w*\s+por\s+(?:el|la|los|las)\s+due[ñn][oa]s?\b"
    r"|\bdecisi[óo]n\s+del\s+due[ñn][oa]s?\b"
    r"|\bel\s+due[ñn][oa]s?\s+(?:(?:no|lo|la|los|las|ya|ha|han)\s+)*(?:acept|aprueb|aprob|decid)\w*"
    # #1926: orden inverso, «aceptado por el dueño», «lo aceptó el dueño», «aprobado (por el dueño)».
    r"|\b(?:acept|aprob|decid)\w*\W+(?:\w+\W+){0,2}el\s+due[ñn][oa]s?\b"
    r"|\bowner(?:'s)?\s+(?:decision|accepted|approved|decided)\b",
    re.IGNORECASE)
OWNER_PENDING_RX = re.compile(r"\bpendiente\b[^\n]*\bdue[ñn][oa]s?\b|\bpending\s+owner\b", re.IGNORECASE)
REGISTRY_LINK_RX = re.compile(
    r"https?://github\.com/\S+/(?:issues|pull|pulls|discussions)/\d+"
    r"|#\d+|\b[\w.-]+/[\w.-]+#\d+|\b\d{8}T\d{6}Z-\d+\b")
OWNER_FRAGMENT_RX = re.compile(r"(?:^|/)changelog\.d/(?!README\.md$)[^/]+\.md$")


def _owner_claim_lines(text):
    """(número, línea) de lo que cuenta: sin comentarios HTML ni bloques de código."""
    text = re.sub(r"<!--.*?-->", lambda m: re.sub(r"[^\n]", " ", m.group(0)), text or "", flags=re.S)
    out, fence = [], False
    for number, line in enumerate(text.split("\n"), 1):
        if line.lstrip().startswith("```"):
            fence = not fence
        elif not fence:
            out.append((number, line))
    return out


def _owner_claim_findings(text, where):
    findings = []
    for number, line in _owner_claim_lines(text):
        if not OWNER_CLAIM_RX.search(line) or OWNER_PENDING_RX.search(line):
            continue
        if REGISTRY_LINK_RX.search(line):
            continue
        findings.append(
            f"HR-94: la línea {number} de {where} afirma una decisión del dueño sin enlace al "
            f"registro en esa misma línea: «{line.strip()[:120]}». Añada el enlace (PR, issue, "
            "comentario, #N o id de coord) o escriba «pendiente del dueño» "
            "(personal/ardelperal/ci-pattern/SKILL.md).")
    return findings


def check_owner_decision_body(pr, findings):
    """HR-94: el cuerpo del PR no afirma una decisión del dueño sin enlace en su línea."""
    findings.extend(_owner_claim_findings(pr.get("body") or "", "el cuerpo del PR"))


def check_owner_decision_fragments(repo, changed, findings):
    """HR-94: cada fragmento `changelog.d/*.md` cambiado en el PR pasa la misma regla.
    Un fragmento que no cambia no se mide. Si no se puede leer, bloquea (HR-3)."""
    for rel in changed:
        if not OWNER_FRAGMENT_RX.search(rel):
            continue
        path = Path(repo) / rel
        if not path.is_file():
            continue
        try:
            text = path.read_text(encoding="utf-8")
        except (OSError, UnicodeDecodeError) as exc:
            findings.append(f"HR-94: no se puede leer {rel} para medir la afirmación del dueño: {exc}")
            continue
        findings.extend(_owner_claim_findings(text, rel))


def _pr_level_checks(active, data, pr, ctx, verdict):
    """Comprueba el nivel de PR: `verdict.findings` bloquean, `verdict.advisories` avisan.

    Los avisos se acumulan en el veredicto que recibe el llamante (#1093,
    #1172): no cambian el exit code.
    """
    _repo, policy = ctx
    base_ref = pr.get("base", {}).get("ref", "main")
    default_branch = data.get("repository", {}).get("default_branch", "main")
    sinks = _sinks(policy, verdict)
    # #1172: HR-7 avisa (no bloquea), como HR-53, HR-64, HR-54 y la asistencia
    # de IA. El enlace a la issue lo sigue exigiendo `issue-spec`.
    if "closes" in active:
        _, notes = sinks["closes"]
        check_closes(pr, base_ref, default_branch, policy, notes)
        check_closing_mentions(pr, data, sinks["closes"][0], notes)
    # #1093 R3/R9: Chain Context y Asistencia de IA avisan; no bloquean.
    if "chain_context" in active:
        check_chain_context(pr, base_ref, default_branch, policy, sinks["chain_context"][1])
    if "closes" in active:
        check_chain_closes(pr, data, policy, sinks["closes"][1])
    if "issue_links" in active:
        check_issue_links(pr, data, sinks["issue_links"][0])
    # HR-93 (#1726): el tipo de la PR sale de su titulo convencional; bloquea
    # si el titulo no lo es (HR-92: check nuevo que bloquea, dentro del job
    # `pr-gate`, que ya es requerido). Va por su sink (#1786): advise lo avisa.
    if "pr_title" in active:
        check_pr_title(pr, sinks["pr_title"][0], sinks["pr_title"][1])
    if "ai_disclosure" in active:
        check_ai_disclosure(pr, sinks["ai_disclosure"][1])
    # HR-94 (#1924): bloquea siempre, sin pasar por la política de avisos.
    check_owner_decision_body(pr, verdict.findings)


def closure_data(repo, texts, policy):
    """ClosureData desde los textos del rango (#918). Política inválida: sin rutas
    no ejecutables, así que «No aplica» falla (cerrado)."""
    raw = policy.get("closure_not_applicable_paths", DEFAULT_NOT_APPLICABLE_PATHS)
    paths = tuple(raw) if isinstance(raw, (list, tuple)) and all(
        isinstance(x, str) for x in raw) else ()
    changed = None
    if "changed_files" in texts:
        changed = tuple(line for line in texts["changed_files"].split("\n") if line)
    return ClosureData(Path(repo), frozenset(texts["tracked_files"].split("\n")),
                       changed, paths)


def _range_checks(active, pr, ctx, texts, verdict):
    """Comprobaciones sobre el rango git; `DocsEvidenceConfigError` sube a main.
    #1093 R1: HR-53 y HR-64 avisan; #1172: HR-7 también (cuerpo y commits).
    El resto sigue bloqueando. Los avisos se acumulan en el veredicto que
    recibe el llamante."""
    repo, policy = ctx
    sinks = _sinks(policy, verdict)
    # HR-94 (#1924): los fragmentos cambiados del PR; sin --changed-files no se miden.
    if "changed_files" in texts:
        check_owner_decision_fragments(repo, texts["changed_files"].split(), verdict.findings)
    if "closure_tests" in active:
        check_closure_tests(pr, closure_data(repo, texts, policy), policy,
                            sinks["closure_tests"][1])
    if "docs_evidence" in active:
        check_docs_evidence(pr, repo, texts["changed_files"].split(), policy,
                            sinks["docs_evidence"][1])
    if "budget" in active:
        origins = parse_origins(texts["origins_file"]) if "origins_file" in texts else None
        figure = BudgetFigure(
            lines=budget_lines(texts["numstat_file"], origins,
                               generated_patterns(texts.get("gitattributes_file", ""))),
            vendored=vendored_lines(texts["numstat_file"]),
            origins_supplied=origins is not None,
        )
        check_budget(pr, figure, policy, sinks["budget"][0])
    if "commits" in active:
        check_commits(texts["commits_file"], policy, sinks["commits"][0])
        # HR-7 (#1056) sobre el mismo texto: cuelga de `commits` porque comparte
        # el fichero de datos, así la política lo apaga con la clave que ya usa
        # para HR-14 y el contrato `checks` no crece. #1172: avisa.
        check_closing_in_commits(texts["commits_file"], pr, policy, sinks["commits"][1])
    if "deleted_tests" in active:
        _deleted_tests_check(pr, ctx, texts, verdict)


def _load_deleted_tests_data(args, texts):
    """HR-88 (#1509): lee `--diff-file` y `--tracked-files`; si falla, lo dice por `stderr`."""
    try:
        if args.diff_file:
            texts["diff_file"] = read_data_file(args.diff_file)
        if "tracked_files" not in texts and args.tracked_files:
            texts["tracked_files"] = read_data_file(args.tracked_files)
    except (OSError, UnicodeDecodeError) as exc:
        texts.pop("diff_file", None)
        print(f"PR-CONTRACT: HR-88 no se mide: {exc}", file=sys.stderr)  # sin-cita: aviso de otra HR, no bloquea


def _deleted_tests_check(pr, ctx, texts, verdict):
    """HR-88 (#1509): sin `--diff-file` o `--tracked-files` no se mide y se dice."""
    if "diff_file" not in texts or "tracked_files" not in texts:
        print("PR-CONTRACT: HR-88 no se mide sin --diff-file y --tracked-files: los tests "
              "borrados se leen del diff de la PR.", file=sys.stderr)  # sin-cita: aviso de otra HR, no bloquea
        return
    repo, policy = ctx
    tracked = frozenset(line for line in texts["tracked_files"].splitlines() if line)
    check_deleted_tests(pr, texts["diff_file"], _HeadTree(repo, tracked), policy, verdict.warnings)


def main(argv=None):
    _pin_output_encoding()
    parser = argparse.ArgumentParser(description="Gate de contrato de PR y commits (#193).")
    parser.add_argument("--event-file", required=True, help="Payload del evento de PR.")
    parser.add_argument("--policy-file", required=True, help="Política del gate.")
    parser.add_argument("--repo", default=".", help="Raíz del repo, para leer ficheros (no ejecuta git).")
    parser.add_argument("--changed-files", help="`git diff --name-only BASE...HEAD` (merge-base: los cambios de la PR, no los de main).")
    parser.add_argument("--numstat-file", help="`git diff --numstat BASE...HEAD`.")
    parser.add_argument("--commits-file",
                        help="`git log --format='%%P%%n%%B%%n---COMMIT-END---' BASE..HEAD`.")
    parser.add_argument("--tracked-files", help="`git ls-files`.")
    parser.add_argument("--diff-file",
                        help="Opcional (#1509, HR-88): `git diff --no-renames -U0 BASE...HEAD -- '*.py'`.")
    parser.add_argument("--origins-file",
                        help="Opcional (#931): origen de cada fichero vendorizado, que genera el runner local.")
    parser.add_argument("--gitattributes-file",
                        help="Opcional (#1440): `.gitattributes` de la BASE; lo marcado `linguist-generated` no cuenta para el presupuesto.")
    args = parser.parse_args(argv)

    data, pr, policy, error = _load_inputs(args)
    if error:
        print(_cita(f"ERROR: {error}"), file=sys.stderr)
        return 2

    try:
        active = active_checks(policy)
    except ChecksConfigError as exc:
        print(_cita(f"ERROR: {exc}"), file=sys.stderr)
        return 2
    off = [name for name in CHECK_NAMES if name not in active]
    if off:
        print(f"PR-CONTRACT: apagadas por política: {', '.join(off)}", file=sys.stderr)  # sin-cita: aviso

    pr_with_live, error = _pr_with_live_data(args, data, pr, active)
    if error:
        print(_cita(f"ERROR: {error}"), file=sys.stderr)
        return 2
    identity, pr_commits, error = _load_commit_identity(args, data, pr, policy, active)
    texts = None
    if not error:
        texts, error = _load_range_data(args, active)
    if error:
        print(_cita(f"ERROR: {error}"), file=sys.stderr)
        return 2

    ctx = (Path(args.repo), policy)
    verdict = Verdict()
    _pr_level_checks(active, data, pr_with_live, ctx, verdict)
    try:
        _range_checks(active, pr_with_live, ctx, texts, verdict)
    except DocsEvidenceConfigError as exc:
        print(_cita(f"ERROR: {exc}"), file=sys.stderr)
        return 2
    if pr_commits is not None:
        sinks_ci = _sinks(policy, verdict)["commit_identity"]
        check_commit_identity(pr_commits, identity, sinks_ci[0], sinks_ci[1])
    # HR-31: el gate procesa el estado actual sin importar la acción
    # (opened, edited, labeled, unlabeled, synchronize).
    return _verdict(verdict, pr, action_text=data.get("action", "opened"))


def _pr_with_live_data(args, data, pr, active):
    """(PR con los datos vivos o los del payload, error).

    #938/#996: etiquetas, cuerpo y título se leen por API o del payload. API
    caída, error (HR-3); y con `pr_title` como única comprobación activa y sin
    título, tampoco se mide nada: error (HR-3)."""
    if not use_live_api(args.event_file, pr, os.environ):
        pr_data = pr
    else:
        try:
            live_labels, live_body, live_title = fetch_pr_live(data, pr)
        except _GITHUB_REST.GitHubApiError as exc:
            return pr, f"{exc}; {OBSOLETE_NOTE}"
        pr_data = dict(pr)
        pr_data["labels"] = live_labels
        pr_data["body"] = live_body
        pr_data["title"] = live_title
    if active - {"commit_identity", "deleted_tests"} == {"pr_title"} \
            and pr_data.get("title") is None:
        return pr_data, ("la única comprobación activa es `pr_title` y el payload no "
                         "trae el título del PR; no se mide nada (HR-3)")
    return pr_data, None


def _load_commit_identity(args, data, pr, policy, active):
    """HR-84: (política, commits o None, error). Sin la API viva —modo local,
    propagador, parity— la identidad no se mide y se dice; con ella, un fallo
    de la API es error (fail-closed, HR-3) en los dos modos."""
    identity = commits = error = None
    if "commit_identity" in active:
        try:
            identity = identity_policy(policy)
            if use_live_api(args.event_file, pr, os.environ):
                commits = fetch_pr_commits(data, pr)
            else:
                print("PR-CONTRACT: HR-84 no se mide sin la API viva: la identidad de los "
                      "autores solo la sabe GitHub.", file=sys.stderr)  # sin-cita: aviso de otra HR, no bloquea
        except CommitIdentityConfigError as exc:
            error = str(exc)
        except _GITHUB_REST.GitHubApiError as exc:
            error = f"HR-84: no se pudieron leer los commits de la PR: {exc}"
    return identity, commits, error


def _verdict(verdict, pr, *, action_text):
    """Imprime los avisos (#1093: no cambian el veredicto) y el veredicto:
    0 (OK) o 1 (hallazgos). Los hallazgos de un control en `advise` (#1786)
    salen por stderr y tampoco cambian el exit code."""
    for advisory in verdict.advisories:
        print(f"AVISO (no bloquea): {advisory}")  # sin-cita: aviso
    for item in verdict.advised:
        print(f"AVISO (advise, no bloquea): {item}", file=sys.stderr)  # sin-cita: aviso
    for warning in verdict.warnings:
        print(f"::warning::{warning}")  # sin-cita: aviso
    findings = verdict.findings
    if findings:
        print(_cita(f"FAIL: contrato de PR con {len(findings)} hallazgo(s):"))
        for f in findings:
            print(_cita(f"  ✗ {f}"))
        return 1
    print(f"PR-CONTRACT OK: PR #{pr.get('number', '?')} ({action_text}) sin hallazgos.")  # sin-cita: informativo
    return 0

if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
