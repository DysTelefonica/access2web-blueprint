#!/usr/bin/env python3
"""Un candidato no se despliega con un incidente P0 abierto que contiene su historia (#1932, eslabón 2).

`check` lee las issues abiertas con ALGUNA de las etiquetas de prioridad: la unión de las del contrato del commit
DESPLEGADO (el del candidato sin deploy previo), las del contrato del candidato y `priority:p0`, leídos por la API
(`governed_path.incident_labels`). Una consulta por etiqueta, unidas por número de issue. Cada una lleva en el cuerpo el marcador `<!-- incident-sha: SHA -->` que deja el
detective. Bloquea si ese commit es antepasado del candidato y, con `--since`, no lo es ya del último deploy.

Una issue con la etiqueta pero SIN marcador no decide: `priority:p0` la puede poner cualquiera. Se avisa con su
URL y no bloquea (#1932, revisión). Un incidente ya desplegado (`--since`) no bloquea el siguiente deploy: se
resuelve en su propia issue. Pagina hasta una página corta; más de MAX_PAGES páginas llenas es fallo cerrado.

Códigos de salida:
  0  ningún incidente con marcador bloquea el candidato (puede haber avisos)
  1  hay un incidente con marcador abierto que bloquea (se nombra su URL)
  2  no se puede decidir: lectura de la API fallida, lista demasiado larga, página que no es una lista o estado desconocido
"""

import argparse
import base64
import binascii
import importlib.util
import json
import os
import re
import sys
import urllib.parse
from pathlib import Path

PAGE_SIZE = 100
HTTP_NOT_FOUND = 404
MAX_PAGES = 10  # #1932 (revisión): tope de páginas llenas; por encima, la lista no se asegura completa
SHA_RE = re.compile(r"^[0-9a-f]{40}([0-9a-f]{24})?$")
MARKER_RE = re.compile(r"<!-- incident-sha: ([0-9a-f]{40}(?:[0-9a-f]{24})?) -->")
ANCESTOR_STATUSES = ("ahead", "identical")
COMPARE_STATUSES = ("ahead", "behind", "identical", "diverged")
CLEAR, BLOCKED, UNREADABLE = 0, 1, 2
DEFAULT_LABEL = "priority:p0"


class ReadError(Exception):
    """No se puede decidir: el helper sale con 2 y no bloquea ni libera a ciegas."""


class ApiError(Exception):
    def __init__(self, message: str, status: int = 0) -> None:
        super().__init__(message)
        self.status = status


def _load_module(relative: str, name: str):
    """Carga un módulo de runner-controls por ruta, como red_issues (#1592)."""
    path = Path(__file__).resolve().parents[1] / "runner-controls" / relative
    if not path.is_file():
        return None
    spec = importlib.util.spec_from_file_location(name, str(path))
    if spec is None or spec.loader is None:
        return None
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)
    return module


_RUNNER_CONTROLS = Path(__file__).resolve().parents[1] / "runner-controls"
_REST = _load_module("github_rest.py", "open_incidents_github_rest")
# check_push_compliance importa `github_rest` como módulo de nivel superior: su carpeta va al final de sys.path.
if str(_RUNNER_CONTROLS) not in sys.path:
    sys.path.append(str(_RUNNER_CONTROLS))
_PUSH = _load_module("check_push_compliance.py", "open_incidents_push_compliance")


def rest_api(method: str, path: str, body: dict | None = None):
    """Cliente real de solo lectura: JSON de la respuesta."""
    if _REST is None or method != "GET":
        reason = "github_rest.py no disponible: no se puede leer la API"
        raise ApiError(reason)
    try:
        text, _link = _REST.call_con_reintento(method, path, body)
    except _REST.GitHubApiError as exc:
        raise ApiError(str(exc), exc.status) from exc
    return json.loads(text) if text else None


def incident_labels(contract: dict) -> list[str]:
    """La etiqueta del contrato; sin ella, priority:p0 (la define check_push_compliance, #1932)."""
    if _PUSH is None:
        reason = "check_push_compliance.py no disponible: no se conoce la etiqueta del contrato"
        raise ReadError(reason)
    return _PUSH.incident_labels(contract)


def contract_labels(api, repo: str, ref: str) -> list[str] | None:
    """Etiquetas del `.github/host-contract.json` de `ref`, o None si ese commit no trae el contrato (404, #1945).

    Solo un 404 exacto es «no existe»; cualquier otro fallo, o un contrato ilegible, retiene.
    """
    path = f"repos/{repo}/contents/.github/host-contract.json?ref={ref}"
    try:
        body = api("GET", path)
    except ApiError as exc:
        if exc.status == HTTP_NOT_FOUND:
            return None
        reason = f"GET {path} failed: {exc}"
        raise ReadError(reason) from exc
    try:
        contract = json.loads(base64.b64decode(body["content"], validate=False).decode("utf-8"))
    except (KeyError, TypeError, ValueError, binascii.Error) as exc:
        reason = f"el contrato de {ref[:12]} no se puede decodificar: {exc}"
        raise ReadError(reason) from exc
    if not isinstance(contract, dict):
        reason = f"el contrato de {ref[:12]} no es un objeto JSON"
        raise ReadError(reason)
    return incident_labels(contract)


def _read(api, path: str):
    try:
        return api("GET", path)
    except ApiError as exc:
        reason = f"GET {path} failed: {exc}"
        raise ReadError(reason) from exc


def _valid_sha(value: str, what: str) -> str:
    if not isinstance(value, str) or not SHA_RE.match(value):
        reason = f"{what} no es un SHA completo: {value!r}"
        raise ReadError(reason)
    return value


def open_incidents(api, repo: str, labels: list[str]) -> list[dict]:
    """Issues abiertas con AL MENOS UNA de las etiquetas, sin duplicados.

    GitHub devuelve con `labels=a,b` solo las que llevan TODAS: se consulta cada etiqueta por separado y se unen
    los resultados por número de issue. Cada consulta pagina hasta una página corta (#1932, revisión).
    """
    found: dict[object, dict] = {}
    for label in dict.fromkeys(labels):
        for issue in _open_with_label(api, repo, label):
            found.setdefault(issue.get("number"), issue)
    return list(found.values())


def _open_with_label(api, repo: str, label: str) -> list[dict]:
    query = urllib.parse.quote(label, safe=":")
    matches: list[dict] = []
    for page in range(1, MAX_PAGES + 1):
        path = f"repos/{repo}/issues?state=open&labels={query}&per_page={PAGE_SIZE}&page={page}"
        found = _read(api, path)
        if not isinstance(found, list):
            reason = f"GET repos/{repo} issues page {page} did not return a list"
            raise ReadError(reason)
        for issue in found:
            if not isinstance(issue, dict) or "pull_request" in issue or issue.get("state", "open") != "open":
                continue
            names = {item.get("name") for item in issue.get("labels") or [] if isinstance(item, dict)}
            if label in names:
                matches.append(issue)
        if len(found) < PAGE_SIZE:
            return matches
    reason = f"más de {MAX_PAGES} páginas de incidentes abiertos: lista no asegurada completa, no se decide"
    raise ReadError(reason)


def is_ancestor(api, repo: str, ancestor: str, descendant: str) -> bool:
    """``ancestor`` es el mismo commit que ``descendant`` o uno de sus antepasados."""
    body = _read(api, f"repos/{repo}/compare/{ancestor}...{descendant}")
    status = body.get("status") if isinstance(body, dict) else None
    if status not in COMPARE_STATUSES:
        reason = f"compare {ancestor[:12]}...{descendant[:12]} sin estado usable: {status!r}"
        raise ReadError(reason)
    return status in ANCESTOR_STATUSES


def incident_sha(issue: dict) -> str | None:
    """El SHA del marcador, o None si la issue no lo trae (no decide: se avisa, #1932 revisión)."""
    body = issue.get("body") if isinstance(issue.get("body"), str) else ""
    found = MARKER_RE.search(body)
    return found.group(1) if found else None


def _resolve_labels(api, repo: str, sha: str, since: str | None) -> tuple[list[str], str]:
    """Unión de etiquetas del desplegado (o del candidato sin deploy previo), del candidato y la de defecto.

    Devuelve las etiquetas y el aviso de arranque/ausencia (#1945) que va al mensaje.
    """
    deployed = contract_labels(api, repo, since or sha)
    candidate = contract_labels(api, repo, sha)
    labels = list(dict.fromkeys((deployed or []) + (candidate or []) + [DEFAULT_LABEL]))
    first = "primer despliegue: contrato del candidato; " if since is None else ""
    if since is not None and deployed is None and candidate is not None:
        first += "arranque: la revisión desplegada no trae host-contract; se usa el del candidato; "
    if deployed is None and candidate is None:
        first += "sin host-contract en el desplegado ni en el candidato; se usa priority:p0; "
    return labels, first


def check(api, repo: str, sha: str, since: str | None, labels: list[str] | None = None) -> tuple[int, str]:
    """Decide si `sha` puede desplegarse. Devuelve (código, mensaje).

    Sin `labels`, son la unión de las del contrato desplegado (`since`, o el candidato en el primer despliegue),
    las del contrato del candidato (siempre se lee) y `priority:p0`. Con `labels` explícitas se usan tal cual.
    """
    first = ""
    try:
        _valid_sha(sha, "el candidato")
        if since is not None:
            _valid_sha(since, "el último deploy")
        if labels is None:
            labels, first = _resolve_labels(api, repo, sha, since)
        blocking, unmarked = [], []
        for issue in open_incidents(api, repo, labels):
            commit = incident_sha(issue)
            if commit is None:
                unmarked.append(issue)
                continue
            if not is_ancestor(api, repo, commit, sha):
                continue
            if since is not None and is_ancestor(api, repo, commit, since):
                continue  # ya desplegado: lo que hay en producción lo contiene
            blocking.append(issue)
    except ReadError as exc:
        return UNREADABLE, f"RETENIDO: no se puede decidir el despliegue de {sha[:12]}: {exc}"
    notice = _notice(unmarked)
    if blocking:
        urls = ", ".join(_url(i) for i in blocking)
        return BLOCKED, f"BLOQUEADO: {first}incidente P0 abierto sobre el candidato {sha[:12]}: {urls}{notice}"
    return CLEAR, f"OK: {first}ningún incidente P0 abierto bloquea {sha[:12]}{notice}"


def _url(issue: dict) -> str:
    return str(issue.get("html_url", issue.get("number")))


def _notice(unmarked: list[dict]) -> str:
    """Las issues con etiqueta y sin marcador no deciden: se nombran para que alguien las revise."""
    if not unmarked:
        return ""
    urls = ", ".join(_url(i) for i in unmarked)
    return f"\nAVISO: issues con prioridad y sin marcador incident-sha, ignoradas para decidir: {urls}"


def _pin_output_encoding() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")


def main(argv: list[str] | None = None) -> int:
    _pin_output_encoding()
    parser = argparse.ArgumentParser(description="Incidentes P0 abiertos que bloquean un despliegue (#1932).")
    parser.add_argument("command", choices=["check"])
    parser.add_argument("--sha", required=True, help="commit candidato")
    parser.add_argument("--since", default=None, help="último commit desplegado (opcional)")
    parser.add_argument("--repo-env", default="REPO")
    args = parser.parse_args(argv)
    if args.since is not None and args.since.strip().lower() in ("", "none"):
        args.since = None  # #1932: el candidato nunca desplegado llega como `deployed=none`
    try:
        repo = os.environ[args.repo_env]
    except KeyError as exc:
        print(f"RETENIDO: no se puede decidir el despliegue: {exc}", file=sys.stderr)
        return UNREADABLE
    code, message = check(rest_api, repo, args.sha, args.since)
    print(message, file=sys.stderr if code == UNREADABLE else sys.stdout)
    return code


if __name__ == "__main__":
    sys.exit(main())
