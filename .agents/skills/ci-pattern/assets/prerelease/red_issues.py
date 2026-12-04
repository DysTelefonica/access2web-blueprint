#!/usr/bin/env python3
# ci-pattern asset -- la noche en rojo abre una issue prioritaria por job rojo (#1929).
"""El job `report` del nocturno (ver park-issues.md, #1627).

Una noche con jobs en `failure`, `cancelled` o `timed_out` (incluido `candidate`) abre una issue
prioritaria por job, con la etiqueta de arreglo (`prerelease:night-red`). Si ya hay una abierta con
el mismo título, comenta el run y el sha en vez de abrir otra. Una noche verde solo comenta las
issues abiertas de este flujo («verde en run X, sha Y»). Nunca cierra: el cierre lo decide quien
arregla el rojo. Falla cerrado: sin poder leer o escribir la API sale con 2 y no crea nada más.
"""

import argparse
import importlib.util
import json
import os
import sys
import urllib.parse
from dataclasses import dataclass
from pathlib import Path

FIX_LABEL = "prerelease:night-red"
TITLE_PREFIX = "[nightly-red] "
RED_RESULTS = ("failure", "cancelled", "timed_out")
MARKER = "<!-- nightly-run:{run} -->"
PAGE_SIZE = 100
HTTP_NOT_FOUND = 404


class ReportError(Exception):
    """La lectura o la escritura de la API falló: el job queda en rojo, nada más se hace."""


def _load_github_rest():
    """Carga `runner-controls/github_rest.py` por ruta, como park_issues.py (#1592)."""
    rest_path = Path(__file__).resolve().parents[1] / "runner-controls" / "github_rest.py"
    if not rest_path.is_file():
        return None
    spec = importlib.util.spec_from_file_location("red_issues_github_rest", str(rest_path))
    if spec is None or spec.loader is None:
        return None
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)
    return module


_REST = _load_github_rest()


class ApiError(Exception):
    def __init__(self, message: str, status: int = 0) -> None:
        super().__init__(message)
        self.status = status


class NotAListError(ReportError):
    """La API devolvió algo que no es una lista: no se decide nada."""


class ListTruncatedError(ReportError):
    """La lista llega al tope de la página: está incompleta, no se decide."""


class MissingTokenError(ApiError):
    """Falta `runner-controls/github_rest.py` en el catálogo (HR-3)."""


def rest_api(method: str, path: str, body: dict | None = None):
    """Cliente real: JSON de la respuesta; ``None`` en un GET 404 (no existe)."""
    if _REST is None:
        raise MissingTokenError()
    try:
        text, _link = _REST.call_con_reintento(method, path, body) if method == "GET" \
            else _REST.call(method, path, body)
    except _REST.GitHubApiError as exc:
        if method == "GET" and exc.status == HTTP_NOT_FOUND:
            return None
        raise ApiError(str(exc), exc.status) from exc
    return json.loads(text) if text else None


def red_jobs(needs: dict) -> list[str]:
    """Los jobs del `needs` de `toJSON(needs)` que terminaron en rojo, ordenados."""
    return sorted(job for job, info in needs.items()
                  if isinstance(info, dict) and info.get("result") in RED_RESULTS)


def title_for(job: str) -> str:
    return f"{TITLE_PREFIX}{job}"


@dataclass
class Summary:
    created: int = 0
    commented: int = 0
    red: tuple = ()


def _open_flow_issues(api, repo: str, label: str) -> list[dict]:
    """Issues abiertas con la etiqueta de arreglo. Si la lista llega al tope, está incompleta: falla."""
    path = f"repos/{repo}/issues?state=open&labels={urllib.parse.quote(label, safe='')}&per_page={PAGE_SIZE}"
    found = api("GET", path)
    if not isinstance(found, list):
        raise NotAListError()
    if len(found) >= PAGE_SIZE:
        raise ListTruncatedError()
    return [i for i in found if isinstance(i, dict) and "pull_request" not in i
            and label in [x.get("name") if isinstance(x, dict) else x for x in i.get("labels") or []]
            and i.get("state", "open") == "open"]


def _ensure_label(api, repo: str, label: str) -> None:
    if api("GET", f"repos/{repo}/labels/{urllib.parse.quote(label, safe='')}") is None:
        api("POST", f"repos/{repo}/labels", {
            "name": label, "color": "b60205",
            "description": "Issue prioritaria de una noche en rojo (red_issues.py, #1929)"})


def _already_commented(api, repo: str, number: int, run_id: int) -> bool:
    comments = api("GET", f"repos/{repo}/issues/{number}/comments?per_page={PAGE_SIZE}")
    if not isinstance(comments, list):
        raise NotAListError()
    marker = MARKER.format(run=run_id)
    return any(marker in (c.get("body") or "") for c in comments if isinstance(c, dict))


@dataclass(frozen=True)
class RunInfo:
    """La ejecución nocturna que se reporta: id, enlace y sha del candidato."""

    run_id: int
    url: str
    sha: str


def report(api, repo: str, run: RunInfo, needs: dict, label: str = FIX_LABEL) -> Summary:
    """Decide y escribe: abre, comenta o no hace nada. Cualquier fallo de la API es ReportError (#1929)."""
    try:
        return _report(api, repo, run, needs, label)
    except ApiError as exc:
        raise ReportError(str(exc)) from exc


def _pin_output_encoding() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")


def _report(api, repo: str, run: RunInfo, needs: dict, label: str) -> Summary:
    run_id, run_url, sha = run.run_id, run.url, run.sha
    red = red_jobs(needs)
    summary = Summary(red=tuple(red))
    if red:
        _ensure_label(api, repo, label)
    issues = _open_flow_issues(api, repo, label)
    marker = MARKER.format(run=run_id)
    if not red:
        for issue in issues:
            if issue.get("title", "").startswith(TITLE_PREFIX) \
                    and not _already_commented(api, repo, issue["number"], run_id):
                api("POST", f"repos/{repo}/issues/{issue['number']}/comments", {
                    "body": f"{marker}\nVerde en run {run_id} ({run_url}), sha {sha}."})
                summary.commented += 1
        return summary
    for job in red:
        existing = next((i for i in issues if i.get("title") == title_for(job)), None)
        if existing is None:
            api("POST", f"repos/{repo}/issues", {
                "title": title_for(job), "labels": [label],
                "body": (f"El job `{job}` terminó en rojo en el nocturno.\n\n"
                         f"Run: {run_url}\nSha candidato: {sha}\n\n{marker}")})
            summary.created += 1
            continue
        if not _already_commented(api, repo, existing["number"], run_id):
            api("POST", f"repos/{repo}/issues/{existing['number']}/comments", {
                "body": f"{marker}\nNoche roja en run {run_id} ({run_url}), sha {sha}."})
            summary.commented += 1
    return summary


def main(argv: list[str] | None = None) -> int:
    _pin_output_encoding()
    parser = argparse.ArgumentParser(description="Issues prioritarias de la noche en rojo (#1929).")
    parser.add_argument("command", choices=["report"])
    # #1933: el workflow pasa todo por variables de entorno; sin ellas, el comando falla cerrado.
    parser.add_argument("--repo-env", default="REPO")
    parser.add_argument("--run-env", default="RUN_ID")
    parser.add_argument("--run-url-env", default="RUN_URL")
    parser.add_argument("--sha-env", default="CANDIDATE_SHA")
    parser.add_argument("--needs-json-env", default="NEEDS_JSON")
    args = parser.parse_args(argv)
    env = os.environ
    try:
        repo = env[args.repo_env]
        run = RunInfo(int(env[args.run_env]), env[args.run_url_env], env.get(args.sha_env, "none"))
        needs = json.loads(env[args.needs_json_env])
        summary = report(rest_api, repo, run, needs)
    except (ApiError, ReportError, ValueError, KeyError) as exc:
        print(f"RED-ISSUES: retenido, nada más se hace: {exc}", file=sys.stderr)
        return 2
    print(f"RED: {', '.join(summary.red) or 'ninguno'}")
    print(f"RESULT: creadas {summary.created}, comentadas {summary.commented}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
