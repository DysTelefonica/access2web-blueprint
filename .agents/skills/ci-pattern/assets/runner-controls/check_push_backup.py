#!/usr/bin/env python3
# ci-pattern asset — auditor de respaldo con estado del detective post-push (DysTelefonica/team-skills#1940)
"""Auditor de respaldo: audita lo que llegó a una rama protegida sin que el detective lo viera.

`check_push_compliance.py` audita cada push con `on: push`. Si ese workflow está deshabilitado, o el runner
pasa más de 24 h caído, un push queda sin auditar (HR-54.15, #1932). Este auditor corre programado, guarda el
último SHA auditado de la rama en una issue de estado y audita el rango `último..HEAD` con la MISMA lógica
(`find_violations`): un cron sin estado solo vería el último commit.

Estado: una issue abierta con la etiqueta `push-audit-state` y el título `push-audit-state: <rama>`, cuyo cuerpo
lleva `<!-- last-audited-sha: SHA -->`. Solo necesita `issues: write`, el mismo permiso del detective.
`--bootstrap` la crea en el HEAD actual la primera vez; sin ella, y sin estado, falla cerrado.

Una violación abre una issue de incidente (marcador `incident-sha`) o, si ya hay una abierta con ese marcador,
la comenta. El estado avanza a HEAD solo cuando el rango quedó juzgado: limpio, o con el incidente ya
abierto o comentado. Nunca avanza ante una duda.

Códigos de salida (HR-3, nunca verde sin medición):
  0  rango limpio, o nada nuevo desde el último SHA auditado
  1  violación: incidente abierto o comentado (se nombra su URL)
  2  no se puede decidir: estado ilegible o ambiguo, HEAD o rango ilegible, rama no protegida
"""
from __future__ import annotations

import argparse
import re
import sys
from urllib.parse import quote

import check_push_compliance as detective
from github_rest import GitHubApiError, call

# #1755: la HR y la ruta del gate; cada mensaje de error o hallazgo las cita.
GATE_HR = "HR-34"
GATE_RUTA = "assets/runner-controls/check_push_backup.py"


def _cita(mensaje):
    """#1755: antepone la HR y la ruta del gate a un mensaje de error o hallazgo."""
    prefijo = f"[{GATE_HR} {GATE_RUTA}]"
    texto = str(mensaje)
    return texto if texto.startswith(prefijo) else f"{prefijo} {texto}"


STATE_LABEL = "push-audit-state"
STATE_MARKER = re.compile(r"<!-- last-audited-sha: ([0-9a-f]{40}) -->")
PAGE_SIZE = 100  # una página llena no asegura la lista completa: duda, exit 2


def state_title(branch: str) -> str:
    return f"{STATE_LABEL}: {branch}"


def open_issues(repo: str, label: str) -> list[dict]:
    """Issues abiertas con la etiqueta (una página; llena = lista no asegurada completa)."""
    found = detective.gh_json(f"repos/{repo}/issues?state=open&labels={quote(label, safe=':')}"
                              f"&per_page={PAGE_SIZE}")
    if not isinstance(found, list):
        detective.fail(f"issues listing for label '{label}' is not a list")
    if len(found) >= PAGE_SIZE:
        detective.fail(f"{PAGE_SIZE} or more open issues labelled '{label}': the list is not provably complete")
    issues = []
    for issue in found:
        if not isinstance(issue, dict) or "pull_request" in issue:
            continue
        names = {item.get("name") for item in issue.get("labels") or [] if isinstance(item, dict)}
        if label in names:
            issues.append(issue)
    return issues


def read_state(repo: str, branch: str) -> tuple[dict, str] | None:
    """(issue de estado, último SHA auditado), o None si no existe. Ambigüedad o forma rota: duda."""
    issues = [i for i in open_issues(repo, STATE_LABEL) if i.get("title") == state_title(branch)]
    if not issues:
        return None
    if len(issues) > 1:
        urls = ", ".join(str(i.get("html_url")) for i in issues)
        detective.fail(f"more than one open state issue for '{branch}': {urls}")
    body = issues[0].get("body")
    found = STATE_MARKER.search(body) if isinstance(body, str) else None
    if found is None or not isinstance(issues[0].get("number"), int):
        detective.fail(f"state issue {issues[0].get('html_url')} carries no readable last-audited-sha marker")
    return issues[0], found.group(1)


def write(method: str, path: str, body: dict, what: str) -> None:
    try:
        call(method, path, body)
    except GitHubApiError as exc:
        detective.fail(f"{what} failed (fail closed): {exc}", exc)


def head_sha(repo: str, branch: str) -> str:
    ref = detective.gh_json(f"repos/{repo}/git/ref/heads/{quote(branch, safe='/')}")
    obj = ref.get("object") if isinstance(ref, dict) else None
    sha = obj.get("sha") if isinstance(obj, dict) else None
    if not isinstance(sha, str) or not detective.SHA_RE.match(sha):
        detective.fail(f"the ref of '{branch}' carries no 40-char commit id")
    return sha


def bootstrap(repo: str, branch: str, head: str) -> int:
    if read_state(repo, branch) is not None:
        detective.fail(f"the state of '{branch}' already exists: --bootstrap would overwrite it")
    detective.gh_open_incident(repo, state_title(branch), f"<!-- last-audited-sha: {head} -->", [STATE_LABEL])
    print(f"BOOTSTRAP: state of '{branch}' created at {head[:7]}; nothing audited")  # sin-cita: informativo
    return 0


def advance(repo: str, issue: dict, head: str) -> None:
    write("PATCH", f"repos/{repo}/issues/{issue['number']}", {"body": f"<!-- last-audited-sha: {head} -->"},
          "updating the state issue")


def report(repo: str, contract: dict, incident: tuple[str, str], sha: str, findings: list[str]) -> str:
    """Comenta el incidente abierto con ese `incident-sha`, o abre uno. Devuelve su URL."""
    title, body = incident
    marker = f"<!-- incident-sha: {sha} -->"
    for label in dict.fromkeys(detective.incident_labels(contract)):
        for issue in open_issues(repo, label):
            if isinstance(issue.get("body"), str) and marker in issue["body"] \
                    and isinstance(issue.get("number"), int):
                write("POST", f"repos/{repo}/issues/{issue['number']}/comments",
                      {"body": "El auditor de respaldo vuelve a ver este incidente:\n\n" + "\n\n".join(findings)},
                      "commenting the open incident")
                return str(issue.get("html_url"))
    return detective.gh_open_incident(repo, title, body, detective.incident_labels(contract))


def audit(args: argparse.Namespace) -> int:
    contract = detective.load_json(args.contract, "contract")
    if not isinstance(contract, dict):
        detective.fail("contract must be a JSON object")
    repo, branch = args.repo, args.branch
    if repo.count("/") != 1:
        detective.fail("--repo must be OWNER/REPO")
    head = head_sha(repo, branch)
    if args.bootstrap:
        return bootstrap(repo, branch, head)
    state = read_state(repo, branch)
    if state is None:
        detective.fail(f"no state issue '{state_title(branch)}': run once with --bootstrap to start at HEAD")
    issue, last = state
    if last == head:
        print(f"OK: '{branch}' has no commits after the last audited {last[:7]}")  # sin-cita: informativo
        return 0
    event = {"ref": f"refs/heads/{branch}", "repository": {"full_name": repo, "default_branch": branch},
             "inputs": {"before": last, "after": head}}
    result = detective.find_violations(event, contract, args.wait_seconds, args.poll_seconds)
    if result is None:
        detective.fail(f"branch '{branch}' is not protected by contract: nothing to back up")
    _, _, commits, findings = result
    if not findings:
        advance(repo, issue, head)
        print(f"OK: {len(commits)} commit(s) on '{branch}' ({last[:7]}..{head[:7]}) carry a merged PR and green checks")  # sin-cita: informativo
        return 0
    incident = detective.incident_report(event, branch, commits, findings)
    url = report(repo, contract, incident, commits[0]["id"], findings)
    advance(repo, issue, head)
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
    parser = argparse.ArgumentParser(description="stateful backup auditor of the post-push detective")
    parser.add_argument("--repo", required=True, help="OWNER/REPO")
    parser.add_argument("--branch", required=True, help="protected branch to audit")
    parser.add_argument("--contract", required=True)
    parser.add_argument("--bootstrap", action="store_true",
                        help="create the state issue at the current HEAD (first run only); audits nothing")
    parser.add_argument("--wait-seconds", type=float, default=detective.DEFAULT_WAIT)
    parser.add_argument("--poll-seconds", type=float, default=detective.DEFAULT_POLL)
    args = parser.parse_args()
    try:
        if args.wait_seconds < 0:
            detective.fail("--wait-seconds must be zero or more")
        if args.poll_seconds <= 0:
            detective.fail("--poll-seconds must be positive")
        return audit(args)
    except detective.FailClosedError as exc:
        print(_cita(f"fail-closed: {exc}"), file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
