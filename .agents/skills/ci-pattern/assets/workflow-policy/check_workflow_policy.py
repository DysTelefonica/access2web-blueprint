#!/usr/bin/env python3
# ci-pattern asset — workflow policy gate: structural reader + HR-26 (DysTelefonica/team-skills#192)
"""Structural policy gate over GitHub Actions workflows (HR-3, HR-26, HR-30).

Reads each workflow with a deliberately small YAML subset, stdlib only:
block mappings and sequences, plain or quoted scalars, block scalars
(``|``/``>``), one-line flow sequences and comments. Anchors, aliases,
merge keys, tags, flow mappings and tab indentation fail closed (exit 2)
instead of being guessed: the tree is walked structurally, never by line
shapes.

HR-26 (pinned toolchain), on every job, required or not: every ``uses:``
action is pinned to a full 40-hex commit SHA, and ``docker://`` images
by digest (``@sha256:`` + 64 hex; local ``./`` actions are exempt);
``actions/setup-python`` / ``actions/setup-node`` declare an exact
``X.Y.Z`` version (``python-version-file`` also counts when the file exists
in the repository and holds exactly ``X.Y.Z``; an inline ``python-version``
wins over it, as in the action); ``pip install`` declares ``==`` inline, or a
requirements file (``-r``) with ``--require-hashes``. Constraint files
(``-c``) are always a finding: the pins inside are invisible to a
structural gate, and reporting OK without measuring them would be the
failure HR-3 forbids — declare the pins inline or in a hash-pinned
requirements file instead. A line whose every target is an explicit local path
(``./app[dev]``, ``-e ./app``, ``.``; prefixes ``./`` ``../`` ``/`` ``~/``) is not a
registry dependency: its pins live in the project's own lock, so it is exempt.
A bare name such as ``app[dev]`` is a registry requirement to pip and stays a finding.

HR-3 (fail loud), on required jobs: no ``continue-on-error: true``
(workflow, job or step level; a conditional expression is a finding too)
and no masking statement in run blocks — ``|| true``, ``|| :``,
``|| exit 0``, ``set +e``, ``set +o errexit`` or a bare ``exit 0``.

HR-30 (required names from PR events only), on required jobs: the
workflow triggers on ``pull_request``; ``schedule`` and
``workflow_dispatch`` do not publish the required check name — the job
either skips them via a job-level ``if`` that is provably false on
``pull_request`` or its name is event-qualified
(``name: x (${{ github.event_name }})``). The ``if`` is evaluated per event in
three-valued logic: ``github.event_name ==``/``!=`` tests, ``!``, ``&&``,
``||`` and groups are decided; any other atom (``needs.*``, ``always()``,
``startsWith(...)``) is unknown and counts as "may run". A condition that
cannot be parsed or is wrapped in ``${{`` is treated as running on every
event. ``push`` is a finding only when it runs on the base branch and on
others: a filter limited to the base, one that never reaches it (other
branches, ``branches-ignore`` covering it, tags only) is fine; negations,
unsupported globs and malformed filters are findings.

With ``--host-contract`` the ``schedule``/``workflow_dispatch`` rule applies
only to the job check names the contract lists in ``required_checks`` (a job
that is not a required check cannot satisfy one from a run that is not the
PR's), whether or not they are in the required-jobs policy; a name no
analyzed job publishes is a finding, and a malformed contract exits 2.
Without the option every job of the required-jobs policy is in scope.

A check that arrives through a reusable workflow is published under a composed
name, ``<job that calls> / <job called>``: the gate recognizes that name when
both workflows are among the analyzed files, and the job that publishes it
enters the scope of the ``schedule``/``workflow_dispatch`` rule. A called
workflow that is not among the analyzed files (or a remote one) proves no
composed name, so nothing is declared published for it (fail closed: a name
that cannot be proven is not published).

A check a job POSTs through the check-runs API (a step that calls `check-runs`) is
published under the literal value of its `CONTEXT` variable (DysTelefonica/team-skills#1313):
the canonical `pr-contract` template publishes its verdict that way. A `CONTEXT` with `${{ }}`
cannot be proven and declares nothing.

The list of required jobs always comes from the required-jobs policy,
never from code. A required job named by the policy but absent from every
analyzed workflow is a finding: silence there would be a gate reporting
OK without having measured.

Structure, on every job: a duplicate mapping key is refused (exit 2; GitHub rejects the
file with ``startup_failure`` and the check never reaches the PR rollup, while a reader
that keeps the last value would report OK), and every job declares ``timeout-minutes``
(a job that calls a reusable workflow is exempt: its schema has none) (#806). Also on every
job (#806): a ``concurrency`` group at job or workflow level, no service container pinning a
host port (``H:C``, ``IP:H:C``), and a ``timeout``-wrapped ``docker info`` before the first
``docker run`` (in an earlier step or earlier in the same step; a comment is no guard).
In a workflow with a ``pull_request`` trigger, ``cancel-in-progress`` may be ``false``, an
expression that is false for every ``pull_request`` action but ``synchronize``, or an expression
on ``github.ref`` that is false for every run on ``refs/heads/main`` (for example
``${{ github.ref != 'refs/heads/main' }}``, #1598). The expression is evaluated, not searched
for a word (#1600): ``||`` with a constant, functions and other contexts are refused. A literal
``true`` and any other expression are refused (#978): a run cancelled after its jobs exist leaves a cancelled required check on the
head SHA. The merge gates skip that cancelled check when a twin of the same name exists on the
SHA (``check_governed_merge`` and ``check_push_compliance``, #1591/#1598), so the ref-based form cancels
superseded runs off ``main`` without blocking the merge.

A workflow that runs on a push to the base branch, on a schedule or on a manual dispatch is judged
too: there is no pull request to protect there, and a literal ``true`` cancels the run of the base
branch, where the merge gates judge the newest run of a group and a cancelled run can hide a failed
one. The only admitted exception is a concurrency group whose name ends with the fixed suffix
``-postmerge`` (``<algo>-postmerge``) in a workflow that runs on a push to the base branch and on
nothing else: the post-merge verification of a newer merge supersedes the previous one
(#4356, APAP_WEB#4356).

The same job can run in two instances: its own workflow (a ``pull_request`` trigger) and the
same file called with ``workflow_call`` from another workflow. Two instances sharing one
concurrency group are a finding (#1145): GitHub keeps a single pending request per group and
cancels the pending one when another arrives, so an instance loses its verdict and, when an
aggregator reads it, the pull request goes red with no defect. The group separates the
instances when it names ``github.run_id``, or ``github.workflow`` when the instances resolve
to distinct workflow names (inside a reusable workflow ``github.workflow`` is the caller's
name), or an ``inputs.<x>`` that every caller fills with a distinct non-empty value; the
other way out is a single instance. The rule reports nothing when the second instance cannot
be proven (the reusable workflow is not among the analysed files).

A plain scalar that continues on a more indented line (``run: cmd \\`` followed by
its arguments) is rejected with the line and the fix: YAML folds it and the
``\\`` stays literal (#787).

Exit codes: 0 no findings · 1 findings · 2 invalid input or empty subject.
"""

from __future__ import annotations

import argparse
import fnmatch
import json
import re
import shlex
import sys
from pathlib import Path
from typing import NamedTuple

# #1755: la HR y la ruta del gate; cada mensaje de error o hallazgo las cita.
GATE_HR = "HR-3"
GATE_RUTA = "assets/workflow-policy/check_workflow_policy.py"


def _cita(mensaje):
    """#1755: antepone la HR y la ruta del gate a un mensaje de error o hallazgo."""
    prefijo = f"[{GATE_HR} {GATE_RUTA}]"
    texto = str(mensaje)
    return texto if texto.startswith(prefijo) else f"{prefijo} {texto}"


SHA40 = re.compile(r"^[0-9a-f]{40}$")
DOCKER_DIGEST = re.compile(r"^sha256:[0-9a-f]{64}$")
EXACT_VERSION = re.compile(r"^\d+\.\d+\.\d+$")
ALIAS = re.compile(r"^[\w.-]+$")
KEY = re.compile(r"""^('[^']*'|"[^"]*"|[^:\s][^:]*?):(?:\s+(.*))?$""")
PIP_INSTALL = re.compile(r"\bpip3? install\b")
PIP_REQUIREMENTS = re.compile(r"\s(-r|--requirement)(\s|=)")
PIP_CONSTRAINTS = re.compile(r"\s(-c|--constraint)(\s|=)")
#: A pip target that is a local path: ``.``/``..``, or a prefix ``./`` ``../`` ``/`` ``~/``; extras optional.
#: A bare name (``app[dev]``) is a registry requirement to pip, never a path.
PIP_LOCAL_PATH = re.compile(r"^(\.{1,2}|(\.{1,2}/|/|~/)[^\s\[\]]*)(\[[\w.,-]+\])?$")
#: Options that take a value, so the value is not a positional target.
PIP_VALUE_OPTIONS = frozenset({"-i", "--index-url", "--extra-index-url", "-f", "--find-links", "-t",
                               "--target", "--prefix", "--root", "--python", "--cache-dir"})
MASK_TOKENS = ("|| true", "|| :", "|| exit 0")
NORUN_TOKENS = ("set +e", "set +o errexit")
SETUP_KEYS = {"actions/setup-python": "python-version", "actions/setup-node": "node-version"}
#: `github.run_id` names the run: every instance lands in its own group (HR-73).
RUN_ID_TERM = "github.run_id"
#: `github.workflow` names the workflow; inside a reusable workflow it is the CALLER's name.
WORKFLOW_TERM = "github.workflow"
#: An input the caller fills can name the instance.
INPUTS_TERM = re.compile(r"inputs\.([A-Za-z_][A-Za-z0-9_-]*)")
#: A local reusable workflow call: `./.github/workflows/<file>.yml`.
LOCAL_WORKFLOW_USE = re.compile(r"^\./\.github/workflows/([A-Za-z0-9_.\-/]+\.ya?ml)$")
#: Instancias minimas para que dos ejecuciones del mismo gate compitan por la misma cola (HR-73).
MIN_COLLIDING_INSTANCES = 2


class InvalidInput(Exception):
    """A condition the gate refuses to interpret; maps to exit 2."""


class Line(NamedTuple):
    number: int
    indent: int
    text: str



#: Los eventos que evalúan un PR. `pull_request_target` corre el workflow de la base, así que
#: también puede publicar el nombre de un check requerido (#1270).
PR_EVENTS = ("pull_request", "pull_request_target")
# The one admitted `cancel-in-progress: true` on the base branch (#4356, APAP_WEB#4356): a
# concurrency group whose name ends with this fixed suffix, in a workflow that runs on a push to
# the base branch and on nothing else.
POSTMERGE_SUFFIX = "-postmerge"


#: El token del catálogo. En `pull_request` el workflow, las acciones locales y el sello
#: vienen de la cabeza del PR, así que un job que puede correr ahí puede leerlo (#1270).
PR_CATALOG_SECRET = "secrets.TEAM_SKILLS_READ_TOKEN"  # noqa: S105 — el NOMBRE del secreto, no un valor.


def _mentions_catalog_secret(node) -> bool:
    """Whether the catalog token appears anywhere in the node."""
    if isinstance(node, str):
        return PR_CATALOG_SECRET in node
    if isinstance(node, dict):
        return any(_mentions_catalog_secret(v) for v in node.values())
    if isinstance(node, list):
        return any(_mentions_catalog_secret(v) for v in node)
    return False
def workflow_id(path: str) -> str:
    """El nombre del workflow dentro de `.github/workflows/`, comparable entre rutas.

    Una ruta de Windows llega con `\\`: se normaliza para que el llamado y quien lo
    llama den el mismo nombre (#1612).
    """
    path = path.replace("\\", "/")
    marker = ".github/workflows/"
    return path.split(marker)[-1] if marker in path else path
def caller_map(docs: list[tuple[str, dict]]) -> dict[str, set[str]]:
    """Quién llama a cada workflow reutilizable."""
    callers: dict[str, set[str]] = {}
    for w, doc in docs:
        for job in doc["jobs"].values():
            uses = job.get("uses")
            if isinstance(uses, str) and uses.startswith("./.github/workflows/"):
                callers.setdefault(workflow_id(uses[2:]), set()).add(workflow_id(w))
    return callers
def effective_events(ident: str, by_id: dict, callers: dict, seen: frozenset) -> set[str]:
    """Los eventos del workflow, más los de quienes lo llaman."""
    if ident in seen:
        return set()
    doc = by_id.get(ident)
    events = set(workflow_events(doc)) if doc is not None else set()
    for caller in callers.get(ident, ()):
        events |= effective_events(caller, by_id, callers, seen | {ident})
    return events
def reads_secret_on_pull_request(job: dict, events: set[str]) -> bool:
    """Si el job puede correr en un PR y lee el token del catálogo."""
    allowed = allowed_events(job, events)
    if allowed is not None and "pull_request" not in allowed:
        return False
    return _mentions_catalog_secret(job)
def pull_request_secret_findings(docs: list[tuple[str, dict]], out: list[str]) -> None:
    """#1270: a job that can run on `pull_request` must not read the catalog token.

    On that event the workflow file, the local actions and the seal all come from
    the PR head: any job that can run there can read the token and hand it on.
    Only `pull_request_target` (whose workflow is the base's), `schedule` and
    `workflow_dispatch` may hold it.

    A reusable workflow inherits the events of whoever calls it, so the callers
    are followed: a `workflow_call` workflow called from a `pull_request` workflow
    is a `pull_request` workflow too, and the secret it declares reaches the PR.
    """
    by_id = {workflow_id(w): doc for w, doc in docs}
    callers = caller_map(docs)
    for w, doc in docs:
        events = effective_events(workflow_id(w), by_id, callers, frozenset())
        if "pull_request" not in events:
            continue
        for jid, job in doc["jobs"].items():
            if reads_secret_on_pull_request(job, events):
                out.append(f"{w} job '{jid}': reads '{PR_CATALOG_SECRET}' in a job that can run on "
                           "pull_request, where the workflow, the local actions and the seal come "
                           "from the PR head (#1270)")
def strip_comment(text: str) -> str:
    quote = None
    for i, c in enumerate(text):
        if quote:
            quote = None if c == quote else quote
        elif c in "'\"":
            quote = c
        elif c == "#" and (i == 0 or text[i - 1] in " \t"):
            return text[:i].rstrip()
    return text.rstrip()


def read_lines(text: str) -> list[Line]:
    lines = []
    for n, raw in enumerate(text.splitlines(), 1):
        content = strip_comment(raw.strip())
        if not content:
            continue
        if "\t" in raw[:len(raw) - len(raw.lstrip())]:
            raise InvalidInput(f"line {n}: tab in indentation")
        lines.append(Line(n, len(raw) - len(raw.lstrip()), content))
    return lines


def parse_scalar(v: str) -> object:
    if v[0] == "&" or v[0] == "!" or (v[0] == "*" and ALIAS.fullmatch(v)):
        raise InvalidInput(f"unsupported YAML construct: {v!r}")
    if v[0] == "{":
        if v == "{}":
            # Mapa de flujo vacío: GitHub Actions lo admite en
            # `on.workflow_call.inputs: {}` y `secrets: {}` (un reusable
            # workflow sin inputs/secrets formales). Lo aceptamos como
            # `dict` vacío. Refs: DysTelefonica/team-skills#903,
            # DysTelefonica/team-skills#806 (cadete #533).
            return {}
        # Mapa inline con contenido (p. ej. `{a: b}`): no se parsea;
        # las formas soportadas son el bloque indentado o el `{}` vacío.
        raise InvalidInput(f"unsupported inline map {v!r}: use block indentation or empty map")  # noqa: TRY003 — diagnóstico inline
    if len(v) >= 2 and v[0] == v[-1] and v[0] in "'\"":
        if v[0] in v[1:-1]:
            raise InvalidInput(f"unterminated quoted scalar: {v!r}")
        return v[1:-1]
    return {"true": True, "false": False}.get(v, v)


def parse_flow_seq(text: str, n: int) -> list:
    if not (text.startswith("[") and text.endswith("]")):
        raise InvalidInput(f"line {n}: unsupported value: {text!r}")
    inner = text[1:-1].strip()
    if any(c in inner for c in "[{"):
        raise InvalidInput(f"line {n}: nested flow collection")
    return [parse_scalar(x.strip()) for x in inner.split(",")] if inner else []


FOLDED_SCALAR = (
    "line {n}: the value of '{key}' continues on line {nxt}: YAML folds a multi-line plain "
    "scalar into one line and keeps a trailing `\\` literally, so the arguments below never "
    "reach the command; use a block scalar (`|`)")


def folded_scalar_error(n: int, key: object, nxt: int) -> InvalidInput:
    return InvalidInput(FOLDED_SCALAR.format(n=n, key=key, nxt=nxt))


DUPLICATE_KEY = (
    "line {n}: duplicate key {key!r} (first seen on line {first}): GitHub rejects the file "
    "with `startup_failure` and the check never reaches the PR rollup")


def duplicate_key_error(n: int, key: object, first: int) -> InvalidInput:
    return InvalidInput(DUPLICATE_KEY.format(n=n, key=key, first=first))


def parse_node(lines: list[Line], i: int, indent: int):
    line = lines[i]
    if line.text == "-" or line.text.startswith("- "):
        seq = []
        while i < len(lines) and lines[i].indent == indent and \
                (lines[i].text == "-" or lines[i].text.startswith("- ")):
            rest = lines[i].text[1:].strip()
            n = lines[i].number
            if rest:
                if not KEY.match(rest):
                    # Bare scalar list item (e.g. "- opened" under
                    # `types:`). The block form
                    #   types:
                    #     - opened
                    #     - synchronize
                    # is semantically equivalent to the flow form
                    #   types: [opened, synchronize]
                    # and the parser must accept both: parse as a
                    # scalar and move to the next line. The previous
                    # behaviour of recursing into parse_node here
                    # raised 'unsupported construct' for any bare
                    # scalar under a list, which is a YAML conformant
                    # form (#BP-857, #BP-951, gate regression noted in
                    # the consumer's PR-B review).
                    seq.append(parse_scalar(rest))
                    i += 1
                    continue
                lines[i] = Line(n, indent + 2, rest)
                val, i = parse_node(lines, i, indent + 2)
            else:
                i += 1
                val, i = parse_node(lines, i, lines[i].indent) \
                    if i < len(lines) and lines[i].indent > indent else (None, i)
            seq.append(val)
        return seq, i
    if not KEY.match(line.text):
        raise InvalidInput(f"line {line.number}: unsupported construct: {line.text!r}")
    out = {}
    first_seen: dict[object, int] = {}
    while i < len(lines) and lines[i].indent == indent:
        m = KEY.match(lines[i].text)
        if not m:
            raise InvalidInput(f"line {lines[i].number}: unsupported construct: {lines[i].text!r}")
        key = parse_scalar(m.group(1))
        if key == "<<":
            raise InvalidInput(f"line {lines[i].number}: merge key")
        if key in first_seen:
            raise duplicate_key_error(lines[i].number, key, first_seen[key])
        first_seen[key] = lines[i].number
        rest = m.group(2)
        n = lines[i].number
        i += 1
        if rest in (None, ""):
            if i < len(lines) and lines[i].indent > indent:
                out[key], i = parse_node(lines, i, lines[i].indent)
            else:
                out[key] = None
        elif rest[0] in "|>":
            while i < len(lines) and lines[i].indent > indent:
                out[key] = out.get(key, "") + lines[i].text + "\n"
                i += 1
        elif rest[0] == "[":
            out[key] = parse_flow_seq(rest, n)
        else:
            out[key] = parse_scalar(rest)
            if i < len(lines) and lines[i].indent > indent:
                raise folded_scalar_error(n, key, lines[i].number)
    return out, i


def parse_workflow(text: str, path: str) -> dict:
    lines = read_lines(text)
    if not lines:
        raise InvalidInput(f"{path}: empty workflow")
    doc, i = parse_node(lines, 0, lines[0].indent)
    if i < len(lines):
        raise InvalidInput(f"{path}: stray content at line {lines[i].number}")
    jobs = doc.get("jobs") if isinstance(doc, dict) else None
    if not isinstance(jobs, dict) or not jobs:
        raise InvalidInput(f"{path}: empty subject (no jobs block)")
    for jid, job in jobs.items():
        if not isinstance(job, dict):
            raise InvalidInput(f"{path}: job '{jid}' is not a mapping")
    return doc


def workflow_events(doc: dict) -> dict:
    raw = doc.get("on", doc.get(".on"))
    if raw is None:
        return {}
    if isinstance(raw, list):
        return {str(e): {} for e in raw}
    if isinstance(raw, dict):
        return {k: (v if isinstance(v, dict) else {}) for k, v in raw.items()}
    raise InvalidInput("unsupported 'on:' value")


EVENT_CMP = re.compile(r"""github\.event_name\s*(==|!=)\s*(?:'([^']*)'|"([^"]*)")""")


def _cond_tokens(text: str) -> list | None:
    """Split a job `if` into parens, `&&`, `||`, `!` and opaque atoms; None if malformed."""
    toks, i, n = [], 0, len(text)
    while i < n:
        c = text[i]
        if c.isspace():
            i += 1
        elif c in "()":
            toks.append((c,))
            i += 1
        elif text.startswith(("&&", "||"), i):
            toks.append((text[i:i + 2],))
            i += 2
        elif c == "!" and not text.startswith("!=", i):
            toks.append(("!",))
            i += 1
        else:
            j, depth, quote = i, 0, None
            while j < n:
                d = text[j]
                if quote:
                    quote = None if d == quote else quote
                elif d in "'\"":
                    quote = d
                elif d == "(":
                    depth += 1
                elif d == ")":
                    if depth == 0:
                        break
                    depth -= 1
                elif depth == 0 and text.startswith(("&&", "||"), j):
                    break
                j += 1
            if quote or depth:
                return None
            toks.append(("atom", text[i:j].strip()))
            i = j
    return toks


def _parse_cond(text: str):
    """Boolean tree of a job `if`; atoms are `github.event_name` tests or unknown. None on error."""
    toks = _cond_tokens(text)
    if not toks:
        return None
    pos = 0

    def peek():
        return toks[pos][0] if pos < len(toks) else None

    def chain(op, sub):
        nonlocal pos
        parts = [sub()]
        while peek() == op:
            pos += 1
            parts.append(sub())
        return parts[0] if len(parts) == 1 else ("and" if op == "&&" else "or", parts)

    def unary():
        nonlocal pos
        kind = peek()
        if kind == "!":
            pos += 1
            return ("not", unary())
        if kind == "(":
            pos += 1
            node = chain("||", lambda: chain("&&", unary))
            if peek() != ")":
                raise ValueError("unbalanced group")
            pos += 1
            return node
        if kind == "atom":
            atom = toks[pos][1]
            pos += 1
            m = EVENT_CMP.fullmatch(atom)
            return ("ev", m.group(1), m.group(2) if m.group(2) is not None else m.group(3)) if m else ("unk",)
        raise ValueError("unexpected token")

    try:
        tree = chain("||", lambda: chain("&&", unary))
        return tree if pos == len(toks) else None
    except (ValueError, RecursionError):
        return None


def _cond_value(node, event: str):
    """True / False / None (unknown) of a condition tree when `github.event_name` is `event`."""
    kind = node[0]
    if kind == "ev":
        hit = event == node[2]
        return hit if node[1] == "==" else not hit
    if kind == "unk":
        return None
    if kind == "not":
        v = _cond_value(node[1], event)
        return None if v is None else not v
    vals = [_cond_value(n, event) for n in node[1]]
    if kind == "and":
        return False if any(v is False for v in vals) else (True if all(v is True for v in vals) else None)
    return True if any(v is True for v in vals) else (False if all(v is False for v in vals) else None)


def _cond_events(node) -> set:
    if node[0] == "ev":
        return {node[2]}
    if node[0] == "not":
        return _cond_events(node[1])
    return set().union(*map(_cond_events, node[1])) if node[0] in ("and", "or") else set()


def allowed_events(job: dict, events=()):
    """Events the job-level if may run on; None when the condition is not provable.

    The condition is evaluated once per event of the workflow (plus those it
    names) in three-valued logic: a `github.event_name` test is true or false,
    every other atom (`needs.*`, `always()`, `startsWith(...)`) is unknown and
    counts as "may run". Only a provably false condition drops an event."""
    cond = job.get("if")
    if not isinstance(cond, str) or not cond or "${{" in cond:
        return None
    tree = _parse_cond(cond)
    if tree is None:
        return None
    return {ev for ev in set(events) | _cond_events(tree) if _cond_value(tree, ev) is not False}


def _branch_glob(pattern: str, name: str) -> bool | None:
    """Whether a push branch filter matches `name`; None when the pattern is not provable."""
    if not pattern or any(c in pattern for c in "!?+[]"):
        return None
    rx, i = "", 0
    while i < len(pattern):
        if pattern.startswith("**", i):
            rx, i = rx + ".*", i + 2
        elif pattern[i] == "*":
            rx, i = rx + "[^/]*", i + 1
        else:
            rx, i = rx + re.escape(pattern[i]), i + 1
    return re.fullmatch(rx, name) is not None


def push_reaches_base_and_others(cfg: dict, base: str) -> bool:
    """HR-30: a `push` that runs on the base and also on other branches.

    A push filtered to the base alone, or one that never reaches the base
    (other branches, tags only), publishes no check on a PR commit. Anything
    not provable (negations, malformed filters, both filter kinds) reports True."""
    branches, ignore = cfg.get("branches"), cfg.get("branches-ignore")
    if branches is not None and ignore is not None:
        return True
    for flt in (branches, ignore):
        if flt is not None and not (isinstance(flt, list) and flt and all(isinstance(x, str) for x in flt)):
            return True
    if branches is not None and set(branches) == {base}:
        return False
    if branches is None and ignore is None:
        return not ("tags" in cfg or "tags-ignore" in cfg)
    hits = [_branch_glob(x, base) for x in (branches if branches is not None else ignore)]
    if None in hits:
        return True
    return any(hits) if branches is not None else not any(hits)


def scan_run(text: str) -> list[str]:
    found = []
    for raw in text.splitlines():
        line = raw.strip()
        for tok in MASK_TOKENS + NORUN_TOKENS:
            if tok in line and f"`{tok}`" not in found:
                found.append(f"`{tok}` masks failure (fail loud, HR-3)")
        if re.fullmatch(r"exit 0\s*;?", line) or line.endswith(("; exit 0", "; exit 0;")):
            found.append("bare `exit 0` masks failure (fail loud, HR-3)")
    return found


def version_file_finding(ref: object, root: Path) -> str | None:
    """HR-26: why a `python-version-file` is not an exact pin, or None when it holds X.Y.Z."""
    if not isinstance(ref, str) or not ref or "${{" in ref or Path(ref).is_absolute():
        return "is not a plain repository-relative path"
    target = (root / ref).resolve()
    if not target.is_relative_to(root.resolve()):
        return "escapes the repository"
    try:
        text = target.read_text(encoding="utf-8")
    except (OSError, UnicodeDecodeError):
        return "is not a readable file in the repository"
    if not EXACT_VERSION.fullmatch(text.strip()):
        return "does not hold exactly X.Y.Z"
    return None


def pin_finding(uses: str) -> str | None:
    if uses.startswith(("./", "../")):
        return None
    if uses.startswith("docker://"):
        ref = uses.rsplit("@", 1)[1] if "@" in uses else ""
        if not DOCKER_DIGEST.fullmatch(ref):
            return f"`{uses}` is not pinned by digest `@sha256:<64 hex>` (HR-26)"
        return None
    ref = uses.rsplit("@", 1)[1] if "@" in uses else ""
    if not SHA40.fullmatch(ref):
        return f"`{uses}` is not pinned to a full 40-char commit SHA (HR-26)"
    return None


def load_declared_checks(path: str) -> list[str]:
    """`required_checks` names of a host contract (same shape host-readback validates)."""
    try:
        data = json.loads(Path(path).read_text(encoding="utf-8"))
    except (OSError, UnicodeDecodeError, json.JSONDecodeError) as exc:
        raise InvalidInput(f"host contract unreadable: {exc}") from exc
    entries = data.get("required_checks", []) if isinstance(data, dict) else None
    if not isinstance(entries, list) or not all(
            isinstance(e, dict) and isinstance(e.get("name"), str) and e["name"] for e in entries):
        raise InvalidInput("host contract: `required_checks` must be a list of entries with a "
                           "non-empty `name`")
    return [e["name"] for e in entries]


def job_display_name(jid: str, job: dict) -> str:
    """El nombre de pantalla del job: su `name:` o, si no lo tiene, su id de job."""
    name = job.get("name")
    return name if isinstance(name, str) else jid


def name_matches(template: str, declared: str) -> bool:
    """Si un nombre publicado casa con un nombre declarado; `${{ }}` en el nombre es comodín."""
    rx = ".+".join(re.escape(part) for part in re.split(r"\$\{\{.*?\}\}", template))
    return re.fullmatch(rx, declared) is not None


def declared_name(jid: str, job: dict, declared: list[str],
                  names: set[str] | None = None) -> str | None:
    """The declared required check this job publishes, or None. `${{ }}` in a name matches anything.

    `names` son los nombres que publica el job (plantillas); sin ellos, solo el
    nombre propio del job."""
    published = names if names is not None else {job_display_name(jid, job)}
    return next((d for d in declared for n in published if name_matches(n, d)), None)


DOCKER_RUN = re.compile(r"\bdocker\s+run\b")
DOCKER_INFO = re.compile(r"\bdocker\s+info\b")
TIMEOUT_CALL = re.compile(r"(?:^|[\s;&|(`])timeout\s")


def has_concurrency_group(node: object) -> bool:
    """A `concurrency:` value that names a group: a non-empty string or a mapping with `group`."""
    if isinstance(node, str):
        return bool(node.strip())
    return isinstance(node, dict) and bool(node.get("group"))


def fixed_host_ports(job: dict) -> list[tuple[str, str]]:
    """(service, port) for every service port that pins a host port (`H:C`, `IP:H:C`)."""
    services = job.get("services")
    found = []
    for name, spec in (services.items() if isinstance(services, dict) else []):
        ports = spec.get("ports") if isinstance(spec, dict) else None
        found.extend((name, str(p)) for p in (ports if isinstance(ports, list) else []) if ":" in str(p))
    return found


def docker_preflight_finding(steps: list) -> str | None:
    """Why the first `docker run` of the job is unguarded, or None.

    The guard is `docker info` under `timeout`, earlier in a previous step or earlier in the same
    step; only executable lines before the first `docker run` count (a comment is not a guard).
    """
    before: list[str] = []
    for st in steps:
        run = st.get("run") if isinstance(st, dict) else None
        lines = [ln for ln in (run.splitlines() if isinstance(run, str) else [])
                 if ln.strip() and not ln.lstrip().startswith("#")]
        hit = next((i for i, ln in enumerate(lines) if DOCKER_RUN.search(ln)), None)
        if hit is None:
            before.extend(lines)
            continue
        guard = "\n".join([*before, *lines[:hit]])
        if not DOCKER_INFO.search(guard):
            return "reaches `docker run` with no `docker info` check before it"
        if not any(DOCKER_INFO.search(ln) and TIMEOUT_CALL.search(ln) for ln in guard.splitlines()):
            return ("checks `docker info` but not under `timeout`: an unwrapped check hangs "
                    "exactly when the daemon is wedged")
        return None
    return None


# #1600: the expression is evaluated, not searched for a word. Only this subset of the GitHub
# expression language is understood; anything else (functions, other contexts) cannot be
# evaluated and is a finding (fail closed).
_EXPR_TOKEN = re.compile(
    r"\s*(?:(?P<op>&&|\|\||==|!=|!|\(|\))|'(?P<str>(?:[^']|'')*)'"
    r"|(?P<name>github\.event\.action|github\.event_name|github\.ref|true|false|null)(?![\w.]))",
    re.IGNORECASE)  # GitHub: context names and literals are case-insensitive
_EXPR_CONTEXTS = ("github.event.action", "github.event_name", "github.ref")
# Same head SHA, new run: every pull_request action except `synchronize` (#978), plus a
# placeholder for an action GitHub may add later (fail closed).
_SAME_SHA_ACTIONS = ("opened", "reopened", "edited", "labeled", "unlabeled", "closed",
                     "ready_for_review", "converted_to_draft", "assigned", "unassigned",
                     "review_requested", "review_request_removed", "milestoned", "demilestoned",
                     "locked", "unlocked", "enqueued", "dequeued", "auto_merge_enabled",
                     "auto_merge_disabled", "<unknown action>")
# Runs on the base branch that a ref-based form must never cancel (#1598).
_BASE_EVENTS = ("push", "workflow_dispatch", "schedule")


def _expr_tokens(text: str) -> list | None:
    tokens, pos = [], 0
    while pos < len(text):
        if text[pos:].strip() == "":
            break
        m = _EXPR_TOKEN.match(text, pos)
        if not m:
            return None
        if m.group("op"):
            tokens.append(("op", m.group("op")))
        elif m.group("str") is not None:
            tokens.append(("val", m.group("str").replace("''", "'")))
        else:
            name = m.group("name").lower()
            literal = {"true": True, "false": False, "null": None}
            tokens.append(("val", literal[name]) if name in literal else ("ctx", name))
        pos = m.end()
    return tokens


class _UnknownExpressionError(Exception):
    """The expression leaves the understood subset: it cannot be judged safe."""


def _truthy(value) -> bool:
    return value not in (None, False, "") and value != 0


def _equal(left, right) -> bool:
    """GitHub `==`: strings compare case-insensitively; null equals null or the empty string."""
    if isinstance(left, str) and isinstance(right, str):
        return left.lower() == right.lower()
    if type(left) is type(right):
        return left == right
    if left is None or right is None:
        return (left or "") == (right or "")
    raise _UnknownExpressionError


class _Evaluator:
    """Evaluate tokens under `context` with GitHub's precedence (! > ==,!= > && > ||);
    string comparison is case-insensitive, as in GitHub Actions."""

    def __init__(self, tokens: list, context: dict):
        self.tokens, self.context, self.pos = tokens, context, 0

    def peek(self):
        return self.tokens[self.pos] if self.pos < len(self.tokens) else (None, None)

    def take(self, expected=None):
        tok = self.peek()
        if tok[0] is None or (expected and tok != ("op", expected)):
            raise _UnknownExpressionError
        self.pos += 1
        return tok

    def primary(self):
        kind, value = self.take()
        if kind == "op" and value == "!":
            return not _truthy(self.primary())
        if kind == "op" and value == "(":
            inner = self.disjunction()
            self.take(")")
            return inner
        if kind == "ctx":
            return self.context[value]
        if kind == "val":
            return value
        raise _UnknownExpressionError

    def comparison(self):
        left = self.primary()
        while self.peek() in (("op", "=="), ("op", "!=")):
            op = self.take()[1]
            equal = _equal(left, self.primary())
            left = equal if op == "==" else not equal
        return left

    def conjunction(self):
        left = self.comparison()
        while self.peek() == ("op", "&&"):
            self.take()
            right = self.comparison()
            left = right if _truthy(left) else left
        return left

    def disjunction(self):
        left = self.conjunction()
        while self.peek() == ("op", "||"):
            self.take()
            right = self.conjunction()
            left = left if _truthy(left) else right
        return left

    def result(self) -> bool:
        value = self.disjunction()
        if self.pos != len(self.tokens):
            raise _UnknownExpressionError
        return _truthy(value)


def _evaluate(tokens: list, context: dict) -> bool:
    """Evaluate tokens under `context` (see `_Evaluator`)."""
    return _Evaluator(tokens, context).result()


def _pr_contexts(pr_events, base_branch: str):
    """Every same-SHA PR run the workflow can get: each declared PR event under each action.
    `pull_request` runs on the merge ref; `pull_request_target` on the PR's base branch, which
    may be the gate's base branch or another one."""
    refs = {"pull_request": ("refs/pull/1/merge",),
            "pull_request_target": (f"refs/heads/{base_branch}", "refs/heads/<other base>")}
    for event in pr_events:
        for ref in refs.get(event, ("refs/pull/1/merge",)):
            for action in _SAME_SHA_ACTIONS:
                yield {"github.event_name": event, "github.event.action": action, "github.ref": ref}


def _cancels_on_any_event(value: object, pr_events=("pull_request",),
                          base_branch: str = "main") -> bool:
    """`cancel-in-progress` that can cancel a run of the same head SHA (#978) and is not the
    ref-based form (#1598). Literal true cancels. An expression is evaluated (#1600):
    - it passes when it is false for every same-SHA action of every PR event the workflow
      declares (only `synchronize`, a new commit, may cancel);
    - or when it reads the `github.ref` context and is false for every run on
      `refs/heads/<base_branch>` (push, dispatch, schedule): the merge gates skip a cancelled
      twin (#1591, #1598);
    - anything outside the understood subset (functions, other contexts) is a finding."""
    if value is True:
        return True
    if not isinstance(value, str):
        return False
    return _text_cancels(value.strip(), pr_events, base_branch)


def _text_cancels(text: str, pr_events, base_branch: str) -> bool:
    """A string `cancel-in-progress` value (see `_cancels_on_any_event`)."""
    if text.lower() == "true":
        return True
    if not (text.startswith("${{") and text.endswith("}}")):
        return "${{" in text
    tokens = _expr_tokens(text[3:-2])
    if not tokens:
        return True
    try:
        return _expression_cancels(tokens, pr_events, base_branch)
    except (_UnknownExpressionError, KeyError):
        return True


def _expression_cancels(tokens: list, pr_events, base_branch: str) -> bool:
    """Whether understood `tokens` can cancel a same-SHA run (see `_cancels_on_any_event`)."""
    if not any(_evaluate(tokens, ctx) for ctx in _pr_contexts(pr_events, base_branch)):
        return False
    if ("ctx", "github.ref") not in tokens:
        return True
    return any(_evaluate(tokens, {"github.event_name": event, "github.event.action": None,
                                  "github.ref": f"refs/heads/{base_branch}"})
               for event in _BASE_EVENTS)


def _push_runs_on_base(cfg: dict, base: str) -> bool:
    """Whether a `push` trigger can fire on the base branch.

    A `push` filtered to the base (or to nothing, which reaches every branch) runs there. A filter
    that excludes the base does not. Anything not provable (both filter kinds, a malformed list)
    reports True: the run is judged, because the gate cannot prove it never reaches the base."""
    branches, ignore = cfg.get("branches"), cfg.get("branches-ignore")
    if branches is not None and ignore is not None:
        return True
    for flt in (branches, ignore):
        if flt is not None and not (isinstance(flt, list) and flt and all(isinstance(x, str) for x in flt)):
            return True
    if branches is not None:
        return any(_branch_glob(x, base) for x in branches)
    if ignore is not None:
        return not any(_branch_glob(x, base) for x in ignore)
    return "tags" not in cfg and "tags-ignore" not in cfg


def _postmerge_group(block: dict) -> bool:
    """A concurrency group whose name ends with the fixed suffix `-postmerge` (#4356)."""
    group = block.get("group")
    return isinstance(group, str) and group.strip().endswith(POSTMERGE_SUFFIX)


def _text_cancels_on_base(text: str, base_branch: str) -> bool:
    """A string `cancel-in-progress` value under the base branch contexts (see `_cancels_on_base`)."""
    if text.lower() == "true":
        return True
    if not (text.startswith("${{") and text.endswith("}}")):
        return "${{" in text
    tokens = _expr_tokens(text[3:-2])
    if not tokens:
        return True
    try:
        return any(_evaluate(tokens, {"github.event_name": ev, "github.event.action": "",
                                      "github.ref": f"refs/heads/{base_branch}"})
                   for ev in _BASE_EVENTS)
    except (_UnknownExpressionError, KeyError):
        return True


def _cancels_on_base(value: object, base_branch: str) -> bool:
    """`cancel-in-progress` that cancels a run of the base branch (push, dispatch, schedule).

    Literal true cancels. An expression is evaluated under the base branch contexts: it is a
    finding when it can be true there (`github.event.action` is empty on those runs: it does not
    exist outside the pull request events). Anything outside the understood subset fails closed."""
    if value is True:
        return True
    if not isinstance(value, str):
        return False
    return _text_cancels_on_base(value.strip(), base_branch)


def cancel_in_progress_findings(wf: str, doc: dict, base_branch: str = "main") -> list[str]:
    """#978: in a workflow with a `pull_request` trigger, only a new commit may cancel a run.

    `edited`, `labeled` and `reopened` fire runs on the same head SHA; cancelling one after its
    jobs exist leaves a `cancelled` check run on that SHA, and a cancelled required check blocks
    the merge even when a later run of the same SHA is green. A pending run that is replaced
    creates no check run, so `cancel-in-progress: ${{ github.event.action == 'synchronize' }}`
    keeps the saving where it matters (the superseded run belongs to an old SHA).

    #1600: the expression is evaluated, so `... || true` no longer passes for naming a word. It is
    evaluated under every PR event the workflow declares (`pull_request_target` too), and the
    ref-based form must be false on `refs/heads/<base_branch>` (`--base-branch`).

    #1598: an expression on the ref (`${{ github.ref != 'refs/heads/main' }}`) is accepted too.
    It can cancel a run of the same SHA, but the merge gates (`check_governed_merge`,
    `check_push_compliance`) let the newest non-cancelled check run of a name decide, so the
    cancelled twin no longer blocks; a cancelled check with no twin still blocks.

    #4356: a workflow that runs on the base branch (a push to it, a schedule or a manual dispatch)
    is judged too: there is no pull request to protect there, so a literal `true` cancels the run of
    the base branch, where the merge gates judge the newest run of a group and a cancelled run can
    hide a failed one. The only admitted exception is a concurrency group whose name ends with the
    fixed suffix `-postmerge`, in a workflow that runs on a push to the base branch and on nothing
    else: the post-merge verification of a newer merge supersedes the previous one (APAP_WEB#4356).
    """
    events = workflow_events(doc)
    pr_events = [ev for ev in PR_EVENTS if ev in events]
    push_base = "push" in events and _push_runs_on_base(events["push"], base_branch)
    base_runs = push_base or "schedule" in events or "workflow_dispatch" in events
    if not pr_events and not base_runs:
        return []
    why = ("`cancel-in-progress` can cancel a run of the same head SHA and leave a cancelled "
           "required check that blocks the merge: use `false`, an expression that is false for "
           "every action but `github.event.action == 'synchronize'` (#978) or an expression on "
           "`github.ref` that is false on the base branch, e.g. "
           f"`${{{{ github.ref != 'refs/heads/{base_branch}' }}}}` "
           "(#1598); the expression is evaluated, and `||` with a constant, functions or other "
           "contexts are refused (#1600)")
    why_base = (
        "`cancel-in-progress` cancels the run of the base branch, where the merge gates judge the "
        "newest run of a group: a cancelled run can hide a failed one. Use `false`, or an expression "
        f"that is false on the base branch, e.g. `${{{{ github.ref != 'refs/heads/{base_branch}' }}}}`; "
        "only a concurrency group whose name ends with `-postmerge` may use `true`, and only in a "
        "workflow that runs on a push to the base branch and on nothing else (#4356)")
    found = []
    blocks = [("workflow", doc.get("concurrency"))]
    for jid, job in doc["jobs"].items():
        blocks.append((f"job '{jid}'", job.get("concurrency")))
    for label, block in blocks:
        if not isinstance(block, dict):
            continue
        # #1760: el juicio de los eventos de PR no corta el de la rama base. Un workflow con
        # pull_request y push a la rama base se juzga en las dos partes.
        if pr_events and _cancels_on_any_event(block.get("cancel-in-progress"), pr_events, base_branch):
            found.append(f"{wf} {label} concurrency: {why}")
            continue
        if not base_runs or not _cancels_on_base(block.get("cancel-in-progress"), base_branch):
            continue
        # The one admitted exception: a `-postmerge` group in a workflow that runs on a push to the
        # base branch and on nothing else (a PR event or a schedule in the same workflow would let
        # that run be cancelled outside the post-merge window).
        if push_base and set(events) == {"push"} and _postmerge_group(block):
            continue
        found.append(f"{wf} {label} concurrency: {why_base}")
    return found


_NEEDS_OUTPUT_RE = re.compile(r"needs\.([A-Za-z0-9_-]+)\.outputs\.")


def _marker_spans(value) -> list[tuple[int, int]]:
    """Spans of the marker filter of #1192: a read used as a filter, not as a value."""
    if not isinstance(value, str):
        return []
    return [(m.start(), m.end()) for m in _MARKER_IF.finditer(value)]


def _needs_output_refs(job: dict) -> set[str]:
    """The jobs whose outputs this job reads, wherever the expression lives.

    The `needs` context only exposes the outputs of the DIRECT dependencies:
    reading a transitive one arrives empty, without an error (HR-79). The marker
    filter of #1192 is the exception: it reads a first-level job on purpose, as
    a filter (`!= 'false'` / `== 'true'`), not as a value.
    """
    refs: set[str] = set()

    def scan(value, skip=()):
        if isinstance(value, str):
            for m in _NEEDS_OUTPUT_RE.finditer(value):
                if not any(start <= m.start() < end for start, end in skip):
                    refs.add(m.group(1))
        elif isinstance(value, dict):
            for key, item in value.items():
                scan(item, _marker_spans(item) if key == "if" else ())
        elif isinstance(value, list):
            for item in value:
                scan(item)

    scan(job)
    return refs


def _needs_output_findings(wf: str, jid: str, job: dict) -> list[str]:
    """HR-79: `needs.<job>.outputs` exists only for a DIRECT dependency.

    The `needs` graph is transitive for the ORDER, but the `needs` CONTEXT is
    not: a job that reads the outputs of a job it does not depend on directly
    gets an empty value and the workflow stays green with the wrong branch
    taken (#1277).
    """
    needs = job.get("needs")
    direct = {needs} if isinstance(needs, str) else {str(n) for n in (needs or [])}
    return [
        f"{wf} job '{jid}': reads `needs.{ref}.outputs`, but '{ref}' is not a direct "
        f"dependency (needs: {', '.join(sorted(direct)) or 'none'}): the value arrives "
        f"empty (HR-79)"
        for ref in sorted(_needs_output_refs(job) - direct)
    ]


def check_job(wf: str, jid: str, job: dict, doc: dict, required: bool, base: str, out: list,
              root: Path = Path("."), contract: HostContract | None = None):
    def finding(msg):
        out.append(f"{wf} job '{jid}': {msg}")

    events = workflow_events(doc)
    allowed = allowed_events(job, events)
    qualified = isinstance(job.get("name"), str) and "github.event_name" in job["name"]
    # A job whose provable if excludes pull_request never publishes a PR check name,
    # so its schedule/dispatch runs cannot satisfy one (HR-30).
    never_on_pr = allowed is not None and not any(ev in allowed for ev in PR_EVENTS)
    if required:
        if doc.get("continue-on-error") is True:
            finding("workflow-level `continue-on-error: true` masks failure (HR-3)")
        if job.get("continue-on-error") is True or isinstance(job.get("continue-on-error"), str):
            finding("`continue-on-error` masks failure (HR-3)")
        if not any(ev in events for ev in PR_EVENTS):
            finding("required check name is never published from a PR event (HR-30)")
        if "push" in events:
            if not qualified and push_reaches_base_and_others(events["push"], base) and \
                    (allowed is None or "push" in allowed):
                finding("`push` trigger reaches branches other than the base (HR-30)")
    # With a host contract, only the names it requires are in scope for schedule/dispatch;
    # without one, every job of the required-jobs policy is (a job that is not a required
    # check cannot satisfy one from a run that is not the PR's). The scope matches ANY of
    # the names the job publishes, including the composed one of a reusable workflow.
    scope = required if contract is None else \
        declared_name(jid, job, contract.names, contract.published.get((wf, jid))) is not None
    if scope:
        for ev in ("schedule", "workflow_dispatch"):
            if ev in events and not qualified and not never_on_pr and (allowed is None or ev in allowed):
                finding(f"publishes its check name on '{ev}', which does not evaluate the PR (HR-30)")

    # A job that calls a reusable workflow has no `timeout-minutes` in its schema.
    if "timeout-minutes" not in job and "uses" not in job:
        finding("no `timeout-minutes`: GitHub's default is 360 minutes, so a wedged runner "
                "holds the queue for six hours instead of failing (#806)")

    if not has_concurrency_group(job.get("concurrency")) and not has_concurrency_group(doc.get("concurrency")):
        finding("no `concurrency` group (job or workflow): a second push runs alongside the first "
                "and both compete for the same runner (#806)")
    for service, port in fixed_host_ports(job):
        finding(f"service '{service}' pins host port '{port}': publish the container port alone "
                "and read the assigned one from `job.services.<id>.ports`, or a second runner "
                "collides or shares one database (#806)")

    steps = job.get("steps") or []
    docker_why = docker_preflight_finding(steps)
    if docker_why:
        finding(f"{docker_why}: a wedged daemon blocks `docker run` instead of failing (#806)")
    for st in steps:
        if not isinstance(st, dict):
            raise InvalidInput(f"{wf}: step of job '{jid}' is not a mapping")
        uses = st.get("uses")
        if isinstance(uses, str):
            msg = pin_finding(uses)
            if msg:
                finding(msg)
            for repo, key in SETUP_KEYS.items():
                if uses.startswith(repo + "@"):
                    with_block = st.get("with")
                    with_block = with_block if isinstance(with_block, dict) else {}
                    version = with_block.get(key)
                    if version is None and key == "python-version" and "python-version-file" in with_block:
                        # The inline key wins in actions/setup-python; the file is judged only without it.
                        why = version_file_finding(with_block["python-version-file"], root)
                        if why:
                            finding(f"`{repo}` python-version-file {why} (HR-26)")
                    elif not isinstance(version, str) or not EXACT_VERSION.fullmatch(version):
                        finding(f"`{repo}` does not declare an exact {key} X.Y.Z (HR-26)")
        if required and (st.get("continue-on-error") is True or
                         isinstance(st.get("continue-on-error"), str)):
            finding("step-level `continue-on-error` masks failure (HR-3)")
        run = st.get("run")
        if isinstance(run, str):
            if required:
                for msg in scan_run(run):
                    finding(msg)
            for raw in run.splitlines():
                if PIP_INSTALL.search(raw) and "==" not in raw:
                    if PIP_REQUIREMENTS.search(raw):
                        if "--require-hashes" not in raw:
                            finding("requirements-file install without `--require-hashes` "
                                    "cannot be verified as exact (HR-26)")
                    elif PIP_CONSTRAINTS.search(raw):
                        finding("constraint-file install cannot be verified as exact; declare "
                                "pins inline or in a hash-pinned requirements file (HR-26)")
                    elif not pip_install_is_local_only(raw):
                        finding("`pip install` without an exact `==` pin (HR-26)")


def pip_install_is_local_only(raw: str) -> bool:
    """True when every target of this ``pip install`` line is a local path (an explicit one).

    ``-e``/``--editable`` values count as targets. A line with no target, a registry name, or
    anything the tokenizer cannot read is not local-only: the caller keeps reporting it.
    """
    try:
        tokens = shlex.split(raw, comments=True)
    except ValueError:
        return False
    start = next((j for j in range(1, len(tokens))
                  if tokens[j] == "install" and tokens[j - 1].rsplit("/", 1)[-1] in ("pip", "pip3")), None)
    if start is None:
        return False
    targets: list[str] = []
    skip = False
    editable = False
    for tok in tokens[start + 1:]:
        if skip:
            skip = False
            continue
        if editable:
            targets.append(tok)
            editable = False
        elif tok in ("-e", "--editable"):
            editable = True
        elif tok.startswith("--editable="):
            targets.append(tok.split("=", 1)[1])
        elif tok in PIP_VALUE_OPTIONS:
            skip = True
        elif tok.startswith("-"):
            continue
        else:
            targets.append(tok)
    return bool(targets) and not editable and all(PIP_LOCAL_PATH.fullmatch(tg) for tg in targets)


def load_required(path: str) -> tuple[list[str], dict]:
    """Lee la politica del policy: de `required-jobs` y devuelve (jobs, data)
    para que el resto del gate acceda a otras claves declaradas (HR-39)."""
    try:
        data = json.loads(Path(path).read_text(encoding="utf-8"))
    except (OSError, UnicodeDecodeError, json.JSONDecodeError) as exc:
        raise InvalidInput(f"required-jobs policy unreadable: {exc}") from exc
    jobs = data.get("required_jobs") if isinstance(data, dict) else None
    if not isinstance(jobs, list) or not jobs or \
            not all(isinstance(j, str) and j for j in jobs) or len(set(jobs)) != len(jobs):
        raise InvalidInput("required-jobs policy: `required_jobs` must be a non-empty "
                           "list of unique job names")
    return jobs, data


def _state_entry_valid(entry: object) -> str | None:
    """None si valida; mensaje si no. Shape invalido -> exit 2 (HR-3, HR-18)."""
    if not isinstance(entry, dict):
        return "entry is not a mapping"
    str_fields = ("name", "command", "pr_workflow", "pr_job",
                  "scheduled_workflow", "alert_command")
    for f in str_fields + ("manifests",):
        if f not in entry:
            return f"missing required field '{f}'"
        v = entry[f]
        if f == "manifests":
            if not isinstance(v, list) or not v or not all(isinstance(m, str) and m for m in v):
                return "field 'manifests' must be a non-empty list of strings"
        elif not isinstance(v, str) or not v:
            return f"field '{f}' must be a non-empty string"
    return None


def _job_runs_command(job: dict, command: str) -> bool:
    steps = job.get("steps") or []
    for step in steps:
        if not isinstance(step, dict):
            continue
        run = step.get("run")
        if isinstance(run, str) and command in run:
            return True
    return False


def _local_reusable_call(job: dict) -> str | None:
    """#1196: ruta del workflow reutilizable local (`uses: ./...`) que llama el job."""
    uses = job.get("uses")
    if isinstance(uses, str) and uses.startswith("./"):
        return uses
    return None


def _any_job_runs_command(doc: dict, command: str) -> bool:
    jobs = doc.get("jobs") or {}
    for job in jobs.values():
        if isinstance(job, dict) and _job_runs_command(job, command):
            return True
    return False


def _find_workflow(workflows: list[tuple[str, dict]], target: str):
    """Busca un workflow por igualdad de ruta normalizada. Sin red y sin
    adivinar: la ruta declarada en el policy debe coincidir con una de las
    que el consumer paso por --workflow.

    Una ruta absoluta (el adoption check resuelve `@ruta` contra el repo) casa
    con una declarada relativa si acaba en los mismos componentes: por
    componentes, nunca por subcadena (HR-39 falso en fase 4 de BP, Refs #1359)."""
    t = Path(target)
    for path, doc in workflows:
        p = Path(path)
        if p == t or (p.is_absolute() and not t.is_absolute()
                      and p.parts[-len(t.parts):] == t.parts):
            return path, doc
    return None, None


def _paths_cover(manifests: list[str], patterns: list[str]) -> list[str]:
    """Manifiestos declarados que ningun pattern de paths cubre (fnmatch)."""
    uncovered = []
    for m in manifests:
        if not any(fnmatch.fnmatch(m, p) for p in patterns if isinstance(p, str)):
            uncovered.append(m)
    return uncovered


_MARKER_IF = re.compile(
    r"needs\.([A-Za-z0-9_-]+)\.outputs\.([A-Za-z0-9_]+)\s*(?:!=\s*'false'|==\s*'true')")


def _marker_gate(pr_job, jobs: dict, workflows: list[tuple[str, dict]]):
    """#1192: el `if:` del pr_job compara un marcador de salida de un job de
    primer nivel que lo publica (en `outputs:` del job, o en
    `workflow_call.outputs` del workflow reutilizable local que llama).
    Equivale a `paths:`: el marcador es funcion del diff, y el `schedule` del
    gate sigue corriendo sin filtro. Devuelve (gate, marcador) o None."""
    cond = pr_job.get("if") if isinstance(pr_job, dict) else None
    if not isinstance(cond, str):
        return None
    m = _MARKER_IF.search(cond)
    if m is None:
        return None
    gate_id, marker = m.groups()
    gate = jobs.get(gate_id)
    if not isinstance(gate, dict):
        return None
    if marker in (gate.get("outputs") or {}):
        return gate_id, marker
    uses = gate.get("uses")
    if isinstance(uses, str) and uses.startswith("./"):
        _, called = _find_workflow(workflows, uses)
        if called is not None:
            published = (workflow_events(called).get("workflow_call") or {}).get("outputs") or {}
            if marker in published:
                return gate_id, marker
    return None


def _pr_trigger_findings(entry: dict, pr_path: str, pr_doc: dict,
                         workflows: list[tuple[str, dict]]) -> list[str]:
    """HR-39: el disparador de PR filtra por los manifiestos (`paths:`) o, en su
    defecto, el pr_job lo hace por un marcador (#1192)."""
    name, manifests = entry["name"], entry["manifests"]
    jobs = pr_doc.get("jobs") or {}
    pr_job = jobs.get(entry["pr_job"])
    pr_paths = workflow_events(pr_doc).get("pull_request", {}).get("paths")
    if not isinstance(pr_paths, list) or not pr_paths:
        if _marker_gate(pr_job, jobs, workflows) is None:
            return [f"HR-39: el gate '{name}' corre en pull_request sin `paths:` "
                    f"en {pr_path}, ni un `if:` con el marcador de un job que lo "
                    "publica; bloquea PRs que no tocan los manifiestos."]
        return []
    return [f"HR-39: el gate '{name}' no cubre el manifiesto '{m}' "
            f"en paths: {pr_paths} ({pr_path})."
            for m in _paths_cover(manifests, pr_paths)]


def _pr_command_findings(entry: dict, pr_path: str, pr_doc: dict,
                         workflows: list[tuple[str, dict]]) -> list[str]:
    """HR-39: el pr_job ejecuta el comando, directamente o en el workflow
    reutilizable local que llama (#1196)."""
    name, command, pr_job_id = entry["name"], entry["command"], entry["pr_job"]
    pr_job = (pr_doc.get("jobs") or {}).get(pr_job_id)
    if not isinstance(pr_job, dict):
        return [f"HR-39: el gate '{name}' declara pr_job='{pr_job_id}' pero "
                f"ese job no existe en {pr_path}."]
    if _job_runs_command(pr_job, command):
        return []
    called = _local_reusable_call(pr_job)
    if called is None:
        return [f"HR-39: el gate '{name}' declara pr_job='{pr_job_id}' pero "
                f"ese job no ejecuta '{command}' en {pr_path}."]
    called_path, called_doc = _find_workflow(workflows, called)
    if called_doc is None:
        return [f"HR-39: el gate '{name}' declara pr_job='{pr_job_id}' que "
                f"llama a '{called}', pero ese workflow no esta entre los inputs."]
    if not any(isinstance(j, dict) and _job_runs_command(j, command)
               for j in (called_doc.get("jobs") or {}).values()):
        return [f"HR-39: el gate '{name}' declara pr_job='{pr_job_id}' pero "
                f"ni ese job ni '{called_path}' ejecutan '{command}'."]
    return []


def check_state_dependent_gates(workflows: list[tuple[str, dict]], data: dict,
                                out: list[str]) -> None:
    """HR-39: un gate cuyo veredicto depende de estado externo mutable va
    programado y solo bloquea PRs que tocan los manifiestos declarados.

    Activacion: la clave `state_dependent_gates` debe estar en el policy
    file. Si esta AUSENTE imprime notice por stderr y termina (el fail-open
    lo cierra por fuera el doctor de flota); si esta PRESENTE se exige, y
    la lista vacia es declaracion valida.
    """
    if "state_dependent_gates" not in data:
        print(_cita("HR-39: state_dependent_gates no declarado en el policy file; "
              "la regla todavia no se exige (se activa al declararse)."),
              file=sys.stderr)
        return
    entries = data["state_dependent_gates"]
    if not isinstance(entries, list):
        raise InvalidInput("`state_dependent_gates` debe ser una lista de entradas")
    for entry in entries:
        err = _state_entry_valid(entry)
        if err is not None:
            raise InvalidInput(f"HR-39: malformed entry ({err})")
        name = entry["name"]
        command = entry["command"]
        pr_wf_path = entry["pr_workflow"]
        sched_path = entry["scheduled_workflow"]
        alert = entry["alert_command"]
        pr_path, pr_doc = _find_workflow(workflows, pr_wf_path)
        if pr_doc is None:
            out.append(f"HR-39: el gate '{name}' declara pr_workflow='{pr_wf_path}' "
                       "pero ese workflow no esta entre los inputs.")
            continue
        sched_real_path, sched_doc = _find_workflow(workflows, sched_path)
        if sched_doc is None:
            out.append(f"HR-39: el gate '{name}' declara scheduled_workflow='{sched_path}' "
                       "pero ese workflow no esta entre los inputs.")
            continue
        pr_events = workflow_events(pr_doc)
        if "pull_request" not in pr_events:
            out.append(f"HR-39: el gate '{name}' no se ejecuta en pull_request en "
                       f"{pr_path}; sin disparador de PR no puede gatear el PR.")
            continue
        out.extend(_pr_trigger_findings(entry, pr_path, pr_doc, workflows))
        out.extend(_pr_command_findings(entry, pr_path, pr_doc, workflows))
        sched_events = workflow_events(sched_doc)
        if "schedule" not in sched_events:
            out.append(f"HR-39: el gate '{name}' declara scheduled_workflow='{sched_real_path}' "
                       "pero ese workflow no tiene disparador schedule:.")
        if not _any_job_runs_command(sched_doc, command):
            out.append(f"HR-39: el gate '{name}' corre programado pero ningun job "
                       f"ejecuta '{command}' en {sched_real_path}.")
        if not _any_job_runs_command(sched_doc, alert):
            out.append(f"HR-39: el gate '{name}' corre programado pero no hay paso "
                       f"que ejecute alert_command='{alert}' en {sched_real_path}; "
                       "sin alerta, el rojo programado queda sin abrir issue.")


class Instance(NamedTuple):
    """Una instancia de un gate: la misma job, ejecutada desde otro workflow o disparador."""

    label: str  # "disparador directo" o "<fichero> job '<id>'"
    workflow: str  # el valor que toma `github.workflow` en esta instancia
    with_: dict  # el `with:` del caller (vacío en la instancia directa)
    is_caller: bool


def workflow_name(path: str, doc: dict) -> str:
    """El valor que toma `github.workflow`: el `name:` del workflow o, si no, su ruta."""
    name = doc.get("name")
    return name if isinstance(name, str) and name.strip() else str(path)


def local_workflow_target(uses: object) -> str | None:
    """El workflow local al que llama un job, o None (un reusable remoto es de otro repo)."""
    if not isinstance(uses, str):
        return None
    m = LOCAL_WORKFLOW_USE.match(uses.strip())
    return m.group(1) if m else None


def _analysed_workflow(target: str, workflows: list[tuple[str, dict]]) -> tuple[str, dict] | None:
    """El workflow de los analizados al que apunta `target` (nombre de fichero), o None.

    Solo si el nombre apunta a UNO de los workflows analizados: con dos homónimos no se
    sabe a cuál se llama, así que no se compone ningún nombre (fail closed)."""
    matches = [(p, d) for p, d in workflows if Path(p).name == target]
    return matches[0] if len(matches) == 1 else None


def _caller_names(path: str, workflows: list[tuple[str, dict]]) -> list[str]:
    """Los nombres de pantalla de los jobs que llaman a este workflow (reutilizable).

    Sin prueba de a qué workflow llama cada `uses:` (el nombre del fichero no es único
    entre los analizados) no se compone ningún nombre (fail closed)."""
    target = Path(path).name
    if _analysed_workflow(target, workflows) is None:
        return []
    names = []
    for cpath, cdoc in workflows:
        if cpath == path:
            continue
        for cjid, cjob in (cdoc.get("jobs") or {}).items():
            if not isinstance(cjob, dict):
                continue
            if local_workflow_target(cjob.get("uses")) == target:
                names.append(job_display_name(cjid, cjob))
    return names


def api_check_names(job: dict) -> set[str]:
    """Check names a job publishes through the check-runs API (DysTelefonica/team-skills#1313).

    A step that POSTs to `repos/.../check-runs` names its check in an env var, the
    canonical `pr-contract` template does it with `CONTEXT`. The literal value is the
    name; a value with `${{ }}` cannot be proven, so it declares nothing (fail closed).
    """
    names: set[str] = set()
    for step in job.get("steps") or []:
        if not isinstance(step, dict) or "check-runs" not in str(step.get("run", "")):
            continue
        env = step.get("env")
        context = env.get("CONTEXT") if isinstance(env, dict) else None
        if isinstance(context, str) and context.strip() and "${{" not in context:
            names.add(context)
    return names


def published_names(path: str, jid: str, job: dict, doc: dict,
                    workflows: list[tuple[str, dict]]) -> set[str]:
    """Los nombres de check que publica el job (plantillas; `${{ }}` es comodín).

    Un job publica su nombre de pantalla. Un job de un workflow reutilizable publica
    además `<llamador> / <job>` por cada job que lo llama, y un job que llama a un
    workflow reutilizable publica `<este job> / <job llamado>` por cada job del workflow
    llamado: así compone GitHub el nombre del check. Un workflow llamado que no está
    entre los ficheros analizados (o uno remoto) no prueba ningún nombre compuesto:
    no se declara nada publicado (fail closed)."""
    display = job_display_name(jid, job)
    names = {display} | api_check_names(job)
    target = local_workflow_target(job.get("uses"))
    called = _analysed_workflow(target, workflows) if target is not None else None
    if called is not None:
        for cid, cjob in (called[1].get("jobs") or {}).items():
            if isinstance(cjob, dict):
                names.add(f"{display} / {job_display_name(cid, cjob)}")
    if "workflow_call" in workflow_events(doc):
        for caller in _caller_names(path, workflows):
            names.add(f"{caller} / {display}")
    return names


def published_names_by_job(docs: list[tuple[str, dict]]) -> dict[tuple[str, str], set[str]]:
    """Los nombres que publica cada job analizado, indexados por (workflow, job)."""
    out: dict[tuple[str, str], set[str]] = {}
    for path, doc in docs:
        for jid, job in doc["jobs"].items():
            out[(path, jid)] = published_names(path, jid, job, doc, docs)
    return out


class HostContract(NamedTuple):
    """El contrato del host y los nombres que publica cada job de los workflows analizados."""
    names: list[str]
    published: dict[tuple[str, str], set[str]]


def host_contract(declared: list[str] | None,
                  docs: list[tuple[str, dict]]) -> HostContract | None:
    """El contrato del host con los nombres publicados de cada job, o None si no hay contrato."""
    if declared is None:
        return None
    return HostContract(declared, published_names_by_job(docs))


def _instances_of(path: str, doc: dict, workflows: list[tuple[str, dict]]) -> list[Instance]:
    """Las instancias en las que puede correr este workflow: su propio disparador y cada
    job de otro workflow que lo llame con `uses:` local."""
    events = workflow_events(doc)
    instances: list[Instance] = []
    if any(event != "workflow_call" for event in events):
        instances.append(Instance("disparador directo", workflow_name(path, doc), {}, False))
    target = Path(path).name
    for cpath, cdoc in workflows:
        if cpath == path:
            continue
        for cjid, cjob in (cdoc.get("jobs") or {}).items():
            if not isinstance(cjob, dict):
                continue
            if local_workflow_target(cjob.get("uses")) != target:
                continue
            with_ = cjob.get("with")
            instances.append(Instance(f"{cpath} job '{cjid}'", workflow_name(cpath, cdoc),
                                      with_ if isinstance(with_, dict) else {}, True))
    return instances


def _group_finding(group: str, instances: list[Instance]) -> str | None:
    """Por qué el grupo NO separa las instancias, o None si las separa."""
    if RUN_ID_TERM in group:
        return None
    if WORKFLOW_TERM in group:
        names = [i.workflow for i in instances]
        if len(set(names)) == len(names):
            return None
        return ("`github.workflow` no separa las instancias: dos de ellas toman el mismo "
                "nombre de workflow")
    m = INPUTS_TERM.search(group)
    if m:
        key = m.group(1)
        values = []
        for i in instances:
            raw = i.with_.get(key) if i.is_caller else None
            values.append(raw if isinstance(raw, str) else "")
        callers = [v for i, v in zip(instances, values, strict=True) if i.is_caller]
        if callers and all(v.strip() for v in callers) and len(set(callers)) == len(callers):
            return None
        return (f"`inputs.{key}` no separa las instancias: cada caller debe pasarle un "
                "valor no vacío y distinto")
    return "el grupo no nombra la instancia"


def check_instance_isolated_groups(workflows: list[tuple[str, dict]], out: list[str]) -> None:
    """HR-73: un gate que corre en dos instancias no comparte el grupo de concurrencia.

    El mismo job puede ejecutarse en dos instancias: su workflow con disparador propio y
    el mismo fichero invocado con `workflow_call` desde otro workflow. Si las dos instancias
    declaran el mismo grupo, GitHub las mete en la misma cola: guarda una sola peticion
    pendiente por grupo y cancela la pendiente cuando llega otra, asi que una instancia
    pierde su veredicto y, si el agregador lo lee, el PR queda rojo sin defecto (BP#1371,
    run `ci` 40084048493 intento 1: job `pr-gate / pr-gate` cancelado a los 0 s).

    El grupo separa las instancias si nombra `github.run_id`, o `github.workflow` cuando las
    instancias toman nombres distintos (dentro de un reusable, `github.workflow` es el del
    CALLER), o un `inputs.<x>` que cada caller rellene con un valor distinto. Sin prueba de
    la segunda instancia no se reporta nada.
    """
    for path, doc in workflows:
        if "workflow_call" not in workflow_events(doc):
            continue
        instances = _instances_of(path, doc, workflows)
        if len(instances) < MIN_COLLIDING_INSTANCES:
            continue
        for jid, job in (doc.get("jobs") or {}).items():
            if not isinstance(job, dict):
                continue
            block = job.get("concurrency") or doc.get("concurrency")
            group = block.get("group") if isinstance(block, dict) else None
            if not isinstance(group, str) or not group.strip():
                continue  # la ausencia de grupo la reporta ya la regla #806
            why = _group_finding(group, instances)
            if why is None:
                continue
            labels = ", ".join(i.label for i in instances)
            out.append(
                f"{path} job '{jid}': {why}; el grupo '{group}' mete las {len(instances)} "
                f"instancias del gate ({labels}) en la misma cola y GitHub guarda una sola "
                f"peticion pendiente por grupo: la pendiente se cancela cuando llega otra, "
                f"una instancia pierde su veredicto y el PR queda rojo sin defecto. Separe la "
                f"instancia en el grupo (`github.workflow` vale el workflow caller dentro de "
                f"un reusable) o deje una sola instancia; `cancel-in-progress: false` se "
                f"mantiene (HR-73)")


def repo_root(workflow: str, explicit: str | None) -> Path:
    if explicit:
        return Path(explicit)
    wf = Path(workflow).resolve()
    if wf.parent.name == "workflows" and wf.parent.parent.name == ".github":
        return wf.parent.parent.parent
    return Path(".")


def _pin_output_encoding() -> None:
    """Pin stdout/stderr to UTF-8: la salida no debe depender del locale."""
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")


def main(argv):
    _pin_output_encoding()
    ap = argparse.ArgumentParser(description="Workflow policy gate "
                                "(HR-3, HR-26, HR-30, HR-39).")
    ap.add_argument("--workflow", action="append", required=True)
    ap.add_argument("--required-jobs", required=True)
    ap.add_argument("--base-branch", default="main")
    ap.add_argument("--host-contract", help="host contract (JSON): HR-30 for schedule/dispatch then "
                    "applies only to the check names its `required_checks` lists")
    ap.add_argument("--repo-root", help="directory a `python-version-file` is resolved against "
                    "(default: the checkout holding .github/workflows/<file>, else the cwd)")
    args = ap.parse_args(argv)
    try:
        required, data = load_required(args.required_jobs)
        declared = load_declared_checks(args.host_contract) if args.host_contract else None
        docs = [(w, parse_workflow(Path(w).read_text(encoding="utf-8"), w)) for w in args.workflow]
    except (InvalidInput, OSError) as exc:
        print(_cita(f"WORKFLOW-POLICY ERROR: {exc}"), file=sys.stderr)
        return 2
    findings, seen, published = [], set(), set()
    contract = host_contract(declared, docs)
    for w, doc in docs:
        findings.extend(cancel_in_progress_findings(w, doc, args.base_branch))
        for jid, job in doc["jobs"].items():
            if jid in required:
                seen.add(jid)
            if contract is not None:
                published.add(declared_name(jid, job, contract.names,
                                            contract.published.get((w, jid))))
            check_job(w, jid, job, doc, jid in required, args.base_branch, findings,
                      repo_root(w, args.repo_root), contract)
            findings.extend(_needs_output_findings(w, jid, job))
    pull_request_secret_findings(docs, findings)
    for name in (declared or []):
        if name not in published:
            findings.append(f"host contract requires check '{name}' but no analyzed workflow job "
                            "publishes it; pass the workflow that does (HR-30)")
    for jid in required:
        if jid not in seen:
            findings.append(f"required job '{jid}' is absent from every analyzed workflow")
    try:
        check_state_dependent_gates(docs, data, findings)
        check_instance_isolated_groups(docs, findings)
    except InvalidInput as exc:
        print(_cita(f"WORKFLOW-POLICY ERROR: {exc}"), file=sys.stderr)
        return 2
    if findings:
        print(_cita(f"WORKFLOW-POLICY FAIL: {len(findings)} finding(s)"))
        for f in findings:
            print(_cita(f"  - {f}"))
        return 1
    print(f"WORKFLOW-POLICY OK: {len(docs)} workflow(s), {len(seen)} required job(s) "
          "checked; no findings.")  # sin-cita: informativo
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
