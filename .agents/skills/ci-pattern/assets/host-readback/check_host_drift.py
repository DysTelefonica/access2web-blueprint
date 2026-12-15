#!/usr/bin/env python3
# ci-pattern asset — fail-closed host readback drift check (DysTelefonica/team-skills#138)
"""Compare the declared host contract against JSON snapshots of the host API.

Every documented rule — label, required check, merge method, ruleset,
protection flag — is classified in the contract (see
``host-contract.example.json``) as ``host-enforced`` (the host API must
show it) or ``documented-only`` (documentation only; MUST NOT be described
as a gate; HR-34). ``host_capabilities`` (#303) declares each area
(``branch_protection``, ``rulesets``, ``required_checks``) as
``available`` or ``unavailable`` and the readback verifies it in both
directions: the real plan-limit 403 body of a private free-tier repo
records ``unavailable`` (it is evidence, not an error), a real payload
records ``available``, and a contradiction is drift. The class promises a
different thing per area, and the contract must not promise more than the
host applies: for a label, ``host-enforced`` means "the host holds it in
its catalog" (``GET /labels``) — the host does not demand the label at
merge time, the CI does; for a required check, a protection flag or a
ruleset, it means "the host demands it", which is only possible when the
area's capability is ``available`` — with ``unavailable`` the host cannot
demand it and the honest class is ``documented-only``; for a merge method
it means "the host shows that value" (repository settings exist on every
plan). The caller captures host API responses with read-only
GETs and passes them as snapshot files (``--snapshot kind=path``, all four
kinds required); the script never touches the network, never mutates the
host, never probes a write. Drift (exit 1) is either direction: a
``host-enforced`` declaration the host does not show or shows with a
different value, or an enforced required check / merge method / protection
flag the contract does not declare; ``documented-only`` entries are listed
and never judged. A host ruleset that the contract does not declare
host-enforced is drift in any enforcement mode other than ``disabled``
(``evaluate`` records evaluations and usually precedes activation); an
unknown ``enforcement`` value is doubt and fails closed (HR-3). Missing/unreadable/malformed contract or snapshot is
doubt, and doubt fails closed (HR-3). Exit codes: 0 no drift; 1 drift
findings; 2 fail-closed.

Labels were the one area that was not bidirectional: a host label the
contract did not declare was never a finding. #955 closes that and adds the
axis that was missing entirely — the host against the phase-0 label
snapshot, which the inventory coverage (#312) reads but never compares with
the host. With ``--labels-names`` the gate compares, in both directions,
the readback (which IS the phase-4 ``labels`` snapshot) against:

* the phase-0 snapshot, a JSON list of label names;
* the contract's ``labels``, whether it declares them at all.

Three details that are not negotiable:

* **A label name may contain spaces** (``good first issue``,
  ``help wanted``). Names are compared whole; splitting on whitespace
  invents labels the host does not have and produces findings in both
  directions at once.
* **The readback must be fully paginated.** Block 3 of
  ``assets/audit-issue-to-merge.md`` captures it; a readback truncated by
  ``per_page`` turns every label past the page into a false finding.
* **The mode is advisory by default.** A read-only GET of CADETE, BP and
  APAP (comment on #955) shows all three would fail, so the rule ships as a
  warning (exit 0, stderr) and becomes a failure in a later change, once
  the consumers align. Doubt still fails closed in both modes: advisory
  softens findings, never exit 2.
"""
import argparse
import json
import sys
from pathlib import Path

# #330/#332: el detector del 403 de plan vive en assets/host_plan.py, modulo
# compartido con el gate de adopcion, para que no existan dos detectores que
# puedan divergir; se importa en el mismo proceso, nunca en subproceso.
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from host_plan import PLAN_403_MARKER, is_plan_403  # noqa: E402

# #1793: la forma de `stop_the_line` vive en assets/stop_the_line_contract.py, el
# mismo modulo que usa el merge gobernado, para que los dos gates no puedan
# divergir: un contrato con la forma rota no pasa este gate para fallar solo al
# fusionar.
from stop_the_line_contract import (  # noqa: E402
    STOP_THE_LINE_KEY,
    StopTheLineShapeError,
    stop_the_line_switch,
)

# #1755: la HR y la ruta del gate; cada mensaje de error o hallazgo las cita.
GATE_HR = "HR-34"
GATE_RUTA = "assets/host-readback/check_host_drift.py"


def _cita(mensaje):
    """#1755: antepone la HR y la ruta del gate a un mensaje de error o hallazgo."""
    prefijo = f"[{GATE_HR} {GATE_RUTA}]"
    texto = str(mensaje)
    return texto if texto.startswith(prefijo) else f"{prefijo} {texto}"


HOST_ENFORCED = "host-enforced"
DOCUMENTED_ONLY = "documented-only"
RUNNER_ENFORCED = "runner-enforced"
CLASSES = frozenset({HOST_ENFORCED, DOCUMENTED_ONLY, RUNNER_ENFORCED})
CAPABILITIES = ("branch_protection", "rulesets", "required_checks")
CAPABILITY_VALUES = frozenset({"available", "unavailable"})
CAPABILITY_SNAPSHOT = {"branch_protection": "branch-protection",
                       "required_checks": "branch-protection",
                       "rulesets": "rulesets"}
MERGE_METHOD_KEYS = frozenset({"allow_merge_commit", "allow_squash_merge", "allow_rebase_merge", "allow_update_branch", "allow_auto_merge"})
PROTECTION_KEYS = frozenset({"enforce_admins", "required_linear_history", "required_conversation_resolution", "allow_force_pushes", "allow_deletions"})
RULESET_ENFORCEMENTS = frozenset({"active", "evaluate", "disabled"})
SNAPSHOT_KINDS = ("repo", "labels", "branch-protection", "rulesets")

# #946: single source of truth for the gate's `known` set is the schema
# adjacent to this script. Adding a key to the canon means editing
# `host-contract.schema.json`; the gate picks it up on next import.
# HR-3 fail-closed applies: if the schema file is missing or malformed,
# module load raises and the gate cannot start a check.
_SCHEMA_PATH = Path(__file__).resolve().parent / "host-contract.schema.json"
_HOST_CONTRACT_SCHEMA = json.loads(_SCHEMA_PATH.read_text(encoding="utf-8"))

class ContractError(Exception):
    """A condition the check refuses to interpret; maps to exit 2."""

def load_json(path: str, what: str) -> object:
    try:
        return json.loads(Path(path).read_text(encoding="utf-8"))
    except OSError as exc:
        raise ContractError(f"unreadable {what} '{path}': {exc}") from exc
    except json.JSONDecodeError as exc:
        raise ContractError(f"{what} '{path}' is not valid JSON: {exc}") from exc

def validate_backup_publisher(pin: object) -> None:
    """#1705: el pin `deploy_backup_publisher` tiene forma fija; una forma invalida falla cerrado (HR-3)."""
    allowed = {"check_name", "app_id", "todo"}
    if not isinstance(pin, dict):
        problem = "it is not an object"
    elif set(pin) - allowed:
        problem = f"it has keys outside {sorted(allowed)}: {sorted(set(pin) - allowed)}"
    elif not isinstance(pin.get("check_name"), str) or not pin.get("check_name"):
        problem = "check_name is not a non-empty string"
    elif type(pin.get("app_id")) is not int or pin["app_id"] < 0:
        problem = "app_id is not an integer >= 0"
    elif "todo" in pin and not isinstance(pin["todo"], str):
        problem = "todo is not a string"
    else:
        return
    msg = ("deploy_backup_publisher must be {check_name: non-empty string, app_id: integer >= 0, "
           f"todo?: string}} with no other keys; {problem}")
    raise ContractError(msg)

def validate_deploy_coolify(block: object) -> None:
    """#1976: `deploy_coolify` tiene forma fija; una forma invalida falla cerrado (HR-3)."""
    if not isinstance(block, dict):
        problem = "it is not an object"
    elif set(block) - {"application_uuid"}:
        problem = f"it has keys outside ['application_uuid']: {sorted(set(block) - {'application_uuid'})}"
    elif not isinstance(block.get("application_uuid"), str) or not block.get("application_uuid"):
        problem = "application_uuid is not a non-empty string"
    else:
        return
    msg = f"deploy_coolify must be {{application_uuid: non-empty string}} with no other keys; {problem}"
    raise ContractError(msg)

def validate_stop_the_line(data: dict) -> None:
    """#1793: la forma de `stop_the_line`, con la misma regla que el merge gobernado.

    El modulo compartido decide cual es la forma valida; aqui una forma rota se
    traduce al exit 2 del gate de deriva: un contrato que este gate acepta no
    puede fallar solo al intentar fusionar (HR-3).
    """
    if STOP_THE_LINE_KEY not in data:
        return
    try:
        stop_the_line_switch(data)
    except StopTheLineShapeError as exc:
        raise ContractError(str(exc)) from exc


ADVISORY_CHECKS_ERROR = ("advisory_checks must be a list of non-empty glob patterns "
                         "(the check names that do not block the merge, #1762)")


class AdvisoryContractShapeError(ContractError):
    """La declaracion `advisory_checks` no es una lista de globs no vacios (#1762)."""

    def __init__(self) -> None:
        super().__init__(ADVISORY_CHECKS_ERROR)


def validate_coordinator(data: dict) -> None:
    """`coordinator`: un login no vacio si esta declarado (HR-89)."""
    coordinator = data.get("coordinator", "-")
    if not isinstance(coordinator, str) or not coordinator.strip():
        msg = "coordinator must be a non-empty GitHub login (owner of the ci-red issue, HR-89)"
        raise ContractError(msg)


def validate_advisory_checks(data: dict) -> None:
    """`advisory_checks`: los nombres de check que no bloquean, como globs (#1762).

    Sin la clave, nada que declarar. Con la clave, una lista de globs no vacios:
    una forma invalida falla cerrado (exit 2, HR-3), no se ignora en silencio.
    """
    if "advisory_checks" not in data:
        return
    advisory = data["advisory_checks"]
    if not isinstance(advisory, list) or not all(isinstance(p, str) and p.strip() for p in advisory):
        raise AdvisoryContractShapeError()


def validate_contract(data: object) -> dict:
    """Validate the declared contract; every structural doubt raises (exit 2)."""
    if not isinstance(data, dict) or data.get("contract_version") != 1:
        raise ContractError("contract must be an object with contract_version 1")
    known = set(_HOST_CONTRACT_SCHEMA["properties"].keys())
    protected = data.get("protected_branches")
    if protected is not None and (not isinstance(protected, list) or not protected
                                  or any(not isinstance(b, str) or not b for b in protected)):
        raise ContractError("protected_branches must be a non-empty list of branch names")
    if set(data) - known:
        raise ContractError(f"contract has unknown keys: {sorted(set(data) - known)}")
    validate_advisory_checks(data)
    validate_coordinator(data)
    caps = data.get("host_capabilities", {})
    if not isinstance(caps, dict) or set(caps) - set(CAPABILITIES):
        raise ContractError(
            f"host_capabilities must be an object with keys from {list(CAPABILITIES)}")
    for cap, value in caps.items():
        if value not in CAPABILITY_VALUES:
            raise ContractError(
                f"host_capabilities[{cap}] = {value!r}; need one of {sorted(CAPABILITY_VALUES)}")
    runner = data.get("runner", {})
    if not isinstance(runner, dict) or set(runner) - {"label"} \
            or ("label" in runner and (not isinstance(runner["label"], str) or not runner["label"])):
        raise ContractError(
            "runner must be an object with a single non-empty string 'label' "
            "(the self-hosted runner that applies runner-enforced rules)")
    if "deploy_backup_publisher" in data:
        validate_backup_publisher(data["deploy_backup_publisher"])
    if "deploy_coolify" in data:
        validate_deploy_coolify(data["deploy_coolify"])
    validate_stop_the_line(data)
    contract: dict = {"labels": {}, "required_checks": {}, "merge_methods": {}, "protection": {}, "rulesets": [],
                      "host_capabilities": {cap: caps.get(cap, "available") for cap in CAPABILITIES}}
    for where in ("labels", "required_checks"):
        entries = data.get(where, [])
        if not isinstance(entries, list):
            raise ContractError(f"{where} must be a list")
        for entry in entries:
            if not isinstance(entry, dict) or not isinstance(entry.get("name"), str) or not entry["name"] or entry.get("class") not in CLASSES:
                raise ContractError(f"{where}: every entry needs a non-empty 'name' and 'class' one of {sorted(CLASSES)}")
            if entry["name"] in contract[where]:
                raise ContractError(f"{where}: duplicate name '{entry['name']}'")
            contract[where][entry["name"]] = entry["class"]
    for where, keys in (("merge_methods", MERGE_METHOD_KEYS), ("protection", PROTECTION_KEYS)):
        section = data.get(where, {})
        if not isinstance(section, dict) or set(section) - keys:
            raise ContractError(f"{where} must be an object with keys from {sorted(keys)}")
        for key, value in section.items():
            if not isinstance(value, dict) or not isinstance(value.get("declared"), bool) or value.get("class") not in CLASSES:
                raise ContractError(f"{where}[{key}] must be {{'declared': bool, 'class': {sorted(CLASSES)}}}")
            contract[where][key] = (value["declared"], value["class"])
    rulesets = data.get("rulesets", [])
    if not isinstance(rulesets, list):
        raise ContractError("rulesets must be a list")
    for entry in rulesets:
        if not isinstance(entry, dict) or not isinstance(entry.get("name"), str) or not entry["name"] or entry.get("enforcement") not in RULESET_ENFORCEMENTS or entry.get("class") not in CLASSES:
            raise ContractError(f"rulesets: bad entry {entry!r} (need 'name', "
                                f"'enforcement' one of {sorted(RULESET_ENFORCEMENTS)}, 'class' one of {sorted(CLASSES)})")
        contract["rulesets"].append((entry["name"], entry["enforcement"], entry["class"]))
    contract["runner_label"] = runner.get("label")
    has_runner_rules = any(cls == RUNNER_ENFORCED for cls in contract["labels"].values()) \
        or any(cls == RUNNER_ENFORCED for cls in contract["required_checks"].values()) \
        or any(cls == RUNNER_ENFORCED for _, cls in contract["merge_methods"].values()) \
        or any(cls == RUNNER_ENFORCED for _, cls in contract["protection"].values()) \
        or any(cls == RUNNER_ENFORCED for _, _, cls in contract["rulesets"])
    if has_runner_rules and not contract["runner_label"]:
        raise ContractError(
            "runner-enforced rules require contract key 'runner' with a non-empty 'label' "
            "(the self-hosted runner that applies them); a runner-enforced rule with no "
            "declared runner is unverifiable doubt (HR-3)")
    return contract

def load_snapshots(pairs: list[str]) -> dict:
    """Load the four required JSON snapshots; a missing one is doubt (HR-3)."""
    given: dict[str, str] = {}
    for pair in pairs:
        kind, sep, path = pair.partition("=")
        if not sep or kind not in SNAPSHOT_KINDS or kind in given:
            raise ContractError(f"--snapshot must be <kind>=<path>, kind one of {list(SNAPSHOT_KINDS)}, no duplicates")
        given[kind] = path
    missing = [kind for kind in SNAPSHOT_KINDS if kind not in given]
    if missing:
        raise ContractError(f"missing snapshots: {missing}; a snapshot that cannot be read is doubt, not a pass (HR-3)")
    snaps = {kind: load_json(path, f"snapshot '{kind}'") for kind, path in given.items()}
    for kind in SNAPSHOT_KINDS:
        want = dict if kind in ("repo", "branch-protection") else list
        # El cuerpo real del límite de plan en un kind con capacidad (#303)
        # se registra como 'unavailable': lo interpreta compare() contra el
        # host_capabilities del contrato. Fuera de esos kinds (labels, repo)
        # un cuerpo de error sigue siendo duda.
        if kind in CAPABILITY_SNAPSHOT.values() and is_plan_403(snaps[kind]):
            continue
        if not isinstance(snaps[kind], want):
            raise ContractError(
                f"snapshot '{kind}' ('{given[kind]}') must be a JSON {'object' if want is dict else 'array'}; "
                "got " + type(snaps[kind]).__name__)
    # Un cuerpo de error de la API (p.ej. 404: {'message': 'Not Found',
    # 'documentation_url': ...}) tiene forma de objeto válido pero no
    # contiene ningún campo esperado: la lectura falló y es duda, no un
    # pase (HR-3). Se nombra el fichero para que el operador lo vea.
    # Un valor de 'enforcement' fuera del enum conocido es duda: el host
    # aplica algo que esta version del control no sabe interpretar. Falla
    # cerrado nombrando el fichero, el ruleset y el valor (HR-3).
    if not is_plan_403(snaps["rulesets"]):
        for entry in snaps["rulesets"]:
            if isinstance(entry, dict) and "enforcement" in entry \
                    and entry["enforcement"] not in RULESET_ENFORCEMENTS:
                name = entry.get("name") if isinstance(entry.get("name"), str) else "<sin nombre>"
                raise ContractError(
                    f"snapshot 'rulesets' ('{given['rulesets']}'): unknown enforcement "
                    f"{entry['enforcement']!r} for ruleset {name!r}; a value outside "
                    f"{sorted(RULESET_ENFORCEMENTS)} is doubt, not evidence (HR-3)")
    for kind in ("repo", "branch-protection"):
        if kind in CAPABILITY_SNAPSHOT.values() and is_plan_403(snaps[kind]):
            continue
        snap = snaps[kind]
        expected = MERGE_METHOD_KEYS if kind == "repo" else PROTECTION_KEYS
        if "message" in snap and not (expected & set(snap)):
            raise ContractError(
                f"snapshot '{kind}' ('{given[kind]}') looks like a GitHub API error body "
                f"(has 'message' {snap['message']!r} and none of the expected '{kind}' fields); "
                "a failed API read is doubt, not a pass (HR-3)")
    for where, keys in (("repo", MERGE_METHOD_KEYS), ("branch-protection", PROTECTION_KEYS)):
        for key in keys & set(snaps[where]):
            value = snaps[where][key]
            if not isinstance(value, bool) and not (
                    isinstance(value, dict) and isinstance(value.get("enabled"), bool)):
                raise ContractError(f"snapshot '{where}': unexpected value for '{key}': {value!r}")
    return snaps

def host_flag(value: object) -> bool:
    """Accept a raw boolean or the branch-protection ``{"enabled": bool}`` shape."""
    if isinstance(value, bool):
        return value
    return bool(isinstance(value, dict) and isinstance(value.get("enabled"), bool) and value["enabled"])

def _flags_drift(section: dict, host: dict, keys: frozenset, noun: str,
                 ok: list, documented: list, findings: list) -> None:
    for key in sorted(keys):
        entry = section.get(key)
        if entry is not None and entry[1] == HOST_ENFORCED and key not in host:
            raise ContractError(
                f"snapshot '{noun}': '{key}' is declared host-enforced but absent from the host snapshot; "
                "absence is doubt, not evidence (HR-3)")
        host_val = host_flag(host.get(key))
        if entry is None:
            if host_val:
                findings.append(f"{noun} '{key}' is enabled on the host but not declared in the contract")
        elif entry[1] == DOCUMENTED_ONLY:
            documented.append(f"{noun} '{key}' (declared {entry[0]})")
        elif entry[1] == RUNNER_ENFORCED:
            continue  # juzgado en la pre-pasada runner-enforced
        elif host_val != entry[0]:
            findings.append(f"{noun} '{key}' is declared {entry[0]} but the host reports {host_val}")
        else:
            ok.append(f"{noun} '{key}' matches the host")

def compare(contract: dict, snaps: dict) -> tuple[list[str], list[str], list[str], list[str]]:
    ok: list[str] = []
    documented: list[str] = []
    findings: list[str] = []
    notes: list[str] = []
    caps = contract["host_capabilities"]
    repo, bp = snaps["repo"], snaps["branch-protection"]
    bp_unavailable = is_plan_403(bp)
    rs_unavailable = is_plan_403(snaps["rulesets"])
    seen = {"branch_protection": bp_unavailable, "required_checks": bp_unavailable,
            "rulesets": rs_unavailable}
    # #303: cada capacidad declarada se contrasta con la relectura en las
    # dos direcciones. El 403 de plan es evidencia de 'unavailable'; un
    # payload real es evidencia de 'available'; la contradicción es drift.
    for cap in CAPABILITIES:
        declared = caps[cap]
        noun = CAPABILITY_SNAPSHOT[cap]
        if seen[cap] and declared == "available":
            findings.append(f"capability '{cap}' is declared available but the readback recorded "
                            f"the plan 403 limit (snapshot '{noun}': {PLAN_403_MARKER}...)")
        elif not seen[cap] and declared == "unavailable":
            findings.append(f"capability '{cap}' is declared unavailable but the readback shows "
                            f"the capability (snapshot '{noun}')")
        else:
            notes.append(f"capability '{cap}' matches the readback ({declared})")
    # #303: tercera clase de HR-34. runner-enforced solo es valida en un
    # area cuya capacidad el host declara unavailable; la etiqueta del
    # runner viene de validate_contract (fallo cerrado sin ella).
    runner_entries: list[tuple[str, str, str]] = []
    for name, cls in contract["labels"].items():
        if cls == RUNNER_ENFORCED:
            findings.append(f"label '{name}' is declared runner-enforced but labels are applicable "
                            f"on every plan: declare host-enforced or documented-only")
    for name, cls in contract["required_checks"].items():
        if cls == RUNNER_ENFORCED:
            runner_entries.append(("required check", name, "required_checks"))
    for key, (_, cls) in contract["merge_methods"].items():
        if cls == RUNNER_ENFORCED:
            findings.append(f"merge method '{key}' is declared runner-enforced but repository settings "
                            f"are applicable on every plan: declare host-enforced or documented-only")
    for key, (_, cls) in contract["protection"].items():
        if cls == RUNNER_ENFORCED:
            runner_entries.append(("protection flag", key, "branch_protection"))
    for name, _, cls in contract["rulesets"]:
        if cls == RUNNER_ENFORCED:
            runner_entries.append(("ruleset", name, "rulesets"))
    for noun, name, cap in runner_entries:
        if caps[cap] == "available":
            findings.append(f"{noun} '{name}' is declared runner-enforced but capability '{cap}' "
                            f"is available: the host can enforce it (host-enforced)")
        else:
            notes.append(f"runner-enforced {noun} '{name}' applied by the workflow on runner "
                         f"'{contract['runner_label']}'")
    host_labels = {e["name"] for e in snaps["labels"]
                   if isinstance(e, dict) and isinstance(e.get("name"), str)}
    for name, cls in contract["labels"].items():
        if cls == DOCUMENTED_ONLY:
            documented.append(f"label '{name}'")
        elif cls == RUNNER_ENFORCED:
            continue  # juzgado en la pre-pasada runner-enforced
        elif name not in host_labels:
            findings.append(f"label '{name}' is declared host-enforced but is absent from the host")
        else:
            ok.append(f"label '{name}' matches the host")
    rsc = bp.get("required_status_checks") if not bp_unavailable and isinstance(bp.get("required_status_checks"), dict) else {}
    host_contexts = {c for c in (rsc.get("contexts") or []) if isinstance(c, str)}
    host_contexts |= {c["context"] for c in (rsc.get("checks") or []) if isinstance(c, dict) and isinstance(c.get("context"), str)}
    declared_checks = contract["required_checks"]
    if bp_unavailable:
        # La relectura registró el 403 de plan: el host no puede exigir
        # checks ni aplicar protección. Cada entrada host-enforced del
        # área es contradicción del contrato (drift con nombre).
        for name in sorted(declared_checks):
            if declared_checks[name] == HOST_ENFORCED:
                findings.append(f"required check '{name}' is declared host-enforced but the readback "
                                f"recorded the plan 403 limit for 'required_checks': the host cannot require it")
            elif declared_checks[name] == RUNNER_ENFORCED:
                continue  # juzgado en la pre-pasada runner-enforced
            else:
                documented.append(f"required check '{name}'")
    else:
        for name, cls in declared_checks.items():
            if cls == DOCUMENTED_ONLY:
                documented.append(f"required check '{name}'")
            elif cls == RUNNER_ENFORCED:
                continue  # juzgado en la pre-pasada runner-enforced
            elif name not in host_contexts:
                findings.append(f"required check '{name}' is declared host-enforced but the host does not require it")
            else:
                ok.append(f"required check '{name}' matches the host")
        for name in sorted(host_contexts - set(declared_checks)):
            findings.append(f"required check '{name}' is required on the host but not declared in the contract")
    _flags_drift(contract["merge_methods"], repo, MERGE_METHOD_KEYS, "merge method", ok, documented, findings)
    if bp_unavailable:
        for key in sorted(PROTECTION_KEYS):
            entry = contract["protection"].get(key)
            if entry is None:
                continue
            if entry[1] == HOST_ENFORCED:
                findings.append(f"protection flag '{key}' is declared host-enforced but the readback "
                                f"recorded the plan 403 limit for 'branch_protection': the host cannot enforce it")
            elif entry[1] == RUNNER_ENFORCED:
                continue  # juzgado en la pre-pasada runner-enforced
            else:
                documented.append(f"protection flag '{key}' (declared {entry[0]})")
    else:
        _flags_drift(contract["protection"], bp, PROTECTION_KEYS, "protection flag", ok, documented, findings)
    host_rs = {e["name"]: e.get("enforcement") for e in snaps["rulesets"]
               if isinstance(e, dict) and isinstance(e.get("name"), str)}
    if rs_unavailable:
        for name, _enforcement, cls in contract["rulesets"]:
            if cls == HOST_ENFORCED:
                findings.append(f"ruleset '{name}' is declared host-enforced but the readback recorded "
                                f"the plan 403 limit for 'rulesets': the host cannot apply it")
            elif cls == RUNNER_ENFORCED:
                continue  # juzgado en la pre-pasada runner-enforced
            else:
                documented.append(f"ruleset '{name}'")
        return ok, documented, findings, notes
    for name, enforcement, cls in contract["rulesets"]:
        if cls == DOCUMENTED_ONLY:
            documented.append(f"ruleset '{name}'")
        elif cls == RUNNER_ENFORCED:
            continue  # juzgado en la pre-pasada runner-enforced
        elif name not in host_rs:
            findings.append(f"ruleset '{name}' is declared host-enforced but is absent from the host")
        elif host_rs[name] != enforcement:
            findings.append(f"ruleset '{name}' is declared with enforcement '{enforcement}' "
                            f"but the host reports '{host_rs[name]}'")
        else:
            ok.append(f"ruleset '{name}' matches the host")
    # Bidireccional: un ruleset del host que el contrato no declara
    # host-enforced (porque no esta, o porque lo clasifico documented-only)
    # es drift en cualquier modo distinto de 'disabled': 'active' bloquea
    # merges y 'evaluate' registra evaluaciones y suele preceder a la
    # activacion (gobierno no documentado, HR-34).
    declared_host_enforced_rs = {name for name, _, cls in contract["rulesets"] if cls == HOST_ENFORCED}
    for name in sorted(host_rs):
        mode = host_rs[name]
        if mode == "disabled" or name in declared_host_enforced_rs:
            continue
        if mode == "active":
            findings.append(f"ruleset '{name}' is active on the host but not declared host-enforced in the contract")
        elif mode == "evaluate":
            findings.append(f"ruleset '{name}' is in evaluate mode on the host but not declared host-enforced in the contract")
        else:
            findings.append(f"ruleset '{name}' on the host has no known enforcement mode but is not declared host-enforced in the contract")
    return ok, documented, findings, notes


def load_label_names(path: str) -> set[str]:
    """Instantánea de etiquetas de la fase 0: lista JSON de nombres (#955).

    Los nombres se comparan enteros: uno puede llevar espacios, y partirlo
    inventaría etiquetas que el host no tiene.
    """
    data = load_json(path, "labels-names snapshot")
    if not isinstance(data, list) or not all(isinstance(x, str) and x for x in data):
        raise ContractError(  # noqa: TRY003
            f"labels-names snapshot must be a list of non-empty label names: {path}")
    return set(data)


def host_label_names(snaps: dict) -> set[str]:
    """Nombres que muestra el readback del host."""
    return {e["name"] for e in snaps["labels"]
            if isinstance(e, dict) and isinstance(e.get("name"), str)}


def compare_label_drift(contract: dict, snaps: dict, names_path: str,
                        names: set[str]) -> tuple[list[str], list[str], list[str]]:
    """#955: host contra la instantánea de la fase 0 y contra el contrato.

    Devuelve ``(findings, ok, notes)`` y no toca el veredicto: el modo decide
    si sus hallazgos son aviso o fallo, para que la propagación no ponga a
    ningún consumer en rojo de golpe (HR-21).
    """
    findings: list[str] = []
    ok: list[str] = []
    notes: list[str] = []
    host = host_label_names(snaps)
    declared = set(contract["labels"])
    for name in sorted(names - host):
        findings.append(f"label '{name}' is in snapshot '{names_path}' "
                        "but absent from the host readback")
    for name in sorted(host - names):
        findings.append(f"label '{name}' is in the host readback "
                        f"but absent from snapshot '{names_path}'")
    for name in sorted(host & names):
        ok.append(f"label '{name}' matches the phase-0 label snapshot")
    # La dirección inversa de las etiquetas: el host la tiene y el contrato no
    # la declara de ninguna clase. Declararla `documented-only` es la vía
    # documentada para las etiquetas que crea el host (AC10, opción 1).
    for name in sorted(host - declared):
        findings.append(f"label '{name}' is in the host readback "
                        "but not declared in the contract")
    notes.append(f"labels compared: {len(host)} in the readback, "
                 f"{len(names)} in the phase-0 snapshot, "
                 f"{len(declared)} declared in the contract")
    return findings, ok, notes


def read_label_drift(contract: dict, snaps: dict, names_path: str | None
                     ) -> tuple[list[str], list[str], list[str]]:
    """Compara las etiquetas si el gate recibió la instantánea de la fase 0."""
    if not names_path:
        return [], [], []
    findings, ok, notes = compare_label_drift(contract, snaps, names_path,
                                              load_label_names(names_path))
    return findings, ok, notes


def report_label_drift(label_findings: list[str], mode: str) -> list[str]:
    """Imprime la deriva de etiquetas y devuelve los hallazgos que cuentan.

    En `strict` van al informe como DRIFT y salen 1. En `advisory` van a
    stderr y no tocan el veredicto: la propagación no pone a ningún consumer en
    rojo de golpe (#955, misma secuencia que HR-21). La duda no pasa por aquí:
    sigue fallando cerrada en los dos modos.
    """
    if not label_findings:
        return []
    stream = sys.stdout if mode == "strict" else sys.stderr
    prefix = "DRIFT  " if mode == "strict" else "label-drift warning  "
    print(_cita(f"  label drift ({mode}): {len(label_findings)} finding(s)"), file=stream)
    for line in label_findings:
        print(_cita(f"  {prefix}{line}"), file=stream)
    return label_findings if mode == "strict" else []

def _pin_output_encoding() -> None:
    """Pin stdout/stderr to UTF-8: la salida no debe depender del locale."""
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")


def main() -> int:
    _pin_output_encoding()
    parser = argparse.ArgumentParser(
        description="Read-only drift check: declared host contract vs JSON snapshots of the host API (HR-34).")
    parser.add_argument("--contract", required=True)
    parser.add_argument("--snapshot", action="append", default=[], metavar="KIND=PATH")
    parser.add_argument("--labels-names", metavar="PATH",
                        help="instantánea de etiquetas de la fase 0: lista JSON de "
                             "nombres. Con ella el gate compara el readback con esa "
                             "instantánea y con el contrato, en las dos direcciones (#955)")
    parser.add_argument("--label-drift-mode", choices=("advisory", "strict"), default="advisory",
                        help="advisory (por defecto, #955): los hallazgos de etiqueta van a "
                             "stderr y el veredicto no cambia. strict: son DRIFT y salen 1. "
                             "La duda sigue fallando cerrada en los dos modos")
    args = parser.parse_args()
    try:
        contract = validate_contract(load_json(args.contract, "contract"))
        snaps = load_snapshots(args.snapshot)
        ok, documented, findings, notes = compare(contract, snaps)
        label_findings, label_ok, label_notes = read_label_drift(
            contract, snaps, args.labels_names)
        ok = ok + label_ok
        notes = notes + label_notes
    except ContractError as exc:
        print(_cita(f"fail-closed: {exc}"), file=sys.stderr)
        return 2
    if not ok and not findings:
        # HR-18 (liveness de la medición): un sujeto vacío o una medición
        # degenerada no es un PASS. Si el contrato no declara nada que el
        # host verifique y el host no muestra nada no declarado, el
        # readback no midió nada: falla cerrado.
        print(_cita("fail-closed: vacuous readback: the contract declares no host-enforced rule "
              "and the host snapshots enforce nothing; a degenerate measurement is not a pass (HR-18)"),
              file=sys.stderr)
        return 2
    print("HOST READBACK REPORT")  # sin-cita: informativo
    for line in notes:
        print(_cita(f"  {line}"))
    for line in ok:
        print(f"  ok  {line}")  # sin-cita: informativo
    print(f"documented-only rules (listed, not judged): {len(documented)}")  # sin-cita: informativo
    for line in documented:
        print(f"  documented-only  {line}")  # sin-cita: informativo
    for line in findings:
        print(_cita(f"  DRIFT  {line}"))
    # La deriva de etiquetas es la única que sale como aviso mientras los
    # consumers se alinean (#955, lectura de CADETE/BP/APAP). Los hallazgos que
    # ya existían antes de esta regla no se ablandan: siguen siendo DRIFT.
    findings = findings + report_label_drift(label_findings, args.label_drift_mode)
    print(_cita("VERDICT: FAIL") if findings else "VERDICT: PASS")
    return 1 if findings else 0

if __name__ == "__main__":
    sys.exit(main())
