#!/usr/bin/env python3
# ci-pattern asset — runner binding (DysTelefonica/team-skills#303)
"""Binding ejecutable entre la declaracion runner-enforced y los workflows.

Una regla `runner-enforced` declarada en el contrato del host sin un
workflow que la aplique es autodeclaracion, no gate. Este asset verifica
el binding en el repo destino:

- cada AREA del contrato con alguna regla `runner-enforced` exige un job,
  en algun workflow del directorio, cuyo `runs-on` incluya la etiqueta
  `runner.label` y que invoque al asset que cubre el area — `labels` y
  `rulesets` -> `check_governed_merge.py`; `required_checks` ->
  `check_push_compliance.py` o `check_governed_merge.py`; `protection` ->
  `check_force_push_guard.py`;
- y los tres controles compensatorios (detective, merge gobernado, guard)
  deben estar cableados en jobs de esa etiqueta, porque un merge fuera del
  camino gobernado solo lo marca el detective.

Sin cablear: exit 1 nombrando el asset y la etiqueta. Entrada insalvable
(contrato malformado, `runner.label` ausente con reglas runner-enforced,
directorio de workflows inexistente, workflow sin `jobs:`): exit 2 (HR-3).
Solo stdlib, sin red; el escaneo es a nivel de job, no de fichero, para
no contar un asset ejecutado en un runner ajeno.
"""
import argparse
import json
import re
import sys
from pathlib import Path

from check_push_compliance import FailClosedError

# #1755: la HR y la ruta del gate; cada mensaje de error o hallazgo las cita.
GATE_HR = "HR-34"
GATE_RUTA = "assets/runner-controls/check_runner_binding.py"


def _cita(mensaje):
    """#1755: antepone la HR y la ruta del gate a un mensaje de error o hallazgo."""
    prefijo = f"[{GATE_HR} {GATE_RUTA}]"
    texto = str(mensaje)
    return texto if texto.startswith(prefijo) else f"{prefijo} {texto}"


class _RefusalError(FailClosedError):
    """Fail-closed refusal with a fixed message; raise sites pass data only."""

    template = ""

    def __init__(self, *details: object) -> None:
        super().__init__(self.template.format(*details))

class UnreadableInputError(_RefusalError):
    template = "unreadable {0} '{1}': {2}"


class InvalidJsonError(_RefusalError):
    template = "{0} '{1}' is not valid JSON: {2}"


class ContractRunnerMissingError(_RefusalError):
    template = "runner-enforced rules require contract key 'runner' with a non-empty 'label'"


class WorkflowNoJobsError(_RefusalError):
    template = "workflow '{0}' has no 'jobs:' section: malformed input"


class ContractNotObjectError(_RefusalError):
    template = "contract must be a JSON object"


class WorkflowsDirMissingError(_RefusalError):
    template = "workflows directory '{0}' does not exist"


DETECTIVE = "check_push_compliance.py"
MERGE = "check_governed_merge.py"
GUARD = "check_force_push_guard.py"
ALL_ASSETS = (DETECTIVE, MERGE, GUARD)
AREA_ASSETS = {"labels": {MERGE}, "rulesets": {MERGE},
               "required_checks": {DETECTIVE, MERGE}, "protection": {GUARD}}
JOB_KEY = re.compile(r"^  ([A-Za-z0-9_-]+):\s*$")
RUNS_ON = re.compile(r"^\s*runs-on:\s*(.+)$")


def load_json(path: str, what: str) -> object:
    try:
        return json.loads(Path(path).read_text(encoding="utf-8"))
    except OSError as exc:
        raise UnreadableInputError(what, path, exc) from exc
    except json.JSONDecodeError as exc:
        raise InvalidJsonError(what, path, exc) from exc


def declared_areas(contract: dict) -> tuple[dict, str | None]:
    """Areas con reglas runner-enforced y la etiqueta del runner."""
    sections = {"labels": [e.get("class") for e in contract.get("labels", []) if isinstance(e, dict)],
                "required_checks": [e.get("class") for e in contract.get("required_checks", []) if isinstance(e, dict)],
                "protection": [v.get("class") for v in contract.get("protection", {}).values()
                               if isinstance(v, dict)],
                "rulesets": [e.get("class") for e in contract.get("rulesets", []) if isinstance(e, dict)]}
    areas = {name for name, classes in sections.items() if "runner-enforced" in classes}
    runner = contract.get("runner", {})
    if not isinstance(runner, dict) or (areas and (
            not isinstance(runner.get("label"), str) or not runner["label"])):
        raise ContractRunnerMissingError()
    label = runner.get("label") if isinstance(runner.get("label"), str) else None
    return areas, label


def job_blocks(text: str, name: str) -> list[str]:
    """Bloques de job (indentacion 2) de la seccion `jobs:`."""
    if not re.search(r"^jobs:\s*$", text, re.M):
        raise WorkflowNoJobsError(name)
    blocks: list[str] = []
    current: str | None = None
    for line in text.splitlines():
        if re.match(r"^jobs:\s*$", line):
            continue
        if current is not None and line.strip() and not line.startswith("  "):
            blocks.append(current)
            current = None
        match = JOB_KEY.match(line)
        if match:
            if current is not None:
                blocks.append(current)
            current = line + "\n"
        elif current is not None:
            current += line + "\n"
    if current is not None:
        blocks.append(current)
    return blocks


def block_tokens(block: str) -> set[str]:
    """Tokens declarados en los `runs-on:` de un bloque de job."""
    tokens: set[str] = set()
    for line in block.splitlines():
        match = RUNS_ON.match(line)
        if match:
            tokens |= {t.strip().strip("\"'")
                       for t in re.split(r"[\s,\[\]]+", match.group(1)) if t.strip()}
    return tokens


def wired_files(wdir: Path, label: str, asset: str) -> list[Path]:
    """Workflows con al menos un job cuyo runs-on incluye `label` y cuyo
    bloque invoca `asset`. Unica fuente de la deteccion workflow→asset
    el documento operativo (#351) la reutiliza en el mismo
    proceso en vez de adivinar por nombre de fichero."""
    found: list[Path] = []
    for path in sorted(list(wdir.glob("*.yml")) + list(wdir.glob("*.yaml"))):
        text = path.read_text(encoding="utf-8")
        for block in job_blocks(text, path.name):
            if label in block_tokens(block) and asset in block:
                found.append(path)
                break
    return found


# #1819: sangrias de la forma del catalogo (como check_governed_merge): ``on:`` a columna 0,
# ``workflow_dispatch:`` a dos espacios, ``inputs:`` a cuatro.
_DISPATCH_INDENT = 2
_INPUTS_INDENT = 4
_REQUIRED_TRUE = re.compile(r"required\s*:\s*[\"']?true[\"']?\s*(#.*)?$")


def _dispatch_input_lines(text: str) -> list[tuple[int, str]]:
    """Lineas (sangria, texto) bajo ``on: workflow_dispatch: inputs:``."""
    out: list[tuple[int, str]] = []
    in_on = in_dispatch = in_inputs = False
    for line in text.splitlines():
        if not line.strip() or line.lstrip().startswith("#"):
            continue
        indent = len(line) - len(line.lstrip())
        stripped = line.strip()
        if indent == 0:
            in_on = re.match(r"on\s*:", line) is not None
            in_dispatch = in_inputs = False
        elif in_on and indent == _DISPATCH_INDENT:
            in_dispatch, in_inputs = stripped.startswith("workflow_dispatch"), False
        elif in_on and in_dispatch and indent == _INPUTS_INDENT:
            in_inputs = stripped.startswith("inputs:")
        elif in_on and in_dispatch and in_inputs:
            out.append((indent, stripped))
    return out


def required_dispatch_inputs(text: str) -> set[str]:
    """#1819: claves de ``workflow_dispatch: inputs:`` marcadas ``required: true``.

    Misma forma de indentacion que ``check_governed_merge.dispatch_input_keys``: cada
    clave a la indentacion de la primera y su ``required: true`` a la de la clave + 2.
    Solo ``re``/texto; lo que no entiende no cuenta como obligatorio.
    """
    found: set[str] = set()
    lines = _dispatch_input_lines(text)
    if not lines:
        return found
    key_indent = lines[0][0]
    current: str | None = None
    for indent, stripped in lines:
        if indent == key_indent and stripped.endswith(":"):
            current = stripped[:-1].strip("\"'")
        elif current and indent == key_indent + 2 and _REQUIRED_TRUE.match(stripped):
            found.add(current)
    return found


def wired_assets(wdir: Path, label: str) -> set[str]:
    """Assets invocados por jobs cuyo runs-on incluye la etiqueta."""
    return {asset for asset in ALL_ASSETS if wired_files(wdir, label, asset)}


def _pin_output_encoding() -> None:
    """Pin stdout/stderr to UTF-8: la salida no debe depender del locale."""
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")


def unbound_findings(areas: dict, wired: set[str], label: str) -> list[str]:
    """Areas declared runner-enforced and compensating assets without a wired workflow."""
    findings = []
    for area in sorted(areas):
        coverage = AREA_ASSETS[area]
        if not (coverage & wired):
            findings.append(f"area '{area}' is declared runner-enforced but no workflow on runner "
                            f"'{label}' invokes any of {sorted(coverage)}")
    for asset in ALL_ASSETS:
        if asset not in wired:
            findings.append(f"compensating asset '{asset}' is not wired in any workflow "
                            f"on runner '{label}'")
    return findings


def print_report(areas: dict, wired: set[str], label: str) -> None:
    print("RUNNER BINDING REPORT")  # sin-cita: informativo
    for area in sorted(areas):
        print(f"  ok  area '{area}' enforced by {sorted(AREA_ASSETS[area] & wired)} on '{label}'")  # sin-cita: informativo
    for asset in ALL_ASSETS:
        print(f"  ok  compensating asset {asset} wired on '{label}'")  # sin-cita: informativo
    print(f"BINDING OK: runner-enforced declarations match the workflows on '{label}'")  # sin-cita: informativo


def run(args: argparse.Namespace) -> int:
    contract = load_json(args.contract, "contract")
    if not isinstance(contract, dict):
        raise ContractNotObjectError()
    areas, label = declared_areas(contract)
    wdir = Path(args.workflows)
    if not wdir.is_dir():
        raise WorkflowsDirMissingError(wdir)
    if not label:
        print("SKIP: no runner-enforced rules declared; nothing to bind")  # sin-cita: informativo
        return 0
    wired = wired_assets(wdir, label)
    findings = unbound_findings(areas, wired, label)
    if findings:
        for finding in findings:
            print(_cita(f"  UNBOUND  {finding}"))
        print(_cita(f"FAIL: {len(findings)} unbound runner-enforced declaration(s)"))
        return 1
    print_report(areas, wired, label)
    return 0


def main() -> int:
    _pin_output_encoding()
    parser = argparse.ArgumentParser(description="runner-enforced declaration vs workflow wiring")
    parser.add_argument("--contract", required=True)
    parser.add_argument("--workflows", required=True, help="consumer .github/workflows directory")
    args = parser.parse_args()
    try:
        return run(args)
    except FailClosedError as exc:
        print(_cita(f"fail-closed: {exc}"), file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
