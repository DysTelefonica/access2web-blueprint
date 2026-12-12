"""#1755: contrato gate -> HR -> ruta -> mensajes con ratchet de solo reducir.

Cada gate distribuido (`assets/<carpeta>/check_*.py`) declara una HR que existe
en SKILL.md (`GATE_HR`), la entrada de esa HR cita su ruta, y todo mensaje de
error o hallazgo que emite cita la HR y la ruta (`_cita`). Los incumplimientos
de hoy estaban en `baseline.json` y ya no queda ninguno: uno nuevo falla, y
uno corregido también falla hasta quitarlo del baseline, así el baseline solo
se reduce.
"""

import importlib.util
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

SKILL_ROOT = Path(__file__).resolve().parents[3]
MODULE_PATH = SKILL_ROOT / "assets" / "gate-hr-contract" / "gate_hr_contract.py"
BASELINE_PATH = SKILL_ROOT / "assets" / "gate-hr-contract" / "baseline.json"


def _load(name, path):
    spec = importlib.util.spec_from_file_location(name, path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


CONTRACT = _load("gate_hr_contract", MODULE_PATH)

GATE = "assets/x/check_x.py"
SKILL_MD = f"# skill\n\n## Reglas\n\n- **HR-1 \u2014 Regla.** El gate `{GATE}` la aplica.\n"


def _gate_source(hr="HR-1", ruta=GATE, cita=None, body=None, library=False):
    """Un gate sintético que cumple el contrato; los argumentos lo estropean."""
    cita = CONTRACT.CITA_SOURCE if cita is None else cita
    head = f'GATE_HR = "{hr}"\nGATE_RUTA = "{ruta}"\n\n\n' + cita
    if library:
        return head + "\n\n" + (body or "def check(repo):\n    return []\n")
    return head + "\n\n" + (body or 'def MAIN():\n    PRINT(_cita("FAIL: x"))\n    return 1\n')


def _real(source):
    """Las fuentes sintéticas escriben `PRINT(` y `MAIN(` para que este fichero no parezca un gate que imprime."""
    return source.replace("PRINT(", "pr" + "int(").replace("MAIN(", "ma" + "in(")


def _skill(root, gate_source, skill_md=SKILL_MD):
    root = Path(root)
    (root / "SKILL.md").write_text(skill_md, encoding="utf-8")
    gate = root / GATE
    gate.parent.mkdir(parents=True, exist_ok=True)
    gate.write_text(_real(gate_source), encoding="utf-8")
    return root


def _violations(gate_source, skill_md=SKILL_MD):
    with tempfile.TemporaryDirectory() as tmp:
        return CONTRACT.violations(_skill(tmp, gate_source, skill_md))


class GateHrContractTests(unittest.TestCase):
    def test_a_gate_that_meets_the_contract_is_clean(self):
        self.assertEqual(_violations(_gate_source()), set())

    def test_gate_without_a_declared_hr_is_flagged(self):
        source = _gate_source().replace('GATE_HR = "HR-1"\n', "")
        self.assertIn(f"{GATE}|sin-hr", _violations(source))

    def test_gate_that_only_mentions_an_hr_in_a_comment_does_not_declare_it(self):
        source = _gate_source().replace('GATE_HR = "HR-1"', "# cumple HR-1")
        self.assertIn(f"{GATE}|sin-hr", _violations(source))

    def test_gate_declaring_two_hrs_is_flagged(self):
        source = _gate_source().replace('GATE_HR = "HR-1"', 'GATE_HR = "HR-1"\nGATE_HR = "HR-2"')
        self.assertIn(f"{GATE}|sin-hr", _violations(source))

    def test_gate_declaring_a_nonexistent_hr_is_flagged(self):
        self.assertIn(f"{GATE}|hr-inexistente:HR-999", _violations(_gate_source(hr="HR-999")))

    def test_gate_citing_a_nonexistent_hr_in_its_code_is_flagged(self):
        source = _gate_source() + "# cumple HR-999\n"
        self.assertIn(f"{GATE}|hr-inexistente:HR-999", _violations(source))

    def test_declared_hr_entry_that_does_not_cite_the_route_is_flagged(self):
        skill_md = (SKILL_MD
                    + "- **HR-2 \u2014 Otra.** Sin la ruta del gate.\n")
        self.assertIn(f"{GATE}|ruta-no-citada",
                      _violations(_gate_source(hr="HR-2"), skill_md))

    def test_route_cited_by_another_hr_does_not_satisfy_the_declared_one(self):
        skill_md = f"- **HR-1 \u2014 Regla.** Sin ruta.\n- **HR-2 \u2014 Otra.** Cita `{GATE}`.\n"
        self.assertIn(f"{GATE}|ruta-no-citada", _violations(_gate_source(), skill_md))

    def test_declared_route_must_be_the_real_one(self):
        self.assertIn(f"{GATE}|ruta-declarada-distinta",
                      _violations(_gate_source(ruta="assets/y/check_y.py")))

    def test_altered_or_missing_cita_helper_is_flagged(self):
        altered = CONTRACT.CITA_SOURCE.replace('else f"{prefijo} {texto}"', "else texto")
        self.assertIn(f"{GATE}|cita-distinta", _violations(_gate_source(cita=altered)))
        self.assertIn(f"{GATE}|cita-distinta", _violations(_gate_source(cita="")))

    def test_bare_print_is_flagged_with_its_line(self):
        source = _gate_source(body="def MAIN():\n    PRINT(\"FAIL: sin cita\")\n    return 1\n")
        lines = _real(source).splitlines()
        line = next(i for i, text in enumerate(lines, 1) if "sin cita" in text)
        self.assertIn(f"{GATE}|salida-sin-cita:L{line}", _violations(source))

    def test_print_marked_sin_cita_with_a_reason_is_clean(self):
        body = 'def MAIN():\n    PRINT("OK")  # sin-cita: informativo\n    return 0\n'
        self.assertEqual(_violations(_gate_source(body=body)), set())

    def test_print_marked_sin_cita_without_a_reason_is_flagged(self):
        body = 'def MAIN():\n    PRINT("OK")  # sin-cita:\n    return 0\n'
        self.assertTrue(any("|salida-sin-cita:" in v for v in _violations(_gate_source(body=body))))

    def test_print_citing_inside_a_github_annotation_is_clean(self):
        body = 'def MAIN():\n    PRINT(f"::error::{_cita(\'x\')}")\n    return 1\n'
        self.assertEqual(_violations(_gate_source(body=body)), set())

    def test_library_gate_must_decorate_its_check(self):
        bare = _gate_source(library=True)
        self.assertIn(f"{GATE}|hallazgos-sin-cita", _violations(bare))
        decorated = _gate_source(library=True, body="@_cita_hallazgos\ndef check(repo):\n    return []\n")
        self.assertEqual(_violations(decorated), set())

    def test_new_violation_fails_against_the_baseline(self):
        key = f"{GATE}|hr-inexistente:HR-999"
        self.assertEqual(CONTRACT.new_violations({key}, set()), {key})
        self.assertEqual(CONTRACT.new_violations({key}, {key}), set())

    def test_fixed_violation_must_leave_the_baseline(self):
        key = f"{GATE}|sin-hr"
        self.assertEqual(CONTRACT.stale_violations(set(), {key}), {key})
        self.assertEqual(CONTRACT.stale_violations({key}, {key}), set())

    def test_real_tree_matches_the_baseline_exactly(self):
        baseline = set(json.loads(BASELINE_PATH.read_text(encoding="utf-8")))
        current = CONTRACT.violations(SKILL_ROOT)
        self.assertEqual(sorted(CONTRACT.new_violations(current, baseline)), [],
                         "incumplimiento nuevo: corrígelo, no lo añadas al baseline")
        self.assertEqual(sorted(CONTRACT.stale_violations(current, baseline)), [],
                         "incumplimiento corregido: quítalo de baseline.json")

    def test_baseline_is_empty_and_every_gate_is_covered(self):
        # #1755: el ratchet llegó a cero; nada se añade al baseline.
        self.assertEqual(json.loads(BASELINE_PATH.read_text(encoding="utf-8")), [])
        self.assertEqual(len(list(SKILL_ROOT.glob(CONTRACT.GATE_GLOB))), 43)


class GateMessagesCiteTheirHrTests(unittest.TestCase):
    """Los mensajes reales de un gate llevan la HR y la ruta (criterio 4 de #1755)."""

    def test_cli_gate_error_cites_hr_and_route(self):
        gate = SKILL_ROOT / "assets" / "branch-name" / "check_branch_name.py"
        done = subprocess.run([sys.executable, str(gate), ""], capture_output=True,
                              text=True, encoding="utf-8", check=False)
        self.assertEqual(done.returncode, 2)
        self.assertTrue(
            done.stderr.startswith("[HR-1 assets/branch-name/check_branch_name.py] branch-name:"),
            done.stderr)

    def test_library_gate_findings_cite_hr_and_route(self):
        module = _load("check_docs_decisions",
                       SKILL_ROOT / "assets" / "docs-decisions" / "check_docs_decisions.py")
        with tempfile.TemporaryDirectory() as tmp:
            findings = module.check(tmp, {})
        self.assertEqual(len(findings), 1)
        self.assertTrue(
            findings[0].startswith("[HR-67 assets/docs-decisions/check_docs_decisions.py] HR-67:"),
            findings)

    def test_cita_is_idempotent(self):
        module = _load("check_docs_decisions",
                       SKILL_ROOT / "assets" / "docs-decisions" / "check_docs_decisions.py")
        once = module._cita("fallo")
        self.assertEqual(module._cita(once), once)


if __name__ == "__main__":
    unittest.main()
