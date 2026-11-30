"""#1755 (paso a): contrato gate -> HR -> ruta con ratchet de solo reducir.

Cada gate distribuido (`assets/<carpeta>/check_*.py`) cita una HR que existe en
SKILL.md, y su ruta aparece en el bloque de esa HR. Los incumplimientos de hoy
están en `baseline.json`: uno nuevo falla, y uno corregido también falla hasta
quitarlo del baseline, así el baseline solo se reduce.
"""

import importlib.util
import json
import tempfile
import unittest
from pathlib import Path

SKILL_ROOT = Path(__file__).resolve().parents[3]
MODULE_PATH = SKILL_ROOT / "assets" / "gate-hr-contract" / "gate_hr_contract.py"
BASELINE_PATH = SKILL_ROOT / "assets" / "gate-hr-contract" / "baseline.json"


def _load():
    spec = importlib.util.spec_from_file_location("gate_hr_contract", MODULE_PATH)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


CONTRACT = _load()

SKILL_MD = "# skill\n\n## Reglas\n\n- **HR-1 — Regla.** El gate `assets/x/check_x.py` la aplica.\n"


def _skill(root, gate_source, skill_md=SKILL_MD):
    root = Path(root)
    (root / "SKILL.md").write_text(skill_md, encoding="utf-8")
    gate = root / "assets" / "x" / "check_x.py"
    gate.parent.mkdir(parents=True, exist_ok=True)
    gate.write_text(gate_source, encoding="utf-8")
    return root


class GateHrContractTests(unittest.TestCase):
    def test_gate_citing_a_nonexistent_hr_is_flagged(self):
        # Gate sintético: cita HR-999, que no existe en SKILL.md.
        with tempfile.TemporaryDirectory() as tmp:
            root = _skill(tmp, "# cumple HR-999\n")
            self.assertIn("assets/x/check_x.py|hr-inexistente:HR-999",
                          CONTRACT.violations(root))

    def test_gate_citing_an_existing_hr_with_its_route_is_clean(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = _skill(tmp, "# cumple HR-1\n")
            self.assertEqual(CONTRACT.violations(root), set())

    def test_gate_without_any_hr_is_flagged(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = _skill(tmp, "x = 1\n")
            self.assertIn("assets/x/check_x.py|sin-hr", CONTRACT.violations(root))

    def test_hr_entry_that_does_not_cite_the_route_is_flagged(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = _skill(tmp, "# cumple HR-1\n",
                          skill_md="- **HR-1 — Regla.** Sin ruta del gate.\n")
            self.assertIn("assets/x/check_x.py|ruta-no-citada",
                          CONTRACT.violations(root))

    def test_new_violation_fails_against_the_baseline(self):
        key = "assets/x/check_x.py|hr-inexistente:HR-999"
        self.assertEqual(CONTRACT.new_violations({key}, set()), {key})
        self.assertEqual(CONTRACT.new_violations({key}, {key}), set())

    def test_fixed_violation_must_leave_the_baseline(self):
        key = "assets/x/check_x.py|sin-hr"
        self.assertEqual(CONTRACT.stale_violations(set(), {key}), {key})
        self.assertEqual(CONTRACT.stale_violations({key}, {key}), set())

    def test_real_tree_matches_the_baseline_exactly(self):
        baseline = set(json.loads(BASELINE_PATH.read_text(encoding="utf-8")))
        current = CONTRACT.violations(SKILL_ROOT)
        self.assertEqual(sorted(CONTRACT.new_violations(current, baseline)), [],
                         "incumplimiento nuevo: corrígelo, no lo añadas al baseline")
        self.assertEqual(sorted(CONTRACT.stale_violations(current, baseline)), [],
                         "incumplimiento corregido: quítalo de baseline.json")


if __name__ == "__main__":
    unittest.main()
