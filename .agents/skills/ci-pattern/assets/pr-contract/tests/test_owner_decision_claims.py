#!/usr/bin/env python3
"""HR-94 (#1924): una afirmación de decisión del dueño lleva su enlace en la misma línea.

Un test por regla: T1 a T9 de la issue, más T10 (la cita con `>` cuenta) y T11
(variantes sin ñ y en inglés). El gate es bloqueante y no tiene caso especial de
Dependabot.
"""

import importlib.util
import tempfile
import unittest
from pathlib import Path

GATE = Path(__file__).resolve().parents[1] / "check_pr_contract.py"
spec = importlib.util.spec_from_file_location("check_pr_contract_owner", GATE)
MOD = importlib.util.module_from_spec(spec)
spec.loader.exec_module(MOD)

FRAGMENT = "personal/ardelperal/ci-pattern/changelog.d/1924-prueba.md"


class OwnerDecisionBodyTests(unittest.TestCase):
    def _judge(self, body):
        findings = []
        MOD.check_owner_decision_body({"body": body}, findings)
        return findings

    def test_t1_claim_without_link_is_blocked(self):
        self.assertTrue(self._judge("Riesgo residual aceptado por el dueño, 2026-12-04."))

    def test_t2_claim_with_github_url_passes(self):
        body = ("Aceptado por el dueño: https://github.com/DysTelefonica/team-skills/"
                "issues/1919#issuecomment-1")
        self.assertEqual(self._judge(body), [])

    def test_t3_claim_with_hash_number_passes(self):
        self.assertEqual(self._judge("Decidido por el dueño en #1924."), [])

    def test_t4_claim_with_coord_id_passes(self):
        self.assertEqual(self._judge("Decisión del dueño (coord 20261204T120554Z-19624)."), [])

    def test_t5_pending_owner_is_never_blocked(self):
        self.assertEqual(self._judge("Riesgo residual pendiente del dueño."), [])
        self.assertEqual(self._judge("Accepted risk: pending owner review."), [])

    def test_t8_html_comment_is_not_counted(self):
        body = "<!-- aceptado por el dueño -->\nSin afirmaciones.\n"
        self.assertEqual(self._judge(body), [])

    def test_t9_fenced_code_block_is_not_counted(self):
        body = "```\naceptado por el dueño\n```\nSin afirmaciones.\n"
        self.assertEqual(self._judge(body), [])

    def test_t10_quoted_claim_counts(self):
        self.assertTrue(self._judge("> aceptado por el dueño, 2026-12-04"))

    def test_t11_variants_without_tilde_and_in_english_count(self):
        self.assertTrue(self._judge("Riesgo aceptado por el dueno."))
        self.assertTrue(self._judge("Owner accepted this risk."))
        self.assertTrue(self._judge("Owner's decision: ship it."))

    def test_t12_common_spanish_forms_are_blocked_and_pass_with_a_link(self):
        # #1926: formas frecuentes que la primera versión no casaba.
        phrases = [
            "el dueño aprobó el cambio",
            "el dueño lo aceptó",
            "el dueño ya decidió",
            "el dueño ha aprobado el cambio",
            "lo aceptó el dueño",
            "aprobado (por el dueño)",
        ]
        for phrase in phrases:
            with self.subTest(phrase=phrase):
                self.assertTrue(self._judge(phrase), "debe bloquear sin enlace")
                self.assertEqual(self._judge(f"{phrase} (#1926)"), [], "con #N debe pasar")

    def test_t13_negated_claim_stays_blocked_and_is_rewritten_as_pending(self):
        self.assertTrue(self._judge("el dueño no ha decidido"))
        self.assertEqual(self._judge("el dueño no ha decidido: pendiente del dueño"), [])

    def test_message_names_the_rule_and_the_line(self):
        findings = self._judge("Primera línea.\naceptado por el dueño\n")
        self.assertEqual(len(findings), 1)
        self.assertIn("HR-94", findings[0])
        self.assertIn("línea 2", findings[0])


class OwnerDecisionFragmentTests(unittest.TestCase):
    def _judge(self, text, changed=(FRAGMENT,)):
        with tempfile.TemporaryDirectory() as tmp:
            repo = Path(tmp)
            target = repo / FRAGMENT
            target.parent.mkdir(parents=True)
            target.write_text(text, encoding="utf-8")
            findings = []
            MOD.check_owner_decision_fragments(repo, list(changed), findings)
            return findings

    def test_t6_claim_in_changed_fragment_without_link_is_blocked(self):
        findings = self._judge("**Riesgo**: aceptado por el dueño, 2026-12-04.\n")
        self.assertEqual(len(findings), 1)
        self.assertIn(FRAGMENT, findings[0])

    def test_fragment_with_link_passes(self):
        self.assertEqual(self._judge("aceptado por el dueño, ver #1919\n"), [])

    def test_t7_unchanged_fragment_is_not_measured(self):
        self.assertEqual(self._judge("aceptado por el dueño\n", changed=()), [])


if __name__ == "__main__":
    unittest.main()
