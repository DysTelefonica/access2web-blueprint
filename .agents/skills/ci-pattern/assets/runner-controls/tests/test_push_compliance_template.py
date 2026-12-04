"""Plantilla del detective post-push (#1932, eslabón 3): on push, sin cron, runs-on configurable.

Lee el texto de la plantilla; no depende de un parser YAML. El cron no se añade: sin estado no hay forma de
auditar un push de varios commits (coord, 20261204T174030Z).
"""

import re
import unittest
from pathlib import Path

TEMPLATE = Path(__file__).resolve().parents[1] / "push-compliance.template.yml"


class PushComplianceTemplateTests(unittest.TestCase):
    def setUp(self) -> None:
        self.text = TEMPLATE.read_text(encoding="utf-8")

    def test_the_template_exists(self) -> None:
        self.assertTrue(TEMPLATE.is_file(), TEMPLATE)

    def test_it_triggers_only_on_push_to_main(self) -> None:
        self.assertIn("on:\n  push:", self.text)
        self.assertIn("branches: [main]", self.text)

    def test_it_has_no_schedule(self) -> None:
        # Un cron sin estado auditaría solo el último commit (coord, 20261204T174030Z). Se mira solo el YAML,
        # no los comentarios, que explican por qué no hay cron.
        code = [line for line in self.text.splitlines() if not line.lstrip().startswith("#")]
        self.assertNotIn("schedule:", "\n".join(code))
        self.assertNotIn("cron:", "\n".join(code))

    def test_runs_on_comes_from_the_configurable_variable(self) -> None:
        self.assertIn("runs-on: ${{ vars.CI_DETECTIVE_RUNNER || 'ubuntu-latest' }}", self.text)

    def test_no_plain_scalar_contains_a_colon_space(self) -> None:
        # #1932 (verificación de la PR 1941): `name: push a main: compliance` no es YAML válido sin comillas.
        # PyYAML no está fijado en testing/ci-tools.txt, así que la comprobación es textual: un valor sin comillas
        # no puede llevar ": " dentro.
        for number, line in enumerate(self.text.splitlines(), 1):
            if line.lstrip().startswith("#"):
                continue
            match = re.match(r"^\s*(?:- )?[\w-]+: (.*)$", line)
            if not match:
                continue
            value = match.group(1).strip()
            if value[:1] in ("'", '"', "[", "{", "|", ">", "$"):
                continue
            self.assertNotIn(": ", value, f"línea {number}: valor sin comillas con ': ': {line!r}")

    def test_the_detective_is_checked_out_from_the_commit_before_the_push(self) -> None:
        # #1932 (revisión): un push que modifique check_push_compliance.py no se juzga con su propia versión.
        self.assertIn("ref: ${{ github.event.before }}", self.text)
        self.assertIn("path: detective", self.text)

    def test_the_script_and_the_contract_come_from_that_copy(self) -> None:
        # #1932 (revisión): el contrato de la copia previa, para que un push no relaje su propio contrato.
        run = self.text.split("run: >-", 1)[1]
        self.assertIn("detective/.agents/skills/ci-pattern/assets/runner-controls/check_push_compliance.py", run)
        self.assertIn("--contract detective/.github/host-contract.json", run)
        # Ninguna ruta del detective sin el prefijo de la copia previa.
        self.assertNotIn(" .agents/skills", run.replace("detective/.agents/skills", ""))

    def test_it_audits_the_event_that_triggered_it(self) -> None:
        self.assertIn('--event "$GITHUB_EVENT_PATH"', self.text)
        self.assertIn("check_push_compliance.py", self.text)


if __name__ == "__main__":
    unittest.main()
