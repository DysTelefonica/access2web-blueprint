#!/usr/bin/env python3
# ci-pattern asset tests — un job obligatorio nuevo con sus skips no relaja nada
# (DysTelefonica/team-skills#1833, fricción equivalente: ardelperal/APAP_WEB#5379)
"""Un job obligatorio NUEVO con sus skips aceptados no es una relajación.

La regla de relajación de `accepted_skips` contaba como relajación cualquier skip
aceptado que la pull request añadía a un evento, incluso cuando ese job no estaba
en `required_jobs` de la base: en la base ese job no era obligatorio, así que su skip
no quitaba ninguna garantía y no había nada que relajar. La pull request que vuelve
obligatorio un job nuevo con sus skips tenía que aportar un campo `relaxation` que no
exigía nadie (APAP_WEB#5369, el gate del esquema de migraciones).

Estos tests fijan el comportamiento por la interfaz pública del agregador (el que el
job `required` ejecuta), con políticas base y candidata sintéticas:

1. añadir un job a `required_jobs` y aceptarle skips en otros eventos: verde, sin
   campo `relaxation` nuevo;
2. quitar un job de `required_jobs`: rojo;
3. añadir un skip aceptado a un job que ya estaba en `required_jobs`: rojo.

Stdlib only; the gate runs as a subprocess.
"""

from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ASSET = Path(__file__).resolve().parent.parent
SCRIPT = ASSET / "check_required_jobs.py"


def _policy(required_jobs: list[str], skips_by_event: dict[str, list[str]]) -> dict:
    """Una política de jobs requeridos, con los saltos aceptados de cada evento."""
    return {
        "required_jobs": required_jobs,
        "events": {
            event: {"accepted_skips": sorted(skips)}
            for event, skips in skips_by_event.items()
        },
    }


def base_policy() -> dict:
    """La política de la base: los jobs que ya son obligatorios, con sus saltos de siempre.

    Un skip aceptado tiene que ser de un job obligatorio: el agregador rechaza antes la
    política si no (falla cerrado), así que una base coherente es lo que deja medir la
    relajación.
    """
    return _policy(
        ["pr-gate", "lint", "build", "security", "e2e"],
        {
            "pull_request": ["build", "security"],
            "push": ["build", "e2e"],
            "schedule": [],
            "workflow_dispatch": [],
        },
    )


def run_gate(candidate: dict, base: dict, event: str = "pull_request") -> subprocess.CompletedProcess:
    """Ejecuta el agregador con la política nueva y la de la base, por su interfaz pública."""
    with tempfile.TemporaryDirectory() as tmp:
        base_path = Path(tmp) / "base.json"
        candidate_path = Path(tmp) / "head.json"
        base_path.write_text(json.dumps(base), encoding="utf-8")
        candidate_path.write_text(json.dumps(candidate), encoding="utf-8")
        needs = {job: {"result": "success", "outputs": {}} for job in candidate["required_jobs"]}
        return subprocess.run(
            [sys.executable, str(SCRIPT),
             "--policy", str(candidate_path),
             "--base-policy", str(base_path),
             "--event", event],
            input=json.dumps(needs), capture_output=True, text=True, check=False,
        )


class NewRequiredJobWithItsSkipsTests(unittest.TestCase):
    """El caso que #1833 arregla: un job que la propia PR vuelve obligatorio."""

    def test_a_new_required_job_with_its_skips_is_not_a_relaxation(self) -> None:
        """Un job nuevo que la PR hace obligatorio no es una relajación.

        En la base ese job no estaba en `required_jobs`, así que sus skips en otros
        eventos no quitan ninguna garantía: no hay nada que relajar. La guarda no debe
        pedir campo `relaxation` por esto.
        """
        candidate = _policy(
            ["pr-gate", "lint", "build", "security", "e2e", "migration-schema-gate"],
            {
                "pull_request": ["build", "security"],
                "push": ["build", "e2e", "migration-schema-gate"],
                "schedule": ["migration-schema-gate"],
                "workflow_dispatch": ["migration-schema-gate"],
            },
        )

        proc = run_gate(candidate, base_policy())

        self.assertEqual(proc.returncode, 0, proc.stdout + proc.stderr)
        self.assertIn("no relaxation detected", proc.stdout)

    def test_removing_a_required_job_is_still_a_relaxation(self) -> None:
        """Quitar un job de `required_jobs` relaja la garantía: sigue en rojo."""
        candidate = _policy(
            ["pr-gate", "lint", "build", "security"],
            {
                "pull_request": ["build", "security"],
                "push": ["build"],
                "schedule": [],
                "workflow_dispatch": [],
            },
        )

        proc = run_gate(candidate, base_policy())

        self.assertEqual(proc.returncode, 1, proc.stdout + proc.stderr)
        self.assertIn("job 'e2e' removed from required_jobs", proc.stdout)

    def test_adding_an_accepted_skip_to_an_already_required_job_is_still_a_relaxation(self) -> None:
        """Aceptar un salto de un job que ya era obligatorio sí relaja: sigue en rojo."""
        candidate = _policy(
            ["pr-gate", "lint", "build", "security", "e2e"],
            {
                "pull_request": ["build", "security", "lint"],
                "push": ["build", "e2e"],
            },
        )

        proc = run_gate(candidate, base_policy())

        self.assertEqual(proc.returncode, 1, proc.stdout + proc.stderr)
        self.assertIn("event 'pull_request': accepted skip 'lint' added", proc.stdout)


if __name__ == "__main__":
    unittest.main()
