#!/usr/bin/env python3
# ci-pattern asset tests -- plantilla del workflow nocturno pre-release (DysTelefonica/team-skills#1627, slice 3)
"""``nightly-pipeline.template.yml``: contrato del workflow, leido solo con la stdlib.

No usa PyYAML (el catalogo no añade dependencias): separa los bloques de ``jobs:`` por
indentacion y compara las lineas exactas que importan. Comprueba que el gate necesita
exactamente los seis jobs requeridos y ejecuta el ``plan``, que el deploy solo corre con la
expresion exacta, y que el paso ``mig`` no escribe ningun valor (asi el gate retiene).
"""
import os
import re
import subprocess
import tempfile
import textwrap
import unittest
from pathlib import Path

ASSETS = Path(__file__).resolve().parents[1]
TEMPLATE = ASSETS / "nightly-pipeline.template.yml"
REQUIRED_JOBS = ["build", "e2e-full", "integration", "upgrade-path", "trivy", "security-deep"]
# #1724: el gate lee las salidas del job candidate (el sha de deploy), así que lo necesita además
# de los seis jobs requeridos, que siguen siendo los únicos que deciden el veredicto.
NEEDS_LINE = "needs: [candidate, " + ", ".join(REQUIRED_JOBS) + "]"
DEPLOY_IF = "if: ${{ inputs.dry_run != true && needs.gate.result == 'success' }}"


def job_blocks(text: str) -> dict:
    """Bloques ``  <job>:`` bajo ``jobs:``, cada uno como lista de lineas (sin indentar el bloque)."""
    lines = text.splitlines()
    start = lines.index("jobs:")
    blocks, current = {}, None
    for line in lines[start + 1:]:
        if line.startswith("  ") and not line.startswith("   ") and line.strip().endswith(":"):
            current = line.strip()[:-1]
            blocks[current] = []
        elif current is not None and line.strip():
            blocks[current].append(line)
    return blocks


def stripped(block: list) -> list:
    return [line.strip() for line in block]



def _job_block(text: str, job: str) -> str:
    """Texto de un job de nivel superior (desde `  job:` hasta el siguiente job)."""
    lines = text.splitlines()
    start = lines.index(f"  {job}:")
    end = next((i for i in range(start + 1, len(lines)) if re.match(r"^  [a-z][a-z-]*:$", lines[i])), len(lines))
    return "\n".join(lines[start:end])


class IncidentReadPermissionTests(unittest.TestCase):
    """#1932 (revisión de la PR 1941): el gate y el deploy leen issues por la API; sin `issues: read` falla."""

    def setUp(self) -> None:
        self.text = TEMPLATE.read_text(encoding="utf-8")

    def test_gate_and_deploy_can_read_issues(self) -> None:
        for job in ("gate", "deploy"):
            with self.subTest(job=job):
                self.assertIn("issues: read", _job_block(self.text, job))


class TemplateTest(unittest.TestCase):
    def setUp(self) -> None:
        self.text = TEMPLATE.read_text(encoding="utf-8")
        self.jobs = job_blocks(self.text)

    def test_reusable_and_dispatchable_with_a_dry_run_input(self) -> None:
        for trigger in ("schedule:", "workflow_dispatch:", "workflow_call:"):
            self.assertIn(trigger, self.text)
        self.assertEqual(self.text.count("dry_run:"), 2)
        self.assertEqual(self.text.count("type: boolean"), 2)

    def test_gate_needs_exactly_the_required_jobs_and_runs_the_plan(self) -> None:
        self.assertIn(NEEDS_LINE, stripped(self.jobs["gate"]))
        self.assertTrue(any("nightly_pipeline.py plan" in line for line in self.jobs["gate"]))

    def test_deploy_needs_the_gate_and_has_the_exact_condition(self) -> None:
        deploy = stripped(self.jobs["deploy"])
        # #1724 (bloqueo A): deploy necesita candidate para leer su sha, además del gate.
        self.assertIn("needs: [candidate, gate]", deploy)
        self.assertIn(DEPLOY_IF, deploy)

    def test_build_mig_step_writes_no_value(self) -> None:
        build = self.jobs["build"]
        starts = [i for i, line in enumerate(build) if line.strip() == "- id: mig"]
        self.assertEqual(len(starts), 1)
        step = []
        for line in build[starts[0] + 1:]:
            if line.strip().startswith("- "):
                break
            step.append(line)
        self.assertFalse(any("pending" in line for line in step), step)

    def test_every_placeholder_job_fails_closed(self) -> None:
        for job in REQUIRED_JOBS + ["deploy"]:
            with self.subTest(job=job):
                steps = [line.strip().removeprefix("- ") for line in self.jobs[job]]
                runs = [line for line in steps if line.startswith("run:")]
                self.assertTrue(any("PLACEHOLDER" in run and "exit 1" in run for run in runs), runs)


class CandidateJobTest(unittest.TestCase):
    """#1724: el sha de deploy lo elige el job candidate; build, pruebas y plan trabajan sobre ese sha."""

    def setUp(self) -> None:
        self.jobs = job_blocks(TEMPLATE.read_text(encoding="utf-8"))

    def test_candidate_job_picks_the_sha_and_writes_it_to_the_output(self) -> None:
        candidate = self.jobs["candidate"]
        self.assertTrue(any("nightly_pipeline.py candidate" in line for line in candidate), candidate)
        self.assertTrue(any("--github-output" in line and "GITHUB_OUTPUT" in line for line in candidate))
        self.assertIn("sha: ${{ steps.pick.outputs.sha }}", stripped(candidate))

    def test_required_jobs_run_on_the_candidate_sha(self) -> None:
        for job in REQUIRED_JOBS:
            with self.subTest(job=job):
                lines = stripped(self.jobs[job])
                self.assertIn("needs: candidate", lines)
                self.assertTrue(any(line == "ref: ${{ needs.candidate.outputs.sha }}" for line in lines),
                                lines)

    def test_candidate_exposes_the_deployed_revision_too(self) -> None:
        self.assertIn("deployed: ${{ steps.pick.outputs.deployed }}", stripped(self.jobs["candidate"]))

    def test_deploy_runs_on_the_candidate_sha(self) -> None:
        # #1724 (bloqueo A): el registro de deployment sale del sha candidato, no de github.sha.
        deploy = stripped(self.jobs["deploy"])
        self.assertTrue(any(line == "ref: ${{ needs.candidate.outputs.sha }}" for line in deploy), deploy)

    def test_gate_plans_the_candidate_sha(self) -> None:
        self.assertTrue(any("--candidate ${{ needs.candidate.outputs.sha }}" in line
                            for line in self.jobs["gate"]), self.jobs["gate"])


class DeploymentRecordTest(unittest.TestCase):
    """#1930: el deployment que cuenta para deployed_revision() lleva el sha del candidato."""

    def setUp(self) -> None:
        self.text = TEMPLATE.read_text(encoding="utf-8")
        self.deploy = job_blocks(self.text)["deploy"]

    def test_deploy_job_has_write_permission_for_deployments(self) -> None:
        self.assertIn("deployments: write", stripped(self.deploy))

    def test_a_step_creates_the_deployment_with_the_candidate_as_ref(self) -> None:
        # El job `environment:` registra github.sha (la punta). Este paso crea su propio deployment
        # con ref = candidato, despues del despliegue, y es el que deployed_revision() lee primero.
        body = "\n".join(line.strip() for line in self.deploy)
        self.assertIn("repos/${{ github.repository }}/deployments", body)
        self.assertIn('"ref": "${{ needs.candidate.outputs.sha }}"', body)
        self.assertIn('"environment": "production"', body)

    def test_the_record_is_marked_success_after_creation(self) -> None:
        body = "\n".join(line.strip() for line in self.deploy)
        self.assertIn("repos/${{ github.repository }}/deployments/", body)
        self.assertIn('"state": "success"', body)

    def test_the_record_step_comes_after_the_deploy_step(self) -> None:
        body = "\n".join(line.strip() for line in self.deploy)
        self.assertLess(body.index("PLACEHOLDER: deploy"), body.index("gh api --method POST"))

    def test_the_incident_check_runs_on_the_candidate_before_the_deploy_step(self) -> None:
        # #1932: comprobar incidentes P0 abiertos tras el checkout y antes del despliegue.
        body = "\n".join(line.strip() for line in self.deploy)
        self.assertIn("name: Comprobar incidentes P0 abiertos", body)
        step = body[body.index("name: Comprobar incidentes P0 abiertos"):]
        self.assertIn('open_incidents.py" check', step)
        self.assertIn('--sha "$CANDIDATE_SHA"', step)
        self.assertIn('--since "$DEPLOYED_SHA"', step)
        self.assertLess(body.index("uses: actions/checkout@v4"), body.index("name: Comprobar incidentes P0"))
        self.assertLess(body.index("name: Comprobar incidentes P0"), body.index("PLACEHOLDER: deploy"))

    def test_the_incident_check_step_passes_everything_by_env_without_a_contract_file(self) -> None:
        # #1933: ninguna expresion dentro del run; #1932: la etiqueta la resuelve el helper por la API.
        steps = "\n".join(line.strip() for line in self.deploy).split("\n- ")
        step = next(s for s in steps if "check --sha" in s)
        run = next(line for line in step.splitlines() if line.startswith("run:"))
        self.assertEqual(run.count("${{"), 0, run)
        self.assertIn("CANDIDATE_SHA: ${{ needs.candidate.outputs.sha }}", step)
        self.assertIn("DEPLOYED_SHA: ${{ needs.candidate.outputs.deployed }}", step)
        self.assertNotIn("--contract", run)

    def test_the_gate_plan_has_no_contract_option(self) -> None:
        gate = "\n".join(line.strip() for line in job_blocks(self.text)["gate"])
        self.assertNotIn("--contract", gate)


DEPLOYED_REF = ("${{ (needs.candidate.outputs.deployed != 'none' && needs.candidate.outputs.deployed != '') "
                "&& needs.candidate.outputs.deployed || needs.candidate.outputs.sha }}")
HELPER = "$HELPER_DIR/ci-pattern/assets/prerelease/open_incidents.py"


def pick_run(step: str) -> str:
    """El cuerpo del `run: |` de un step (texto sin la sangría del bloque)."""
    lines = step.splitlines()
    head = next(i for i, line in enumerate(lines) if line.strip() == "run: |")
    indent = len(lines[head]) - len(lines[head].lstrip())
    body = []
    for line in lines[head + 1:]:
        if line.strip() and len(line) - len(line.lstrip()) <= indent:
            break
        body.append(line)
    return textwrap.dedent("\n".join(body))


def _steps(block: list) -> list:
    """Pasos de un job: texto de cada `- ` de primer nivel de `steps:`."""
    text = "\n".join(block)
    body = text[text.index("    steps:\n") + len("    steps:\n"):]
    return [s for s in re.split(r"(?m)^      - ", body) if s.strip()]


class DeployedRevisionTest(unittest.TestCase):
    """#1942: el código que decide el bloqueo sale de la revisión desplegada, no del candidato."""

    def setUp(self) -> None:
        self.jobs = job_blocks(TEMPLATE.read_text(encoding="utf-8"))

    def test_gate_and_deploy_check_out_the_deployed_revision_in_its_own_path(self) -> None:
        for job in ("gate", "deploy"):
            with self.subTest(job=job):
                checkouts = [s for s in _steps(self.jobs[job]) if "path: deployed" in s]
                self.assertEqual(len(checkouts), 1, job)
                self.assertIn("uses: actions/checkout@v4", checkouts[0])
                self.assertIn(f"ref: {DEPLOYED_REF}", checkouts[0])

    def test_the_incident_steps_run_the_helper_from_the_deployed_copy_without_expressions(self) -> None:
        for job in ("gate", "deploy"):
            with self.subTest(job=job):
                found = [s for s in _steps(self.jobs[job]) if "check --sha" in s]
                self.assertEqual(len(found), 1, job)
                run = next(line for line in found[0].splitlines() if "run:" in line)
                self.assertIn(f'python "{HELPER}" check', run)
                self.assertNotIn("ci-pattern/assets/prerelease/open_incidents.py", run.replace(HELPER, ""))
                self.assertEqual(run.count("${{"), 0, run)
                self.assertIn("CANDIDATE_SHA: ${{ needs.candidate.outputs.sha }}", found[0])
                self.assertIn("DEPLOYED_SHA: ${{ needs.candidate.outputs.deployed }}", found[0])

    def test_the_gate_incident_step_fails_the_gate_on_a_non_zero_exit(self) -> None:
        step = next(s for s in _steps(self.jobs["gate"]) if "check --sha" in s)
        self.assertNotIn("continue-on-error", step)
        self.assertNotIn("|| true", step)

    def test_the_gate_keeps_its_plan_step(self) -> None:
        plan = [s for s in _steps(self.jobs["gate"]) if "nightly_pipeline.py plan" in s]
        self.assertEqual(len(plan), 1)
        self.assertIn("python ci-pattern/assets/prerelease/nightly_pipeline.py plan", plan[0])

    def test_the_pick_step_runs_no_script_from_the_checkout(self) -> None:
        # #1944 (verificación): el candidato no puede elegir qué control lo juzga cambiando un script del checkout.
        for job in ("gate", "deploy"):
            with self.subTest(job=job):
                found = [s for s in _steps(self.jobs[job]) if "id: pick" in s]
                self.assertEqual(len(found), 1, job)
                self.assertNotIn("pick_incident_helper", found[0])
                self.assertNotIn("${{", pick_run(found[0]))
                self.assertIn('echo "dir=$dir" >> "$GITHUB_OUTPUT"', found[0])
                self.assertNotIn("continue-on-error", found[0])

    def test_the_pick_logic_chooses_the_helper_dir_in_each_case(self) -> None:
        # #1944: la lógica del run se ejecuta de verdad en un directorio temporal, en los cuatro casos.
        body = pick_run(next(s for s in _steps(self.jobs["gate"]) if "id: pick" in s))
        cases = [
            ("no checkout", None, None, 2),
            ("control presente", True, True, 0),
            ("arranque: directorio sin control", True, False, 0),
            ("control ilegible", True, "unreadable", 2),
        ]
        for name, has_dir, has_file, code in cases:
            with self.subTest(case=name), tempfile.TemporaryDirectory() as tmp:
                root = Path(tmp)
                if has_dir:
                    target = root / "deployed" / "ci-pattern" / "assets" / "prerelease"
                    target.mkdir(parents=True)
                    if has_file == "unreadable":
                        (target / "open_incidents.py").write_text("", encoding="utf-8")
                        (target / "open_incidents.py").chmod(0o000)
                    elif has_file:
                        (target / "open_incidents.py").write_text("", encoding="utf-8")
                out = root / "output"
                out.write_text("", encoding="utf-8")
                proc = subprocess.run(["bash", "-e", "-c", body], cwd=root, capture_output=True, text=True,
                                      env={"PATH": os.environ["PATH"], "GITHUB_OUTPUT": str(out)})
                if has_file == "unreadable" and os.geteuid() == 0:
                    continue  # root lee aunque el modo sea 000: el caso no es comprobable aquí
                self.assertEqual(proc.returncode, code, proc.stderr)
                if code == 0:
                    expected = "dir=deployed" if has_file else "dir=."
                    self.assertEqual(out.read_text(encoding="utf-8").strip(), expected)
                if not has_dir:
                    self.assertIn("no existe o no se puede leer", proc.stderr)
                if has_dir and not has_file:
                    self.assertIn("arranque: la revisión desplegada no trae el control", proc.stderr)

    def test_the_check_step_reads_the_helper_dir_from_the_pick_step_by_env(self) -> None:
        for job in ("gate", "deploy"):
            with self.subTest(job=job):
                steps = _steps(self.jobs[job])
                check = next(s for s in steps if "check --sha" in s)
                self.assertIn("HELPER_DIR: ${{ steps.pick.outputs.dir }}", check)
                run = next(line for line in check.splitlines() if "run:" in line)
                self.assertEqual(run.count("${{"), 0, run)
                pick = next(i for i, s in enumerate(steps) if "id: pick" in s)
                self.assertLess(pick, steps.index(check))
                deployed = next(i for i, s in enumerate(steps) if "path: deployed" in s)
                self.assertLess(deployed, pick)

    def test_the_deployed_checkout_has_no_continue_on_error(self) -> None:
        for job in ("gate", "deploy"):
            with self.subTest(job=job):
                checkout = next(s for s in _steps(self.jobs[job]) if "path: deployed" in s)
                self.assertNotIn("continue-on-error", checkout)


class RedReportJobTest(unittest.TestCase):
    """#1929: la noche en rojo abre una issue por job rojo; un fallo de report no toca el deploy."""

    def setUp(self) -> None:
        self.text = TEMPLATE.read_text(encoding="utf-8")
        self.jobs = job_blocks(self.text)

    def test_report_job_runs_always_and_needs_every_job(self) -> None:
        report = stripped(self.jobs["report"])
        self.assertIn("if: always()", report)
        needs_line = next(line for line in report if line.startswith("needs: ["))
        for job in ["candidate", *REQUIRED_JOBS, "gate", "deploy"]:  # #1933: un deploy fallido es noche roja
            self.assertIn(job, needs_line)

    def test_report_job_runs_the_red_issues_script_with_the_needs_map(self) -> None:
        body = "\n".join(self.jobs["report"])
        self.assertIn("red_issues.py report", body)
        # #1933: el mapa de needs y el sha llegan por env, no interpolados en el shell.
        report_env = "\n".join(stripped(self.jobs["report"]))
        self.assertIn("NEEDS_JSON: ${{ toJSON(needs) }}", report_env)
        self.assertIn("CANDIDATE_SHA: ${{ needs.candidate.outputs.sha }}", report_env)

    def test_report_run_step_has_no_expression_interpolated_into_the_shell(self) -> None:
        # #1933: ${{ ... }} dentro de `run:` lo expande el runner en el shell (inyección). Va por env.
        run_lines = []
        in_run = False
        for line in self.jobs["report"]:
            stripped_line = line.strip()
            if stripped_line.startswith("- run:") or stripped_line == "- run: >-":
                in_run = True
                run_lines.append(stripped_line)
                continue
            if in_run and stripped_line.startswith("- "):
                in_run = False
            if in_run:
                run_lines.append(stripped_line)
        self.assertTrue(run_lines, "el job report no tiene paso run")
        self.assertFalse(any("${{" in line for line in run_lines), run_lines)

    def test_only_the_report_job_may_write_issues(self) -> None:
        self.assertIn("issues: write", stripped(self.jobs["report"]))
        for job, block in self.jobs.items():
            if job != "report":
                self.assertNotIn("issues: write", stripped(block), job)

    def test_deploy_does_not_depend_on_the_report(self) -> None:
        self.assertNotIn("report", stripped(self.jobs["deploy"]))
        self.assertNotIn("report", stripped(self.jobs["gate"]))


if __name__ == "__main__":
    unittest.main()
