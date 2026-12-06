"""#1742: aviso cuando un gate distribuido no lo invoca ningún workflow del consumer.

El canon de gates es `assets/*/check_*.py` de la skill (una sola fuente). La
invariante es la línea HR de SKILL.md que cita el asset. Es detectivo: avisa por
stderr y no añade hallazgos, así que no cambia el veredicto de la fase 4.
"""

import contextlib
import importlib.machinery
import importlib.util
import io
import tempfile
import unittest
from pathlib import Path

SKILL_ROOT = Path(__file__).resolve().parents[3]
CLI_PATH = SKILL_ROOT / "assets" / "bin" / "ci-pattern"
E2E = "assets/e2e-evidence/check_e2e_evidence.py"


def _load_cli():
    spec = importlib.util.spec_from_loader(
        "ci_pattern_cli_unwired_gates",
        importlib.machinery.SourceFileLoader("ci_pattern_cli_unwired_gates", str(CLI_PATH)),
    )
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


CLI = _load_cli()


def _write(path, text):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text, encoding="utf-8")


def _consumer(root, gates=(E2E,), workflow=""):
    """Consumer con los assets de `gates` vendorizados y un workflow dado."""
    repo = Path(root)
    for rel in gates:
        _write(repo / ".agents" / "skills" / "ci-pattern" / rel, "# vendored\n")
    _write(repo / ".github" / "workflows" / "ci.yml", workflow or "name: ci\non: pull_request\njobs: {}\n")
    return repo


WIRED = ("name: ci\non: pull_request\njobs:\n  gates:\n    steps:\n"
         "      - run: python3 .agents/skills/ci-pattern/" + E2E + " --repo .\n")


def _warn(repo):
    buf = io.StringIO()
    with contextlib.redirect_stderr(buf):
        CLI._warn_unwired_gates(repo)
    return buf.getvalue()


class UnwiredGatesTests(unittest.TestCase):
    def test_fuente_unica_es_el_canon_de_assets(self):
        esperado = sorted(p.relative_to(SKILL_ROOT).as_posix()
                          for p in (SKILL_ROOT / "assets").glob("*/check_*.py"))
        self.assertEqual(CLI._gate_assets(SKILL_ROOT), esperado)
        self.assertIn(E2E, CLI._gate_assets(SKILL_ROOT))

    def test_gate_distribuido_y_no_invocado_avisa_con_su_invariante(self):
        with tempfile.TemporaryDirectory() as root:
            repo = _consumer(root)
            aviso = _warn(repo)
            self.assertIn("check_e2e_evidence.py", aviso)
            self.assertIn("HR-58", aviso)

    def test_gate_cableado_en_un_workflow_no_avisa(self):
        with tempfile.TemporaryDirectory() as root:
            repo = _consumer(root, workflow=WIRED)
            self.assertEqual(_warn(repo), "")

    def test_gate_no_distribuido_no_avisa(self):
        with tempfile.TemporaryDirectory() as root:
            repo = _consumer(root, gates=())
            self.assertEqual(_warn(repo), "")

    def test_wrapper_de_la_misma_carpeta_cuenta_como_cableado(self):
        # APAP_WEB (#1742): el workflow llama a run_docs_links.py, que ejecuta
        # check_docs_links.py de la misma carpeta; el nombre del gate no aparece.
        wired = ("name: ci\non: pull_request\njobs:\n  docs:\n    steps:\n"
                 "      - run: python3 .agents/skills/ci-pattern/assets/docs-links/"
                 "run_docs_links.py\n")
        with tempfile.TemporaryDirectory() as root:
            repo = _consumer(root, gates=("assets/docs-links/check_docs_links.py",),
                             workflow=wired)
            self.assertEqual(_warn(repo), "")

    def test_copia_adoptada_en_scripts_cuenta_como_cableada(self):
        # APAP_WEB (#1742): ci.yml ejecuta scripts/docs-decisions/run_docs_decisions.py,
        # una copia adoptada del gate en scripts/, no el asset vendorizado.
        wired = ("name: ci\non: pull_request\njobs:\n  docs:\n    steps:\n"
                 "      - run: python scripts/docs-decisions/run_docs_decisions.py .\n")
        with tempfile.TemporaryDirectory() as root:
            repo = _consumer(root, gates=("assets/docs-decisions/check_docs_decisions.py",),
                             workflow=wired)
            self.assertEqual(_warn(repo), "")

    def test_copia_renombrada_que_cita_el_asset_cuenta_como_cableada(self):
        # APAP_WEB (#1742, APAP_WEB#4215): ci.yml ejecuta
        # scripts/check_e2e_evidence_gate.py, un adaptador renombrado que importa
        # el asset vendorizado; el nombre del gate no aparece en el workflow.
        adaptador = ("#!/usr/bin/env python3\n"
                     "from pathlib import Path\n"
                     "ASSET = Path('.agents/skills/ci-pattern/assets/e2e-evidence/"
                     "check_e2e_evidence.py')\n")
        wired = ("name: ci\non: pull_request\njobs:\n  gates:\n    steps:\n"
                 "      - run: python scripts/check_e2e_evidence_gate.py --repo .\n")
        with tempfile.TemporaryDirectory() as root:
            repo = _consumer(root, workflow=wired)
            _write(repo / "scripts" / "check_e2e_evidence_gate.py", adaptador)
            self.assertEqual(_warn(repo), "")

    def test_copia_renombrada_del_contenido_del_asset_cuenta_como_cableada(self):
        # El asset copiado byte a byte con otro nombre tambien cablea el gate.
        lineas = [f"linea_{i} = {i}" for i in range(20)]
        copia = ["# copia renombrada"] + lineas[1:]
        wired = ("name: ci\non: pull_request\njobs:\n  gates:\n    steps:\n"
                 "      - run: python scripts/check_e2e_evidence_gate.py\n")
        with tempfile.TemporaryDirectory() as root:
            repo = _consumer(root, workflow=wired)
            _write(repo / ".agents" / "skills" / "ci-pattern" / E2E,
                   "\n".join(lineas) + "\n")
            _write(repo / "scripts" / "check_e2e_evidence_gate.py",
                   "\n".join(copia) + "\n")
            self.assertEqual(_warn(repo), "")

    def test_fichero_ajeno_con_nombre_parecido_no_cuenta_como_cableado(self):
        # Un script cuyo nombre se parece al del gate pero que no lo cita no
        # cablea el gate: el aviso sigue.
        wired = ("name: ci\non: pull_request\njobs:\n  gates:\n    steps:\n"
                 "      - run: python scripts/check_e2e_evidence_helper.py\n")
        with tempfile.TemporaryDirectory() as root:
            repo = _consumer(root, workflow=wired)
            _write(repo / "scripts" / "check_e2e_evidence_helper.py",
                   "#!/usr/bin/env python3\nprint('otro script')\n")
            aviso = _warn(repo)
            self.assertIn("check_e2e_evidence.py", aviso)
            self.assertIn("HR-58", aviso)

    def test_gate_que_invoca_la_propia_cli_no_avisa(self):
        # host-readback lo ejecuta `ci-pattern adoption check` (ADOPTION_GATES).
        with tempfile.TemporaryDirectory() as root:
            repo = _consumer(root, gates=("assets/host-readback/check_host_drift.py",))
            self.assertEqual(_warn(repo), "")


class HrCitingGateTests(unittest.TestCase):
    """#1756: la invariante de un gate esta en su bloque HR, no solo en su primera linea.

    La cita del asset puede caer en la continuacion de una entrada HR larga o
    en una sub-regla indentada (HR-54.5): el resolvedor tiene que leer el
    bloque entero. Lo que ya resolvia la primera linea no cambia.
    """

    def test_hr_citada_en_la_continuacion_del_bloque_se_resuelve(self):
        self.assertEqual(
            CLI._hr_citing_gate(SKILL_ROOT, "assets/exemptions/check_exemptions.py"),
            "HR-33",
        )
        self.assertEqual(
            CLI._hr_citing_gate(SKILL_ROOT, "assets/local-ci-parity/check_local_ci_parity.py"),
            "HR-4",
        )
        # #1844: varias citas fuertes se listan todas, en orden. Antes salía solo HR-15
        # (la primera en orden de fichero); HR-16 también cita el gate.
        self.assertEqual(
            CLI._hr_citing_gate(SKILL_ROOT, "assets/ratchet/check_ratchet.py"),
            "HR-15, HR-16",
        )

    def test_hr_de_una_subregla_indentada_se_resuelve(self):
        self.assertEqual(
            CLI._hr_citing_gate(SKILL_ROOT, "assets/issue-spec/check_issue_spec.py"),
            "HR-54.5",
        )
        self.assertEqual(
            CLI._hr_citing_gate(SKILL_ROOT, "assets/pr-size/check_pr_size.py"),
            "HR-54.11",
        )
        # #1844: HR-93 cita la ruta completa de este gate; antes salía solo HR-54.15.
        # #1975: el resolvedor atribuye por carpeta (assets/runner-controls/), así que HR-95
        # (#1971, cita check_governed_merge.py de la misma carpeta) también aparece aquí.
        self.assertEqual(
            CLI._hr_citing_gate(SKILL_ROOT, "assets/runner-controls/check_runner_binding.py"),
            "HR-54.15, HR-93, HR-95",
        )

    def test_lo_que_resolvia_la_primera_linea_no_cambia(self):
        # #1844: seis HR citan la ruta completa de este gate; antes salía solo HR-73.
        self.assertEqual(
            CLI._hr_citing_gate(SKILL_ROOT, "assets/workflow-policy/check_workflow_policy.py"),
            "HR-3, HR-26, HR-30, HR-39, HR-73, HR-79",
        )
        self.assertEqual(
            CLI._hr_citing_gate(SKILL_ROOT, "assets/e2e-evidence/check_e2e_evidence.py"),
            "HR-58",
        )
        # #1844: nueve HR citan la ruta completa de este gate; antes salía solo HR-53.
        # #1924 (HR-94) cita la ruta del gate: la expectativa suma HR-94.
        self.assertEqual(
            CLI._hr_citing_gate(SKILL_ROOT, "assets/pr-contract/check_pr_contract.py"),
            "HR-14, HR-34, HR-53, HR-54.1, HR-54.11, HR-64, HR-84, HR-88, HR-93, HR-94",
        )

    def test_gate_sin_ninguna_cita_no_inventa_hr(self):
        # Ninguna entrada HR cita este asset: el aviso lo dice sin inventar
        # invariante (las HR que faltan son el paso 4 de #1755).
        self.assertIsNone(
            CLI._hr_citing_gate(SKILL_ROOT, "assets/where-to-work/check_where_to_work.py")
        )


class HrMultipleCitationsTests(unittest.TestCase):
    """#1844: un gate citado por varias HR no elige la primera en orden de fichero.
    Con varias citas fuertes (ruta completa) las lista todas; una cita débil (solo
    la carpeta) no afirma nada del gate y solo cuenta si no hay ninguna fuerte."""

    GATE = "assets/x/check_x.py"
    STRONG = ("HR-1", "el gate `assets/x/check_x.py` la aplica.")
    STRONG2 = ("HR-2", "el gate `assets/x/check_x.py` la aplica también.")
    WEAK = ("HR-9", "aplica el conjunto de `assets/x/`, sin el fichero.")

    def _skill(self, root, *blocks):
        lines = ["# skill", "", "## Reglas", ""]
        lines += [f"- **{hr} \u2014 Regla.** {texto}" for hr, texto in blocks]
        (Path(root) / "SKILL.md").write_text("\n".join(lines) + "\n", encoding="utf-8")
        return Path(root)

    def test_gate_cited_by_two_hr_lists_both(self):
        with tempfile.TemporaryDirectory() as root:
            label = CLI._hr_citing_gate(self._skill(root, self.STRONG, self.STRONG2), self.GATE)
            self.assertEqual(label, "HR-1, HR-2")

    def test_result_does_not_depend_on_file_order(self):
        with tempfile.TemporaryDirectory() as root:
            forward = CLI._hr_citing_gate(self._skill(root, self.STRONG, self.STRONG2), self.GATE)
        with tempfile.TemporaryDirectory() as root:
            reverse = CLI._hr_citing_gate(self._skill(root, self.STRONG2, self.STRONG), self.GATE)
        self.assertEqual(forward, reverse)

    def test_weak_mention_does_not_claim_a_strong_citation(self):
        # Pin: con una cita fuerte la débil no entra; la respuesta no cambia.
        with tempfile.TemporaryDirectory() as root:
            skill = self._skill(root, self.STRONG, self.WEAK)
            self.assertEqual(CLI._hr_citing_gate(skill, self.GATE), "HR-1")

    def test_weak_mention_alone_is_the_fallback(self):
        with tempfile.TemporaryDirectory() as root:
            skill = self._skill(root, self.WEAK)
            self.assertEqual(CLI._hr_citing_gate(skill, self.GATE), "HR-9")


def _equivalent(canonical=E2E, target="scripts/e2e_gate.py"):
    """#1747: entrada `equivalent` del inventario: el gate del consumer sustituye al canon."""
    return {"artifact": "e2e-evidence", "disposition": "equivalent",
            "target": target, "canonical": canonical,
            "reason": "el gate del consumer cubre la misma invariante",
            "reference": ".github/workflows/ci.yml:1", "actor": "dys-agentes"}


def _warn_with(repo, inventory):
    buf = io.StringIO()
    with contextlib.redirect_stderr(buf):
        CLI._warn_unwired_gates(repo, inventory)
    return buf.getvalue()


class EquivalentCoverageTests(unittest.TestCase):
    """#1747 (paso 2/2): un gate que el inventario declara `equivalent` con su
    `canonical` cubierto queda cubierto por su `target`; no se informa como unwired.
    Una entrada inválida o ajena no silencia el aviso (fallo cerrado)."""

    def test_equivalent_covers_the_canonical_gate(self):
        with tempfile.TemporaryDirectory() as root:
            repo = _consumer(root)
            _write(repo / "scripts" / "e2e_gate.py", "print('ok')\n")
            self.assertEqual(_warn_with(repo, [_equivalent()]), "")

    def test_canonical_written_without_assets_prefix_also_covers(self):
        with tempfile.TemporaryDirectory() as root:
            repo = _consumer(root)
            _write(repo / "scripts" / "e2e_gate.py", "print('ok')\n")
            entry = _equivalent(canonical="e2e-evidence/check_e2e_evidence.py")
            self.assertEqual(_warn_with(repo, [entry]), "")

    def test_equivalent_with_missing_target_keeps_the_warning(self):
        with tempfile.TemporaryDirectory() as root:
            repo = _consumer(root)
            aviso = _warn_with(repo, [_equivalent()])
            self.assertIn("check_e2e_evidence.py", aviso)

    def test_equivalent_for_another_canonical_does_not_cover_this_gate(self):
        with tempfile.TemporaryDirectory() as root:
            repo = _consumer(root)
            _write(repo / "scripts" / "e2e_gate.py", "print('ok')\n")
            entry = _equivalent(canonical="assets/where-to-work/check_where_to_work.py")
            self.assertIn("check_e2e_evidence.py", _warn_with(repo, [entry]))

    def test_empty_inventory_keeps_the_warning(self):
        with tempfile.TemporaryDirectory() as root:
            repo = _consumer(root)
            self.assertIn("check_e2e_evidence.py", _warn_with(repo, []))


if __name__ == "__main__":
    unittest.main()
