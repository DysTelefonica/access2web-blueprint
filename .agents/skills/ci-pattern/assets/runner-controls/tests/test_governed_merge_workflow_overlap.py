#!/usr/bin/env python3
# ci-pattern asset tests — governed merge: gancho de solape de workflows (#1971)
"""Gancho opcional del merge gobernado: si ``host-contract`` declara ``workflow_file_overlap``
en true, el merge se niega cuando otra PR abierta de la base toca el mismo fichero de
``.github/workflows/``. Ausente o false: sin cambio. Cualquier lectura incompleta o un valor no
booleano falla cerrado (HR-3). El listado de PRs y los ficheros de cada PR se paginan.
"""
import json
import tempfile
import unittest
from pathlib import Path

from _github_stub import MERGED_SHA  # noqa: F401  (el stub se carga con run_gate)
from test_governed_merge import OTHER_SHA, SHA, base_state, contract, pull, run_gate  # noqa: E402

WF = ".github/workflows/ci.yml"
WF_OTHER = ".github/workflows/release.yml"

OVERLAP_KEY = "workflow_file_overlap"  # la clave del host-contract (#1971)
# Orden de la regla (#1971, como pr-gate de APAP_WEB): gana la PR creada antes.
OLDER = "2026-11-01T10:00:00Z"
NEWER = "2026-11-10T10:00:00Z"
# La regla del dueño, literal (APAP_WEB AGENTS.md, #4039).
RULE = "como máximo una PR abierta por fichero de workflow"


def with_flag(value):
    data = contract()
    data["workflow_file_overlap"] = value
    return data


def _paged(files):
    """Los ficheros en el formato paginado del stub: una pagina y la siguiente vacia, como la API."""
    if isinstance(files, dict):
        return files
    return {"pages": [files]}


def state_with(open_pulls=(), pr_files=None, **extra):
    state = base_state()
    # Mi PR es la mas nueva salvo que el test diga otra cosa.
    state["pr_details"]["7"]["created_at"] = NEWER
    state["open_pulls"] = list(open_pulls)
    files = {"7": [{"filename": WF}], **(pr_files or {})}
    state["pr_files"] = {number: _paged(value) for number, value in files.items()}
    state.update(extra)
    return state


def other_pr(number, created_at=OLDER, **over):
    return pull(number=number, head={"sha": OTHER_SHA}, base={"ref": "main"},
                created_at=created_at, **over)


class TestWorkflowOverlapHook(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)

    def gate(self, contract_data, state, *extra):
        return run_gate(self.root, contract_data, state, *extra)

    def merges(self):
        return json.loads((self.root / "state.json").read_text(encoding="utf-8"))["merges"]

    # Sin cambio: ausente o false.
    def test_absent_flag_keeps_the_current_behaviour(self):
        state = state_with([other_pr(9)], {"9": [{"filename": WF}]})
        result = self.gate(contract(), state)
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(len(self.merges()), 1)

    def test_false_flag_keeps_the_current_behaviour(self):
        state = state_with([other_pr(9)], {"9": [{"filename": WF}]})
        result = self.gate(with_flag(False), state)
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(len(self.merges()), 1)

    # Activado: sin solape fusiona; con solape niega nombrando PR y fichero.
    def test_true_without_overlap_merges(self):
        state = state_with([other_pr(9)], {"9": [{"filename": WF_OTHER}]})
        result = self.gate(with_flag(True), state)
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(len(self.merges()), 1)

    def test_true_with_overlap_denies_and_names_the_pr_and_the_file(self):
        state = state_with([other_pr(9)], {"9": [{"filename": WF}]})
        result = self.gate(with_flag(True), state)
        self.assertNotEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertEqual(self.merges(), [])
        text = result.stdout + result.stderr
        self.assertIn("#9", text)
        self.assertIn(WF, text)

    def test_own_pr_is_excluded_from_the_listing(self):
        # La PR 7 aparece en el listado con el mismo fichero: no es solape con ella misma.
        state = state_with([pull(number=7), other_pr(9)], {"9": [{"filename": WF_OTHER}]})
        result = self.gate(with_flag(True), state)
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(len(self.merges()), 1)

    # A1 (#1971): la semantica de pr-gate. Un borrador no bloquea ni queda bloqueado mientras lo es;
    # entre PRs no borrador gana la mas antigua; un renombrado cuenta como solape.
    def test_draft_other_pr_does_not_block(self):
        state = state_with([other_pr(9, draft=True)], {"9": [{"filename": WF}]})
        result = self.gate(with_flag(True), state)
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertEqual(len(self.merges()), 1)

    def test_older_pr_merges_although_a_newer_draft_overlaps(self):
        state = state_with([other_pr(9, created_at=NEWER, draft=True)], {"9": [{"filename": WF}]})
        state["pr_details"]["7"]["created_at"] = OLDER
        result = self.gate(with_flag(True), state)
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertEqual(len(self.merges()), 1)

    def test_overlap_exit_code_is_1_and_names_the_rule(self):
        state = state_with([other_pr(9, created_at=OLDER)], {"9": [{"filename": WF}]})
        result = self.gate(with_flag(True), state)
        text = result.stdout + result.stderr
        self.assertEqual(result.returncode, 1, text)
        self.assertIn("PR #9", text)
        self.assertIn(RULE, text)
        self.assertEqual(self.merges(), [])

    def test_oldest_pr_merges_and_the_newer_one_is_blocked(self):
        state = state_with([other_pr(9, created_at=NEWER)], {"9": [{"filename": WF}]})
        state["pr_details"]["7"]["created_at"] = OLDER
        result = self.gate(with_flag(True), state)
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertEqual(len(self.merges()), 1)

    def test_same_created_at_lower_number_wins(self):
        # Desempate (#1971): misma fecha de creacion, gana el numero menor. La PR 5 es la mas antigua.
        state = state_with([other_pr(5, created_at=NEWER)], {"5": [{"filename": WF}]})
        state["compares"] = {f"{OTHER_SHA}...{SHA}": {
            "total_commits": 0, "behind_by": 0, "ahead_by": 0, "status": "identical", "files": [],
            "commits": [], "merge_base_commit": {"sha": OTHER_SHA, "commit": {"tree": {"sha": OTHER_SHA}}}}}
        result = self.gate(with_flag(True), state)
        text = result.stdout + result.stderr
        self.assertEqual(result.returncode, 1, text)
        self.assertIn("PR #5 (older", text)
        self.assertEqual(self.merges(), [])

    def test_same_created_at_the_lower_number_merges_and_the_higher_is_blocked(self):
        # Mismo created_at: la PR 7 (numero menor) es la que va primero y fusiona; la 9 queda bloqueada.
        state = state_with([other_pr(9, created_at=NEWER)], {"9": [{"filename": WF}]})
        state["compares"] = {f"{OTHER_SHA}...{SHA}": {
            "total_commits": 0, "behind_by": 0, "ahead_by": 0, "status": "identical", "files": [],
            "commits": [], "merge_base_commit": {"sha": OTHER_SHA, "commit": {"tree": {"sha": OTHER_SHA}}}}}
        result = self.gate(with_flag(True), state)
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertEqual(len(self.merges()), 1)

    def test_rename_counts_as_overlap(self):
        # Mi PR renombra WF a WF_OTHER: toca WF aunque la otra solo lo modifique.
        state = state_with([other_pr(9)], {"9": [{"filename": WF}],
                                           "7": [{"filename": WF_OTHER, "previous_filename": WF}]})
        result = self.gate(with_flag(True), state)
        self.assertEqual(result.returncode, 1, result.stdout + result.stderr)
        self.assertEqual(self.merges(), [])

    def test_other_base_is_ignored(self):
        other = pull(number=9, head={"sha": OTHER_SHA}, base={"ref": "release"}, created_at=OLDER)
        state = state_with([other], {"9": [{"filename": WF}]})
        result = self.gate(with_flag(True), state)
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertEqual(len(self.merges()), 1)

    def test_page_cap_of_pr_files_fails_closed(self):
        # 30 paginas llenas de la PR 9 y ninguna vacia: no se puede leer completa, falla cerrado.
        full_page = [{"filename": "README.md"}] * 100
        state = state_with([other_pr(9)], {"9": {"pages": [full_page] * 31}})
        result = self.gate(with_flag(True), state)
        self.assertNotEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertEqual(self.merges(), [])

    def test_invalid_flag_exits_2_even_when_another_gate_already_denies(self):
        # El valor invalido se valida en run(), antes de la API: gana a cualquier otro hallazgo.
        state = state_with([other_pr(9)], {"9": [{"filename": WF}]})
        state["pr_details"]["7"]["draft"] = True
        result = self.gate(with_flag("yes"), state)
        self.assertEqual(result.returncode, 2, result.stdout + result.stderr)
        self.assertEqual(self.merges(), [])

    # Fallo cerrado: lectura imposible o valor no booleano.
    def test_unreadable_pr_files_fails_closed(self):
        # La PR 9 no tiene fixture de ficheros: la API responde 404 y no se puede saber.
        state = state_with([other_pr(9)], {})
        result = self.gate(with_flag(True), state)
        self.assertNotEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertEqual(self.merges(), [])

    def test_non_boolean_flag_fails_closed(self):
        for bad in ("yes", 1, None, ["ci"]):
            with self.subTest(valor=bad):
                state = state_with([other_pr(9)], {"9": [{"filename": WF_OTHER}]})
                result = self.gate(with_flag(bad), state)
                self.assertNotEqual(result.returncode, 0, result.stdout + result.stderr)
                self.assertEqual(self.merges(), [])

    # Paginacion: una pagina extra con solape se ve; una pagina de ficheros incompleta no es «sin solape».
    def test_overlap_on_a_second_page_of_open_pulls_is_seen(self):
        state = state_with([], {"9": [{"filename": WF}]}, open_pulls_pages=[[], [other_pr(9)]])
        result = self.gate(with_flag(True), state)
        self.assertNotEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertEqual(self.merges(), [])

    def test_overlap_on_a_second_page_of_pr_files_is_seen(self):
        pages = [[{"filename": WF_OTHER}] * 1, [{"filename": WF}]]
        state = state_with([other_pr(9)], {"9": {"pages": pages}})
        result = self.gate(with_flag(True), state)
        self.assertNotEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertEqual(self.merges(), [])


class TestWorkflowOverlapSchema(unittest.TestCase):
    """#1971: el esquema del host-contract declara el campo como booleano opcional."""

    def test_schema_declares_the_field_as_an_optional_boolean(self):
        schema = json.loads((Path(__file__).resolve().parents[2] / "host-readback"
                             / "host-contract.schema.json").read_text(encoding="utf-8"))
        self.assertIn(OVERLAP_KEY, schema["properties"])
        self.assertEqual(schema["properties"][OVERLAP_KEY]["type"], "boolean")
        self.assertNotIn(OVERLAP_KEY, schema.get("required", []))


if __name__ == "__main__":
    unittest.main()
