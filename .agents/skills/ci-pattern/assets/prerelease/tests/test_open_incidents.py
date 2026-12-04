"""Tests de open_incidents.py (#1932, eslabón 2): el candidato no se despliega con un incidente P0 abierto.

Cliente API falso, como red_issues: no hay red ni stub. Los estados de `compare` se fijan por par de commits.
"""

import base64
import importlib.util
import json
import os
import unittest
import urllib.parse
from pathlib import Path

ASSET = Path(__file__).resolve().parents[1] / "open_incidents.py"
spec = importlib.util.spec_from_file_location("open_incidents", str(ASSET))
OI = importlib.util.module_from_spec(spec)
spec.loader.exec_module(OI)

REPO = "DysTelefonica/team-skills"
CAND = "1" * 40  # candidato
INC = "2" * 40  # commit del incidente
SINCE = "3" * 40  # último deploy
PRIORITY = ["priority:p0"]


def incident(number: int = 7, sha: str = INC, labels: tuple[str, ...] = ("priority:p0",),
             marker: bool = True) -> dict:
    body = "Incidente de push.\n\n" + (f"<!-- incident-sha: {sha} -->" if marker else "")
    return {"number": number, "html_url": f"https://github.com/{REPO}/issues/{number}",
            "title": "[P0] incident: force-push", "state": "open", "body": body,
            "labels": [{"name": name} for name in labels]}


class FakeApi:
    """Responde a `issues` y `compare` con lo que el test fija. Anota las rutas pedidas."""

    def __init__(self, issues=None, compares=None, list_error=None, pages=None, contracts=None,
                 contract_error=None, by_label=False) -> None:
        self.by_label = by_label  # como GitHub: la consulta devuelve solo las issues con la etiqueta pedida
        self.contracts = contracts or {}  # ref -> contrato (objeto, o texto crudo ya codificado)
        self.contract_error = contract_error
        self.issues = [] if issues is None else issues
        self.compares = {} if compares is None else compares
        self.list_error = list_error
        self.pages = pages  # #1932 (revisión): páginas fijadas por el test; None = una sola página
        self.paths: list[str] = []

    def __call__(self, method: str, path: str, body=None):
        self.paths.append(path)
        if method != "GET":
            raise AssertionError(f"el helper solo lee: {method} {path}")
        if "/contents/" in path:
            if self.contract_error is not None:
                raise self.contract_error
            ref = path.split("ref=", 1)[1]
            if ref not in self.contracts:
                raise OI.ApiError("Not Found", 404)
            raw = self.contracts[ref]
            data = raw if isinstance(raw, bytes) else json.dumps(raw).encode()
            return {"content": base64.b64encode(data).decode(), "encoding": "base64"}
        if self.list_error is not None:
            raise self.list_error
        if "/issues?" in path:
            query = urllib.parse.parse_qs(path.split("?", 1)[1])
            page = int(query.get("page", ["1"])[0])
            if self.pages is not None:
                return self.pages[page - 1] if page <= len(self.pages) else []
            issues = self.issues
            if self.by_label:
                wanted = set(query.get("labels", [""])[0].split(","))
                issues = [i for i in issues if wanted <= {item["name"] for item in i["labels"]}]
            return issues if page == 1 else []
        if "/compare/" in path:
            spec_ = path.split("/compare/", 1)[1]
            return {"status": self.compares.get(spec_, "diverged")}
        raise AssertionError(f"ruta no esperada: {path}")


def candidate_after(incident_sha: str = INC) -> dict:
    # INC es antepasado de CAND (ahead) y no de SINCE (diverged): el incidente está en el rango del candidato.
    return {f"{incident_sha}...{CAND}": "ahead", f"{incident_sha}...{SINCE}": "diverged"}


class OpenIncidentBlocksTests(unittest.TestCase):
    def test_an_open_p0_incident_on_an_ancestor_blocks_with_exit_1_and_names_it(self) -> None:
        api = FakeApi(issues=[incident()], compares=candidate_after())
        code, message = OI.check(api, REPO, CAND, None, PRIORITY)
        self.assertEqual(code, 1, message)
        self.assertIn("https://github.com/DysTelefonica/team-skills/issues/7", message)

    def test_an_incident_already_deployed_since_the_last_deploy_does_not_block(self) -> None:
        # INC ya es antepasado del último deploy: lo desplegado ya lo contiene, no bloquea.
        compares = {f"{INC}...{CAND}": "ahead", f"{INC}...{SINCE}": "ahead"}
        code, message = OI.check(FakeApi(issues=[incident()], compares=compares), REPO, CAND, SINCE, PRIORITY)
        self.assertEqual(code, 0, message)

    def test_an_incident_in_the_range_since_the_last_deploy_blocks(self) -> None:
        compares = {f"{INC}...{CAND}": "ahead", f"{INC}...{SINCE}": "diverged"}
        code, _message = OI.check(FakeApi(issues=[incident()], compares=compares), REPO, CAND, SINCE, PRIORITY)
        self.assertEqual(code, 1)

    def test_an_incident_on_a_commit_the_candidate_does_not_contain_does_not_block(self) -> None:
        # INC no es antepasado del candidato (diverged): no está en lo que se despliega.
        compares = {f"{INC}...{CAND}": "diverged"}
        code, message = OI.check(FakeApi(issues=[incident()], compares=compares), REPO, CAND, None, PRIORITY)
        self.assertEqual(code, 0, message)

    def test_no_open_incidents_is_exit_0(self) -> None:
        code, _message = OI.check(FakeApi(issues=[]), REPO, CAND, None, PRIORITY)
        self.assertEqual(code, 0)


class ContractLabelTests(unittest.TestCase):
    def test_the_query_uses_the_labels_declared_by_the_contract(self) -> None:
        api = FakeApi(issues=[])
        OI.check(api, REPO, CAND, None, ["sev0"])
        self.assertTrue(any("labels=sev0" in p for p in api.paths), api.paths)

    def test_an_incident_missing_a_declared_label_is_not_read(self) -> None:
        # La consulta ya filtra por la etiqueta; aquí el incidente llega sin ella y no bloquea.
        api = FakeApi(issues=[incident(labels=("priority:p0",))], compares=candidate_after())
        code, _message = OI.check(api, REPO, CAND, None, ["sev0"])
        self.assertEqual(code, 0)


SEV0 = {"governed_path": {"incident_labels": ["sev0"]}}


class DeployedContractLabelTests(unittest.TestCase):
    """#1932: la etiqueta sale del contrato del commit DESPLEGADO, leído por la API."""

    def test_the_candidate_only_label_also_blocks_because_the_labels_are_the_union(self) -> None:
        # Antes ganaba el contrato desplegado (#1932); ahora la unión amplía (#1942, punto 3).
        api = FakeApi(issues=[incident(labels=("sev0",))], compares=candidate_after(),
                      contracts={CAND: SEV0, SINCE: {}}, by_label=True)
        code, message = OI.check(api, REPO, CAND, SINCE)
        self.assertEqual(code, 1, message)
        self.assertTrue(any(f"ref={SINCE}" in p for p in api.paths), api.paths)
        self.assertTrue(any(f"ref={CAND}" in p for p in api.paths), api.paths)

    def test_two_labels_on_two_issues_block_and_both_urls_are_named(self) -> None:
        issues = [incident(number=7, sha=INC, labels=("sev0",)), incident(number=8, sha=INC, labels=("priority:p0",))]
        api = FakeApi(issues=issues, compares=candidate_after(), contracts={CAND: SEV0, SINCE: {}}, by_label=True)
        code, message = OI.check(api, REPO, CAND, SINCE)
        self.assertEqual(code, 1, message)
        self.assertIn("issues/7", message)
        self.assertIn("issues/8", message)

    def test_an_issue_returned_by_two_label_queries_counts_once(self) -> None:
        issue = incident(number=7, labels=("sev0", "priority:p0"))
        api = FakeApi(issues=[issue], compares=candidate_after(), contracts={CAND: SEV0, SINCE: {}}, by_label=True)
        code, message = OI.check(api, REPO, CAND, SINCE)
        self.assertEqual(code, 1, message)
        self.assertEqual(message.count("issues/7"), 1, message)
        self.assertEqual(len([p for p in api.paths if "/issues?" in p]), 2, api.paths)  # una consulta por etiqueta

    def test_each_label_is_queried_on_its_own(self) -> None:
        api = FakeApi(issues=[], contracts={CAND: SEV0, SINCE: {}}, by_label=True)
        OI.check(api, REPO, CAND, SINCE)
        queries = [p for p in api.paths if "/issues?" in p]
        self.assertTrue(any("labels=sev0&" in p for p in queries), queries)
        self.assertTrue(any("labels=priority:p0&" in p or "labels=priority%3Ap0&" in p for p in queries), queries)
        self.assertFalse(any("," in p.split("labels=", 1)[1].split("&", 1)[0] for p in queries), queries)

    def test_an_unreadable_candidate_contract_is_exit_2_even_if_the_deployed_one_reads(self) -> None:
        # #1945: ilegible (no 404) en el candidato → 2, aunque el desplegado sea legible.
        api = FakeApi(contracts={SINCE: {}, CAND: b"{no"})
        code, message = OI.check(api, REPO, CAND, SINCE)
        self.assertEqual(code, 2, message)
        self.assertIn("RETENIDO", message)

    def test_a_candidate_without_host_contract_uses_the_deployed_one(self) -> None:
        # #1945: 404 en el candidato no bloquea: se usa el desplegado (unión con la de defecto).
        api = FakeApi(issues=[incident(labels=("sev0",))], compares=candidate_after(), contracts={SINCE: SEV0})
        code, message = OI.check(api, REPO, CAND, SINCE)
        self.assertEqual(code, 1, message)

    def test_a_priority_p0_incident_blocks_under_the_deployed_default_label(self) -> None:
        api = FakeApi(issues=[incident()], compares=candidate_after(), contracts={CAND: SEV0, SINCE: {}})
        code, message = OI.check(api, REPO, CAND, SINCE)
        self.assertEqual(code, 1, message)

    def test_without_a_previous_deploy_the_candidate_contract_is_read(self) -> None:
        api = FakeApi(issues=[incident(labels=("sev0",))], compares=candidate_after(), contracts={CAND: SEV0})
        code, message = OI.check(api, REPO, CAND, None)
        self.assertEqual(code, 1, message)
        self.assertIn("primer despliegue", message)

    def test_an_unreadable_contract_api_is_exit_2_with_a_message(self) -> None:
        api = FakeApi(contract_error=OI.ApiError("boom", 500))
        code, message = OI.check(api, REPO, CAND, SINCE)
        self.assertEqual(code, 2)
        self.assertIn("RETENIDO", message)
        self.assertIn("boom", message)

    def test_a_deployed_without_host_contract_uses_the_candidate_with_a_notice(self) -> None:
        # #1945: arranque. 404 en el desplegado → el del candidato, y el aviso lo dice.
        api = FakeApi(issues=[incident(labels=("sev0",))], compares=candidate_after(), contracts={CAND: SEV0})
        code, message = OI.check(api, REPO, CAND, SINCE)
        self.assertEqual(code, 1, message)
        self.assertIn("arranque", message)
        self.assertIn("host-contract", message)

    def test_a_deployed_unreadable_contract_is_exit_2(self) -> None:
        # #1945: existe pero no es legible (JSON inválido) → 2, aunque el candidato sea legible.
        api = FakeApi(contracts={SINCE: b"{no", CAND: SEV0})
        code, message = OI.check(api, REPO, CAND, SINCE)
        self.assertEqual(code, 2, message)

    def test_no_host_contract_in_either_revision_uses_priority_p0_with_a_notice(self) -> None:
        # #1945: 404 en el desplegado y en el candidato → solo priority:p0, con aviso (como el detective sin contrato).
        api = FakeApi(issues=[incident()], compares=candidate_after(), contracts={})
        code, message = OI.check(api, REPO, CAND, SINCE)
        self.assertEqual(code, 1, message)
        self.assertIn("sin host-contract", message)
        self.assertIn("priority:p0", message)

    def test_an_invalid_base64_or_non_object_contract_is_exit_2(self) -> None:
        class BadBase64(FakeApi):
            def __call__(self, method, path, body=None):
                if "/contents/" in path:
                    return {"content": "@@@", "encoding": "base64"}
                return super().__call__(method, path, body)

        for name, api in (("base64", BadBase64()), ("json", FakeApi(contracts={SINCE: b"{no"})),
                          ("lista", FakeApi(contracts={SINCE: [1]}))):
            with self.subTest(caso=name):
                code, message = OI.check(api, REPO, CAND, SINCE)
                self.assertEqual(code, 2, message)


class UnreadableIsExit2Tests(unittest.TestCase):
    def test_a_failed_issue_list_is_exit_2(self) -> None:
        code, message = OI.check(FakeApi(list_error=OI.ApiError("boom", 500)), REPO, CAND, None, PRIORITY)
        self.assertEqual(code, 2)
        self.assertIn("boom", message)

    def test_a_list_that_is_not_a_list_is_exit_2(self) -> None:
        class NotAList(FakeApi):
            def __call__(self, method, path, body=None):
                return {"message": "oops"}

        code, _message = OI.check(NotAList(), REPO, CAND, None, PRIORITY)
        self.assertEqual(code, 2)

    def test_a_second_page_is_read_and_its_incident_can_block(self) -> None:
        # #1932 (revisión): con 100 issues en la primera página se pide `page=2`; el bloqueo está ahí.
        full = [incident(number=n, labels=("other",)) for n in range(OI.PAGE_SIZE)]
        api = FakeApi(pages=[full, [incident(number=7)]], compares=candidate_after())
        code, message = OI.check(api, REPO, CAND, None, PRIORITY)
        self.assertEqual(code, 1, message)
        self.assertTrue(any("page=2" in p for p in api.paths), api.paths)

    def test_more_pages_than_the_cap_fail_closed(self) -> None:
        # Tope de 10 páginas llenas: a partir de ahí no se puede asegurar que la lista esté completa.
        full = [incident(number=n, labels=("other",)) for n in range(OI.PAGE_SIZE)]
        code, message = OI.check(FakeApi(pages=[full] * OI.MAX_PAGES), REPO, CAND, None, PRIORITY)
        self.assertEqual(code, 2, message)

    def test_a_p0_issue_without_marker_alone_is_exit_0_with_a_warning_naming_it(self) -> None:
        # #1932 (revisión): priority:p0 es genérica; sin marcador no decide. Se avisa y el deploy sigue.
        code, message = OI.check(FakeApi(issues=[incident(marker=False)]), REPO, CAND, None, PRIORITY)
        self.assertEqual(code, 0, message)
        self.assertIn("AVISO", message)
        self.assertIn("https://github.com/DysTelefonica/team-skills/issues/7", message)

    def test_an_unmarked_p0_next_to_a_marked_blocking_one_is_exit_1(self) -> None:
        issues = [incident(number=8, marker=False), incident(number=7)]
        code, message = OI.check(FakeApi(issues=issues, compares=candidate_after()), REPO, CAND, None, PRIORITY)
        self.assertEqual(code, 1, message)
        self.assertIn("issues/7", message)
        self.assertIn("issues/8", message)  # la sin marcador aparece como aviso

    def test_an_unknown_compare_status_is_exit_2(self) -> None:
        class OddCompare(FakeApi):
            def __call__(self, method, path, body=None):
                if "/compare/" in path:
                    return {"status": "weird"}
                return super().__call__(method, path, body)

        code, _message = OI.check(OddCompare(issues=[incident()]), REPO, CAND, None, PRIORITY)
        self.assertEqual(code, 2)

    def test_a_malformed_candidate_sha_is_exit_2(self) -> None:
        code, _message = OI.check(FakeApi(issues=[]), REPO, "no-es-un-sha", None, PRIORITY)
        self.assertEqual(code, 2)


class CommandLineTests(unittest.TestCase):
    def test_without_the_repository_the_command_is_exit_2_and_blocks_nothing(self) -> None:
        import os
        os.environ.pop("REPO", None)
        self.assertEqual(OI.main(["check", "--sha", CAND]), 2)


    def test_since_none_or_empty_is_absent(self) -> None:
        # #1932: el candidato nunca desplegado llega como `deployed=none`; no debe salir 2 por el SHA.
        import os
        from unittest import mock
        os.environ["REPO"] = REPO
        try:
            for since in ("none", ""):
                with self.subTest(since=since), mock.patch.object(OI, "check", return_value=(0, "OK")) as chk:
                    self.assertEqual(OI.main(["check", "--sha", CAND, "--since", since]), 0)
                    self.assertIsNone(chk.call_args.args[3])
        finally:
            os.environ.pop("REPO", None)


class NoContractOptionTests(unittest.TestCase):
    def test_the_contract_option_no_longer_exists(self) -> None:
        os.environ["REPO"] = REPO
        try:
            with self.assertRaises(SystemExit):
                OI.main(["check", "--sha", CAND, "--contract", "x.json"])
        finally:
            os.environ.pop("REPO", None)


if __name__ == "__main__":
    unittest.main()
