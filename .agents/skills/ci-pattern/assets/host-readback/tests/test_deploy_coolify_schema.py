#!/usr/bin/env python3
"""`deploy_coolify` del host-contract: declarada en el esquema y con forma validada (#1976).

La fixture ``fixtures/apap-web-host-contract.json`` es una copia de la FORMA del contrato de
APAP_WEB (sus claves y sus tipos), con el ``application_uuid`` falseado: el uuid real de
produccion no se vendoriza en los consumers (este directorio viaja con ci-pattern).

APAP_WEB lee `deploy_coolify.application_uuid` en sus scripts. El esquema tiene
`additionalProperties: false`, asi que la clave debe declararse. Stdlib exclusivamente.
"""
import json
import sys
import unittest
from pathlib import Path

THIS_DIR = Path(__file__).resolve().parent
GATE = THIS_DIR.parent  # assets/host-readback/
sys.path.insert(0, str(GATE))

from check_host_drift import ContractError, validate_contract  # noqa: E402

SCHEMA = GATE / "host-contract.schema.json"
APAP_CONTRACT = THIS_DIR / "fixtures" / "apap-web-host-contract.json"


def _with(**extras):
    data = json.loads(APAP_CONTRACT.read_text(encoding="utf-8"))
    data.update(extras)
    return data


class DeployCoolifySchemaTest(unittest.TestCase):
    def test_schema_declares_deploy_coolify_as_an_optional_object(self):
        props = json.loads(SCHEMA.read_text(encoding="utf-8"))["properties"]
        self.assertIn("deploy_coolify", props)
        block = props["deploy_coolify"]
        self.assertEqual(block["type"], "object")
        self.assertFalse(block.get("additionalProperties", True))
        self.assertEqual(block["properties"]["application_uuid"]["type"], "string")
        self.assertIn("description", block)
        self.assertNotIn("deploy_coolify", json.loads(SCHEMA.read_text(encoding="utf-8")).get("required", []))


class DeployCoolifyValidationTest(unittest.TestCase):
    def test_the_apap_web_host_contract_validates(self):
        validate_contract(_with())  # no debe lanzar

    def test_absent_deploy_coolify_is_accepted(self):
        data = _with()
        data.pop("deploy_coolify")
        validate_contract(data)

    def test_wrong_type_for_application_uuid_fails_closed(self):
        with self.assertRaises(ContractError) as ctx:
            validate_contract(_with(deploy_coolify={"application_uuid": 5}))
        self.assertIn("application_uuid", str(ctx.exception))

    def test_a_key_outside_application_uuid_fails_closed(self):
        with self.assertRaises(ContractError) as ctx:
            validate_contract(_with(deploy_coolify={"application_uuid": "abc", "extra": "x"}))
        self.assertIn("extra", str(ctx.exception))

    def test_a_non_object_fails_closed(self):
        with self.assertRaises(ContractError):
            validate_contract(_with(deploy_coolify="abc"))


if __name__ == "__main__":
    unittest.main()
