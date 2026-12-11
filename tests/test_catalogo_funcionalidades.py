"""Catalogue of functions for the users of an application (owner request, 2026-12-11).

``scripts/catalogo_funcionalidades.py <app>`` reads ``docs/07-migracion/catalogo/<app>.json``
and writes ``<app>-usuarios.html``: one self-contained page where non-technical users decide,
function by function, whether it stays or is deprecated. The ids stay visible so the answers
trace back to the technical inventory in the JSON. No network.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
SCRIPT = ROOT / "scripts" / "catalogo_funcionalidades.py"
CATALOGO = ROOT / "docs" / "07-migracion" / "catalogo"
DATA = json.loads((CATALOGO / "expedientes.json").read_text(encoding="utf-8"))
IDS = [f"EXP-{n:03d}" for n in range(1, 186)]


def _run(*args: str) -> subprocess.CompletedProcess[str]:
    env = {**os.environ, "PYTHONIOENCODING": "utf-8"}
    return subprocess.run(
        [sys.executable, str(SCRIPT), *args],
        capture_output=True, text=True, encoding="utf-8", check=False, env=env,
    )  # fmt: skip


@pytest.fixture(scope="module")
def page(tmp_path_factory: pytest.TempPathFactory) -> str:
    out = tmp_path_factory.mktemp("catalogo")
    result = _run("expedientes", "--out-dir", str(out))
    assert result.returncode == 0, result.stderr
    return (out / "expedientes-usuarios.html").read_text(encoding="utf-8")


def test_data_is_the_inventory_of_tag_2026_011() -> None:
    assert [f["id"] for f in DATA["funciones"]] == IDS
    assert DATA["fuente"] == "Expedientes, tag 2026-011 (b570d3a)"
    assert {f["area"] for f in DATA["funciones"]} == {a["id"] for a in DATA["areas"]}
    assert not re.search(r"AIza|apiKey|secret|password", json.dumps(DATA), re.I)


def test_every_id_appears_once_in_a_card(page: str) -> None:
    for fid in IDS:
        assert page.count(f'data-id="{fid}"') == 1, fid
        assert page.count(f'<span class="fid">{fid}</span>') == 1, fid


def test_three_options_share_one_name_per_function(page: str) -> None:
    for fid in IDS:
        options = re.findall(rf'<input type="radio" name="d-{fid}" value="(\w+)"', page)
        assert options == ["queda", "depreca", "nose"], fid
    assert page.count("<fieldset>") == page.count("<legend>") == len(IDS)
    for text in (
        "Se queda",
        "Se depreca",
        "No lo sé",
        "Descargar mis respuestas",
        "Imprimir",
    ):
        assert text in page


def test_page_is_self_contained_and_has_no_code(page: str) -> None:
    assert "http" not in page
    assert not re.search(r'(?:src|href)="(?!#)', page)
    assert not re.search(r"src/forms|\.cls|\.bas|\.form\.txt", page)
    assert '<html lang="es">' in page and "width=device-width" in page
    for token in (
        "prefers-reduced-motion",
        ":focus-visible",
        "@media (max-width",
        "@media print",
    ):
        assert token in page


def test_embedded_data_has_the_fields_the_download_needs(page: str) -> None:
    raw = re.search(
        r'<script type="application/json" id="fnlist">(.*?)</script>', page, re.S
    )
    embedded = json.loads(raw.group(1) if raw else "")
    assert embedded["app"] == "expedientes" and embedded["version"] == "2026-011"
    assert [f["id"] for f in embedded["funciones"]] == IDS
    assert set(embedded["funciones"][0]) == {"id", "nombre", "area"}


def test_inline_script_is_valid_javascript(page: str, tmp_path: Path) -> None:
    node = shutil.which("node")
    if node is None:
        pytest.skip("node is not installed")
    script = re.findall(r"<script>(.*?)</script>", page, re.S)
    assert len(script) == 1
    source = tmp_path / "inline.js"
    source.write_text(script[0], encoding="utf-8")
    env = (
        {"SYSTEMROOT": r"C:\Windows"} if sys.platform == "win32" else {}
    )  # unit env is wiped
    result = subprocess.run(
        [node, "--check", str(source)], capture_output=True, text=True, env=env
    )
    assert result.returncode == 0, result.stderr


def test_committed_page_is_up_to_date(page: str) -> None:
    committed = (CATALOGO / "expedientes-usuarios.html").read_text(encoding="utf-8")
    assert committed == page, (
        "regenerate: python scripts/catalogo_funcionalidades.py expedientes"
    )


def test_unknown_app_fails_and_writes_nothing(tmp_path: Path) -> None:
    result = _run("inexistente", "--out-dir", str(tmp_path))
    assert result.returncode == 2
    assert (
        "unknown app 'inexistente'" in result.stderr and "expedientes" in result.stderr
    )
    assert list(tmp_path.iterdir()) == []


def test_help_documents_the_command() -> None:
    result = _run("--help")
    assert result.returncode == 0
    assert "app" in result.stdout and "--out-dir" in result.stdout
