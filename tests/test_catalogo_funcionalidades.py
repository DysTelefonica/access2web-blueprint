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
# app -> (id prefix, number of functions, source recorded in the inventory, version)
APPS = {
    "expedientes": ("EXP", 185, "Expedientes, tag 2026-011 (b570d3a)", "2026-011"),
    "gestionriesgos": (
        "GR", 159, "Gestión de Riesgos, rama 2026-008.2.rc1 (2790b09)", "2026-008.2.rc1",
    ),
}  # fmt: skip


def _run(*args: str) -> subprocess.CompletedProcess[str]:
    env = {**os.environ, "PYTHONIOENCODING": "utf-8"}
    return subprocess.run(
        [sys.executable, str(SCRIPT), *args],
        capture_output=True, text=True, encoding="utf-8", check=False, env=env,
    )  # fmt: skip


@pytest.fixture(scope="module", params=sorted(APPS))
def app(request: pytest.FixtureRequest) -> str:
    return request.param


@pytest.fixture(scope="module")
def data(app: str) -> dict:
    return json.loads((CATALOGO / f"{app}.json").read_text(encoding="utf-8"))


@pytest.fixture(scope="module")
def ids(app: str) -> list[str]:
    prefix, count, _, _ = APPS[app]
    return [f"{prefix}-{n:03d}" for n in range(1, count + 1)]


@pytest.fixture(scope="module")
def page(app: str, tmp_path_factory: pytest.TempPathFactory) -> str:
    out = tmp_path_factory.mktemp("catalogo")
    result = _run(app, "--out-dir", str(out))
    assert result.returncode == 0, result.stderr
    return (out / f"{app}-usuarios.html").read_text(encoding="utf-8")


def test_data_is_the_inventory_of_the_source(app: str, data: dict, ids: list[str]) -> None:
    assert [f["id"] for f in data["funciones"]] == ids
    assert data["app"] == app and data["fuente"] == APPS[app][2]
    assert {f["area"] for f in data["funciones"]} == {a["id"] for a in data["areas"]}
    assert not re.search(r"AIza|apiKey|secret|password", json.dumps(data), re.I)


def test_every_id_appears_once_in_a_card(page: str, ids: list[str]) -> None:
    for fid in ids:
        assert page.count(f'data-id="{fid}"') == 1, fid
        assert page.count(f'<span class="fid">{fid}</span>') == 1, fid


def test_three_options_share_one_name_per_function(page: str, ids: list[str]) -> None:
    for fid in ids:
        options = re.findall(rf'<input type="radio" name="d-{fid}" value="(\w+)"', page)
        assert options == ["queda", "depreca", "nose"], fid
    assert page.count("<fieldset>") == page.count("<legend>") == len(ids)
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


def test_embedded_data_has_the_fields_the_download_needs(
    app: str, page: str, ids: list[str]
) -> None:
    raw = re.search(r'<script type="application/json" id="fnlist">(.*?)</script>', page, re.S)
    embedded = json.loads(raw.group(1) if raw else "")
    assert embedded["app"] == app and embedded["version"] == APPS[app][3]
    assert [f["id"] for f in embedded["funciones"]] == ids
    assert set(embedded["funciones"][0]) == {"id", "nombre", "area"}


def test_inline_script_is_valid_javascript(page: str, tmp_path: Path) -> None:
    node = shutil.which("node")
    if node is None:
        pytest.skip("node is not installed")
    script = re.findall(r"<script>(.*?)</script\s*>", page, re.S | re.I)
    assert len(script) == 1
    source = tmp_path / "inline.js"
    source.write_text(script[0], encoding="utf-8")
    env = {"SYSTEMROOT": r"C:\Windows"} if sys.platform == "win32" else {}  # unit env is wiped
    result = subprocess.run([node, "--check", str(source)], capture_output=True, text=True, env=env)
    assert result.returncode == 0, result.stderr


def test_committed_page_is_up_to_date(app: str, page: str) -> None:
    committed = (CATALOGO / f"{app}-usuarios.html").read_text(encoding="utf-8")
    assert committed == page, f"regenerate: python scripts/catalogo_funcionalidades.py {app}"


def test_search_hint_uses_the_id_prefix_of_the_app(app: str, page: str) -> None:
    assert f'placeholder="Palabra o código {APPS[app][0]}-…"' in page


def test_unknown_app_fails_and_writes_nothing(tmp_path: Path) -> None:
    result = _run("inexistente", "--out-dir", str(tmp_path))
    assert result.returncode == 2
    assert "unknown app 'inexistente'" in result.stderr
    assert all(app in result.stderr for app in APPS)
    assert list(tmp_path.iterdir()) == []


def test_help_documents_the_command() -> None:
    result = _run("--help")
    assert result.returncode == 0
    assert "app" in result.stdout and "--out-dir" in result.stdout
