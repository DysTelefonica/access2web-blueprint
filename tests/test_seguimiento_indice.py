"""Index of the migration tracking: eagle view first, detail on demand (issue #1907)."""

from __future__ import annotations

import json
import os
import re
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SCRIPT = ROOT / "scripts" / "seguimiento_indice.py"
TRACKING = ROOT / "docs" / "07-migracion" / "seguimiento"
BLOB = "https://github.com/DysTelefonica/access2web-blueprint/blob/main/docs/07-migracion/"
CONDOR = "https://github.com/DysTelefonica/CONDOR/issues/"
RESUMEN = "resumen-saneamiento-2026-12-02"
PHASES = {
    "phases": [
        {"id": 0, "name": "Inventario", "status": "revisada", "tasks": []},
        {"id": 1, "name": "Saneamiento en Access", "status": "en curso", "tasks": []},
        {"id": 2, "name": "Unificar el acceso a datos", "status": "pendiente", "tasks": []},
        {"id": 3, "name": "Ensayo en Citrix", "status": "en curso", "tasks": []},
    ],
    "hitos": [{"id": "2027-01", "name": "Primeras aplicaciones", "start": "2027-01-01",
               "end": "2027-01-31", "replanificaciones": []}],
}  # fmt: skip
MEASURED = {
    "nombre": "Condor", "hito": "2027-01", "frena": "Nueve generadores por sustituir.",
    "fase0": {"hecho": 2, "total": 3, "evidencia": {"ficha": BLOB + "fase-0/condor.md"}},
    "postgresql": {"hecho": 1, "total": 12, "sin_medir": 11,
                   "evidencia": {"informe": CONDOR + "7"}},
    "citrix": {"hecho": 0, "total": 6, "sin_medir": 6},
    "certificacion": {"estado": "carpeta lista", "evidencia": {"evidencia": CONDOR + "9"}},
    "cola_correo": {"estado": "no", "evidencia": {"issue": CONDOR + "5"}},
    "base_pruebas": {"estado": "pruebas y control",
                     "evidencia": {"resumen": BLOB + "seguimiento/"
                                              "resumen-saneamiento-2026-12-02.md"}},
}  # fmt: skip
UNMEASURED = {
    "nombre": "Registro", "hito": None, "frena": "Por empezar.", "citrix": "no aplica",
    "fase0": {"hecho": 0, "total": 3, "sin_medir": 3},
    "postgresql": {"hecho": 0, "total": 12, "sin_medir": 12},
    "certificacion": {"estado": "pendiente"}, "cola_correo": {"estado": "no escribe"},
    "base_pruebas": {"estado": "sin medir"},
}  # fmt: skip
RESUMEN_MD = """# Resumen para dirección
> Foto fija con corte del 2 de diciembre.
**Para qué es**

El objetivo es **llegar** a `PostgreSQL`:
- las aplicaciones en Citrix;
- los datos en Linux.
1. **Arnés.** Primero las pruebas.
| Aplicación | Ahora |
|---|---|
| Condor | en curso |
Detalle en [semanal/2026-12-02.html](semanal/2026-12-02.html) y en https://github.com/DysTelefonica/access2web-blueprint/issues/1854
"""


def _tracking(tmp_path: Path, apps: list[dict[str, object]]) -> Path:
    tracking = tmp_path / "07-migracion" / "seguimiento"
    (tracking / "semanal").mkdir(parents=True)
    writers = sum(app["cola_correo"]["estado"] == "no" for app in apps)  # type: ignore[index]
    saneamiento = {
        "corte": "2026-12-02", "nota": "Versión manual.", "aplicaciones": apps,
        "cola_correo": {"escritores": writers, "listos": 0, "hito": "2027-01",
                        "evidencia": {"#1740": "https://github.com/DysTelefonica/x/issues/1"}},
        "hitos_comunes": {"citrix": "2027-01", "certificacion": "2027-01"},
    }  # fmt: skip
    files = {
        "fases.json": json.dumps(PHASES),
        "saneamiento-por-aplicacion.json": json.dumps(saneamiento),
        "semanal/2026-11-26.html": "", "semanal/2026-12-02.html": "", "avance.html": "",
        f"{RESUMEN}.md": RESUMEN_MD, "../hallazgos-saneamiento.md": "# Hallazgos\n",
        "glosario.md": "# Glosario\n\n| Término | Qué significa |\n|---|---|\n| Hito | El mes. |\n",
    }  # fmt: skip
    for name, content in files.items():
        (tracking / name).write_text(content, encoding="utf-8")
    return tracking


def _run(tracking: Path, out_dir: Path | None = None) -> subprocess.CompletedProcess[str]:
    command = [sys.executable, str(SCRIPT), "--tracking-dir", str(tracking)]
    command += ["--out-dir", str(out_dir)] if out_dir else []
    env = {**os.environ, "PYTHONIOENCODING": "utf-8"}
    return subprocess.run(command, capture_output=True, text=True, encoding="utf-8",
                          check=False, env=env, timeout=60)  # fmt: skip


def _index(tmp_path: Path, apps: list[dict[str, object]]) -> str:
    tracking = _tracking(tmp_path, apps)
    result = _run(tracking)
    assert result.returncode == 0, result.stderr
    return (tracking / "index.html").read_text(encoding="utf-8")


def _app_block(page: str, name: str) -> str:
    return page.split(f"<summary>{name}</summary>", 1)[1].split("</details>", 1)[0]


def test_eagle_view_links_reports_and_generated_glossary_and_every_phase(tmp_path: Path) -> None:
    eagle = _index(tmp_path, [MEASURED]).split("<details", 1)[0]
    for href in ("semanal/2026-12-02.html", "avance.html", f"{RESUMEN}.html"):
        assert f'href="{href}"' in eagle
    assert '<a href="glosario.html">Glosario: qué significa cada término</a>' in eagle
    glossary = next(tmp_path.rglob("glosario.html")).read_text(encoding="utf-8")
    assert "<h1>Glosario</h1>" in glossary and "<tr><td>Hito</td><td>El mes.</td></tr>" in glossary
    assert "2026-11-26" not in eagle and "Condor" not in eagle
    for phase in PHASES["phases"]:
        assert re.search(rf"{phase['name']}</th><td>.*?{phase['status']}", eagle), phase


def test_only_registered_phases_get_a_detail_block_and_it_is_collapsed(tmp_path: Path) -> None:
    page = _index(tmp_path, [MEASURED])
    tags = re.findall(r"<details[^>]*>", page)
    assert tags and not [tag for tag in tags if re.search(r"\bopen\b", tag)]
    blocks = re.findall(r'<details class="fase[^>]*>\s*<summary>(.*?)</summary>', page)
    assert blocks == ["Detalle de la fase 1. Saneamiento en Access"]
    details = dict(re.findall(r"\d\. ([^<]+)</th><td>.*?</td><td>(.*?)</td></tr>", page))
    assert details == {
        "Inventario": "",
        "Saneamiento en Access": '<a href="#fase-1">ver detalle</a>',
        "Unificar el acceso a datos": "detalle cuando empiece la fase",
        "Ensayo en Citrix": "",
    }


def test_each_application_has_its_states_and_evidence_links_or_sin_medir(tmp_path: Path) -> None:
    page = _index(tmp_path, [MEASURED, UNMEASURED])
    condor, registro = _app_block(page, "Condor"), _app_block(page, "Registro")
    assert "2/3" in condor and "1/12" in condor and "carpeta lista" in condor
    assert "Nueve generadores por sustituir." in condor and BLOB not in condor
    evidence = re.compile(r"<li>([^<:]+): (.*?)</li>")
    assert evidence.findall(condor) == [
        ("Ficha de fase 0", '<a href="../fase-0/condor.md">ficha</a>'),
        ("Informe de PostgreSQL", f'<a href="{CONDOR}7">informe</a>'),
        ("Issue de certificación", f'<a href="{CONDOR}9">evidencia</a>'),
    ]
    assert [link for _, link in evidence.findall(registro)] == ["sin medir"] * 3


def test_cli_writes_the_pages_deterministically_and_converts_the_summary(tmp_path: Path) -> None:
    tracking = _tracking(tmp_path, [MEASURED, UNMEASURED])
    names = ("index.html", f"{RESUMEN}.html", "glosario.html")
    runs = []
    for _ in range(2):
        assert _run(tracking).returncode == 0
        runs.append([(tracking / name).read_bytes() for name in names])
    assert runs[0] == runs[1]
    summary = (tracking / f"{RESUMEN}.html").read_text(encoding="utf-8")
    url = "https://github.com/DysTelefonica/access2web-blueprint/issues/1854"
    for fragment in (
        "<style>",
        "<h1>Resumen para dirección</h1>",
        "<blockquote><p>Foto fija con corte del 2 de diciembre.</p></blockquote>",
        "<p><strong>Para qué es</strong></p>",
        "<strong>llegar</strong> a <code>PostgreSQL</code>:</p>",
        "<ul>\n<li>las aplicaciones en Citrix;</li>\n<li>los datos en Linux.</li>\n</ul>",
        "<ol>\n<li><strong>Arnés.</strong> Primero las pruebas.</li>",
        "<thead><tr><th>Aplicación</th><th>Ahora</th></tr></thead><tbody><tr><td>Condor</td>",
        '<a href="semanal/2026-12-02.html">semanal/2026-12-02.html</a>',
        f'<a href="{url}">{url}</a>',
    ):
        assert fragment in summary
    assert "<link" not in summary


def test_real_tracking_files_generate_the_committed_pages(tmp_path: Path) -> None:
    result = _run(TRACKING, tmp_path)
    assert result.returncode == 0, result.stderr
    for name in ("index.html", f"{RESUMEN}.html", "glosario.html"):
        committed = (TRACKING / name).read_text(encoding="utf-8").replace("\r\n", "\n")
        assert (tmp_path / name).read_text(encoding="utf-8") == committed, name
