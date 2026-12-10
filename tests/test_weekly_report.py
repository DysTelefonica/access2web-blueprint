"""Weekly progress report by milestone for management (issue #1802).

``scripts/weekly_report.py`` reads the milestones (``hitos``) of
``docs/07-migracion/seguimiento/fases.json``, the issues labelled
``saneamiento:coexistencia`` and the open ``bloqueado``, ``riesgo`` and
``decision:gerencia`` issues, and writes a weekly snapshot and a single-file HTML
under ``semanal/``. The management view is a funnel: future milestones show no
figures and nothing is reported ahead of its estimated week. These tests feed the
input with ``--from-json``: no network.
"""

from __future__ import annotations

import json
import os
import re
import subprocess
import sys
from pathlib import Path
from typing import Any

import pytest

ROOT = Path(__file__).resolve().parent.parent
SCRIPT = ROOT / "scripts" / "weekly_report.py"
PHASES = ROOT / "docs" / "07-migracion" / "seguimiento" / "fases.json"


def _issue(
    repo: str,
    number: int,
    state: str,
    title: str,
    body: str = "",
    labels: tuple[str, ...] = (),
) -> dict[str, object]:
    return {
        "repository": {"name": repo},
        "number": number,
        "state": state,
        "title": title,
        "url": f"https://github.com/DysTelefonica/{repo}/issues/{number}",
        "body": body,
        "createdAt": "2026-11-20T09:00:00Z",
        "labels": [{"name": label} for label in labels],
    }


def _flagged(
    number: int, title: str, body: str = "", labels: tuple[str, ...] = ()
) -> dict[str, object]:
    issue = _issue("access2web-blueprint", number, "OPEN", title, body, labels)
    del issue["repository"]
    return issue


def _phases(
    tmp_path: Path,
    weeks: dict[str, str],
    replans: dict[str, list[dict[str, str]]] | None = None,
) -> Path:
    definition = json.loads(PHASES.read_text(encoding="utf-8"))
    # These funnels start at block A: the AGEDYS milestone has no issues to close it.
    definition["hitos"] = [h for h in definition["hitos"] if h["id"] != AGEDYS]
    for hito in definition["hitos"]:
        hito.pop("esfuerzo", None)
        hito["semana_estimada"] = weeks.get(hito["id"])
        hito["replanificaciones"] = (replans or {}).get(hito["id"], [])
        hito["tasks"] = []
    path = tmp_path / "fases.json"
    path.write_text(json.dumps(definition), encoding="utf-8")
    return path


def _run(
    tmp_path: Path, data: dict[str, object], date: str, phases: Path = PHASES
) -> subprocess.CompletedProcess[str]:
    source = tmp_path / f"input-{date}.json"
    source.write_text(json.dumps(data), encoding="utf-8")
    out_dir = tmp_path / "out"
    out_dir.mkdir(exist_ok=True)
    command = [sys.executable, str(SCRIPT), "--from-json", str(source), "--date", date]
    command += ["--phases", str(phases), "--out-dir", str(out_dir)]
    env = {**os.environ, "PYTHONIOENCODING": "utf-8"}
    return subprocess.run(
        command, capture_output=True, text=True, encoding="utf-8", check=False, env=env
    )


def _page(tmp_path: Path, date: str) -> str:
    return (tmp_path / "out" / "semanal" / f"{date}.html").read_text(encoding="utf-8")


def _section_text(page: str, heading: str) -> str:
    return page.split(f"<h2>{heading}</h2>", 1)[1].split("</section>", 1)[0]


def _items(page: str, heading: str) -> list[str]:
    return re.findall(r"<li>(.*?)</li>", _section_text(page, heading))


def _with_saneamiento(tmp_path: Path, change: object = None) -> Path:
    """The real fases.json with the fixture saneamiento JSON next to it, optionally changed."""
    folder = tmp_path / "def"
    folder.mkdir(exist_ok=True)
    data = json.loads(SANEAMIENTO.read_text(encoding="utf-8"))
    if callable(change):
        change(data)
    (folder / "saneamiento-por-aplicacion.json").write_text(json.dumps(data), encoding="utf-8")
    phases = folder / "fases.json"
    phases.write_text(PHASES.read_text(encoding="utf-8"), encoding="utf-8")
    return phases


def _rows(page: str) -> dict[str, str]:
    section = _section_text(page, "Saneamiento por aplicación")
    rows = re.findall(r'<tr><th scope="row">(.*?)</th>(.*?)</tr>', section)
    return dict(rows)


def _delete(path: tuple[object, ...]) -> object:
    def change(data: dict[str, object]) -> None:
        target: object = data
        for key in path[:-1]:
            target = target[key]  # type: ignore[index]
        del target[path[-1]]  # type: ignore[attr-defined]

    return change


def _set(path: tuple[object, ...], value: object) -> object:
    def change(data: dict[str, object]) -> None:
        target: object = data
        for key in path[:-1]:
            target = target[key]  # type: ignore[index]
        target[path[-1]] = value  # type: ignore[index]

    return change


BASE_PRUEBAS_RESUMEN = (
    "https://github.com/DysTelefonica/access2web-blueprint/blob/main/docs/07-migracion/"
    "seguimiento/resumen-saneamiento-2026-12-02.md"
)
SANEAMIENTO = ROOT / "tests" / "fixtures" / "weekly_report" / "saneamiento-por-aplicacion.json"
AGEDYS = "2026-11"
IDCORREO = "refactor: dejar de calcular IDCorreo al encolar correos"
PROBLEM = "### Problema y contexto\n\n{}\n\n### Evidencia verificable\n\nOtra cosa."
CLOSED_DECEMBER = "semana del 21 de diciembre de 2026"
REPLANNED_DECEMBER = "semana del 11 de enero de 2027"
FEBRUARY = "Febrero 2027: Saneamiento del bloque central y acceso a datos preparado"


def test_future_hitos_show_no_figures_and_nothing_is_reported_ahead(tmp_path: Path) -> None:
    issues = [
        _issue("BRASS", 7, "open", IDCORREO),
        _issue("Lanzadera", 39, "closed", "feat: módulo de migraciones"),
        _issue("HPS", 3, "closed", "fix: hecha antes de tiempo"),
    ]
    result = _run(tmp_path, {"issues": issues}, "2026-11-25")
    assert result.returncode == 0, result.stderr
    # The real fases.json: one issue plus the static task of the hito, and its replanned week.
    assert f"Hito 2026-12: 0/2 (0 %), {REPLANNED_DECEMBER}, en preparación" in result.stdout
    page = _page(tmp_path, "2026-11-25")
    assert "adelantado" not in page
    assert page.count("<progress") == 1
    assert (
        f'<tr><th scope="row">{FEBRUARY}</th><td></td><td>semana por definir</td>'
        "<td>sin estimar</td></tr>"
    ) in page
    assert "fix: hecha antes de tiempo" not in page


def test_a_hito_without_estimated_week_shows_it_undefined_and_never_closes(
    tmp_path: Path,
) -> None:
    issues = [_issue("BRASS", 7, "closed", IDCORREO), _issue("HPS", 3, "closed", IDCORREO)]
    result = _run(tmp_path, {"issues": issues}, "2027-01-15", _phases(tmp_path, {}))
    assert result.returncode == 0, result.stderr
    current = _section_text(_page(tmp_path, "2027-01-15"), "Hito actual")
    assert "Diciembre 2026" in current
    assert '<span class="rag-pill rag-green">en plazo</span></td><td>semana por definir</td>' in (
        current
    )


@pytest.mark.parametrize(
    ("date", "states", "line"),
    [
        (
            "2026-12-28",
            ("closed", "closed", "open"),
            "Hito 2027-01: 2/3 (67 %), semana del 25 de enero de 2027, en preparación",
        ),
        (
            "2027-01-20",
            ("closed", "closed", "closed"),
            "Hito 2027-01: 3/3 (100 %), semana del 25 de enero de 2027, en plazo",
        ),
    ],
)
def test_the_current_hito_shows_real_progress_and_stays_in_plazo_before_its_week(
    tmp_path: Path, date: str, states: tuple[str, str, str], line: str
) -> None:
    phases = _phases(tmp_path, {"2026-12": "2026-12-21", "2027-01": "2027-01-25"})
    issues = [
        _issue("BRASS", 7, "closed", IDCORREO),
        _issue("Lanzadera", 39, states[0], "feat: migraciones"),
        _issue("Lanzadera", 40, states[1], "fix: clave"),
        _issue("Expedientes", 5, states[2], "fix: fecha"),
    ]
    result = _run(tmp_path, {"issues": issues}, date, phases)
    assert result.returncode == 0, result.stderr
    assert line in result.stdout.splitlines()
    current = _section_text(_page(tmp_path, date), "Hito actual")
    assert "Enero 2027" in current
    assert f'<td class="num">{line.split()[2]}</td>' in current


def test_all_done_in_its_week_closes_the_hito_and_the_next_becomes_current(
    tmp_path: Path,
) -> None:
    phases = _phases(tmp_path, {"2026-12": "2026-12-21"})
    issues = [_issue("BRASS", 7, "closed", IDCORREO), _issue("Lanzadera", 40, "open", "fix")]
    before = _run(tmp_path, {"issues": issues}, "2026-12-20", phases)
    assert f"Hito 2026-12: 1/1 (100 %), {CLOSED_DECEMBER}, en plazo" in before.stdout
    assert "Diciembre 2026" in _section_text(_page(tmp_path, "2026-12-20"), "Hito actual")
    result = _run(tmp_path, {"issues": issues}, "2026-12-21", phases)
    assert f"Hito 2026-12: 1/1 (100 %), {CLOSED_DECEMBER}, cerrado" in result.stdout
    page = _page(tmp_path, "2026-12-21")
    assert "Enero 2027" in _section_text(page, "Hito actual")
    assert (
        '<span class="rag-pill rag-green">cerrado</span></td><td>' + CLOSED_DECEMBER + "</td>"
    ) in _section_text(page, "Todos los hitos")


@pytest.mark.parametrize(
    ("replans", "delay", "listed"),
    [
        (
            [],
            "Motivo del retraso: motivo pendiente de indicar<br />"
            "Nueva semana prevista: semana por definir",
            [],
        ),
        (
            [{"fecha": "2026-12-20", "semana_estimada": "2027-01-11", "motivo": "Baja."}],
            "Motivo del retraso: Baja.<br />Nueva semana prevista: semana del 11 de enero de 2027",
            [
                "Replanificado: de la semana del 14 de diciembre de 2026 a la del "
                "11 de enero de 2027 — Baja."
            ],
        ),
    ],
)
def test_a_hito_past_its_week_with_pending_work_is_delayed_with_the_replan_motivo(
    tmp_path: Path, replans: list[dict[str, str]], delay: str, listed: list[str]
) -> None:
    phases = _phases(tmp_path, {"2026-12": "2026-12-14"}, {"2026-12": replans})
    issues = [_issue("BRASS", 7, "open", IDCORREO)]
    assert _run(tmp_path, {"issues": issues}, "2026-12-16", phases).returncode == 0
    result = _run(tmp_path, {"issues": issues}, "2026-12-28", phases)
    assert result.returncode == 0, result.stderr
    assert result.stdout.startswith("Hito 2026-12: 0/1 (0 %)")
    assert ", retrasado" in result.stdout.splitlines()[0]
    page = _page(tmp_path, "2026-12-28")
    assert delay in _section_text(page, "Hito actual")
    assert _items(page, "Hito actual") == listed


def test_done_and_new_this_week_list_only_issues_of_current_and_past_hitos(
    tmp_path: Path,
) -> None:
    first = [
        _issue("BRASS", 7, "open", "refactor: IDCorreo en BRASS"),
        _issue("Lanzadera", 39, "open", "feat: migraciones"),
    ]
    phases = _phases(tmp_path, {"2026-12": "2026-12-21"})
    result = _run(tmp_path, {"issues": first}, "2026-11-18", phases)
    assert result.returncode == 0, result.stderr
    page = _page(tmp_path, "2026-11-18")
    assert "Primer corte, sin comparación." in _section_text(page, "Hecho esta semana")

    second = [
        _issue("BRASS", 7, "closed", "refactor: IDCorreo en BRASS"),
        _issue("Lanzadera", 39, "closed", "feat: migraciones"),
        _issue("HPS", 3, "open", "refactor: IDCorreo en HPS", PROBLEM.format("Es texto. Más.")),
        _issue("condor", 9, "open", "refactor: IDCorreo en Condor"),
        _issue("BRASS", 10, "open", "refactor: IDCorreo largo", PROBLEM.format("a" * 300 + ".")),
        _issue("Lanzadera", 41, "open", "fix: clave nueva", PROBLEM.format("Nueva.")),
    ]
    result = _run(tmp_path, {"issues": second}, "2026-11-25", phases)
    assert result.returncode == 0, result.stderr
    page = _page(tmp_path, "2026-11-25")
    assert _items(page, "Hecho esta semana") == ["refactor: IDCorreo en BRASS"]
    assert _items(page, "Nuevas esta semana") == [
        f'refactor: IDCorreo largo<span class="motivo">Motivo: {"a" * 199}…</span>',
        'refactor: IDCorreo en Condor<span class="motivo">Motivo: sin motivo indicado</span>',
        'refactor: IDCorreo en HPS<span class="motivo">Motivo: Es texto.</span>',
    ]
    assert "feat: migraciones" not in page
    assert "fix: clave nueva" not in page


def test_the_snapshot_has_one_line_per_record_and_no_issue_bodies(tmp_path: Path) -> None:
    closed = _issue("BRASS", 7, "closed", IDCORREO, PROBLEM.format("Correo duplicado. Más."))
    closed["closedAt"] = "2026-11-24T10:00:00Z"
    issues = [closed, *(_issue("HPS", n, "open", "fix", PROBLEM.format("x.")) for n in range(30))]
    # gh search reports the zero time as closedAt of an open issue.
    issues[1]["closedAt"] = "0001-01-01T00:00:00Z"
    data: dict[str, object] = {
        "issues": issues,
        "riesgo": [_flagged(21, "Riesgo", PROBLEM.format("y."))],
    }
    assert _run(tmp_path, data, "2026-11-25").returncode == 0
    text = (tmp_path / "out" / "semanal" / "2026-11-25.json").read_text(encoding="utf-8")
    snapshot = json.loads(text)
    records = sum(len(v) for v in snapshot.values() if isinstance(v, list))
    assert len(text.splitlines()) <= records + 15
    assert '"body"' not in text and "Problema y contexto" not in text
    assert snapshot["issues"][0] == {
        "key": "BRASS#7",
        "state": "closed",
        "hito": "2026-12",
        "title": IDCORREO,
        "url": "https://github.com/DysTelefonica/BRASS/issues/7",
        "createdAt": "2026-11-20T09:00:00Z",
        "closedAt": "2026-11-24T10:00:00Z",
        "labels": [],
        "motivo": "Correo duplicado.",
    }
    assert snapshot["issues"][1]["closedAt"] is None


def test_criterion_3_blockers_risks_and_decisions_are_listed_whatever_their_hito(
    tmp_path: Path,
) -> None:
    blocked_body = PROBLEM.format("Falta la copia de producción.")
    blueprint_blocker = _flagged(20, "Copia de referencia", labels=("bloqueado",))
    blueprint_blocker["comments"] = [{"body": "Primero."}, {"body": "Esperando. Luego."}]
    data: dict[str, object] = {
        "issues": [
            _issue("Lanzadera", 40, "open", "fix: clave", blocked_body, ("bloqueado",)),
            _issue("Lanzadera", 39, "closed", "feat: hecha", labels=("bloqueado",)),
        ],
        "bloqueado": [blueprint_blocker],
        "riesgo": [_flagged(21, "Dependencia de dos personas", labels=("riesgo", "riesgo:alto"))],
        "decision:gerencia": [
            _flagged(22, "Elegir la fecha del ensayo", PROBLEM.format("Hay dos fechas."))
        ],
    }
    assert _run(tmp_path, data, "2026-11-18").returncode == 0
    risks = data["riesgo"]
    assert isinstance(risks, list)
    risks.append(_flagged(23, "Baja de un aplicador", labels=("riesgo",)))
    result = _run(tmp_path, data, "2026-11-25")
    assert result.returncode == 0, result.stderr
    page = _page(tmp_path, "2026-11-25")
    assert _items(page, "Bloqueos") == [
        'Copia de referencia<span class="motivo">Motivo: Esperando.</span>',
        'fix: clave<span class="motivo">Motivo: Falta la copia de producción.</span>',
    ]
    assert _items(page, "Riesgos") == [
        '<span class="rag-pill rag-red">alto</span> Dependencia de dos personas',
        '<span class="rag-pill rag-grey">sin nivel</span> Baja de un aplicador '
        '<span class="rag-pill rag-violet">nuevo</span>',
    ]
    assert _items(page, "Decisiones que necesitamos") == [
        'Elegir la fecha del ensayo<span class="motivo">Motivo: Hay dos fechas.</span>'
    ]


def test_criterion_4_the_report_is_one_html_file_without_external_resources(
    tmp_path: Path,
) -> None:
    data: dict[str, object] = {
        "issues": [],
        "decision:gerencia": [_flagged(22, "<script>alert(1)</script>")],
    }
    result = _run(tmp_path, data, "2026-11-25")
    assert result.returncode == 0, result.stderr
    assert sorted(p.name for p in (tmp_path / "out" / "semanal").iterdir()) == [
        "2026-11-25.html",
        "2026-11-25.json",
    ]
    page = _page(tmp_path, "2026-11-25")
    assert "<link" not in page
    assert "src=" not in page
    assert "<style>" in page and "--color-brand" in page
    assert "&lt;script&gt;alert(1)&lt;/script&gt;" in page
    assert "<script>" not in page
    assert '<html lang="es">' in page


def test_the_inlined_stylesheets_keep_every_declaration_in_fewer_lines(
    tmp_path: Path,
) -> None:
    """The report inlines four stylesheets: the rules go in one line each."""
    data: dict[str, object] = {"issues": [], "decision:gerencia": []}
    result = _run(tmp_path, data, "2026-11-25")
    assert result.returncode == 0, result.stderr
    page = _page(tmp_path, "2026-11-25")
    style = re.search(r"<style>(.*?)</style>", page, re.S)
    assert style, "the report has no styles"
    block = style.group(1)
    sources = [
        ROOT / "docs" / "uat" / "assets" / "style-base.css",
        ROOT / "docs" / "07-migracion" / "seguimiento" / "avance.css",
        ROOT / "docs" / "07-migracion" / "seguimiento" / "semanal.css",
        ROOT / "docs" / "07-migracion" / "seguimiento" / "ficha-proyecto.css",
    ]
    assert block.count("{") == sum(
        path.read_text(encoding="utf-8").count("{") for path in sources
    ), "a rule was lost"
    assert block.count("}") == sum(
        path.read_text(encoding="utf-8").count("}") for path in sources
    ), "a rule was lost"
    assert len(block.splitlines()) < sum(
        len(path.read_text(encoding="utf-8").splitlines()) for path in sources
    )


def test_the_report_starts_with_the_shared_project_card(tmp_path: Path) -> None:
    """The management view carries the shared project card in front."""
    data: dict[str, object] = {"issues": [], "decision:gerencia": []}
    result = _run(tmp_path, data, "2026-11-25")
    assert result.returncode == 0, result.stderr
    page = _page(tmp_path, "2026-11-25")
    card = (ROOT / "docs" / "07-migracion" / "seguimiento" / "ficha-proyecto.html").read_text(
        encoding="utf-8"
    )
    assert "Ficha base del proyecto" in card, "the card has no title"
    assert "Ficha base del proyecto" in page, "the card is not in the report"
    assert "a2w-ficha" in page, "the card styles are not in the report"
    assert page.index("a2w-ficha") < page.index("Seguimiento semanal")


def test_the_report_links_the_tracking_index_before_the_current_hito(tmp_path: Path) -> None:
    """Issue #1907: the management view opens the index to widen the view."""
    result = _run(tmp_path, {"issues": [], "decision:gerencia": []}, "2026-11-25")
    assert result.returncode == 0, result.stderr
    page = _page(tmp_path, "2026-11-25")
    link = '<a href="../index.html">Ampliar la vista: índice del seguimiento</a>'
    glossary = '<a href="../glosario.html">Glosario: qué significa cada término</a>'
    assert page.index("</header>") < page.index(link) < page.index(glossary)
    assert page.index(glossary) < page.index("<section", page.index("</header>"))


def test_a_phase_one_group_in_no_hito_fails_naming_it_and_writes_nothing(tmp_path: Path) -> None:
    definition = json.loads(PHASES.read_text(encoding="utf-8"))
    next(h for h in definition["hitos"] if h["id"] == "2027-01")["groups"].remove("Condor")
    phases = tmp_path / "fases.json"
    phases.write_text(json.dumps(definition), encoding="utf-8")
    result = _run(tmp_path, {"issues": []}, "2026-11-25", phases)
    assert result.returncode == 2
    assert "Condor" in result.stderr
    assert list((tmp_path / "out").iterdir()) == []


def test_the_effort_of_every_hito_is_shown_with_its_observaciones_or_sin_estimar(
    tmp_path: Path,
) -> None:
    definition = json.loads(PHASES.read_text(encoding="utf-8"))
    # The test pins the state of the hito it checks; the real progress must not move it.
    for task in next(h for h in definition["hitos"] if h["id"] == AGEDYS)["tasks"]:
        task["done"] = False
    february = next(h for h in definition["hitos"] if h["id"] == "2027-02")
    february["esfuerzo"] = {"jornadas": 1, "observaciones": "Una <b>tarea</b>."}
    phases = tmp_path / "fases.json"
    phases.write_text(json.dumps(definition), encoding="utf-8")
    result = _run(
        tmp_path, {"issues": [_issue("BRASS", 7, "open", IDCORREO)]}, "2026-11-27", phases
    )
    assert result.returncode == 0, result.stderr
    assert f"Hito {AGEDYS}: 0/2 (0 %), semana del 7 de diciembre de 2026, en preparación" in (
        result.stdout
    )
    page = _page(tmp_path, "2026-11-27")
    assert "Noviembre 2026: AGEDYS y AGEDYS ECO testeables" in _section_text(page, "Hito actual")
    summary = _section_text(page, "Todos los hitos")
    assert "<th>Esfuerzo</th>" in summary
    assert (
        '<td>10 jornadas<span class="motivo">AGEDYS y AGEDYS ECO no tienen pruebas automáticas'
    ) in summary
    # A future milestone shows no figures, but it shows its effort.
    assert (
        f'<tr><th scope="row">{FEBRUARY}</th><td></td><td>semana por definir</td>'
        '<td>1 jornada<span class="motivo">Una &lt;b&gt;tarea&lt;/b&gt;.</span></td></tr>'
    ) in summary
    assert (
        '<tr><th scope="row">Diciembre 2026: Vía de entrega en verde y arranque del '
        f"saneamiento</th><td></td><td>{REPLANNED_DECEMBER}</td><td>sin estimar</td></tr>"
    ) in summary


def test_hitos_without_effort_still_render_as_before_with_sin_estimar(tmp_path: Path) -> None:
    phases = _phases(tmp_path, {"2026-12": "2026-12-21"})
    result = _run(
        tmp_path, {"issues": [_issue("BRASS", 7, "open", IDCORREO)]}, "2026-11-25", phases
    )
    assert result.returncode == 0, result.stderr
    assert f"Hito 2026-12: 0/1 (0 %), {CLOSED_DECEMBER}, en preparación" in result.stdout
    summary = _section_text(_page(tmp_path, "2026-11-25"), "Todos los hitos")
    assert summary.count("<td>sin estimar</td></tr>") == summary.count("<tr><th scope") == 6


@pytest.mark.parametrize(
    ("effort", "problem"),
    [
        ({"jornadas": -1, "observaciones": "x"}, "jornadas"),
        ({"jornadas": 1.5, "observaciones": "x"}, "jornadas"),
        ({"jornadas": "10", "observaciones": "x"}, "jornadas"),
        ({"jornadas": True, "observaciones": "x"}, "jornadas"),
        ({"observaciones": "x"}, "jornadas"),
        ({"jornadas": 3}, "observaciones"),
        ({"jornadas": 3, "observaciones": "  "}, "observaciones"),
        ({"jornadas": 3, "observaciones": "x", "horas": 24}, "horas"),
        (10, "object"),
    ],
)
def test_an_invalid_effort_fails_naming_the_hito_and_writes_nothing(
    tmp_path: Path, effort: object, problem: str
) -> None:
    definition = json.loads(PHASES.read_text(encoding="utf-8"))
    next(h for h in definition["hitos"] if h["id"] == "2027-01")["esfuerzo"] = effort
    phases = tmp_path / "fases.json"
    phases.write_text(json.dumps(definition), encoding="utf-8")
    result = _run(tmp_path, {"issues": []}, "2026-11-25", phases)
    assert result.returncode == 2
    assert "hito 2027-01" in result.stderr
    assert problem in result.stderr
    assert result.stdout == ""
    assert list((tmp_path / "out").iterdir()) == []


def test_a_base_pruebas_solo_control_shows_amber_and_requires_evidence(tmp_path: Path) -> None:
    estado = ("aplicaciones", 1, "base_pruebas", "estado")
    phases = _with_saneamiento(tmp_path, _set(estado, "solo control"))
    result = _run(tmp_path, {"issues": []}, "2026-11-25", phases)
    assert result.returncode == 0, result.stderr
    cell = _rows(_page(tmp_path, "2026-11-25"))["No Conformidades"]
    assert '<span class="rag-pill rag-amber">solo control</span>' in cell

    def without_evidence(data: dict[str, Any]) -> None:
        app = data["aplicaciones"][1]["base_pruebas"]
        app["estado"] = "solo control"
        del app["evidencia"]

    other = tmp_path / "other"
    other.mkdir()
    result = _run(other, {"issues": []}, "2026-11-25", _with_saneamiento(other, without_evidence))
    assert result.returncode == 2
    assert "No Conformidades: base_pruebas: missing evidencia" in result.stderr


def test_the_saneamiento_card_follows_the_current_hito_with_pills_that_carry_text(
    tmp_path: Path,
) -> None:
    result = _run(tmp_path, {"issues": []}, "2026-11-25", _with_saneamiento(tmp_path))
    assert result.returncode == 0, result.stderr
    page = _page(tmp_path, "2026-11-25")
    assert page.index("<h2>Hito actual</h2>") < page.index("<h2>Saneamiento por aplicación</h2>")
    assert page.index("<h2>Saneamiento por aplicación</h2>") < page.index("<h2>Todos los hitos")
    section = _section_text(page, "Saneamiento por aplicación")
    assert "Corte 2 de diciembre de 2026 · Cola de correo: 1 de 2 listas" in section
    rows = _rows(page)
    assert list(rows) == ["AGEDYS ECO", "No Conformidades", "SICA", "Automatización (servidor)"]
    eco = rows["AGEDYS ECO"]
    assert (
        "<th>Saneamiento: fecha estimada</th><th>Base de pruebas y control de backend</th>"
        "<th>Fase 0</th>"
    ) in section
    assert (
        '<td><span class="rag-pill rag-green">pruebas y control</span> <a href="'
        f'{BASE_PRUEBAS_RESUMEN}">resumen</a><span class="motivo">al empezar: sin pruebas ni '
        "control</span></td>"
    ) in eco
    assert '<span class="rag-pill rag-red">sin pruebas ni control</span>' in rows["SICA"]
    assert (
        '<td><span class="rag-pill rag-grey">sin medir</span></td><td>no aplica'
        in rows["Automatización (servidor)"]
    )
    assert (
        "<b>Base de pruebas y control de backend</b> La aplicación tiene pruebas automáticas y "
        "elige con qué datos trabaja sin tocar el código."
    ) in section
    assert (
        '<td><b>2/3</b><span class="rag-pill rag-amber">parcial</span> <a href="https://github.com/'
        'DysTelefonica/access2web-blueprint/blob/main/docs/07-migracion/fase-0/agedys-eco.md">'
        'ficha</a><span class="motivo">ficha · issues 19/19 · cerradas 16/22</span></td>'
    ) in eco
    assert (
        '<td><b>7/12</b><span class="rag-pill rag-amber">parcial</span> <a href='
        '"https://github.com/DysTelefonica/AGEDYS_ECO/issues/22#issuecomment-7308875905">informe</a>'
        '<span class="motivo">3 pendientes · 1 parcial · 1 sin medir</span></td>'
    ) in eco
    # Citrix is not measured: it says so, never a 0 that reads as measured and failed.
    assert '<td><b>—/6</b><span class="rag-pill rag-grey">sin medir</span></td>' in eco
    assert "0/6" not in section
    assert '<span class="rag-pill rag-amber">carpeta lista</span>' in eco
    assert '<span class="rag-pill rag-green">sí</span> <a href=' in eco
    assert (
        '<span class="rag-pill rag-green">✔ certificada salvo correo</span>'
        in rows["No Conformidades"]
    )
    assert '<b>0/12</b><span class="rag-pill rag-red">pendiente</span>' in rows["SICA"]
    assert "<td>no escribe</td>" in rows["SICA"]
    assert section.count('<tbody class="servidor">') == 1
    servidor = section.split('<tbody class="servidor">', 1)[1]
    assert "Automatización (servidor)" in servidor and "SICA" not in servidor
    assert '<td><span class="rag-pill rag-grey">sin medir</span> <a href=' in servidor


def test_the_saneamiento_dates_come_only_from_the_hitos_of_fases_json(tmp_path: Path) -> None:
    result = _run(tmp_path, {"issues": []}, "2026-11-25", _with_saneamiento(tmp_path))
    assert result.returncode == 0, result.stderr
    page = _page(tmp_path, "2026-11-25")
    section = _section_text(page, "Saneamiento por aplicación")
    rows = _rows(page)
    assert (
        '<td>mar. 2027<span class="motivo">AGEDYS y AGEDYS ECO testeables: '
        "30 nov.–11 dic. 2026</span></td>"
    ) in rows["AGEDYS ECO"]
    assert "<td>feb. 2027</td>" in rows["No Conformidades"]
    for name in ("SICA", "Automatización (servidor)"):
        assert "<td>sin fecha: decisión pendiente</td>" in rows[name]
    assert (
        "cambio común previsto: semana del 11 de enero de 2027, replanificado (hito 2026-12)"
    ) in section
    assert "Ensayo en Citrix con todos los datos: abril 2027 (hito 2027-04)" in section
    assert "Listos para el traslado: mayo 2027 (hito 2027-05)" in section
    assert (
        "1 aplicación fuera del alcance de los seis meses también tiene que funcionar en "
        "Citrix con el backend común: falta fijar su ventana"
    ) in section


@pytest.mark.parametrize(
    ("change", "problem"),
    [
        (_set(("aplicaciones", 0, "certificacion", "estado"), "casi"), "AGEDYS ECO: certificacion"),
        (_set(("aplicaciones", 2, "cola_correo", "estado"), "quizá"), "SICA: cola_correo"),
        (
            _delete(("aplicaciones", 0, "base_pruebas")),
            "AGEDYS ECO: missing keys ['base_pruebas']",
        ),
        (_set(("aplicaciones", 2, "base_pruebas", "estado"), "casi"), "SICA: base_pruebas"),
        (
            _set(("aplicaciones", 1, "base_pruebas", "evidencia"), None),
            "No Conformidades: base_pruebas: missing evidencia",
        ),
        (
            _set(("aplicaciones", 0, "fase0", "hecho"), 4),
            "AGEDYS ECO: fase0: hecho 4 is greater than total 3",
        ),
        (
            _set(("aplicaciones", 1, "postgresql", "evidencia"), None),
            "No Conformidades: postgresql: missing evidencia",
        ),
        (
            _set(("aplicaciones", 0, "certificacion", "evidencia"), {"x": "C:/x.md"}),
            "AGEDYS ECO: certificacion: evidencia must map labels to GitHub URLs",
        ),
        (_set(("aplicaciones", 1, "hito"), "2027-13"), "No Conformidades: unknown hito 2027-13"),
        (_set(("hitos_comunes", "citrix"), "2026-04"), "hitos_comunes: unknown hito 2026-04"),
        (_set(("cola_correo", "listos"), 2), "cola_correo: listos 2"),
    ],
)
def test_an_invalid_saneamiento_json_fails_naming_the_problem_and_writes_nothing(
    tmp_path: Path, change: object, problem: str
) -> None:
    result = _run(tmp_path, {"issues": []}, "2026-11-25", _with_saneamiento(tmp_path, change))
    assert result.returncode == 2
    assert "saneamiento-por-aplicacion.json" in result.stderr
    assert problem in result.stderr
    assert result.stdout == ""
    assert list((tmp_path / "out").iterdir()) == []


def test_without_the_saneamiento_json_the_card_and_its_snapshot_key_are_omitted(
    tmp_path: Path,
) -> None:
    result = _run(tmp_path, {"issues": []}, "2026-11-25", _phases(tmp_path, {}))
    assert result.returncode == 0, result.stderr
    assert "Saneamiento por aplicación" not in _page(tmp_path, "2026-11-25")
    snapshot = json.loads((tmp_path / "out" / "semanal" / "2026-11-25.json").read_text("utf-8"))
    assert "saneamiento" not in snapshot


def test_the_snapshot_keeps_the_figures_of_each_app_one_line_each(tmp_path: Path) -> None:
    result = _run(tmp_path, {"issues": []}, "2026-11-25", _with_saneamiento(tmp_path))
    assert result.returncode == 0, result.stderr
    text = (tmp_path / "out" / "semanal" / "2026-11-25.json").read_text(encoding="utf-8")
    rows = json.loads(text)["saneamiento"]
    assert [row["aplicacion"] for row in rows] == [
        "AGEDYS ECO", "No Conformidades", "SICA", "Automatización (servidor)"
    ]  # fmt: skip
    assert rows[0] == {
        "aplicacion": "AGEDYS ECO",
        "fase0": {"hecho": 2, "total": 3},
        "postgresql": {"hecho": 7, "total": 12, "pendientes": 3, "parciales": 1, "sin_medir": 1},
        "citrix": {"hecho": 0, "total": 6, "sin_medir": 6},
        "certificacion": "carpeta lista",
        "cola_correo": "sí",
        "base_pruebas": "pruebas y control",
    }
    assert rows[3]["base_pruebas"] == "sin medir"
    assert rows[3]["fase0"] == "no aplica"
    assert rows[3]["postgresql"] == {"estado": "sin medir"}
    assert json.dumps(rows[1], ensure_ascii=False) in text


def test_criterion_5_the_local_skill_is_linked_from_the_local_part_of_agents_md() -> None:
    agents = (ROOT / "AGENTS.md").read_text(encoding="utf-8")
    local = agents.split("<!-- /personal-skills:slice:access2web-blueprint -->", 1)[1]
    assert "skills/a2w-seguimiento-semanal/SKILL.md" in local
    assert "informe semanal" in local
    skill = (ROOT / "skills" / "a2w-seguimiento-semanal" / "SKILL.md").read_text(encoding="utf-8")
    assert "description: 'Trigger: informe semanal, reunión semanal con la gerencia" in skill


def test_a_not_planned_issue_is_left_out_of_the_counts_and_listed_in_the_snapshot(
    tmp_path: Path,
) -> None:
    dropped = {**_issue("SICA", 3, "closed", "fix: retirada"), "stateReason": "NOT_PLANNED"}
    issues = [_issue("BRASS", 7, "open", IDCORREO), dropped]
    phases = _phases(tmp_path, {"2026-12": "2026-12-21"})
    result = _run(tmp_path, {"issues": issues}, "2026-12-11", phases)
    assert result.returncode == 0, result.stderr
    assert result.stdout.startswith("Hito 2026-12: 0/1 (0 %)")
    snapshot = json.loads((tmp_path / "out" / "semanal" / "2026-12-11.json").read_text("utf-8"))
    assert [i["key"] for i in snapshot["issues"]] == ["BRASS#7"]
    assert [i["key"] for i in snapshot["descartadas"]] == ["SICA#3"]
    assert "SICA" not in _page(tmp_path, "2026-12-11")
