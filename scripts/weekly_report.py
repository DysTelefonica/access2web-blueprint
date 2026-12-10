#!/usr/bin/env python3
"""Generate the weekly progress report by milestone for management (issue #1802).

Reads the milestones (``hitos``) and phases of
``docs/07-migracion/seguimiento/fases.json``, the issues labelled for phase 1 and
the open ``bloqueado``, ``riesgo`` and ``decision:gerencia`` issues, and writes:

- ``semanal/AAAA-MM-DD.json``: the snapshot of the cut, one line per record,
  compared next week;
- ``semanal/AAAA-MM-DD.html``: one self-contained page for management;
- ``avance.md`` and ``avance.html``, the internal view of ``migration_progress.py``.

The management view is a funnel. The current milestone is the first one not
declared closed, and a milestone is declared closed only when all its work is done
and the cut reaches its estimated week (``semana_estimada``, or the week of its
last ``replanificaciones`` entry). A milestone counts its issues, the static tasks of
its ``phases`` and its own ``tasks``. Future milestones show no figures; done and new
issues are listed only for the current and closed milestones; a milestone past its
first estimated week with work pending is delayed. Every milestone shows its
optional ``esfuerzo`` (days and why) or «sin estimar». Every phase-1 group must
belong to exactly one milestone; everything is validated before anything is
written.

When ``saneamiento-por-aplicacion.json`` sits next to ``fases.json``, the page adds
the card «Saneamiento por aplicación» (test harness and backend control, four
blocks and the mail queue per application, each with its evidence) and the
snapshot adds its figures under ``saneamiento``. Its dates come only from hito ids
of ``fases.json``.

Exit codes:
    0  report written
    2  invalid input (group in no milestone or in several, invalid esfuerzo or
       saneamiento JSON, gh or JSON error)
"""

from __future__ import annotations

import datetime
import html
import json
import re
import sys
from pathlib import Path
from typing import Any

import migration_progress as mp

BLUEPRINT = "access2web-blueprint"
FLAG_LABELS = ("bloqueado", "riesgo", "decision:gerencia")
WEEK = datetime.timedelta(days=7)
MOTIVO_MAX = 200
NO_MOTIVO = "sin motivo indicado"
NO_DELAY_MOTIVO = "motivo pendiente de indicar"
NO_EFFORT = "sin estimar"
FIRST_CUT = "Primer corte, sin comparación."
PROBLEM_HEADING = "### Problema y contexto"
SNAPSHOT_NAME = re.compile(r"^\d{4}-\d{2}-\d{2}\.json$")
STYLE_SOURCES = (
    mp.ROOT / "docs" / "uat" / "assets" / "style-base.css",
    mp.TRACKING_DIR / "avance.css",
    mp.TRACKING_DIR / "semanal.css",
    mp.TRACKING_DIR / "ficha-proyecto.css",
)
FICHA = mp.TRACKING_DIR / "ficha-proyecto.html"
MONTHS = (
    "enero", "febrero", "marzo", "abril", "mayo", "junio",
    "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre",
)  # fmt: skip
STATUS_PILL = {
    "cerrado": "rag-green",
    "en plazo": "rag-green",
    "en preparación": "rag-grey",
    "retrasado": "rag-red",
}
RISK_PILL = {"alto": "rag-red", "medio": "rag-amber", "bajo": "rag-green", "sin nivel": "rag-grey"}
SANEAMIENTO_NAME = "saneamiento-por-aplicacion.json"
NO_APLICA = "no aplica"
SIN_MEDIR = "sin medir"
NO_DATE = "sin fecha: decisión pendiente"
CERTIFICACION_PILL = {
    "certificada": "rag-green",
    "certificada salvo correo": "rag-green",
    "carpeta lista": "rag-amber",
    "pendiente": "rag-red",
    NO_APLICA: "",
}
BASE_PRUEBAS_PILL = {
    "pruebas y control": "rag-green",
    "solo control": "rag-amber",
    "sin pruebas ni control": "rag-red",
    SIN_MEDIR: "rag-grey",
    NO_APLICA: "",
}
COLA_PILL = {"sí": "rag-green", "no": "rag-red", "no escribe": "", NO_APLICA: ""}
COUNT_KEYS = ("hecho", "total", "pendientes", "parciales", "sin_medir")
BLOCKS = ("fase0", "postgresql", "citrix")
APP_KEYS = {
    "nombre", "servidor", "hito", "hito_previo", "base_pruebas", *BLOCKS, "certificacion",
    "cola_correo",
}  # fmt: skip
BLOCK_MEANINGS = (
    (
        "Base de pruebas y control de backend",
        "La aplicación tiene pruebas automáticas y elige con qué datos trabaja"
        " sin tocar el código.",
    ),
    ("Fase 0", "La aplicación está inventariada y cada cambio necesario tiene su issue cerrada."),
    ("PostgreSQL (12)", "El código funciona igual con la base actual y con PostgreSQL."),
    ("Citrix (6)", "Se ejecuta en el servidor Citrix sin rutas de red y con varios usuarios."),
    ("Certificación", "Sus pruebas pasan contra la copia de PostgreSQL de ensayo."),
    ("Cola de correo", "La versión en producción ya no calcula el número del correo."),
)

Issue = mp.Issue
Snapshot = dict[str, Any]
Week = datetime.date | None


# --- input -----------------------------------------------------------------------------------


def with_repo(issue: Issue) -> Issue:
    return {**issue, "repository": {"name": BLUEPRINT}}


def fetch_flagged(gh: str, label: str) -> list[Issue]:
    command = [gh, "issue", "list", "-R", f"DysTelefonica/{BLUEPRINT}", "--label", label]
    command += ["--state", "open", "--limit", str(mp.SEARCH_LIMIT), "--json"]
    command += ["number,state,title,url,body,createdAt,closedAt,labels,comments"]
    return [with_repo(issue) for issue in mp.run_gh(command)]


def load_input(args: Any, definition: dict[str, Any]) -> tuple[list[Issue], dict[str, list[Issue]]]:
    """Phase-1 issues plus the open flagged issues of this repository, by label."""
    if args.from_json is not None:
        data = mp.read_json(args.from_json)
        flagged = {label: [with_repo(i) for i in data.get(label, [])] for label in FLAG_LABELS}
        return data["issues"], flagged
    issues = [i for label in mp.issue_labels(definition) for i in mp.fetch_issues(args.gh, label)]
    return issues, {label: fetch_flagged(args.gh, label) for label in FLAG_LABELS}


def label_names(issue: Issue) -> list[str]:
    return sorted(label["name"] for label in issue.get("labels", []))


def first_sentence(text: str) -> str:
    flat = " ".join(text.split())
    match = re.match(r"(.+?[.!?])(?:\s|$)", flat)
    sentence = match.group(1) if match else flat
    return sentence if len(sentence) <= MOTIVO_MAX else sentence[: MOTIVO_MAX - 1] + "…"


def motivo(issue: Issue) -> str:
    parts = (issue.get("body") or "").split(PROBLEM_HEADING, 1)
    if len(parts) < 2:
        return NO_MOTIVO
    section = re.split(r"^#{1,3} ", parts[1], maxsplit=1, flags=re.MULTILINE)[0]
    return first_sentence(section) or NO_MOTIVO


def blocker_reason(issue: Issue) -> str:
    comments = issue.get("comments") or []
    return first_sentence(comments[-1]["body"]) if comments else motivo(issue)


def collect_flags(issues: list[Issue], flagged: dict[str, list[Issue]]) -> dict[str, list[Issue]]:
    """Add the open phase-1 issues labelled ``bloqueado``; each issue appears once."""
    blocked = [i for i in issues if not mp.is_done(i) and "bloqueado" in label_names(i)]
    unique = {mp.issue_ref(i): i for i in [*blocked, *flagged["bloqueado"]]}
    merged = {**flagged, "bloqueado": list(unique.values())}
    return {label: mp.sort_issues(items) for label, items in merged.items()}


# --- milestones ------------------------------------------------------------------------------


def phase1_groups(definition: dict[str, Any]) -> list[str]:
    spec = next(phase["issues"] for phase in definition["phases"] if "issues" in phase)
    return [spec["block_a"]["name"]] + [group["name"] for group in spec["groups"]]


def validate_hitos(definition: dict[str, Any]) -> None:
    names = phase1_groups(definition)
    hitos = definition["hitos"]
    problems = [
        f"{name} (in {sum(name in h['groups'] for h in hitos)} hitos)"
        for name in names
        if sum(name in h["groups"] for h in hitos) != 1
    ]
    problems += [f"{g} (unknown group)" for h in hitos for g in h["groups"] if g not in names]
    if problems:
        raise mp.ProgressError("each phase-1 group must be in one hito: " + ", ".join(problems))


def planned_weeks(hito: dict[str, Any]) -> list[Week]:
    """The estimated week, then the new week of each replanning, in order."""
    replans = hito.get("replanificaciones", [])
    raws = [hito.get("semana_estimada"), *(r["semana_estimada"] for r in replans)]
    return [datetime.date.fromisoformat(raw) if raw else None for raw in raws]


def hito_status(item: dict[str, Any], cut: datetime.date) -> str:
    complete = 0 < item["total"] == item["done"]
    if complete and item["week"] is not None and cut >= item["week"]:
        return "cerrado"
    if not complete and any(week and cut >= week + WEEK for week in item["planned"]):
        return "retrasado"
    if cut < item["start"]:
        return "en preparación"
    return "en plazo"


def build_hito(
    hito: dict[str, Any],
    groups: dict[str, list[Issue]],
    phases: list[dict[str, Any]],
    cut: datetime.date,
) -> dict[str, Any]:
    items = [issue for name in hito["groups"] for issue in groups[name]]
    tasks = [t for p in phases if p["id"] in hito.get("phases", []) for t in p.get("tasks", [])]
    done, total = mp.counts(items, [*tasks, *hito.get("tasks", [])])
    start = datetime.date.fromisoformat(hito["start"])
    planned = planned_weeks(hito)
    item = {
        "id": hito["id"],
        "start": start,
        "done": done,
        "total": total,
        "percent": 100 * done / total if total else 0.0,
        "planned": planned,
        "week": planned[-1],
        "replans": hito.get("replanificaciones", []),
        "phases": hito.get("phases", []),
        "tasks": hito.get("tasks", []),
        "refs": {mp.issue_ref(issue) for issue in items},
        "effort": hito.get("esfuerzo"),
        "label": f"{MONTHS[start.month - 1].capitalize()} {start.year}: {hito['name']}",
    }
    return {**item, "status": hito_status(item, cut)}


def build_hitos(
    definition: dict[str, Any], phases: list[dict[str, Any]], cut: datetime.date
) -> list[dict[str, Any]]:
    groups = {g["name"]: g["issues"] for p in phases for g in p["groups"]}
    hitos = [build_hito(hito, groups, phases, cut) for hito in definition["hitos"]]
    return sorted(hitos, key=lambda hito: hito["start"])


def current_hito(hitos: list[dict[str, Any]]) -> dict[str, Any] | None:
    return next((hito for hito in hitos if hito["status"] != "cerrado"), None)


# --- saneamiento por aplicación --------------------------------------------------------------


def load_saneamiento(phases: Path, hitos: dict[str, dict[str, Any]]) -> dict[str, Any] | None:
    """The per-application data next to ``fases.json``; ``None`` when it is absent."""
    path = phases.parent / SANEAMIENTO_NAME
    if not path.is_file():
        return None
    data = mp.read_json(path)
    problems = saneamiento_problems(data, set(hitos))
    if problems:
        raise mp.ProgressError(f"{SANEAMIENTO_NAME}: " + "; ".join(problems))
    return data


def evidence_problems(where: str, evidence: Any, required: bool) -> list[str]:
    if evidence is None:
        return [f"{where}: missing evidencia"] if required else []
    urls = evidence.values() if isinstance(evidence, dict) else [None]
    if not evidence or not all(str(url).startswith("https://github.com/") for url in urls):
        return [f"{where}: evidencia must map labels to GitHub URLs"]
    return []


def block_problems(where: str, block: Any) -> list[str]:
    if block == NO_APLICA:
        return []
    if not isinstance(block, dict) or set(block) - {*COUNT_KEYS, "estado", "detalle", "evidencia"}:
        return [f"{where}: must be «{NO_APLICA}» or an object with counts or estado"]
    if "estado" in block:
        if block["estado"] != SIN_MEDIR or set(block) & set(COUNT_KEYS):
            return [f"{where}: estado can only be «{SIN_MEDIR}», without counts"]
        return evidence_problems(where, block.get("evidencia"), False)
    counts = [block.get(key, 0) for key in COUNT_KEYS]
    if not {"hecho", "total"} <= set(block) or not all(type(n) is int and n >= 0 for n in counts):
        return [f"{where}: hecho and total must be whole numbers, and every count too"]
    done, total, *rest = counts
    if done > total:
        return [f"{where}: hecho {done} is greater than total {total}"]
    if total == 0 or done + sum(rest) > total:
        return [f"{where}: the counts must add up to at most total {total}, and total be > 0"]
    return evidence_problems(where, block.get("evidencia"), done > 0)


def state_problems(where: str, value: Any, pills: dict[str, str], counted: set[str]) -> list[str]:
    if not isinstance(value, dict) or value.get("estado") not in pills:
        return [f"{where}: estado must be one of {', '.join(pills)}"]
    if set(value) - {"estado", "detalle", "evidencia"}:
        return [f"{where}: unknown keys"]
    return evidence_problems(where, value.get("evidencia"), value["estado"] in counted)


def hito_problems(where: str, value: Any, hito_ids: set[str]) -> list[str]:
    return [] if value is None or value in hito_ids else [f"{where}: unknown hito {value}"]


def app_problems(app: dict[str, Any], hito_ids: set[str]) -> list[str]:
    if not isinstance(app, dict):
        return ["each entry of aplicaciones must be an object"]
    name = app.get("nombre", "?")
    missing = sorted({*APP_KEYS, "frena"} - {"servidor", "hito_previo"} - set(app))
    unknown = sorted(set(app) - APP_KEYS - {"frena"})
    if missing or unknown:
        return [f"{name}: missing keys {missing}, unknown keys {unknown}"]
    problems = [p for block in BLOCKS for p in block_problems(f"{name}: {block}", app[block])]
    measured = set(BASE_PRUEBAS_PILL) - {SIN_MEDIR, NO_APLICA}
    problems += state_problems(
        f"{name}: base_pruebas", app["base_pruebas"], BASE_PRUEBAS_PILL, measured
    )
    certified = set(CERTIFICACION_PILL) - {"pendiente", NO_APLICA}
    problems += state_problems(
        f"{name}: certificacion", app["certificacion"], CERTIFICACION_PILL, certified
    )
    problems += state_problems(f"{name}: cola_correo", app["cola_correo"], COLA_PILL, {"sí"})
    problems += hito_problems(name, app["hito"], hito_ids)
    return problems + hito_problems(name, app.get("hito_previo"), hito_ids)


def saneamiento_problems(data: Any, hito_ids: set[str]) -> list[str]:
    keys = {"corte", "nota", "cola_correo", "hitos_comunes", "aplicaciones"}
    if not isinstance(data, dict) or set(data) != keys:
        return [f"the top level must have exactly the keys {', '.join(sorted(keys))}"]
    apps, common, queue = data["aplicaciones"], data["hitos_comunes"], data["cola_correo"]
    if not (isinstance(apps, list) and isinstance(common, dict) and isinstance(queue, dict)):
        return ["aplicaciones must be a list; hitos_comunes and cola_correo, objects"]
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", str(data["corte"])):
        return [f"corte must be a date AAAA-MM-DD, not {data['corte']}"]
    problems = [p for app in apps for p in app_problems(app, hito_ids)]
    problems += [p for key in ("citrix", "certificacion") for p in hito_problems(
        "hitos_comunes", common.get(key, ""), hito_ids)]  # fmt: skip
    problems += hito_problems("cola_correo", queue.get("hito", ""), hito_ids)
    problems += evidence_problems("cola_correo", queue.get("evidencia"), True)
    states = [app["cola_correo"]["estado"] for app in apps if not problems]
    writers, ready = sum(s in ("sí", "no") for s in states), states.count("sí")
    if not problems and (queue.get("escritores"), queue.get("listos")) != (writers, ready):
        problems.append(
            f"cola_correo: listos {queue.get('listos')} of escritores {queue.get('escritores')}"
            f" does not match the applications: {ready} «sí» of {writers} that write"
        )
    return problems


def saneamiento_rows(data: dict[str, Any]) -> list[dict[str, Any]]:
    """The figures of each application, without evidence, for next week's comparison."""

    def figures(block: Any) -> Any:
        if isinstance(block, str):
            return block
        return {key: block[key] for key in (*COUNT_KEYS, "estado") if key in block}

    return [
        {
            "aplicacion": app["nombre"],
            "base_pruebas": app["base_pruebas"]["estado"],
            **{block: figures(app[block]) for block in BLOCKS},
            "certificacion": app["certificacion"]["estado"],
            "cola_correo": app["cola_correo"]["estado"],
        }
        for app in data["aplicaciones"]
    ]


# --- snapshot and comparison -----------------------------------------------------------------


def issue_entry(issue: Issue, hito: str | None) -> dict[str, Any]:
    return {
        "key": mp.issue_ref(issue),
        "state": str(issue["state"]).lower(),
        "hito": hito,
        "title": issue["title"],
        "url": issue["url"],
        "createdAt": issue.get("createdAt", ""),
        # gh search reports the zero time as the closedAt of an open issue.
        "closedAt": issue.get("closedAt") if mp.is_done(issue) else None,
        "labels": label_names(issue),
        "motivo": motivo(issue),
    }


def make_snapshot(
    date: str,
    phases: list[dict[str, Any]],
    hitos: list[dict[str, Any]],
    issues: list[Issue],
    flags: dict[str, list[Issue]],
) -> Snapshot:
    hito_of = {ref: hito["id"] for hito in hitos for ref in hito["refs"]}
    task_hito = {phase: hito["id"] for hito in hitos for phase in hito["phases"]}

    def entries(items: list[Issue]) -> list[dict[str, Any]]:
        return [issue_entry(i, hito_of.get(mp.issue_ref(i))) for i in mp.sort_issues(items)]

    tasks = [
        {"phase": p["id"], "hito": task_hito.get(p["id"]), "title": t["title"], "done": t["done"]}
        for p in phases
        for t in p.get("tasks", [])
    ]
    tasks += [
        {"phase": None, "hito": h["id"], "title": t["title"], "done": t["done"]}
        for h in hitos
        for t in h["tasks"]
    ]
    flagged = {label: entries(items) for label, items in flags.items()}
    return {"date": date, "issues": entries(issues), "tasks": tasks, **flagged}


def compact_json(snapshot: Snapshot) -> str:
    """One record per line, so a weekly snapshot stays a few hundred lines."""
    parts = []
    for key, value in snapshot.items():
        if isinstance(value, list):
            rows = ",\n".join("    " + json.dumps(row, ensure_ascii=False) for row in value)
            parts.append(f"  {json.dumps(key)}: [\n{rows}\n  ]" if rows else f'  "{key}": []')
        else:
            parts.append(f"  {json.dumps(key)}: {json.dumps(value, ensure_ascii=False)}")
    return "{\n" + ",\n".join(parts) + "\n}\n"


def previous_snapshot(weekly_dir: Path, date: str) -> Snapshot | None:
    if not weekly_dir.is_dir():
        return None
    names = sorted(
        p.name for p in weekly_dir.iterdir() if SNAPSHOT_NAME.match(p.name) and p.stem < date
    )
    return mp.read_json(weekly_dir / names[-1]) if names else None


def done_this_week(snapshot: Snapshot, previous: Snapshot, visible: set[str]) -> list[str]:
    closed_before = {r["key"] for r in previous["issues"] if r["state"] == "closed"}
    done_before = {(t["phase"], t["title"]) for t in previous["tasks"] if t["done"]}
    issues = [
        r["title"]
        for r in snapshot["issues"]
        if r["hito"] in visible and r["state"] == "closed" and r["key"] not in closed_before
    ]
    tasks = [
        t["title"]
        for t in snapshot["tasks"]
        if t["hito"] in visible and t["done"] and (t["phase"], t["title"]) not in done_before
    ]
    return issues + tasks


def new_this_week(snapshot: Snapshot, previous: Snapshot, visible: set[str]) -> list[str]:
    seen = {r["key"] for r in previous["issues"]}
    return [
        with_motivo(r["title"], r["motivo"])
        for r in snapshot["issues"]
        if r["hito"] in visible and r["key"] not in seen
    ]


def risk_level(issue: Issue) -> str:
    levels = [name.split(":", 1)[1] for name in label_names(issue) if name.startswith("riesgo:")]
    return levels[0] if levels else "sin nivel"


# --- HTML ------------------------------------------------------------------------------------


def esc(text: str) -> str:
    return html.escape(text)


def pill(text: str, css: str) -> str:
    return f'<span class="rag-pill {css}">{esc(text)}</span>'


def with_motivo(title: str, reason: str) -> str:
    return f'{esc(title)}<span class="motivo">Motivo: {esc(reason)}</span>'


def card(title: str, body: list[str]) -> list[str]:
    return [f'<section class="card"><h2>{esc(title)}</h2>', *body, "</section>"]


def item_list(items: list[str] | None, empty: str) -> list[str]:
    """Items are HTML already escaped; ``None`` means there is no previous snapshot."""
    if items is None:
        return [f'<p class="empty">{esc(FIRST_CUT)}</p>']
    if not items:
        return [f'<p class="empty">{esc(empty)}</p>']
    return ['<ul class="items">', *(f"<li>{item}</li>" for item in items), "</ul>"]


def long_date(date: datetime.date) -> str:
    return f"{date.day} de {MONTHS[date.month - 1]} de {date.year}"


def week_of(week: Week) -> str:
    return f"del {long_date(week)}" if week else "por definir"


def week_text(week: Week) -> str:
    return f"semana {week_of(week)}"


def replan_lines(hito: dict[str, Any], since: str) -> list[str]:
    weeks = hito["planned"]
    return [
        esc(f"Replanificado: de la semana {week_of(weeks[n])} a la {week_of(weeks[n + 1])}")
        + f" — {esc(replan['motivo'])}"
        for n, replan in enumerate(hito["replans"])
        if replan["fecha"] > since
    ]


def delay_lines(hito: dict[str, Any]) -> list[str]:
    if hito["status"] != "retrasado":
        return []
    replans = hito["replans"]
    reason = replans[-1]["motivo"] if replans else NO_DELAY_MOTIVO
    week = hito["week"] if replans else None
    return [
        f'<p class="delay">Motivo del retraso: {esc(reason)}<br />'
        f"Nueva semana prevista: {esc(week_text(week))}</p>"
    ]


def current_section(hito: dict[str, Any] | None, since: str) -> list[str]:
    if hito is None:
        return card("Hito actual", ['<p class="empty">Todos los hitos están cerrados.</p>'])
    head = (
        "<tr><th>Hito</th><th>Estado</th><th>Semana estimada</th>"
        "<th>Avance</th><th>Hechas</th><th>%</th></tr>"
    )
    extra = (
        f"<td>{pill(hito['status'], STATUS_PILL[hito['status']])}</td>"
        f"<td>{esc(week_text(hito['week']))}</td>"
    )
    replans = replan_lines(hito, since)
    return card(
        "Hito actual",
        [
            '<table class="data-table progress-table">',
            f"<thead>{head}</thead><tbody>",
            mp.progress_row(hito["label"], hito["done"], hito["total"], extra),
            "</tbody></table>",
            *delay_lines(hito),
            *(item_list(replans, "") if replans else []),
        ],
    )


def hito_when(hito: dict[str, Any], short: bool) -> str:
    """The window of a hito, or its replanned week, marked as such."""
    if hito.get("replanificaciones"):
        return f"{week_text(planned_weeks(hito)[-1])}, replanificado"
    start, end = (datetime.date.fromisoformat(hito[key]) for key in ("start", "end"))

    def month(day: datetime.date) -> str:
        name = MONTHS[day.month - 1]
        return f"{name[:3]}." if short else name

    if (start.year, start.month) == (end.year, end.month):
        return f"{month(start)} {start.year}"
    year = "" if start.year == end.year else f" {start.year}"
    return f"{start.day} {month(start)}{year}–{end.day} {month(end)} {end.year}"


def evidence_links(evidence: dict[str, str] | None) -> str:
    return " · ".join(
        f'<a href="{esc(url)}">{esc(label)}</a>' for label, url in (evidence or {}).items()
    )


def status_cell(figure: str, css: str, text: str, sub: str, evidence: Any) -> str:
    """A figure, a pill that always says its status in words, the links and a detail line."""
    parts = [f"<b>{esc(figure)}</b>" if figure else "", pill(text, css) if css else esc(text)]
    parts += [f" {evidence_links(evidence)}"] if evidence else []
    parts += [f'<span class="motivo">{esc(sub)}</span>'] if sub else []
    return "<td>" + "".join(parts) + "</td>"


def count_cell(block: Any) -> str:
    if block == NO_APLICA:
        return status_cell("", "", NO_APLICA, "", None)
    detail, evidence = block.get("detalle", ""), block.get("evidencia")
    if "estado" in block:
        return status_cell("", "rag-grey", SIN_MEDIR, detail, evidence)
    done, total, pending, partial, unmeasured = (block.get(key, 0) for key in COUNT_KEYS)
    if unmeasured == total:
        return status_cell(f"—/{total}", "rag-grey", SIN_MEDIR, detail, evidence)
    figure = f"{done}/{total}"
    if done == total:
        css, text = "rag-green", "✔"
    elif done or partial:
        css, text = "rag-amber", "parcial"
    else:
        css, text = "rag-red", "pendiente"
    breakdown = [
        f"{pending} pendiente{'s' * (pending != 1)}" * bool(pending),
        f"{partial} parcial{'es' * (partial != 1)}" * bool(partial),
        f"{unmeasured} {SIN_MEDIR}" * bool(unmeasured),
    ]
    return status_cell(figure, css, text, detail or " · ".join(filter(None, breakdown)), evidence)


def state_cell(value: dict[str, Any], pills: dict[str, str]) -> str:
    state = value["estado"]
    text = f"✔ {state}" if state.startswith("certificada") else state
    return status_cell("", pills[state], text, value.get("detalle", ""), value.get("evidencia"))


def date_cell(app: dict[str, Any], hitos: dict[str, dict[str, Any]]) -> str:
    if app["hito"] is None:
        return f"<td>{esc(NO_DATE)}</td>"
    before = hitos.get(app.get("hito_previo") or "")
    sub = f"{before['name']}: {hito_when(before, True)}" if before else ""
    return status_cell("", "", hito_when(hitos[app["hito"]], True), sub, None)


def app_row(app: dict[str, Any], hitos: dict[str, dict[str, Any]]) -> str:
    cells = [
        date_cell(app, hitos),
        state_cell(app["base_pruebas"], BASE_PRUEBAS_PILL),
        *(count_cell(app[block]) for block in BLOCKS),
        state_cell(app["certificacion"], CERTIFICACION_PILL),
        state_cell(app["cola_correo"], COLA_PILL),
        f'<td class="frena">{esc(app["frena"])}</td>',
    ]
    return f'<tr><th scope="row">{esc(app["nombre"])}</th>{"".join(cells)}</tr>'


def saneamiento_section(data: dict[str, Any] | None, hitos: dict[str, dict[str, Any]]) -> list[str]:
    if data is None:
        return []
    apps, queue, common = data["aplicaciones"], data["cola_correo"], data["hitos_comunes"]
    undated = sum(app["hito"] is None and not app.get("servidor") for app in apps)
    many = undated != 1
    milestones = " · ".join(
        f"{hitos[common[key]]['name']}: {hito_when(hitos[common[key]], False)} (hito {common[key]})"
        for key in ("citrix", "certificacion")
    )
    head = "".join(f"<th>{esc(name)}</th>" for name in (
        "Aplicación", "Saneamiento: fecha estimada", "Base de pruebas y control de backend",
        "Fase 0", "PostgreSQL", "Citrix",
        "Certificación", "Cola de correo", "Qué la frena"))  # fmt: skip
    bodies = [[app_row(app, hitos) for app in apps if bool(app.get("servidor")) is side]
              for side in (False, True)]  # fmt: skip
    strip = (
        f"Corte {long_date(datetime.date.fromisoformat(data['corte']))} · Cola de correo: "
        f"{queue['listos']} de {queue['escritores']} listas "
        f"({evidence_links(queue['evidencia'])}) · cambio común previsto: "
        f"{esc(hito_when(hitos[queue['hito']], False))} (hito {esc(queue['hito'])})"
    )
    return card(
        "Saneamiento por aplicación",
        [
            f'<p class="saneamiento-strip">{strip}</p>',
            '<ul class="saneamiento-blocks">',
            *(f"<li><b>{esc(name)}</b> {esc(text)}</li>" for name, text in BLOCK_MEANINGS),
            "</ul>",
            f'<p class="saneamiento-strip">{esc(milestones)}</p>',
            f'<p class="saneamiento-strip">{undated} aplicaci{"ones" if many else "ón"} fuera '
            f"del alcance de los seis meses también tiene{'n' * many} que funcionar en Citrix "
            "con el backend común: falta fijar su ventana</p>" * bool(undated),
            f'<p class="saneamiento-strip">Leyenda: {pill("✔", "rag-green")} hecho '
            f"{pill('parcial', 'rag-amber')} {pill('pendiente', 'rag-red')} "
            f"{pill(SIN_MEDIR, 'rag-grey')} · «hecho/total» cuenta solo lo que tiene evidencia; "
            "«sin medir» nunca cuenta como hecho.</p>",
            '<table class="data-table saneamiento">',
            f"<thead><tr>{head}</tr></thead>",
            f"<tbody>{''.join(bodies[0])}</tbody>",
            f'<tbody class="servidor">{"".join(bodies[1])}</tbody>' if bodies[1] else "",
            "</table>",
            f'<p class="motivo">{esc(data["nota"])}</p>',
        ],
    )


def effort_text(effort: dict[str, Any] | None) -> str:
    if effort is None:
        return esc(NO_EFFORT)
    days = effort["jornadas"]
    unit = "jornada" if days == 1 else "jornadas"
    return f'{days} {unit}<span class="motivo">{esc(effort["observaciones"])}</span>'


def summary_row(hito: dict[str, Any], visible: set[str]) -> str:
    """A future milestone shows only its name, month, estimated week and effort."""
    status = pill(hito["status"], STATUS_PILL[hito["status"]]) if hito["id"] in visible else ""
    return (
        f'<tr><th scope="row">{esc(hito["label"])}</th><td>{status}</td>'
        f"<td>{esc(week_text(hito['week']))}</td><td>{effort_text(hito['effort'])}</td></tr>"
    )


def summary_table(hitos: list[dict[str, Any]], visible: set[str]) -> list[str]:
    return [
        '<table class="data-table progress-table">',
        "<thead><tr><th>Hito</th><th>Estado</th><th>Semana estimada</th>"
        "<th>Esfuerzo</th></tr></thead><tbody>",
        *(summary_row(hito, visible) for hito in hitos),
        "</tbody></table>",
    ]


def compact_css(css: str) -> str:
    """One rule per line, with its declarations in the same line.

    The report inlines four stylesheets: a rule written in several lines makes
    the published file long and the diff unreadable. The declarations stay the
    same, only their line breaks change.
    """
    out: list[str] = []
    buffer: list[str] = []
    depth = 0
    for raw in css.splitlines():
        line = raw.strip()
        if not line:
            continue
        buffer.append(line)
        depth += line.count("{") - line.count("}")
        if depth <= 0:
            out.append(_one_rule_per_line(" ".join(buffer)))
            buffer = []
            depth = 0
    if buffer:
        out.append(" ".join(buffer))
    return "\n".join(out)


def _one_rule_per_line(block: str) -> str:
    """Put the declarations of a rule in one line, recursing into nested blocks."""
    head, sep, rest = block.partition("{")
    if not sep:
        return block
    depth = 0
    for index, char in enumerate(rest):
        if char == "{":
            depth += 1
        elif char == "}":
            if depth == 0:
                inner = rest[:index]
                tail = rest[index + 1 :]
                declarations = "; ".join(_split_declarations(inner))
                suffix = "; ".join(_split_declarations(tail))
                end = "" if declarations.endswith("}") else ";"
                rule = (
                    f"{head.strip()} {{ {declarations}{end} }}"
                    if declarations
                    else f"{head.strip()} {{}}"
                )
                return f"{rule} {suffix}".strip()
            depth -= 1
    return block


def _split_declarations(text: str) -> list[str]:
    """Split a block on the semicolons that are not inside braces."""
    parts: list[str] = []
    depth = 0
    current: list[str] = []
    for char in text:
        if char == "{":
            depth += 1
        elif char == "}":
            depth -= 1
        if char == ";" and depth == 0:
            parts.append("".join(current))
            current = []
            continue
        current.append(char)
    parts.append("".join(current))
    return [part.strip() for part in parts if part.strip()]


def ficha_card() -> str:
    """The shared project card, when the repository carries it.

    The card explains, in plain language, what the project is and why the
    cleanup takes as long as it takes, so a report read outside the team arrives
    with its context. It is optional: without the file the report is generated
    exactly as before.
    """
    if not FICHA.is_file():
        return ""
    return FICHA.read_text(encoding="utf-8").strip()


def render_weekly(report: dict[str, Any]) -> str:
    css = compact_css(
        "\n".join(path.read_text(encoding="utf-8") for path in STYLE_SOURCES if path.is_file())
    )
    lines = [
        "<!doctype html>",
        '<html lang="es">',
        "<head>",
        '<meta charset="utf-8" />',
        '<meta name="viewport" content="width=device-width, initial-scale=1" />',
        f"<style>\n{css}</style>",
        "<title>Access2Web: seguimiento semanal de la migración</title>",
        "</head>",
        "<body>",
        ficha_card(),
        '<div class="page">',
        '<header class="hero" role="banner">',
        f'<div class="eyebrow">Fecha de corte: {esc(long_date(report["cut"]))}</div>',
        "<h1>Seguimiento semanal de la migración</h1>",
        '<p class="lead">Avance del hito en curso a partir de las tareas del proyecto: '
        "una tarea cerrada cuenta como hecha.</p>",
        "</header>",
        '<p class="ampliar"><a href="../index.html">Ampliar la vista: índice del seguimiento</a>'
        ' · <a href="../glosario.html">Glosario: qué significa cada término</a></p>',
        *current_section(report["current"], report["since"]),
        *saneamiento_section(report["saneamiento"], report["hito_defs"]),
        *card("Todos los hitos", summary_table(report["hitos"], report["visible"])),
        *card("Hecho esta semana", item_list(report["done"], "Nada cerrado esta semana.")),
        *card("Nuevas esta semana", item_list(report["new"], "Ninguna tarea nueva esta semana.")),
        *card("Bloqueos", item_list(report["blockers"], "Sin bloqueos abiertos.")),
        *card("Riesgos", item_list(report["risks"], "Sin riesgos abiertos.")),
        *card(
            "Decisiones que necesitamos",
            item_list(report["decisions"], "Sin decisiones pendientes."),
        ),
        '<p class="generated">Informe generado a partir de las tareas; no se edita a mano.</p>',
        "</div>",
        "</body>",
        "</html>",
    ]
    return "\n".join(lines) + "\n"


# --- report ----------------------------------------------------------------------------------


def risk_items(risks: list[Issue], previous: Snapshot | None) -> list[str]:
    known = {r["key"] for r in previous["riesgo"]} if previous else None
    items = []
    for issue in risks:
        level = risk_level(issue)
        is_new = known is not None and mp.issue_ref(issue) not in known
        mark = f" {pill('nuevo', 'rag-violet')}" if is_new else ""
        items.append(f"{pill(level, RISK_PILL.get(level, 'rag-grey'))} {esc(issue['title'])}{mark}")
    return items


def build_report(
    hitos: list[dict[str, Any]],
    flags: dict[str, list[Issue]],
    snapshot: Snapshot,
    previous: Snapshot | None,
) -> dict[str, Any]:
    current = current_hito(hitos)
    visible = {hito["id"] for hito in hitos if hito["status"] == "cerrado"}
    visible |= {current["id"]} if current else set()
    return {
        "cut": datetime.date.fromisoformat(snapshot["date"]),
        "hitos": hitos,
        "visible": visible,
        "current": current,
        "since": previous["date"] if previous else "",
        "done": None
        if previous is None
        else [esc(t) for t in done_this_week(snapshot, previous, visible)],
        "new": None if previous is None else new_this_week(snapshot, previous, visible),
        "blockers": [with_motivo(i["title"], blocker_reason(i)) for i in flags["bloqueado"]],
        "risks": risk_items(flags["riesgo"], previous),
        "decisions": [with_motivo(i["title"], motivo(i)) for i in flags["decision:gerencia"]],
    }


def generate(args: Any) -> list[dict[str, Any]]:
    cut = datetime.date.fromisoformat(args.date)
    definition = mp.read_json(args.phases)
    validate_hitos(definition)
    mp.validate_esfuerzo(definition)
    hito_defs = {hito["id"]: hito for hito in definition["hitos"]}
    saneamiento = load_saneamiento(args.phases, hito_defs)
    issues, flagged = load_input(args, definition)
    phases = mp.build_phases(definition, issues)
    discarded = [i for i in issues if mp.is_discarded(i)]
    issues = [i for i in issues if not mp.is_discarded(i)]
    hitos = build_hitos(definition, phases, cut)
    flags = collect_flags(issues, flagged)
    weekly_dir = args.out_dir / "semanal"
    snapshot = make_snapshot(args.date, phases, hitos, issues, flags)
    snapshot["descartadas"] = [issue_entry(i, None) for i in mp.sort_issues(discarded)]
    if saneamiento is not None:
        snapshot["saneamiento"] = saneamiento_rows(saneamiento)
    report = build_report(hitos, flags, snapshot, previous_snapshot(weekly_dir, args.date))
    page = render_weekly({**report, "saneamiento": saneamiento, "hito_defs": hito_defs})
    mp.write_report(phases, args.date, args.out_dir)
    weekly_dir.mkdir(exist_ok=True)
    (weekly_dir / f"{args.date}.json").write_text(
        compact_json(snapshot), encoding="utf-8", newline="\n"
    )
    (weekly_dir / f"{args.date}.html").write_text(page, encoding="utf-8", newline="\n")
    return hitos


def main(argv: list[str]) -> int:
    args = mp.build_parser(__doc__).parse_args(argv)
    try:
        hitos = generate(args)
    except (mp.ProgressError, ValueError, KeyError) as exc:
        print(f"weekly_report: {exc}", file=sys.stderr)
        return 2
    for h in hitos:
        print(
            f"Hito {h['id']}: {h['done']}/{h['total']} ({round(h['percent'])} %), "
            f"{week_text(h['week'])}, {h['status']}"
        )
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
