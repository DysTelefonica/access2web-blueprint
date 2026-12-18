#!/usr/bin/env python3
"""Generate the index of the migration tracking (issue #1907), without network.

Writes ``index.html`` (eagle view, then the collapsed detail of each phase registered in
``PHASE_DETAIL``) and the HTML of the latest ``resumen-saneamiento-*.md`` and of
``glosario.md``. Exit codes: 0 pages written; 2 invalid or missing input, nothing written.
"""

from __future__ import annotations

import argparse
import datetime
import html
import itertools
import posixpath
import re
import sys
from collections.abc import Callable
from pathlib import Path
from typing import Any

import migration_progress as mp
import weekly_report as wr

PAGE_DIR = "docs/07-migracion/seguimiento"
BLUEPRINT_BLOB = "https://github.com/DysTelefonica/access2web-blueprint/blob/main/"
WEEKLY_NAME = re.compile(r"^\d{4}-\d{2}-\d{2}\.html$")
NO_DETAIL = "detalle cuando empiece la fase"
GLOSSARY_LINK = "Glosario: qué significa cada término"
PHASE_PILL = {"revisada": "rag-green", "en curso": "rag-amber"}
EVIDENCE = (("Ficha de fase 0", "fase0", "ficha"), ("Informe de PostgreSQL", "postgresql",
            "informe"), ("Issue de certificación", "certificacion", "evidencia"))  # fmt: skip
APP_COLUMNS = "Fecha estimada|Fase 0|PostgreSQL|Citrix|Certificación|Cola de correo".split("|")
SUMMARY_CSS = "details > summary { cursor: pointer; font-weight: 600; }"
BLOCK = re.compile(r"(?P<h>#{1,3} )|(?P<blockquote>> )|(?P<table>\|)|(?P<ul>- )|(?P<ol>\d+\. )")
INLINE = (
    (re.compile(r"`([^`]+)`"), r"<code>\1</code>"),
    (re.compile(r"\*\*(.+?)\*\*"), r"<strong>\1</strong>"),
    (re.compile(r"\[([^\]]+)\]\(([^)\s]+)\)"), r'<a href="\2">\1</a>'),
    (re.compile(r'(?<![">])(https?://[^\s<]+)'), r'<a href="\1">\1</a>'),
)

esc = wr.esc


def local(url: str) -> str:
    """A link to a file of this repository, relative to the generated page."""
    if not url.startswith(BLUEPRINT_BLOB):
        return url
    return posixpath.relpath(url[len(BLUEPRINT_BLOB) :], PAGE_DIR)


def evidence_item(app: dict[str, Any], label: str, block: str, key: str) -> str:
    value = app.get(block)
    url = (value.get("evidencia") or {}).get(key) if isinstance(value, dict) else None
    link = f'<a href="{esc(url)}">{esc(key)}</a>' if url else esc(wr.SIN_MEDIR)
    return f"<li>{esc(label)}: {link}</li>"


def app_detail(app: dict[str, Any], hitos: dict[str, dict[str, Any]]) -> list[str]:
    app = {key: {**value, "evidencia": {k: local(u) for k, u in value["evidencia"].items()}}
           if isinstance(value, dict) and "evidencia" in value else value
           for key, value in app.items()}  # fmt: skip
    head = "".join(f"<th>{esc(name)}</th>" for name in APP_COLUMNS)
    cells = [wr.date_cell(app, hitos), *(wr.count_cell(app[block]) for block in wr.BLOCKS),
             wr.state_cell(app["certificacion"], wr.CERTIFICACION_PILL),
             wr.state_cell(app["cola_correo"], wr.COLA_PILL)]  # fmt: skip
    return [
        f'<details class="aplicacion"><summary>{esc(app["nombre"])}</summary>',
        f'<table class="data-table"><thead><tr>{head}</tr></thead>',
        f"<tbody><tr>{''.join(cells)}</tr></tbody></table>",
        "<ul>", *(evidence_item(app, *item) for item in EVIDENCE), "</ul>",
        f'<p class="motivo">Qué la frena: {esc(app["frena"])}</p>',
        "</details>",
    ]  # fmt: skip


def saneamiento_detail(sources: dict[str, Any]) -> list[str]:
    data, hitos = sources["saneamiento"], sources["hitos"]
    cut = wr.long_date(datetime.date.fromisoformat(data["corte"]))
    lines = [
        f"<p>Corte del {esc(cut)}. Cada aplicación se abre con su estado por bloque y su "
        "evidencia; lo que no tiene evidencia sale «sin medir». Los hallazgos que afectan "
        'a toda la flota están en el <a href="../hallazgos-saneamiento.md">registro de '
        "hallazgos</a>.</p>"
    ]
    return lines + [line for app in data["aplicaciones"] for line in app_detail(app, hitos)]


PHASE_DETAIL: dict[int, Callable[[dict[str, Any]], list[str]]] = {1: saneamiento_detail}


def page(title: str, body: list[str]) -> str:
    sources = [path.read_text(encoding="utf-8") for path in wr.STYLE_SOURCES if path.is_file()]
    css = wr.compact_css("\n".join([*sources, SUMMARY_CSS]))
    head = [
        '<!doctype html>\n<html lang="es">\n<head>\n<meta charset="utf-8" />',
        '<meta name="viewport" content="width=device-width, initial-scale=1" />',
        f"<style>\n{css}</style>\n<title>Access2Web: {esc(title)}</title>\n</head>",
    ]
    return "\n".join([*head, '<body>\n<div class="page">', *body, "</div>\n</body>\n</html>\n"])


def phase_row(phase: dict[str, Any]) -> str:
    status = wr.pill(phase["status"], PHASE_PILL.get(phase["status"], "rag-grey"))
    note = phase.get("status_note")
    status += f'<span class="motivo">{esc(note)}</span>' if note else ""
    detail = f'<a href="#fase-{phase["id"]}">ver detalle</a>'
    if phase["id"] not in PHASE_DETAIL:
        detail = esc(NO_DETAIL) if phase["status"] == "pendiente" else ""
    name = esc(f"Fase {phase['id']}. {phase['name']}")
    return f'<tr><th scope="row">{name}</th><td>{status}</td><td>{detail}</td></tr>'


def render_index(sources: dict[str, Any]) -> str:
    weekly, phases, resumen = sources["weekly"], sources["phases"], sources["resumen"].stem
    weekly_date = wr.long_date(datetime.date.fromisoformat(weekly.stem))
    links = [(f"semanal/{weekly.name}", f"Informe semanal del {weekly_date}"),
             ("avance.html", "Avance por fases"),
             (f"{resumen}.html", "Resumen del saneamiento para dirección"),
             ("glosario.html", GLOSSARY_LINK),
             ("../catalogo/expedientes-usuarios.html",
              "Catálogo de funcionalidades de Expedientes: "
              "qué se queda y qué se depreca"),
             ("../catalogo/gestionriesgos-usuarios.html",
              "Catálogo de funcionalidades de Gestión de Riesgos: "
              "qué se queda y qué se depreca")]  # fmt: skip
    table = '<table class="data-table"><thead><tr><th>Fase</th><th>Estado</th><th>Detalle</th>'
    return page(
        "índice del seguimiento de la migración",
        [
            '<header class="hero" role="banner">\n<h1>Seguimiento de la migración</h1>',
            '<p class="lead">Vista general del proyecto. El detalle de cada fase está '
            "plegado al final de la página y se abre al pulsarlo.</p>\n</header>",
            *wr.card("Informes", ["<ul>", *(
                f'<li><a href="{href}">{esc(text)}</a></li>' for href, text in links), "</ul>"]),
            *wr.card("Fases", [f"{table}</tr></thead><tbody>",
                               *map(phase_row, phases), "</tbody></table>"]),
            *(line for p in phases if p["id"] in PHASE_DETAIL for line in (
                f'<details class="fase card" id="fase-{p["id"]}">\n<summary>Detalle de la fase '
                f'{p["id"]}. {esc(p["name"])}</summary>', *PHASE_DETAIL[p["id"]](sources),
                "</details>")),
            '<p class="generated">Página generada a partir de los ficheros del seguimiento; '
            "no se edita a mano.</p>",
        ],
    )  # fmt: skip


def inline(text: str) -> str:
    text = html.escape(text, quote=False)
    for pattern, replacement in INLINE:
        text = pattern.sub(replacement, text)
    return text


def table_html(rows: list[str]) -> str:
    cells = [[inline(cell.strip()) for cell in row.strip("|").split("|")]
             for row in rows if not set(row) <= set("|-: ")]  # fmt: skip
    head = "".join(f"<th>{cell}</th>" for cell in cells[0])
    body = "".join("<tr>" + "".join(f"<td>{c}</td>" for c in row) + "</tr>" for row in cells[1:])
    return f'<table class="data-table"><thead><tr>{head}</tr></thead><tbody>{body}</tbody></table>'


def markdown_html(text: str) -> list[str]:
    """The Markdown the summary uses: headings, paragraphs, lists, tables and quotes."""
    out: list[str] = []
    lines = [line.strip() for line in text.splitlines()]

    def kind_of(line: str) -> str | None:
        return (match.lastgroup if (match := BLOCK.match(line)) else "p") if line else ""

    for kind, grouped in itertools.groupby(lines, kind_of):
        group = list(grouped)
        if kind == "h":
            heads = (line.split(" ", 1) for line in group)
            out += [f"<h{len(m)}>{inline(title)}</h{len(m)}>" for m, title in heads]
        elif kind == "blockquote":
            out.append(f"<blockquote><p>{inline(' '.join(x[2:] for x in group))}</p></blockquote>")
        elif kind in ("ul", "ol"):
            items = (f"<li>{inline(line.split(' ', 1)[1])}</li>" for line in group)
            out += [f"<{kind}>", *items, f"</{kind}>"]
        elif kind == "table":
            out.append(table_html(group))
        elif kind == "p":
            out.append(f"<p>{inline(' '.join(group))}</p>")
    return out


def render_resumen(path: Path) -> str:
    text = path.read_text(encoding="utf-8")
    title = re.search(r"^# (.*)$", text, re.M)
    footer = f'<p class="generated">Página generada desde {esc(path.name)}; no se edita a mano.</p>'
    body = ['<section class="card">', *markdown_html(text), "</section>", footer]
    return page(title.group(1).strip() if title else path.stem, body)


def load_sources(tracking: Path) -> dict[str, Any]:
    required = ("fases.json", wr.SANEAMIENTO_NAME, "avance.html", "glosario.md",
                "../hallazgos-saneamiento.md")  # fmt: skip
    for missing in (tracking / name for name in required if not (tracking / name).is_file()):
        raise mp.ProgressError(f"missing {missing}")
    definition = mp.read_json(tracking / "fases.json")
    hitos = {hito["id"]: hito for hito in definition["hitos"]}
    weekly = max((p for p in (tracking / "semanal").glob("*.html") if WEEKLY_NAME.match(p.name)),
                 default=None)  # fmt: skip
    resumen = max(tracking.glob("resumen-saneamiento-*.md"), default=None)
    if weekly is None or resumen is None:
        raise mp.ProgressError(
            f"no semanal/AAAA-MM-DD.html or resumen-saneamiento-*.md in {tracking}"
        )
    return {"phases": definition["phases"], "hitos": hitos, "weekly": weekly, "resumen": resumen,
            "saneamiento": wr.load_saneamiento(tracking / "fases.json", hitos)}  # fmt: skip


def main(argv: list[str]) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--tracking-dir", type=Path, default=mp.TRACKING_DIR)
    parser.add_argument("--out-dir", type=Path, help="default: the tracking directory")
    args = parser.parse_args(argv)
    try:
        sources = load_sources(args.tracking_dir)
        pages = {"index.html": render_index(sources)}
        for summary in (sources["resumen"], args.tracking_dir / "glosario.md"):
            pages[f"{summary.stem}.html"] = render_resumen(summary)
    except (mp.ProgressError, ValueError, KeyError) as exc:
        print(f"seguimiento_indice: {exc}", file=sys.stderr)
        return 2
    out_dir = args.out_dir or args.tracking_dir
    for name, content in pages.items():
        (out_dir / name).write_text(content, encoding="utf-8", newline="\n")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
