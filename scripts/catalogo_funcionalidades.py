#!/usr/bin/env python3
"""Generate the catalogue of functions for the users of an application.

The page lets non-technical users say, function by function, whether it stays in the web
application, is deprecated or they do not know. It is one self-contained HTML: the shared
stylesheets of the tracking pages (``style-base.css``, ``avance.css``, ``semanal.css``), the
page rules ``catalogo.css`` and the script ``catalogo.js`` are inlined; no external URL.

Reads ``docs/07-migracion/catalogo/<app>.json`` (the inventory with its technical fields, which
the page never shows) and writes ``<app>-usuarios.html`` next to it. Users download their
answers as JSON (app, name, date, and per id: decision and comment); the ids EXP-nnn trace each
answer back to the inventory.

Usage: catalogo_funcionalidades.py <app> [--out-dir DIR]

Exit codes:
    0  page written
    2  unknown app or invalid inventory, nothing written
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

import migration_progress as mp
import weekly_report as wr

CATALOG_DIR = mp.ROOT / "docs" / "07-migracion" / "catalogo"
STYLE_SOURCES = (*wr.STYLE_SOURCES[:3], CATALOG_DIR / "catalogo.css")
SCRIPT_SOURCE = CATALOG_DIR / "catalogo.js"
OPTIONS = (("queda", "Se queda"), ("depreca", "Se depreca"), ("nose", "No lo sé"))
USE_NOTES = {
    "escaso": "parece utilizarse poco o sólo en situaciones concretas.",
    "sin_uso": "no hemos encontrado ninguna forma de usar esta función hoy o parece no funcionar.",
}
FILTERS = (("todas", "Todas las funciones"), ("pend", "Pendientes de responder"),
           ("resp", "Ya respondidas"), ("queda", "Las que se quedan"),
           ("depreca", "Las que se deprecan"), ("nose", "Las que no sé"))  # fmt: skip
esc = wr.esc


class CatalogError(Exception):
    """Unknown app or inventory that cannot be rendered."""


def known_apps(data_dir: Path) -> list[str]:
    return sorted(path.stem for path in data_dir.glob("*.json"))


def load_app(app: str, data_dir: Path) -> dict[str, Any]:
    if app not in known_apps(data_dir):
        raise CatalogError(
            f"unknown app '{app}'; known apps: {', '.join(known_apps(data_dir))}"
        )
    data = mp.read_json(data_dir / f"{app}.json")
    ids = [fn["id"] for fn in data["funciones"]]
    areas = {area["id"] for area in data["areas"]}
    if len(set(ids)) != len(ids) or any(
        fn["area"] not in areas for fn in data["funciones"]
    ):
        raise CatalogError(
            f"{app}.json: duplicated ids or functions in an unknown area"
        )
    return data


def function_card(fn: dict[str, Any]) -> str:
    fid = fn["id"]
    options = "".join(
        f'<label class="opt {key}"><input type="radio" name="d-{fid}" value="{key}">'
        f"<span>{label}</span></label>" for key, label in OPTIONS
    )  # fmt: skip
    note = USE_NOTES.get(fn["uso"])
    note_html = (
        f'<p class="note">Nota del equipo técnico: {esc(note)}</p>' if note else ""
    )
    return (
        f'<article class="fn" id="u-{fid}" data-id="{fid}" data-area="{fn["area"]}">'
        f'<header><span class="fid">{fid}</span><h3>{esc(fn["nombre"])}</h3>'
        '<span class="rag-pill" data-badge></span></header>'
        f'<p class="what">{esc(fn["descripcion"])}</p>'
        f'<p class="where"><strong>Dónde está:</strong> {esc(fn["donde"])}</p>'
        f'<p class="who"><strong>Quién puede usarla:</strong> {esc(fn["quien"])}</p>{note_html}'
        "<fieldset><legend>¿Qué debe ocurrir con esta función en la nueva aplicación web?"
        f'</legend>{options}<button type="button" class="sec clr" data-clear>Quitar respuesta'
        "</button></fieldset>"
        '<label class="cm">Comentario (opcional)<textarea rows="2" data-comment '
        'placeholder="Por ejemplo: «La uso a diario» o «Hace años que no la utilizo»"></textarea>'
        '</label><p class="print-dec" aria-hidden="true"></p></article>'
    )


def area_section(area: dict[str, str], functions: list[dict[str, Any]]) -> list[str]:
    return [
        f'<section class="area" id="a-{area["id"]}"><h2>{esc(area["nombre"])}</h2>',
        f'<p class="ap" data-ap="{area["id"]}"></p>',
        *(function_card(fn) for fn in functions if fn["area"] == area["id"]),
        "</section>",
    ]


def controls(data: dict[str, Any]) -> list[str]:
    total = len(data["funciones"])
    filters = "".join(
        f'<option value="{key}">{label}</option>' for key, label in FILTERS
    )
    areas = "".join(
        f'<option value="{a["id"]}">{esc(a["nombre"])}</option>' for a in data["areas"]
    )
    links = "".join(
        f'<li><a href="#a-{a["id"]}"><span>{esc(a["nombre"])}</span>'
        f'<span data-an="{a["id"]}"></span></a></li>' for a in data["areas"]
    )  # fmt: skip
    return [
        '<section class="card"><h2>Su participación</h2>',
        '<label class="field" for="nombre">Su nombre y apellidos</label>',
        '<input type="text" id="nombre" autocomplete="name" placeholder="Nombre y apellidos">',
        '<p class="strong" id="pc" role="status" aria-live="polite"></p>',
        f'<progress id="pg" max="{total}" value="0" aria-label="Progreso de respuestas">'
        "</progress>",
        '<p class="dim">Sus respuestas se guardan automáticamente en este navegador; puede '
        "cerrar y volver más tarde.</p></section>",
        '<section class="card"><h2>Filtrar</h2>',
        f'<label class="field" for="estado">Mostrar</label><select id="estado">{filters}</select>',
        '<label class="field" for="area">Área</label><select id="area">'
        f'<option value="">Todas las áreas</option>{areas}</select>',
        '<label class="field" for="bus">Buscar texto</label>',
        '<input type="search" id="bus" placeholder="Palabra o código EXP-…">',
        '<p class="dim" id="vis" role="status" aria-live="polite"></p></section>',
        '<section class="card"><h2>Cuando termine</h2><div class="btns">',
        '<button type="button" id="bd">Descargar mis respuestas</button>',
        '<button type="button" class="sec" id="bp">Imprimir</button>',
        '<button type="button" class="sec" id="br">Borrar todas mis respuestas</button></div>',
        '<p class="msg" id="msg" role="alert"></p></section>',
        f'<section class="card"><nav aria-label="Áreas"><h2>Áreas</h2><ul>{links}</ul></nav>'
        "</section>",
    ]


def embedded(data: dict[str, Any]) -> str:
    """The JSON the script needs: only id, name and area of each function, never the technical data."""
    payload = {"app": data["app"], "titulo": f'Catálogo de funcionalidades de {data["nombre"]}',
               "version": data["version"],
               "funciones": [{k: fn[k] for k in ("id", "nombre", "area")} for fn in data["funciones"]]}  # fmt: skip
    return json.dumps(payload, ensure_ascii=False).replace("</", "<\\/")


def render(data: dict[str, Any]) -> str:
    name = esc(data["nombre"])
    css = wr.compact_css(
        "\n".join(p.read_text(encoding="utf-8") for p in STYLE_SOURCES)
    )
    script = SCRIPT_SOURCE.read_text(encoding="utf-8").strip()
    lines = [
        '<!doctype html>\n<html lang="es">\n<head>\n<meta charset="utf-8" />',
        '<meta name="viewport" content="width=device-width, initial-scale=1" />',
        f"<style>\n{css}</style>\n<title>{name}: qué funciones se quedan en la nueva aplicación</title>",
        '</head>\n<body>\n<div class="page cat">',
        f'<header class="hero" role="banner">\n<div class="eyebrow">Versión del documento: {esc(data["version"])}</div>',
        f"<h1>{name}: ¿qué funciones deben pasar a la nueva aplicación web?</h1>",
        '<p class="lead">Este documento recoge, en lenguaje sencillo, todo lo que hoy permite hacer '
        f"la herramienta «{name}» y dónde se encuentra cada función. Les pedimos que indiquen, "
        "función por función, si <strong>se queda</strong> en la nueva aplicación web o si "
        "<strong>se depreca</strong> (no se trasladará porque ya no se utiliza).</p>\n</header>",
        '<div class="callout"><strong>Cómo responder</strong><ul>',
        "<li>Cada función aparece con su explicación y el lugar exacto donde se encuentra hoy.</li>",
        "<li>Elija <strong>Se queda</strong>, <strong>Se depreca</strong> o <strong>No lo sé</strong>."
        " Si lo desea, añada un comentario.</li>",
        "<li>Al terminar, escriba su nombre y pulse «Descargar mis respuestas»; envíe el fichero "
        "a quien se lo ha solicitado.</li></ul></div>",
        '<div class="cat-wrap">\n<aside aria-label="Panel de control">', *controls(data),
        "</aside>\n<main>",
        *(line for area in data["areas"] for line in area_section(area, data["funciones"])),
        '<p class="empty hidden" id="vacio">Ninguna función coincide con el filtro elegido.</p>',
        "</main>\n</div>",
        f'<p class="generated">Página generada desde {esc(data["app"])}.json (fuente: '
        f'{esc(data["fuente"])}); no se edita a mano.</p>\n</div>',
        f'<script type="application/json" id="fnlist">{embedded(data)}</script>',
        f"<script>\n{script}\n</script>\n</body>\n</html>",
    ]  # fmt: skip
    return "\n".join(lines) + "\n"


def main(argv: list[str]) -> int:
    parser = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawTextHelpFormatter
    )
    parser.add_argument(
        "app", help="application whose catalogue is generated, e.g. expedientes"
    )
    parser.add_argument("--out-dir", type=Path, default=CATALOG_DIR,
                        help="where <app>-usuarios.html is written (default: the catalogue directory)")  # fmt: skip
    args = parser.parse_args(argv)
    try:
        page = render(load_app(args.app, CATALOG_DIR))
    except (CatalogError, mp.ProgressError, ValueError, KeyError) as exc:
        print(f"catalogo_funcionalidades: {exc}", file=sys.stderr)
        return 2
    (args.out_dir / f"{args.app}-usuarios.html").write_text(
        page, encoding="utf-8", newline="\n"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
