#!/usr/bin/env python3
"""Comprueba que el cuaderno de presentación está al día con sus fuentes.

Responde a la pregunta «¿hay que cambiar algo del cuaderno antes de la
reunión?» con un veredicto y la lista de lo que hay que corregir, en lugar de
depender de que alguien se acuerde de mirarlo.

Las fuentes del cuaderno son documentos vivos que cambian solos (el avance por
fases, el registro de hallazgos y la matriz por aplicación) y fotos fijas de su
corte (el informe semanal y el resumen del saneamiento). Aquí se comprueban
las cifras vivas y la fecha de corte declarada; las fotos fijas se citan con
su fecha y no se tocan.

    python3 scripts/verificar_cuaderno.py [--repo-raiz <ruta>]

Sale con 0 cuando el cuaderno está al día y con 1 cuando hay que corregirlo.
"""

from __future__ import annotations

import argparse
import json
import re
from datetime import date
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
CUADERNO = RAIZ / "design" / "presentacion" / "01-diapositivas.html"
SEGUIMIENTO = RAIZ / "docs" / "07-migracion" / "seguimiento"
AVANCE = SEGUIMIENTO / "avance.md"
HALLAZGOS = RAIZ / "docs" / "07-migracion" / "hallazgos-saneamiento.md"
MATRIZ = SEGUIMIENTO / "saneamiento-por-aplicacion.json"
FASES = SEGUIMIENTO / "fases.json"
SEMANAL = SEGUIMIENTO / "semanal"

#: Como se nombra cada grupo en el cuaderno, cuando no es el mismo nombre.
ALIAS = {
    "Gestión de Riesgos": "Riesgos",
    "Registro": "Registros",
    "Gestión Contratos": "Contratos",
    # El cuaderno agrupa las dos versiones de AGEDYS en una sola entrada.
    "AGEDYS ECO": "APGEDYS",
    "AGEDYS Técnico": "APGEDYS",
}


def texto_cuaderno() -> str:
    return CUADERNO.read_text(encoding="utf-8")


def corte_declarado(html: str) -> str | None:
    """La fecha de corte que declara el cuaderno, en ISO."""
    found = re.search(r"corte de datos:\s*(\d{1,2}) de (\w+) de (\d{4})", html)
    if not found:
        return None
    dias = {
        "enero": 1,
        "febrero": 2,
        "marzo": 3,
        "abril": 4,
        "mayo": 5,
        "junio": 6,
        "julio": 7,
        "agosto": 8,
        "septiembre": 9,
        "octubre": 10,
        "noviembre": 11,
        "diciembre": 12,
    }
    mes = dias.get(found.group(2).lower())
    if mes is None:
        return None
    return f"{found.group(3)}-{mes:02d}-{int(found.group(1)):02d}"


def cortes_de_las_fuentes() -> dict[str, str]:
    """El corte de cada fuente, el más reciente de todos manda."""
    cortes: dict[str, str] = {}
    if AVANCE.is_file():
        found = re.search(
            r"Fecha de corte:\s*(\d{4}-\d{2}-\d{2})", AVANCE.read_text(encoding="utf-8")
        )
        if found:
            cortes["avance"] = found.group(1)
    if MATRIZ.is_file():
        data = json.loads(MATRIZ.read_text(encoding="utf-8"))
        if data.get("corte"):
            cortes["matriz por aplicación"] = str(data["corte"])
    if SEMANAL.is_dir():
        informes = sorted(SEMANAL.glob("????-??-??.html"))
        if informes:
            cortes["informe semanal"] = informes[-1].stem
    return cortes


def tareas_de_saneamiento() -> tuple[int, int] | None:
    """Las tareas cerradas y el total de la fase 1, tal como va el avance."""
    if not AVANCE.is_file():
        return None
    for line in AVANCE.read_text(encoding="utf-8").splitlines():
        cells = [c.strip() for c in line.strip().strip("|").split("|")]
        if len(cells) >= 5 and cells[0] == "1" and cells[1].startswith("Saneamiento"):
            return int(cells[3]), int(cells[4])
    return None


def numero_de_hallazgos() -> int | None:
    """Cuántas entradas tiene el resumen del registro de hallazgos."""
    if not HALLAZGOS.is_file():
        return None
    texto = HALLAZGOS.read_text(encoding="utf-8")
    resumen = re.search(r"^## Resumen$(.*?)^## ", texto, re.S | re.M)
    if not resumen:
        return None
    return len(set(re.findall(r"^\| (H\d+) \|", resumen.group(1), re.M)))


def hito_actual() -> dict | None:
    """El hito en curso, con su ventana efectiva (la última replanificación)."""
    if not FASES.is_file():
        return None
    definition = json.loads(FASES.read_text(encoding="utf-8"))
    hitos = sorted(definition["hitos"], key=lambda h: h["start"])
    if not hitos:
        return None
    hito = hitos[0]
    ventanas = [hito.get("semana_estimada")] + [
        r["semana_estimada"] for r in hito.get("replanificaciones", [])
    ]
    ventanas = [w for w in ventanas if w]
    return {"id": hito["id"], "nombre": hito["name"], "ventana": ventanas[-1] if ventanas else None}


def dias_de_ventana(fecha: str | None) -> str | None:
    if not fecha:
        return None

    dia = date.fromisoformat(fecha)
    meses = [
        "enero",
        "febrero",
        "marzo",
        "abril",
        "mayo",
        "junio",
        "julio",
        "agosto",
        "septiembre",
        "octubre",
        "noviembre",
        "diciembre",
    ]
    return f"semana del {dia.day} de {meses[dia.month - 1]}"


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.parse_args(argv)

    if not CUADERNO.is_file():
        print(f"ERROR: no existe el cuaderno {CUADERNO}")
        return 2
    html = texto_cuaderno()
    problemas: list[str] = []

    # 1. la fecha de corte declarada
    declarado = corte_declarado(html)
    cortes = cortes_de_las_fuentes()
    if not declarado:
        problemas.append("El cuaderno no declara fecha de corte.")
    elif cortes:
        mas_reciente = max(cortes.values())
        if declarado != mas_reciente:
            problemas.append(
                f"La fecha de corte del cuaderno es {declarado} y la fuente más "
                f"reciente va por {mas_reciente} ({cortes})."
            )

    # 2. las tareas de saneamiento
    tareas = tareas_de_saneamiento()
    if tareas:
        hechas, total = tareas
        if f"{hechas} de {total} tareas" not in html:
            problemas.append(
                f"El cuaderno no dice «{hechas} de {total} tareas»; el avance va "
                f"en {hechas}/{total}."
            )

    # 3. los hallazgos
    hallazgos = numero_de_hallazgos()
    if hallazgos is not None:
        if f"{hallazgos} hallazgos" not in html:
            encontrados = sorted(set(re.findall(r"\d+ hallazgos", html)))
            problemas.append(
                f"El cuaderno no dice «{hallazgos} hallazgos»; dice "
                f"{encontrados or 'nada'} y el registro tiene {hallazgos}."
            )

    # 4. el hito en curso y su ventana
    hito = hito_actual()
    if hito and hito["ventana"]:
        ventana = dias_de_ventana(hito["ventana"])
        if ventana and ventana not in html:
            problemas.append(
                f"El cuaderno no menciona la ventana del hito en curso "
                f"({ventana}); en fases.json es {hito['ventana']}."
            )
        if hito["nombre"] and hito["nombre"].lower() not in html.lower():
            problemas.append(f"El cuaderno no menciona el hito en curso «{hito['nombre']}».")

    # 5. cada aplicación con ventana tiene que estar en el cuaderno
    if MATRIZ.is_file():
        data = json.loads(MATRIZ.read_text(encoding="utf-8"))
        for app in data.get("aplicaciones", []):
            if not isinstance(app, dict):
                continue
            nombre = app.get("nombre", "")
            ventana = app.get("hito")
            if ventana and nombre and nombre not in html:
                alias = ALIAS.get(nombre)
                if not alias or alias not in html:
                    problemas.append(
                        f"La aplicación «{nombre}» (ventana {ventana}) no aparece en el cuaderno."
                    )

    if problemas:
        print("El cuaderno NO está al día:")
        for problema in problemas:
            print(f"  - {problema}")
        return 1
    print("El cuaderno está al día.")
    if cortes:
        print(f"  corte declarado: {declarado}")
        for nombre, corte in sorted(cortes.items()):
            print(f"  {nombre}: {corte}")
    if tareas:
        print(f"  tareas de saneamiento: {tareas[0]}/{tareas[1]}")
    if hallazgos is not None:
        print(f"  hallazgos: {hallazgos}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
