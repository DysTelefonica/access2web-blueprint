#!/usr/bin/env python3
"""Comprueba que el cuaderno de presentación está al día con sus fuentes.

Responde a la pregunta «¿hay que cambiar algo del cuaderno antes de la
reunión?» con un veredicto y la lista de lo que hay que corregir, en lugar de
depender de que alguien se acuerde de mirarlo.

Las fuentes del cuaderno son documentos vivos que cambian solos (el avance por
fases, el registro de hallazgos y la matriz por aplicación) y fotos fijas de su
corte (el informe semanal y el resumen del saneamiento). Aquí se comprueban
las cifras vivas, la fecha de corte declarada y el relato: qué aplicaciones
están certificadas, cuáles se han retirado de la flota y cuáles están en
producción. Las fotos fijas se citan con su fecha y no se tocan.

    python3 scripts/verificar_cuaderno.py [--repo-raiz <ruta>]

Sale con 0 cuando el cuaderno está al día y con 1 cuando hay que corregirlo.
"""

from __future__ import annotations

import argparse
import json
import re
from datetime import date
from html import unescape
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
CUADERNO = RAIZ / "design" / "presentacion" / "01-diapositivas.html"
SEGUIMIENTO = RAIZ / "docs" / "07-migracion" / "seguimiento"
AVANCE = SEGUIMIENTO / "avance.md"
HALLAZGOS = RAIZ / "docs" / "07-migracion" / "hallazgos-saneamiento.md"
MATRIZ = SEGUIMIENTO / "saneamiento-por-aplicacion.json"
FASES = SEGUIMIENTO / "fases.json"
SEMANAL = SEGUIMIENTO / "semanal"
#: Catálogo de aplicaciones de la lanzadera: dice qué aplicaciones conoce la
#: flota y cuáles se han retirado de ella. Sirve para distinguir «no hay datos»
#: de «ya no está en la flota».
CATALOGO = RAIZ / "docs" / "07-migracion" / "fase-0" / "catalogo-aplicaciones.md"

#: Como se nombra cada grupo en el cuaderno, cuando no es el mismo nombre.
ALIAS = {
    "Gestión de Riesgos": "Riesgos",
    "Registro": "Registros",
    "Gestión Contratos": "Contratos",
    # El cuaderno agrupa las dos versiones de AGEDYS en una sola entrada.
    "AGEDYS ECO": "APGEDYS",
    "AGEDYS Técnico": "APGEDYS",
}

#: Etiquetas de bloque del cuaderno cuyo texto se lee para buscar menciones.
BLOQUES = ("li", "p", "td", "h3", "div")

#: Etiquetas que, si aparecen dentro de un bloque, lo convierten en un
#: contenedor: su texto se atribuye a los bloques de dentro, no al contenedor.
CONTENEDORES = ("li", "p", "td", "h3", "div")

#: Frases que declaran una aplicación como retirada o fuera de alcance.
FUERA_DE_ALCANCE = (
    "fuera de alcance",
    "fuera del alcance",
    "fuera de la migración",
    "no entra en la migración",
    "no entran en la migración",
    "no se migra",
    "no se sanea",
    "no se certifica",
    "no figura",
    "no se usa",
    "retirad",
    "sale de la flota",
    "queda fuera",
    "otro departamento",
    "no participa",
    "excluid",
    "residuo",
)

#: Frases que dejan una aplicación como algo pendiente de resolver.
PENDIENTE = (
    "pendiente",
    "sin certificar",
    "no certificada",
    "no está certificada",
    "todavía no",
    "aún no",
    "no puede",
    "no pueden",
    "falta ",
    "faltan",
    "hasta que",
    "en espera",
    "a la espera",
    "por decidir",
    "hay que",
    "necesita una decisión",
    "requiere",
    "no tiene fecha",
    "retrasa",
    "bloquea",
)

#: Cardinales escritos con letra, para leer el recuento que declara el cuaderno.
NUMEROS = {
    "una": 1,
    "uno": 1,
    "dos": 2,
    "tres": 3,
    "cuatro": 4,
    "cinco": 5,
    "seis": 6,
    "siete": 7,
    "ocho": 8,
    "nueve": 9,
    "diez": 10,
}

#: Caracteres que no pueden Extremar un nombre de aplicación.
LIMITE = r"[\wÁÉÍÓÚÜÑáéíóúüñ]"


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


def sin_etiquetas(fragmento: str) -> str:
    """El texto de un fragmento de HTML, sin marcas ni entidades."""
    texto = re.sub(r"<[^>]+>", " ", fragmento)
    texto = unescape(texto)
    return re.sub(r"\s+", " ", texto).strip()


def bloques(html: str) -> list[tuple[str, str]]:
    """El texto de cada bloque del cuaderno: viñetas, párrafos, celdas, cajas.

    Las cajas (`div`) solo cuentan si no contienen otros bloques: si no, su
    texto se atribuiría a los bloques de dentro y una frase de una viñeta se
    mezclaría con otra de la misma diapositiva.
    """
    textos: list[tuple[str, str]] = []
    for etiqueta in BLOQUES:
        for encontrado in re.finditer(rf"<{etiqueta}\b[^>]*>(.*?)</{etiqueta}>", html, re.S | re.I):
            contenido = encontrado.group(1)
            if etiqueta == "div" and any(
                f"<{contenedor}" in contenido.lower() for contenedor in CONTENEDORES
            ):
                continue
            texto = sin_etiquetas(contenido)
            if texto:
                textos.append((etiqueta, texto))
    return textos


def variantes(nombre: str) -> list[str]:
    """El nombre de la matriz y el nombre con el que lo dice el cuaderno."""
    nombres = [nombre]
    alias = ALIAS.get(nombre)
    if alias:
        nombres.append(alias)
    return nombres


def menciones(texto: str, nombres: list[str]) -> set[str]:
    """Qué nombres de la lista aparecen en el texto, sin solaparse.

    Los nombres más largos se buscan primero y se tapan al aparecer: así
    «Solicitudes HPS» no cuenta como una mención de «HPS».
    """
    por_variante: dict[str, list[str]] = {}
    for nombre in nombres:
        for variante in variantes(nombre):
            clave = variante.lower()
            destinos = por_variante.setdefault(clave, [])
            if nombre not in destinos:
                destinos.append(nombre)
    restante = texto
    encontradas: set[str] = set()
    for variante in sorted(por_variante, key=len, reverse=True):
        patron = re.compile(
            rf"(?<!{LIMITE}){re.escape(variante)}(?!{LIMITE})",
            re.IGNORECASE,
        )
        encontrado = patron.search(restante)
        if not encontrado:
            continue
        encontradas.update(por_variante[variante])
        restante = (
            restante[: encontrado.start()]
            + "\x00" * (encontrado.end() - encontrado.start())
            + restante[encontrado.end() :]
        )
    return encontradas


def aplicaciones_de_la_matriz() -> list[dict]:
    """Las aplicaciones de la matriz por aplicación, tal como las guarda."""
    if not MATRIZ.is_file():
        return []
    data = json.loads(MATRIZ.read_text(encoding="utf-8"))
    return [app for app in data.get("aplicaciones", []) if isinstance(app, dict)]


def certificadas_de_la_matriz(aplicaciones: list[dict]) -> list[str]:
    """Las aplicaciones que la matriz da por certificadas."""
    certificadas = []
    for app in aplicaciones:
        nombre = app.get("nombre", "")
        certificacion = app.get("certificacion") or {}
        estado = str(certificacion.get("estado", ""))
        if nombre and estado.lower().startswith("certificada"):
            certificadas.append(nombre)
    return certificadas


def nombres_de_la_flota() -> list[str] | None:
    """Las aplicaciones que la lanzadera conoce, según su catálogo.

    Se leen de la tabla de aplicaciones de producción del catálogo, no de una
    lista escrita a mano: si el catálogo cambia de formato, el verificador lo
    dice en vez de dar un verde por omisión.
    """
    if not CATALOGO.is_file():
        return None
    nombres: list[str] = []
    for linea in CATALOGO.read_text(encoding="utf-8").splitlines():
        if not linea.startswith("|"):
            continue
        celdas = [celda.strip() for celda in linea.strip().strip("|").split("|")]
        if len(celdas) != 6:
            continue
        nombre = celdas[1].replace("**", "").replace("`", "").strip()
        if not nombre or nombre in {"Id", "---"}:
            continue
        if nombre not in nombres:
            nombres.append(nombre)
    return nombres


def ausentes_de_la_matriz(aplicaciones: list[dict]) -> list[str] | None:
    """Las aplicaciones de la flota que la matriz ya no recoge.

    Son las que se han retirado: si el cuaderno las nombra, tiene que
    decirlo como retiradas, no como algo que falta.
    """
    flota = nombres_de_la_flota()
    if flota is None:
        return None
    en_matriz = [str(app.get("nombre", "")) for app in aplicaciones]
    en_matriz_mayus = [nombre.lower() for nombre in en_matriz]
    ausentes = []
    for nombre in flota:
        if not nombre:
            continue
        minuscula = nombre.lower()
        if minuscula in en_matriz_mayus:
            continue
        # «AGEDYS» es el nombre de una aplicación que ya no está, pero también
        # está dentro de «AGEDYS ECO»: ese caso lo cubre la matriz.
        if any(minuscula in otra for otra in en_matriz_mayus):
            continue
        ausentes.append(nombre)
    return ausentes


def vineta_de_certificaciones(textos: list[tuple[str, str]], nombres: list[str]) -> str | None:
    """La viñeta del cuaderno que afirma qué está certificado.

    Se localiza por la palabra «certificad» y no por su posición: la que más
    aplicaciones nombra es la del resumen de certificaciones.
    """
    for buscadas in ("li", "p", "td"):
        candidatas = [
            texto
            for etiqueta, texto in textos
            if etiqueta == buscadas and "certificad" in texto.lower() and menciones(texto, nombres)
        ]
        if candidatas:
            return max(candidatas, key=lambda texto: len(menciones(texto, nombres)))
    return None


def dice_que_esta_certificada(html: str, nombre: str) -> bool:
    """Si el cuaderno afirma, en algún sitio, que esa aplicación está certificada."""
    texto = sin_etiquetas(html)
    patron = re.compile(
        rf"certificad\w*\W+(?:[^.]{{0,40}})?{re.escape(nombre)}"
        rf"|{re.escape(nombre)}\W+(?:[^.]{{0,40}})?certificad\w*",
        re.IGNORECASE,
    )
    return bool(patron.search(texto))


def como_pendiente(texto: str, nombre: str) -> bool:
    """Si, en el texto, esa aplicación aparece con algo pendiente."""
    for clausula in re.split(r"[;·,.]|\sy\b", texto):
        if nombre.lower() not in clausula.lower():
            continue
        minuscula = clausula.lower()
        if any(marca in minuscula for marca in PENDIENTE):
            return True
    return False


def recuento_de_certificaciones(texto: str) -> int | None:
    """El número de certificaciones que declara el cuaderno, si lo declara."""
    encontrado = re.search(
        r"\b(\d+|una|uno|dos|tres|cuatro|cinco|seis|siete|ocho|nueve|diez)\s+certificad",
        texto,
        re.IGNORECASE,
    )
    if not encontrado:
        return None
    declarado = encontrado.group(1).lower()
    if declarado.isdigit():
        return int(declarado)
    return NUMEROS.get(declarado)


def tiene_fecha_de_referencia(app: dict) -> bool:
    """Si la matriz da una fecha de versión o de referencia para esa aplicación."""
    partes = []
    for seccion in ("certificacion", "cola_correo"):
        datos = app.get(seccion) or {}
        for clave in ("estado", "detalle"):
            valor = datos.get(clave)
            if valor:
                partes.append(str(valor))
    return bool(re.search(r"20\d{2}-\d{1,3}(?:-\d{1,2})?", " ".join(partes)))


def comprobar_certificaciones(
    html: str, textos: list[tuple[str, str]], aplicaciones: list[dict]
) -> list[str]:
    """Que el cuaderno diga la misma historia de certificaciones que la matriz."""
    problemas: list[str] = []
    nombres = [str(app.get("nombre", "")) for app in aplicaciones if app.get("nombre")]
    certificadas = certificadas_de_la_matriz(aplicaciones)
    vineta = vineta_de_certificaciones(textos, nombres)
    if vineta is None:
        return [
            "El cuaderno no tiene ninguna viñeta que hable de las certificaciones; "
            "no se puede comprobar el relato."
        ]

    nombrados = menciones(vineta, nombres)
    for nombre in certificadas:
        if nombre in nombrados:
            continue
        if dice_que_esta_certificada(html, nombre):
            continue
        problemas.append(f"El cuaderno no dice que «{nombre}» está certificada.")
    for nombre in sorted(nombrados - set(certificadas)):
        if como_pendiente(vineta, nombre):
            continue
        problemas.append(f"El cuaderno dice que «{nombre}» está certificada, pero la matriz no.")

    declarado = recuento_de_certificaciones(vineta)
    if declarado is not None and declarado != len(certificadas):
        problemas.append(
            f"El cuaderno declara {declarado} certificaciones y la matriz tiene "
            f"{len(certificadas)}: {', '.join(certificadas) or 'ninguna'}."
        )
    return problemas


def comprobar_produccion(
    textos: list[tuple[str, str]], aplicaciones: list[dict], ausentes: list[str]
) -> list[str]:
    """Que lo que el cuaderno llama «en producción» tiene respaldo en la matriz."""
    problemas: list[str] = []
    nombres = [str(app.get("nombre", "")) for app in aplicaciones if app.get("nombre")]
    por_nombre = {str(app.get("nombre", "")): app for app in aplicaciones}
    for _, texto in textos:
        for frase in re.split(r"(?<=[.;])\s+", texto):
            if not re.search(r"en producci[oó]n", frase, re.IGNORECASE):
                continue
            nombrados = menciones(frase, nombres + ausentes)
            for nombre in sorted(nombrados):
                if nombre in ausentes:
                    problemas.append(
                        f"El cuaderno nombra «{nombre}» en producción, pero no está en la matriz."
                    )
                    continue
                app = por_nombre.get(nombre)
                if app is None or not tiene_fecha_de_referencia(app):
                    problemas.append(
                        f"El cuaderno nombra «{nombre}» en producción, pero la matriz "
                        "no tiene fecha de versión ni de referencia para ella."
                    )
                elif (
                    not str((app.get("certificacion") or {}).get("estado", ""))
                    .lower()
                    .startswith("certificada")
                ):
                    problemas.append(
                        f"El cuaderno nombra «{nombre}» en producción, pero la matriz "
                        "todavía la da por pendiente de certificar."
                    )
    return problemas


def comprobar_retiradas(
    textos: list[tuple[str, str]], ausentes: list[str], vineta: str | None
) -> list[str]:
    """Que las aplicaciones retiradas se digan como retiradas, no como pendientes."""
    problemas: list[str] = []
    for nombre in ausentes:
        patron = re.compile(rf"(?<!{LIMITE}){re.escape(nombre)}(?!{LIMITE})", re.IGNORECASE)
        for _, texto in textos:
            for frase in re.split(r"(?<=[.;])\s+", texto):
                if not patron.search(frase):
                    continue
                minuscula = frase.lower()
                if not any(marca in minuscula for marca in FUERA_DE_ALCANCE):
                    problemas.append(
                        f"El cuaderno habla de «{nombre}», que ya no está en la matriz, "
                        "sin decir que está retirada o fuera de alcance."
                    )
                elif any(marca in minuscula for marca in PENDIENTE):
                    problemas.append(
                        f"El cuaderno deja «{nombre}» como algo pendiente, pero ya no "
                        "está en la matriz."
                    )
        if vineta and patron.search(vineta):
            problemas.append(
                f"La viñeta de certificaciones nombra «{nombre}», que ya no está en la matriz."
            )
    return problemas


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
        # El cuaderno puede ser más nuevo que sus fuentes (refleja certificaciones
        # del mismo día), pero nunca más viejo.
        if declarado < mas_reciente:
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
    aplicaciones = aplicaciones_de_la_matriz()
    if not MATRIZ.is_file():
        problemas.append(
            f"No se encuentra la matriz por aplicación ({MATRIZ}); no se puede "
            "comprobar el relato del cuaderno."
        )
    else:
        for app in aplicaciones:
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

    # 6, 7 y 8. el relato: certificaciones, producción y retiradas
    textos = bloques(html)
    nombres = [str(app.get("nombre", "")) for app in aplicaciones if app.get("nombre")]
    vineta = vineta_de_certificaciones(textos, nombres)
    ausentes = ausentes_de_la_matriz(aplicaciones) if MATRIZ.is_file() else None
    if ausentes is None:
        problemas.append(
            f"No se encuentra el catálogo de aplicaciones de la flota ({CATALOGO}); "
            "no se puede comprobar qué se ha retirado."
        )
        ausentes = []
    problemas.extend(comprobar_certificaciones(html, textos, aplicaciones))
    problemas.extend(comprobar_produccion(textos, aplicaciones, ausentes))
    problemas.extend(comprobar_retiradas(textos, ausentes, vineta))

    # el mismo problema puede salir de dos bloques: se cuenta una vez.
    problemas = list(dict.fromkeys(problemas))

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
    if MATRIZ.is_file():
        certificadas = certificadas_de_la_matriz(aplicaciones)
        print(f"  certificaciones: {len(certificadas)} ({', '.join(certificadas)})")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
