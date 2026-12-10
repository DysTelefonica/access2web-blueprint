"""El cuaderno de presentación: que sea autónomo, completo y que esté al día.

El cuaderno es un artefacto que se proyecta delante de dirección: no puede
depender de nada externo, no puede nombrar a personas y sus cifras tienen que
cuadrar con las fuentes del repositorio. Este fichero fija las dos cosas.

- Las invariantes del documento (autonomía, número de diapositivas,
  accesibilidad, ausencia de nombres) se comprueban en cada ejecución de la
  suite: no dependen de los datos y no se rompen solas.
- La synchronicidad con los datos se comprueba con
  ``scripts/verificar_cuaderno.py``, que devuelve el veredicto y la lista de
  lo que hay que corregir. Aquí se prueba el verificador con un cuaderno
  desfasado, no con el cuaderno de verdad: cuando los datos avanzan, el
  verificador avisa y el cuaderno se corrige; el fallo no tiene que caerle a
  quien no toque el cuaderno.
"""

from __future__ import annotations

import html.parser
import importlib.util
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
CUADERNO = ROOT / "design" / "presentacion" / "01-diapositivas.html"
SCRIPT = ROOT / "scripts" / "verificar_cuaderno.py"


def _cargar_verificador():
    spec = importlib.util.spec_from_file_location("verificar_cuaderno", SCRIPT)
    modulo = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(modulo)
    return modulo


VERIFICADOR = _cargar_verificador()


class _Contador(html.parser.HTMLParser):
    """Anidamiento, identificadores y atributos que importan."""

    VACIOS = {
        "meta",
        "br",
        "hr",
        "img",
        "input",
        "link",
        "col",
        "area",
        "base",
        "source",
        "path",
        "circle",
        "rect",
        "line",
        "polygon",
        "polyline",
        "text",
        "tspan",
    }

    def __init__(self) -> None:
        super().__init__()
        self.pila: list[str] = []
        self.errores: list[str] = []
        self.ids: list[str] = []
        self.svg: list[str] = []
        self.th: list[str] = []
        self.externos: list[str] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        valores = dict(attrs)
        if "id" in valores and valores["id"]:
            self.ids.append(valores["id"])
        if tag == "svg":
            self.svg.append(valores.get("aria-label") or "")
        if tag == "th":
            self.th.append(valores.get("scope") or "")
        for nombre in ("src", "href"):
            valor = valores.get(nombre)
            if valor and not valor.startswith("#"):
                self.externos.append(valor)
        if tag not in self.VACIOS:
            self.pila.append(tag)

    def handle_endtag(self, tag: str) -> None:
        if tag in self.VACIOS:
            return
        if self.pila and self.pila[-1] == tag:
            self.pila.pop()
        else:
            self.errores.append(tag)


def _analizar(texto: str) -> _Contador:
    contador = _Contador()
    contador.feed(texto)
    return contador


def test_el_cuaderno_es_autonomo_y_no_roto() -> None:
    texto = CUADERNO.read_text(encoding="utf-8")
    contador = _analizar(texto)
    assert not contador.errores, f"cierres que no cuadran: {contador.errores[:5]}"
    assert not contador.pila, f"etiquetas sin cerrar: {contador.pila[:5]}"
    assert not contador.externos, f"recursos externos: {contador.externos[:5]}"
    assert len(contador.ids) == len(set(contador.ids)), "hay identificadores repetidos"


def test_el_cuaderno_tiene_catorce_diapositivas_y_puede_navegarse() -> None:
    texto = CUADERNO.read_text(encoding="utf-8")
    for numero in range(1, 15):
        assert f'id="d{numero}"' in texto, f"falta la diapositiva {numero}"
    assert len(re.findall(r'<section class="slide', texto)) == 14


def test_el_cuaderno_es_accesible() -> None:
    contador = _analizar(CUADERNO.read_text(encoding="utf-8"))
    assert contador.svg, "el cuaderno no tiene dibujos"
    assert all(etiqueta for etiqueta in contador.svg), "un SVG sin aria-label"
    assert all(ambito for ambito in contador.th), "una cabecera de tabla sin scope"


def test_el_cuaderno_no_nombra_a_ninguna_persona() -> None:
    texto = CUADERNO.read_text(encoding="utf-8")
    for nombre in ("Ricardo", "Óscar", "Ana", "Andrés", "Juan Félix", "ardelperal"):
        assert nombre not in texto, f"el cuaderno nombra a {nombre}"


def test_el_verificador_dice_que_el_cuaderno_esta_al_dia() -> None:
    """Con los datos del repositorio, el cuaderno no puede estar desfasado."""
    assert VERIFICADOR.main([]) == 0


def test_el_verificador_avisa_cuando_una_cifra_se_queda_corta(tmp_path: Path) -> None:
    """Un cuaderno con una cifra desfasada tiene que ser señalado, no aceptado."""
    texto = CUADERNO.read_text(encoding="utf-8")
    desfasado = texto.replace("99 de 269 tareas", "98 de 269 tareas")
    assert desfasado != texto, "el cuaderno no dice «99 de 269 tareas»"
    copia = tmp_path / "01-diapositivas.html"
    copia.write_text(desfasado, encoding="utf-8")
    original = VERIFICADOR.CUADERNO
    VERIFICADOR.CUADERNO = copia
    try:
        assert VERIFICADOR.main([]) == 1
    finally:
        VERIFICADOR.CUADERNO = original
