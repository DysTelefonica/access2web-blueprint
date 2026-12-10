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
import json
import re
from contextlib import contextmanager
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


def test_el_verificador_dice_que_el_cuaderno_esta_al_dia(tmp_path: Path) -> None:
    """Un cuaderno que cuadra con sus fuentes se acepta, sin mirar el día.

    La prueba no usa el cuaderno del repositorio: así el verificador se puede
    probar aunque el cuaderno de verdad se actualice en otro pull request.
    """
    with _entorno_de_prueba(tmp_path, "No Conformidades, HPS y Solicitudes HPS"):
        assert VERIFICADOR.main([]) == 0


def test_el_verificador_avisa_cuando_una_cifra_se_queda_corta(tmp_path: Path) -> None:
    """Un cuaderno con una cifra desfasada tiene que ser señalado, no aceptado."""
    texto = CUADERNO.read_text(encoding="utf-8")
    desfasado = texto.replace("61 de 240 tareas", "60 de 240 tareas")
    assert desfasado != texto, "el cuaderno no dice «61 de 240 tareas»"
    copia = tmp_path / "01-diapositivas.html"
    copia.write_text(desfasado, encoding="utf-8")
    original = VERIFICADOR.CUADERNO
    VERIFICADOR.CUADERNO = copia
    try:
        assert VERIFICADOR.main([]) == 1
    finally:
        VERIFICADOR.CUADERNO = original


# --- El relato del cuaderno: certificaciones, retiradas y producción --------

#: Matriz de prueba: tres certificadas y una pendiente.
MATRIZ_DE_PRUEBA = {
    "corte": "2026-12-06",
    "aplicaciones": [
        {
            "nombre": "No Conformidades",
            "certificacion": {"estado": "certificada", "detalle": "criterios v5 · 2026-12-08"},
            "cola_correo": {"estado": "no"},
        },
        {
            "nombre": "HPS",
            "certificacion": {"estado": "certificada", "detalle": "criterios v5 · 2026-12-08"},
            "cola_correo": {"estado": "no"},
        },
        {
            "nombre": "Solicitudes HPS",
            "certificacion": {"estado": "certificada", "detalle": "criterios v5 · 2026-12-07"},
            "cola_correo": {"estado": "no"},
        },
        {
            "nombre": "Brass",
            "certificacion": {"estado": "pendiente", "detalle": "ciclo v5 abierto el 2026-12-06"},
            "cola_correo": {"estado": "no"},
        },
    ],
}

#: Catálogo de prueba: la flota conocida, con SICA ya retirada.
CATALOGO_DE_PRUEBA = """# Catálogo de prueba

| Id | Nombre | Front | Backend | Visible en la lanzadera | En el alcance |
|---|---|---|---|---|---|
| 1 | No Conformidades | a | b | Sí | Sí |
| 2 | HPS | a | b | Sí | Sí |
| 3 | Solicitudes HPS | a | b | Sí | Sí |
| 4 | Brass | a | b | Sí | Sí |
| 5 | SICA | a | b | Sí | No |
"""

#: Cuaderno de prueba con la viñeta de certificaciones que se le pasa.
CUADERNO_DE_PRUEBA = """<!DOCTYPE html>
<html lang="es"><body>
<section class="slide" id="d10">
<ul class="body">
<li><strong>Las certificadas:</strong> {vineta}</li>
</ul>
<p>corte de datos: 6 de diciembre de 2026</p>
</section>
</body></html>
"""


@contextmanager
def _entorno_de_prueba(tmp_path: Path, vineta: str):
    """Monta un cuaderno y una matriz de prueba y los enchufa en el verificador.

    Las pruebas no dependen de los datos del momento: si el cuaderno de
    verdad cambia, estas siguen diciendo lo mismo.
    """
    (tmp_path / "matriz.json").write_text(
        json.dumps(MATRIZ_DE_PRUEBA, ensure_ascii=False), encoding="utf-8"
    )
    (tmp_path / "catalogo.md").write_text(CATALOGO_DE_PRUEBA, encoding="utf-8")
    (tmp_path / "cuaderno.html").write_text(
        CUADERNO_DE_PRUEBA.format(vineta=vineta), encoding="utf-8"
    )
    constantes = ("CUADERNO", "MATRIZ", "CATALOGO", "AVANCE", "HALLAZGOS", "FASES", "SEMANAL")
    valores = {
        "CUADERNO": tmp_path / "cuaderno.html",
        "MATRIZ": tmp_path / "matriz.json",
        "CATALOGO": tmp_path / "catalogo.md",
        "AVANCE": tmp_path / "no-existe-avance.md",
        "HALLAZGOS": tmp_path / "no-existe-hallazgos.md",
        "FASES": tmp_path / "no-existe-fases.json",
        "SEMANAL": tmp_path / "no-existe-semanal",
    }
    originales = {nombre: getattr(VERIFICADOR, nombre) for nombre in constantes}
    try:
        for nombre, valor in valores.items():
            setattr(VERIFICADOR, nombre, valor)
        yield
    finally:
        for nombre, valor in originales.items():
            setattr(VERIFICADOR, nombre, valor)


def test_el_verificador_avisa_de_una_certificacion_que_la_matriz_no_tiene(
    tmp_path: Path, capsys
) -> None:
    """Un cuaderno que certifica lo que la matriz no da por certificado, se señala."""
    with _entorno_de_prueba(tmp_path, "No Conformidades, HPS, Solicitudes HPS y Brass"):
        assert VERIFICADOR.main([]) == 1
    salida = capsys.readouterr().out
    assert "Brass" in salida, salida
    assert "certificada" in salida, salida


def test_el_verificador_avisa_de_una_certificacion_que_el_cuaderno_omite(
    tmp_path: Path, capsys
) -> None:
    """Un cuaderno que se calla una certificación de la matriz, se señala."""
    with _entorno_de_prueba(tmp_path, "No Conformidades y HPS"):
        assert VERIFICADOR.main([]) == 1
    salida = capsys.readouterr().out
    assert "Solicitudes HPS" in salida, salida
    assert "certificada" in salida, salida
