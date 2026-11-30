#!/usr/bin/env python3
"""#1793: la forma de la clave `stop_the_line` del host-contract, en un solo sitio.

La regla la necesitan dos gates: el merge gobernado
(`assets/runner-controls/check_governed_merge.py`) y el gate de deriva del host
(`assets/host-readback/check_host_drift.py`). Vive en un modulo compartido con el
mismo proposito que `assets/host_plan.py`: que no existan dos definiciones que
puedan divergir. Un contrato con `stop_the_line` mal formado no puede pasar el
gate de deriva y solo fallar al intentar fusionar.

Regla (#1784): la clave es opcional y sus miembros tambien; ausente la clave, o
ausente un miembro, la senal sigue activa (el comportamiento de hoy). Cada miembro
es un booleano. Una forma que no sea un objeto con esos miembros es una forma rota,
no una clave ausente: se distingue por presencia, no por el valor. Una declaracion
rota no se ignora en silencio (HR-3): el gate que la encuentra falla cerrado (exit 2),
cada uno con su propio mecanismo; aqui solo se decide cual es la forma valida.

Solo stdlib.
"""
from typing import NamedTuple

STOP_THE_LINE_KEY = "stop_the_line"
STOP_THE_LINE_MEMBERS = ("night_red_enabled", "main_red_enabled")


class StopTheLineShapeError(Exception):
    """La declaracion de `stop_the_line` no tiene una forma valida.

    Quien la levanta no decide como se falla: cada gate la traduce a su exit 2.
    """


class StopTheLine(NamedTuple):
    """Que senales de la parada de linea aplica el gate (#1784)."""

    night_red_enabled: bool = True
    main_red_enabled: bool = True


def stop_the_line_switch(contract: dict) -> StopTheLine:
    """Lee `stop_the_line` del contrato; levanta `StopTheLineShapeError` si la forma no vale.

    Ausente la clave, o ausente un miembro, devuelve la senal activa: el
    comportamiento de hoy. La clave presente con valor `null` es una forma rota.
    """
    if STOP_THE_LINE_KEY not in contract:
        return StopTheLine()
    value = contract[STOP_THE_LINE_KEY]
    if not isinstance(value, dict):
        raise StopTheLineShapeError(  # noqa: TRY003
            f"{STOP_THE_LINE_KEY} must be an object with the boolean members "
            f"{list(STOP_THE_LINE_MEMBERS)}, got {value!r}")
    unknown = sorted(set(value) - set(STOP_THE_LINE_MEMBERS))
    if unknown:
        raise StopTheLineShapeError(  # noqa: TRY003
            f"{STOP_THE_LINE_KEY} has unknown members {unknown}; "
            f"expected {list(STOP_THE_LINE_MEMBERS)}")
    flags = {}
    for member in STOP_THE_LINE_MEMBERS:
        flag = value.get(member, True)
        if not isinstance(flag, bool):
            raise StopTheLineShapeError(  # noqa: TRY003
                f"{STOP_THE_LINE_KEY}.{member} must be a boolean, got {flag!r}")
        flags[member] = flag
    return StopTheLine(night_red_enabled=flags["night_red_enabled"],
                       main_red_enabled=flags["main_red_enabled"])
