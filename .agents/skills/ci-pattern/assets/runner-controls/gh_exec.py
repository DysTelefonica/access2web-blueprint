#!/usr/bin/env python3
# ci-pattern asset -- llamadas `gh api` compartidas de runner-controls (#1978)
"""Helpers de `gh api` que comparten ``rerun_run.py`` y ``check_governed_merge.py``.

Sacados de ``safe_merge.py`` antes de retirarlo (#1978) sin cambiar comportamiento. No es un
camino de fusion: no escribe en la API. ``github_rest.py`` habla con la API por HTTP con token;
estos helpers llaman al ``gh`` del host (credenciales del ``gh``, ``CI_PATTERN_GH`` para los tests).
Solo stdlib; cada llamada lleva timeout.
"""
import json
import os
import shutil
import subprocess
import sys

GH_TIMEOUT = 30


class MergeFailClosedError(Exception):
    """A condition the merge refuses to interpret; maps to exit 2.

    Each subclass owns its message template; raise sites pass data only.
    """

    template = "fail closed"

    def __init__(self, *details: object) -> None:
        super().__init__(self.template.format(*details))


class GhCallFailedError(MergeFailClosedError):
    template = "gh api call failed: {0}"


class GhApiFailedError(MergeFailClosedError):
    template = "gh api failed ({0}): {1}"


class GhJsonInvalidError(MergeFailClosedError):
    template = "gh api returned no valid JSON: {0}"


def gh_command() -> list[str]:
    """``gh`` a ejecutar: ``$CI_PATTERN_GH`` si esta fijada (una ruta ``.py`` corre
    con este mismo Python) y, si no, ``gh`` del PATH. Los tests fijan la ruta del
    ``gh`` falso; nunca dependen de como resuelve el PATH (#1609)."""
    explicit = os.environ.get("CI_PATTERN_GH")
    if explicit and explicit.endswith(".py"):
        return [sys.executable, explicit]
    return [explicit or "gh"]


def run_command(argv: list[str], timeout: int) -> subprocess.CompletedProcess:
    """Run ``argv`` with the executable resolved through PATH to an absolute path.

    The only ``subprocess`` call of this module. A missing executable raises
    ``FileNotFoundError`` (an ``OSError``), as ``subprocess.run`` did before.
    ``gh`` is ``gh_command()`` (#1609).
    """
    if argv[0] == "gh":
        argv = [*gh_command(), *argv[1:]]
    executable = shutil.which(argv[0])
    if executable is None:
        raise FileNotFoundError(argv[0])
    # #1491: UTF-8 con cualquier locale; en Windows (cp1252) un emoji del cuerpo
    # de la PR dejaba stdout en None.
    return subprocess.run([executable, *argv[1:]], capture_output=True, text=True,  # noqa: S603 - fixed argv, no shell
                          encoding="utf-8", errors="replace", timeout=timeout)


def gh_json(path: str) -> object:
    try:
        proc = run_command(["gh", "api", path], GH_TIMEOUT)
    except (OSError, subprocess.TimeoutExpired) as exc:
        raise GhCallFailedError(exc) from exc
    if proc.returncode != 0:
        stderr = proc.stderr.strip()
        # Un error de la API (5xx) es falla cerrada, nunca verde (HR-3).
        raise GhApiFailedError(proc.returncode, stderr)
    try:
        return json.loads(proc.stdout)
    except json.JSONDecodeError as exc:
        raise GhJsonInvalidError(exc) from exc
