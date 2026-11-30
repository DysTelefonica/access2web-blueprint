"""Solape de workflows entre una rama y su base (#783, #1735).

Un PR que cambia el mismo fichero de ``.github/workflows/`` que su base desde la
bifurcación no se puede fusionar con ``GITHUB_TOKEN``: GitHub rechaza un merge que
crea contenido de workflow nuevo y el token no tiene el permiso ``workflows``.

Este módulo es la única fuente de esa detección. Lo usan el gate del merge
(``check_governed_merge``, sobre la API) y el preflight local (``pr_preflight``,
sobre git), así que los dos dan el mismo solape para los mismos ficheros.
Puro: sin red ni subprocesos.
"""

WORKFLOWS_DIR = ".github/workflows/"


def shared_workflow_files(branch_paths, base_paths):
    """Ficheros de ``.github/workflows/`` que la rama y la base han cambiado ambas.

    ``branch_paths``: cambios de la rama desde el merge-base; ``base_paths``: cambios
    de la base desde ese mismo merge-base. Devuelve la lista ordenada, sin duplicados.
    """
    return sorted(name for name in set(branch_paths)
                  if name.startswith(WORKFLOWS_DIR) and name in set(base_paths))
