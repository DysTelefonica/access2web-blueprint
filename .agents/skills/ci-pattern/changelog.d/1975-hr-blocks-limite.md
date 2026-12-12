type: patch

**Qué.** El resolvedor de la HR de un gate (`_hr_blocks` / `_hr_citing_gate`, en `assets/bin/ci-pattern`) corta cada bloque HR en la entrada siguiente o en el siguiente encabezado `##`, y atribuye el gate por la ruta exacta que cita la HR, no por su carpeta.
**Causa.** El último bloque HR de `SKILL.md` llegaba hasta el final del fichero y absorbía las rutas citadas en `## §3 Decision Gates`: HR-93 salía como HR de `check_host_drift.py`, `check_required_jobs.py` y otros. Además, una cita de un gate de `assets/<carpeta>/` atribuía esa HR a todos los gates de la carpeta (HR-95 y HR-54.15 salían en `check_runner_binding.py`).
**Arreglo.** Corte del bloque en el encabezado y atribución solo por ruta exacta. Las HR 93, 94 y 95 vuelven a su orden numérico en `SKILL.md`, que ya no depende del resolvedor.
**A partir de ahora.** Un gate que ninguna HR cita por su ruta sale «sin HR» (`check_branch_name.py`, `check_parity.py`, `check_required_jobs.py`, `check_force_push_guard.py`, `check_runner_binding.py`): el aviso no inventa la atribución. (#1975)
