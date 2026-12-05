type: minor

Gancho opcional de solape de workflows en el merge gobernado canónico (#1971): con `workflow_file_overlap: true` en el host-contract, el merge se niega cuando otra PR abierta de la base toca el mismo fichero de `.github/workflows/`. Regla del dueño: como máximo una PR abierta por fichero; gana la más antigua, un borrador no bloquea, un renombrado cuenta como solape. Lectura incompleta o valor no booleano fallan cerrado.
