type: minor

El gate de deriva del host (`assets/host-readback/check_host_drift.py`) valida también la forma
de la clave `stop_the_line` del `host-contract` (#1793, cierra el follow-up de #1784): antes la
forma la validaba solo el merge gobernado, de modo que un contrato con `stop_the_line` mal
formado pasaba el readback y fallaba al intentar fusionar. La regla vive ahora en un único
módulo compartido, `assets/stop_the_line_contract.py`, con el mismo fin que `assets/host_plan.py`:
que no existan dos definiciones que puedan divergir. Los dos gates aplican la misma regla
(objeto; miembros conocidos `night_red_enabled` y `main_red_enabled`; booleanos; `null` es forma
rota, no clave ausente) y los dos fallan cerrado con exit 2 cuando la forma no vale. El
comportamiento del merge gobernado no cambia: solo cambia dónde vive la definición y qué hace el
readback del host con una declaración rota. Un test de paridad pasa el mismo contrato roto por
los dos gates y comprueba que los dos salen con 2 nombrando `stop_the_line`, así que la paridad
es una propiedad comprobada y no una promesa. Refs #1793.
