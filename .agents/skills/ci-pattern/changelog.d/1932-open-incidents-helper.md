type: minor

Nuevo `open_incidents.py` (#1932, eslabón 2): antes de desplegar, un candidato queda retenido si tiene un incidente P0 abierto con marcador `incident-sha` cuyo commit es antepasado suyo y no del último deploy. Sale con 0 sin bloqueo, 1 bloqueado (nombra la URL del incidente) y 2 si no puede decidir. Una issue con la etiqueta pero sin marcador no bloquea: se avisa con su URL. Pagina hasta una página corta; más de 10 páginas llenas falla cerrado. Lee la etiqueta de prioridad del contrato.
