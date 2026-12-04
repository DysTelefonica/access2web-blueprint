type: minor

El control de incidentes P0 del pipeline nocturno ejecuta el helper desde la revisión desplegada, consulta cada etiqueta por separado (unión del contrato desplegado, el del candidato y `priority:p0`) y el gate también lo aplica (#1942).

En el arranque (el consumer aún no tiene el control), si la revisión desplegada no trae `open_incidents.py` se usa el del candidato y se avisa; si falta el checkout desplegado el job falla y retiene.
