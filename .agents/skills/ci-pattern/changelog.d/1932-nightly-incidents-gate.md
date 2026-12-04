type: minor

El pipeline nocturno comprueba los incidentes P0 abiertos (`open_incidents.py`) en el gate `plan --candidate` y en el job `deploy`, y retiene el despliegue si alguno contiene la historia del candidato; `--since none` equivale a sin último deploy. La etiqueta de prioridad sale del contrato del commit desplegado, leído por la API (el del candidato en el primer despliegue); una lectura fallida retiene.
