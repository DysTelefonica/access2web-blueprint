type: minor

La parada de línea del merge gobernado (`stop_the_line.py`, #1627) admite dos opciones del
consumer que deciden qué ejecuciones cuentan como la noche (#1728): `--night-actor <login>`,
que exige que el `workflow_dispatch` con marcador lo haya lanzado ese actor (login completo,
`[bot]` incluido, sin distinguir mayúsculas; se lee de `triggering_actor`), y
`--no-night-schedule`, que hace que las ejecuciones `schedule` no cuenten (la API ni se
consulta para ellas). Sin las opciones, el comportamiento es el de hoy. Convive con el
interruptor por contrato `stop_the_line` (#1784). Refs #1728.
