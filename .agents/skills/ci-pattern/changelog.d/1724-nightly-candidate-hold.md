type: minor

La noche despliega el verde más reciente de `main` que sea antepasado de la punta y de la revisión desplegada, elegido por un job `candidate` del workflow. Build, pruebas, `plan` y `deploy` trabajan sobre ese sha (#1724). Sin verde anterior, el candidato es la punta y el gate exige igualmente los seis jobs requeridos en verde sobre ella: la noche verde es la única puerta del deploy.
