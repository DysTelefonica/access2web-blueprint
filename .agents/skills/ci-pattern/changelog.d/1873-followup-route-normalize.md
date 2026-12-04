type: patch

El detective de la ronda de propagación (#1873) compara las rutas de los ficheros del PR normalizadas (separadores, `./`, `..`, barras dobles) y sin distinguir mayúsculas, y cuenta también la ruta exacta del directorio de los assets del detective. Trucos de ruta hacia `.agents/skills/ci-pattern/assets/` abren incidente. Tests: los trucos de ruta, exactamente 100 ficheros con una segunda página vacía (lista completa, sin incidente) y una segunda página mal formada (exit 2, sin incidente). Condición del dueño (coord 20261204T134139Z-12372): el riesgo residual no se acepta tal cual.
