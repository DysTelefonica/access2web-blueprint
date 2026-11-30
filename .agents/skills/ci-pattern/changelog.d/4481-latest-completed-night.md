type: patch

**Qué.** La parada de línea toma la **nocturna completada más reciente por `created_at`** y la busca en todas las páginas que hagan falta. Antes se quedaba con la primera ejecución completada que encontraba en la primera página: en APAP_WEB (Refs ardelperal/APAP_WEB#4481) eso fue la noche de las 04:00Z (fallo) en vez de la relanzada de las 04:07Z (verde), y todas las fusiones se pararon desde las 15:18Z. La consulta a la API ya no filtra por estado —su filtro `status=completed` puede esconder una ejecución completada, y la relanzada no aparecía en ninguna página con ese filtro— y el estado se filtra aquí, leyendo cada ejecución.

**Cómo.** El lector pide la página que le pidan (`page`), se recorren hasta `MAX_RUNS_PAGES` o hasta agotar el `total_count` que informa la API, y entre las ejecuciones que cuentan gana la de `created_at` más reciente.

**Tests.** `LatestCompletedNightTests` en `assets/runner-controls/tests/test_stop_the_line.py`: dos noches del mismo día (manda la más reciente), la relanzada en la página 2 (y se han pedido dos páginas), una sola noche que sigue decidiendo, una ejecución a medias más reciente que no levanta la línea, y una página llena sin `total_count` que no corta el recorrido.
