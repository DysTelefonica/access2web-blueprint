type: patch

El deploy nocturno registra el deployment con el sha del candidato, no con la punta: el job `environment:` deja su registro con `github.sha`, así que el paso que crea el deployment con `ref` = candidato, y lo marca en éxito, es el que `deployed_revision()` lee (#1930). Antes, el comentario del template afirmaba algo falso.
