type: minor

La fase 0 del gate `ci-pattern adoption check` admite una cuarta disposición, `local` (#2011): un artefacto propio del proyecto que NO viene del patrón, con `reason` obligatorio y sin `target`. Además, una entrada de inventario que falta (una etiqueta del host sin inventariar o un artefacto de gobierno sin entrada) AVISA por stderr nombrándola y NO bloquea la cadena de adopción; la fase 3, donde se instala el árbol, la sigue exigiendo.
