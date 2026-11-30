type: patch

El generador del documento operativo (`ci-pattern adoption generate-doc`) ahora lee los inputs obligatorios del workflow gobernado y los nombra en el comando del camino gobernado (`gh workflow run <workflow> -f pr=<N> -f sha=<sha>`), de modo que el comando ya se puede ejecutar; un workflow sin inputs obligatorios no cambia. Caso real: APAP_WEB#4672 (PR #4682) declaró `sha` como input obligatorio en `runner-merge.yml` y el documento generado no lo nombraba (#1819).
