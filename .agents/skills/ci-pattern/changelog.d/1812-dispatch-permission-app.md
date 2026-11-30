type: minor

El texto generado del merge en el documento operativo (paso 9 del flujo y sección «Merge») dice «con una identidad (persona o App) con permiso de escritura en el repositorio» en lugar de «con cuenta»: el precheck de despacho de `governed-delivery` depende del tipo de identidad, y una GitHub App con token de instalación no es una cuenta colaboradora (team-skills#1812). Coherente con los partials `web` y `governance/ci-pattern`.
