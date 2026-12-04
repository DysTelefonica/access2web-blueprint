type: minor

El gate de contrato de PR bloquea (HR-94, #1924) una línea del cuerpo del PR o de un fragmento `changelog.d/*.md` cambiado que afirme una decisión del dueño sin un enlace al registro en esa misma línea (PR, issue, comentario, `#N` o id de coord). «pendiente del dueño» no se bloquea. No cuentan los comentarios HTML ni los bloques de código. Origen: el caso de #1919 (#1873), que afirmaba una aceptación del dueño que no constaba en ningún registro. Detalle: `references/owner-decision-claims.md`.
