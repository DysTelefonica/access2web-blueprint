type: patch

El diagrama de la cadena de `governed-delivery` ya no pone la palabra de cierre de la punta: pasa de `PR-N (Closes #N)` a `PR-N (la punta)`. Un eslabón que copiaba el diagrama entero se quedaba bloqueado por HR-7, y el merge gobernado lo bloquearía igual al fusionar, porque GitHub cierra la issue esté donde esté la palabra. La regla 3 añade que la punta se nombra sin palabra de cierre; la palabra de cierre vive en el cuerpo de la punta (#1816).
