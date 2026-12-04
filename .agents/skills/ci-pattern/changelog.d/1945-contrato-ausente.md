type: minor

El control de incidentes arranca sin host-contract (#1945): si la revisión desplegada no trae el contrato (404), se usa el del candidato con aviso; si ninguna lo trae, la etiqueta es priority:p0 con aviso. Un contrato existente pero ilegible sigue reteniendo (exit 2). Solo un 404 exacto cuenta como ausencia.
