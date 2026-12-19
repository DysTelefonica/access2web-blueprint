# Certificación y relevo por aplicación

Una ficha por aplicación con lo que está certificado, lo que falta, qué script se aplica, dónde y en qué orden, y qué **no** hacer todavía. La mantiene al día la sesión de saneamiento (blueprint). Cada certificación, despliegue, ejecución de script o respuesta a la sesión de una aplicación actualiza su ficha y esta tabla el mismo día.

- Plantilla: [plantilla.md](plantilla.md).
- Coordinaciones cerradas: [conversión de `TbUsuariosAplicaciones.ID` (Lanzadera#66)](coordinacion-lanzadera-66.md), cerrada el 2026-12-14 en producción y PRUEBAS.
- Reglas comunes:
  - La D1 certifica el **código** contra el esquema del ensayo PostgreSQL, no el fichero de producción.
  - Un cambio de estructura en producción viaja como un script PS 5.1 dentro de la release, que ejecuta el propietario (`docs/07-migracion/hallazgos-saneamiento.md`, regla (c)).
  - Cuando hay varios escritores, primero se despliegan los fronts tolerantes y después se convierte el backend (`docs/07-migracion/fase-1/plan-aplicacion.md:78-84`).

**Corte: 2026-12-16 (noche).**

| Aplicación | Estado | Producción | D1 | Bloqueo o reserva | Próximo paso |
|---|---|---|---|---|---|
| [Lanzadera](lanzadera.md) | certificada | 2026-023 (rc `0158a7c`) | v6 | — | Lanzadera#77 (próximo ciclo) |
| [Expedientes](expedientes.md) | certificada | 2026-012 (`ca83fc1`) | v5 definitiva + D1 ampliada (Expedientes#368) | — | Cerrar Expedientes#368 |
| [Solicitudes HPS](solicitudes-hps.md) | certificada | 2026-003 (`c8c61308`) en producción; 2026-004 certificada (`dd055d85`) | v6 sobre `dd055d85` | — | UAT, release y script de backend del propietario |
| [HPS](hps.md) | certificada | 2026-007 (`2501c49`, en producción desde el 2026-12-18) | v6 sobre `58a77ff0`; definitiva sobre el tag (delta solo de documentación) | Correo (#1741) | Cierre del círculo hecho (copia local revinculada); siguiente ciclo |
| [Seguridad](seguridad.md) | en certificación | sin verificar | sin veredicto | Lista del DDL 2026-001 cerrada (PR #84); falta recargar `a2w_seguridad` | Recarga del ensayo y pasada D1 en PG |
| [Condor](condor.md) | certificada salvo correo | sin verificar (última release 2026-005.1; `2026-007.rc2` en PRUEBAS) | v5 definitiva sobre `3e80366` | Correo (#1741); aplicar `Aplicar-Estructura-2026-007.ps1` en producción tras UAT | Superar UAT y publicar 2026-007 con su script |
| [No Conformidades](no-conformidades.md) | certificada | 2026-011 | v5 definitiva (`e178571`) | Recertificación v6 abierta (#257) | Cerrar la v6 |
| [Gestión de Riesgos](gestion-riesgos.md) | certificada | sin verificar (última release 2026-007.5) | v6 sobre `d985702` (Access 71/71, PG 429/431; log limpio) | Reservas no bloqueantes: fixtures de test con Max+1, `Test_UATCalidad` escribe en el backend de certificación, cuelgue intermitente del cliente | UAT y publicar 2026-008.2 con `paso-produccion-2026-008.ps1` |
| [Registro](registro.md) | sin empezar | sin verificar (2025-001) | sin veredicto | Sin pasada ni informe | Primera pasada D1 v5 |
| [AGEDYS ECO](agedys-eco.md) | certificada salvo correo | 2026-008 (`6ffceee`) | v6 definitiva sobre `6ffceee` (PG 171/171) | Correo (#1741) | En producción con `Paso-Estructura-2026-003.ps1` aplicado (17/17); pendiente #1741 |
| [AGEDYS Técnico](agedys-tecnico.md) | certificada salvo correo | 2026-003 (`053d6f0`) | v6 definitiva sobre `053d6f0` (PG 472/472 + 8/8 identidad/H33) | Correo (#1741) | En producción con `Paso-Estructura-2026-003.ps1` aplicado (17/17); pendiente #1741 |
| [Brass](brass.md) | sin empezar | sin verificar (última release 2026-003) | sin veredicto | Ninguna issue de saneamiento cerrada | Arrancar el saneamiento |
| [Automatización (servidor)](automatizacion.md) | en certificación | sin verificar (estable v3.3.0) | sin D1 (se certifica script a script) | Reescritura a PowerShell (v4.0.0-rc2) | Comprobaciones 4 y 5 de la UAT del servidor |

## Datos que el JSON de seguimiento tiene desfasados

Detectados al escribir las fichas el 2026-12-14. Se corrigen en `docs/07-migracion/seguimiento/saneamiento-por-aplicacion.json` en el siguiente corte semanal:
- Lanzadera: el JSON dice «tag 2026-013 sin publicar», pero la release publicada es 2026-022.
- Condor y Gestión de Riesgos: el JSON no recoge el cierre de condor#121 y #122 (2026-12-11).
