# Certificación y relevo por aplicación

Una ficha por aplicación con lo que está certificado, lo que falta, qué script se aplica, dónde y en qué orden, y qué **no** hacer todavía. La mantiene al día la sesión de saneamiento (blueprint). Cada certificación, despliegue, ejecución de script o respuesta a la sesión de una aplicación actualiza su ficha y esta tabla el mismo día.

- Plantilla: [plantilla.md](plantilla.md).
- Coordinaciones cerradas: [conversión de `TbUsuariosAplicaciones.ID` (Lanzadera#66)](coordinacion-lanzadera-66.md), cerrada el 2026-12-14 en producción y PRUEBAS.
- Reglas comunes:
  - La D1 certifica el **código** contra el esquema del ensayo PostgreSQL, no el fichero de producción.
  - Un cambio de estructura en producción viaja como un script PS 5.1 dentro de la release, que ejecuta el propietario (`docs/07-migracion/hallazgos-saneamiento.md`, regla (c)).
  - Cuando hay varios escritores, primero se despliegan los fronts tolerantes y después se convierte el backend (`docs/07-migracion/fase-1/plan-aplicacion.md:78-84`).

**Corte: 2026-12-14 (noche).**

| Aplicación | Estado | Producción | D1 | Bloqueo o reserva | Próximo paso |
|---|---|---|---|---|---|
| [Lanzadera](lanzadera.md) | certificada | 2026-023 (rc `0158a7c`) | v6 | — | Lanzadera#77 (próximo ciclo) |
| [Expedientes](expedientes.md) | certificada | 2026-012 (`ca83fc1`) | v5 definitiva + D1 ampliada (Expedientes#368) | — | Cerrar Expedientes#368 |
| [Solicitudes HPS](solicitudes-hps.md) | certificada | 2026-003 (`c8c61308`) | v5 sobre `746b51c` | — | Limpieza opcional #11 → #16, si la quiere el propietario |
| [HPS](hps.md) | certificada | 2026-005 (sin verificar) | v5 sobre `c6928b9` | Publicar 2026-006 exige antes `Deploy-HpsProduccion.ps1` sobre `HPST.accdb` | Publicar 2026-006 con su script |
| [Seguridad](seguridad.md) | en certificación | sin verificar | sin veredicto | Lista del DDL 2026-001 cerrada (PR #84); falta recargar `a2w_seguridad` | Recarga del ensayo y pasada D1 en PG |
| [Condor](condor.md) | en certificación | sin verificar (última release 2026-005.1) | sin veredicto (`.accdb` 713/714, PG 703/714) | Rojos pendientes | Repetir las baterías tras #121 y #122 |
| [No Conformidades](no-conformidades.md) | certificada | 2026-011 | v5 definitiva (`e178571`) | Recertificación v6 abierta (#257) | Cerrar la v6 |
| [Gestión de Riesgos](gestion-riesgos.md) | bloqueada | sin verificar (última release 2026-007.5) | no certificada (B4, B6, B10) | Rojos de producto; conversión a autonumérico pendiente | Corregir los rojos y repetir la pasada completa |
| [Registro](registro.md) | sin empezar | sin verificar (2025-001) | sin veredicto | Sin pasada ni informe | Primera pasada D1 v5 |
| [AGEDYS ECO](agedys-eco.md) | en certificación | 2026-007 (`a6c4692`) | v4 «salvo correo»; batería v5 165/165 sin veredicto | Veredicto v5 pendiente | Publicar el veredicto v5 |
| [AGEDYS Técnico](agedys-tecnico.md) | certificada salvo correo | sin verificar | v5 sobre `fa46f4c` (PG 472/472, `.accdb` 502/502) | Ensayo con la clave de `TbLog` aplicada a mano (plan B) | Recertificación v6 y publicar 2026-003 |
| [Brass](brass.md) | sin empezar | sin verificar (última release 2026-003) | sin veredicto | Ninguna issue de saneamiento cerrada | Arrancar el saneamiento |
| [Automatización (servidor)](automatizacion.md) | en certificación | sin verificar (estable v3.3.0) | sin D1 (se certifica script a script) | Reescritura a PowerShell (v4.0.0-rc2) | Comprobaciones 4 y 5 de la UAT del servidor |

## Datos que el JSON de seguimiento tiene desfasados

Detectados al escribir las fichas el 2026-12-14. Se corrigen en `docs/07-migracion/seguimiento/saneamiento-por-aplicacion.json` en el siguiente corte semanal:
- Lanzadera: el JSON dice «tag 2026-013 sin publicar», pero la release publicada es 2026-022.
- Condor y Gestión de Riesgos: el JSON no recoge el cierre de condor#121 y #122 (2026-12-11).
