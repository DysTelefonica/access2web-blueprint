# Certificación y relevo por aplicación

Una ficha por aplicación con lo que está certificado, lo que falta, qué script se aplica, dónde y en qué orden, y qué **no** hacer todavía. La mantiene al día la sesión de saneamiento (blueprint). Cada certificación, despliegue, ejecución de script o respuesta a la sesión de una aplicación actualiza su ficha y esta tabla el mismo día.

- Plantilla: [plantilla.md](plantilla.md).
- Coordinaciones abiertas: [conversión de `TbUsuariosAplicaciones.ID` (Lanzadera#66)](coordinacion-lanzadera-66.md).
- Reglas comunes:
  - La D1 certifica el **código** contra el esquema del ensayo PostgreSQL, no el fichero de producción.
  - Un cambio de estructura en producción viaja como un script PS 5.1 dentro de la release, que ejecuta el propietario (`docs/07-migracion/hallazgos-saneamiento.md`, regla (c)).
  - Cuando hay varios escritores, primero se despliegan los fronts tolerantes y después se convierte el backend (`docs/07-migracion/fase-1/plan-aplicacion.md:78-84`).

**Corte: 2026-12-14.**

| Aplicación | Estado | Producción | D1 | Bloqueo o reserva | Próximo paso |
|---|---|---|---|---|---|
| [Lanzadera](lanzadera.md) | certificada con reservas | 2026-022 | v6 (rc 2026-023.rc1 `1349ecd`) | `Deploy-2026-023-Backend.ps1` espera a Expedientes#368 | Paso 0 de la [coordinación](coordinacion-lanzadera-66.md): simulación de 2026-013 en PRUEBAS |
| [Expedientes](expedientes.md) | certificada con reservas | 2026-011 (`b570d3a`) | v5 definitiva (Expedientes#341) | #368 abierta, sin PR: único bloqueante de Lanzadera#66 | rc con #368 y D1 ampliada |
| [Solicitudes HPS](solicitudes-hps.md) | certificada | 2026-003 (`c8c61308`) | v5 sobre `746b51c` | — | Limpieza opcional #11 → #16, si la quiere el propietario |
| [HPS](hps.md) | certificada | 2026-005 (sin verificar) | v5 sobre `c6928b9` | Publicar 2026-006 exige antes `Deploy-HpsProduccion.ps1` sobre `HPST.accdb` | Publicar 2026-006 con su script |
| [Seguridad](seguridad.md) | en certificación | sin verificar | sin veredicto | Falta la pasada contra `a2w_seguridad` | Pasada D1 en PG |
| [Condor](condor.md) | en certificación | sin verificar (última release 2026-005.1) | sin veredicto (`.accdb` 713/714, PG 703/714) | Rojos pendientes | Repetir las baterías tras #121 y #122 |
| [No Conformidades](no-conformidades.md) | certificada | 2026-011 | v5 definitiva (`e178571`) | Recertificación v6 abierta (#257) | Cerrar la v6 |
| [Gestión de Riesgos](gestion-riesgos.md) | bloqueada | sin verificar (última release 2026-007.5) | no certificada (B4, B6, B10) | Rojos de producto; conversión a autonumérico pendiente | Corregir los rojos y repetir la pasada completa |
| [Registro](registro.md) | sin empezar | sin verificar (2025-001) | sin veredicto | Sin pasada ni informe | Primera pasada D1 v5 |
| [AGEDYS ECO](agedys-eco.md) | en certificación | 2026-007 (`a6c4692`) | v4 «salvo correo»; batería v5 165/165 sin veredicto | Veredicto v5 pendiente | Publicar el veredicto v5 |
| [AGEDYS Técnico](agedys-tecnico.md) | en certificación | sin verificar | sin veredicto | Sin batería publicada | Pasada D1 v5 sobre 2026-003.rc1 |
| [Brass](brass.md) | sin empezar | sin verificar (última release 2026-003) | sin veredicto | Ninguna issue de saneamiento cerrada | Arrancar el saneamiento |
| [Automatización (servidor)](automatizacion.md) | en certificación | sin verificar (estable v3.3.0) | sin D1 (se certifica script a script) | Reescritura a PowerShell (v4.0.0-rc2) | Comprobaciones 4 y 5 de la UAT del servidor |

## Datos que el JSON de seguimiento tiene desfasados

Detectados al escribir las fichas el 2026-12-14. Se corrigen en `docs/07-migracion/seguimiento/saneamiento-por-aplicacion.json` en el siguiente corte semanal:
- Lanzadera: el JSON dice «tag 2026-013 sin publicar», pero la release publicada es 2026-022.
- Condor y Gestión de Riesgos: el JSON no recoge el cierre de condor#121 y #122 (2026-12-11).
