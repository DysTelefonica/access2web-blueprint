# Seguridad · certificación y relevo

> **Estado al 2026-12-15:** en certificación · sin veredicto D1. Lista del DDL de 2026-001 **cerrada** (PR #84, `95e3d0c`): 24 campos a autonumérico, clave primaria de `TbNombramientoJS` y 10 tablas en cuarentena. Siguiente paso, de la sesión de la aplicación (decisión del propietario de 2026-12-04: cada aplicación recarga y certifica su propio ensayo): extraer el ERD de la copia convertida, recargar `a2w_seguridad` y regenerar `Seguridad-pg`; después, la pasada D1 de #31.

Fuente de cada dato entre paréntesis. Lo que no se ha podido comprobar figura como **sin verificar**.

## Versiones

| Entorno | Versión (tag) | Commit | Desde | Fuente |
|---|---|---|---|---|
| Producción | **sin verificar**. El catálogo declara `2025-001`; el repositorio no tiene tags ni releases (gh) | — | — | `fase-0/seguridad.md` («Base de análisis»), `README.md:9` del repositorio |
| PRUEBAS | **sin verificar** | — | — | Ninguna fuente consultada lo recoge |
| Ciclo en curso | 2026-001.rc1 (rama; sin tag) | `95e3d0c` (PR #84, lista cerrada del DDL) | 2026-12-14 | seguridad PR #84 (`docs/despliegue/lista-para-blueprint-2026-001.md`) |

## Certificación (D1)

| Campo | Valor |
|---|---|
| Issue de la D1 | seguridad#31 (abierta); contrato #33 (abierta); umbrella #37 (abierta) |
| Criterios | v5 (ciclo abierto el 2026-12-06, [seguridad#31, comentario 7462477485](https://github.com/DysTelefonica/seguridad/issues/31#issuecomment-7462477485)) |
| Referencia certificada | Ninguna |
| Resultado PostgreSQL | Sin pasada: «falta la verificación en `a2w_seguridad` dentro de la pasada #31» (seguridad#33, comentario 7596960075) |
| Resultado Access | `Test_ContratoD1` 13/13 sobre 2026-001.rc1 (seguridad#33, comentario 7596960075) |
| Matriz | Sin veredicto: no hay fila certificada |
| Veredicto | **Sin veredicto D1** (seguridad#31: «no tiene veredicto D1 todavía») |

**Qué cubre:** solo los tests del contrato sobre `.accdb`; en ellos se corrigieron B4 (edición con `dbSeeChanges`) y B10 (`LCase` en los lookups); evidencia en `docs/certificacion/contrato-d1-v5-seguridad.md` del repositorio de la aplicación.
**Qué no cubre:** la D1 completa contra PostgreSQL ni el log por pid.

## Backends

| Backend (nombre lógico) | Rol | Vínculos relevantes | Estado del saneamiento |
|---|---|---|---|
| `Seguridad_datos.accdb` | Propio | El front no tiene vínculos (`fase-0/seguridad.md:30`) | 7 de 14 issues cerradas (`avance.md`, «Seguridad»); `TbNombramientoJS` por reconstruir con clave y autonumérico (seguridad#11) |

## Pendiente de saneamiento

| Elemento | Issue | Estado | ¿Bloquea el despliegue del front? | Quién lo aplica |
|---|---|---|---|---|
| Recargar `a2w_seguridad` con la lista cerrada (ERD de la copia convertida + `cola_final`) y regenerar `Seguridad-pg` | — | Pendiente | No (es el ensayo) | Sesión de la aplicación (procedimiento en #1854, comentario 7404348266) |
| D1 completa contra `a2w_seguridad` | seguridad#31, #33, #37 | Abiertas (gh) | Sin verificar | Sesión de la aplicación, tras la recarga; saneamiento registra el veredicto |
| Clave primaria y autonumérico de `TbNombramientoJS` | seguridad#11 | Abierta; incluida en el script de la lista cerrada (PR #84, `95e3d0c`) | Sin verificar | Propietario (script) |
| Integridad referencial y semántica de cadenas | seguridad#14, #21, #22 | Abiertas (gh); la cuarentena de las 10 tablas de G2 ya va en el script (`zzCUARENTENA_`, 3 relaciones quitadas antes) | Sin verificar | Sesión de la aplicación |
| Patrón «una tabla por tipo de registro» | seguridad#20 | Abierta (gh) | Sin verificar | Propietario (decisión) |
| `IDCorreo` tolerante | seguridad#10 | Cerrada (`avance.md`) | No | — |

## Scripts

| Script | Fichero sobre el que actúa | Orden | PRUEBAS | Producción | Evidencia |
|---|---|---|---|---|---|
| `Deploy-2026-001-Backend.ps1` (SHA-256 `2BB4578D…E918A`; convertidor vendorizado de `team-skills@9c8e0def`; lista `db/deploy/autonumericos-seguridad.json`; guía `docs/despliegue/ddl-autonumericos-2026-001.md`) | `Seguridad_datos.accdb` | Con la release 2026-001 | **No ejecutado** | **No ejecutado** (sin release publicada) | Copia local de pruebas convertida (simulacro, real y «nada que hacer», código 0): seguridad PR #84, `docs/despliegue/lista-para-blueprint-2026-001.md` |

**Lista cerrada (2026-12-14):** 24 campos a autonumérico (los 23 anteriores más `Tb0TipoRegistros.IDTipoRegistro`, sin escritor por código), `PK_TbNombramientoJS`, y 10 tablas de G2 a `zzCUARENTENA_`: vacías `Tb0Vinculo`, `Tb0TipoRegistroUso`, `TbAuditorias`, `TbBuzonTEOficio`, `TbCarta` y `TbRecibosMP`; con filas `Tb0AdjuntosIndexaciones` (1), `Tb0Conexiones` (3), `Tb0RegistrosPendientes` (2) y `Tb0TipoRegistrosDescripcion` (21). Las 3 relaciones de G2 se quitan antes del renombrado. Prueba de escritores y vínculos en `prueba-escritores-2026-001.md`: además del nombre local, se leyó `SourceTableName` en 10 de los 22 backends. La herramienta corregida (`9c8e0def`) ya está vendorizada (SHA-256 comprobado por Pester).

## Dependencias con otras aplicaciones

- **Lanzadera:** Seguridad solo lee `TbUsuariosAplicaciones` (cuerpo de Lanzadera#66); no depende de #66.
- **Cola de correo (#1741):** su front ya es tolerante (seguridad#10, cerrada).
- No se ha localizado otra dependencia: **sin verificar** más allá de la ficha de fase 0.

## Relevo

**Para la sesión de la aplicación:**
1. Recargar `a2w_seguridad` con la lista cerrada y regenerar `Seguridad-pg` (`ensayo_app.py`; procedimiento en #1854, comentario 7404348266).
2. Hacer la pasada de la D1 completa de #31 contra `a2w_seguridad`, con el binario de 2026-001.rc1 y los criterios vigentes, e informar a saneamiento del veredicto.
3. Tratar #14, #21 y #22 en el mismo ciclo o en el siguiente.

**Para el propietario:**
1. Con la release 2026-001: copia de `Seguridad_datos.accdb`, simulacro, ejecución real y segunda pasada «NADA QUE HACER» del script, según `docs/despliegue/ddl-autonumericos-2026-001.md`.
2. Decidir #20.

**No hacer todavía:**
- No ejecutar el script de backend antes de que la rc esté certificada.
- No publicar 2026-001 sin veredicto D1.
- No dar la aplicación por certificada con los 13/13 de `.accdb`: falta la mitad PostgreSQL.

## Registro

| Fecha | Hecho | Fuente |
|---|---|---|
| 2026-12-06 | Se abre el ciclo v5; sin veredicto D1 | seguridad#31, comentario 7462477485 |
| 2026-12-10 | Tests del contrato 13/13 sobre `.accdb`; script de `TbNombramientoJS` listo | seguridad#33, comentario 7596960075; seguridad#11, comentario 7590972848 |
| 2026-12-11 | Herramienta común corregida (`9c8e0def`) para vendorizar | seguridad#37, comentario 7612674286 |
| 2026-12-15 | Lista del DDL de 2026-001 cerrada (PR #84, `95e3d0c`): 24 autonuméricos, `PK_TbNombramientoJS`, 10 tablas en cuarentena y 3 relaciones quitadas; script `Deploy-2026-001-Backend.ps1` SHA-256 `2BB4578D…E918A`. La copia local convertida queda lista para extraer el ERD y recargar `a2w_seguridad`. | mensaje de la sesión Seguridad (vía el propietario); seguridad PR #84 |
| 2026-12-15 | Aclarado a la sesión Seguridad que la recarga de `a2w_seguridad` y la pasada D1 las hace ella (decisión del propietario de 2026-12-04); saneamiento registra el veredicto. | mensaje de saneamiento a la sesión Seguridad (vía el propietario) |
