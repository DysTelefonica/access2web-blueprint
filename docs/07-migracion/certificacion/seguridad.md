# Seguridad · certificación y relevo

> **Estado al 2026-12-14:** en certificación · sin veredicto D1; las 10 comprobaciones del contrato pasan sobre `.accdb` (13/13 en 2026-001.rc1) y falta la pasada contra `a2w_seguridad`.

Fuente de cada dato entre paréntesis. Lo que no se ha podido comprobar figura como **sin verificar**.

## Versiones

| Entorno | Versión (tag) | Commit | Desde | Fuente |
|---|---|---|---|---|
| Producción | **sin verificar**. El catálogo declara `2025-001`; el repositorio no tiene tags ni releases (gh) | — | — | `fase-0/seguridad.md` («Base de análisis»), `README.md:9` del repositorio |
| PRUEBAS | **sin verificar** | — | — | Ninguna fuente consultada lo recoge |
| Ciclo en curso | 2026-001.rc1 (rama; sin tag) | `7a3799e` (PR #74, tests del contrato) | 2026-12-10 | [seguridad#33, comentario 7596960075](https://github.com/DysTelefonica/seguridad/issues/33#issuecomment-7596960075) |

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
| D1 completa contra `a2w_seguridad` | seguridad#31, #33, #37 | Abiertas (gh) | Sin verificar | Sesión de saneamiento |
| Clave primaria y autonumérico de `TbNombramientoJS` | seguridad#11 | Abierta; script listo en 2026-001.rc1 (PR #72, `5987e49`) | Sin verificar | Propietario (script) |
| Integridad referencial, semántica de cadenas y cuarentena de 10 tablas | seguridad#14, #21, #22 | Abiertas (gh) | Sin verificar | Sesión de la aplicación |
| Patrón «una tabla por tipo de registro» | seguridad#20 | Abierta (gh) | Sin verificar | Propietario (decisión) |
| `IDCorreo` tolerante | seguridad#10 | Cerrada (`avance.md`) | No | — |

## Scripts

| Script | Fichero sobre el que actúa | Orden | PRUEBAS | Producción | Evidencia |
|---|---|---|---|---|---|
| `Deploy-2026-001-Backend.ps1` (con `Convertir-CampoAutonumerico.ps1`; lista `db/deploy/autonumericos-seguridad.json`; guía `docs/despliegue/ddl-autonumericos-2026-001.md`) | `Seguridad_datos.accdb` | Con la release 2026-001 | **sin verificar** | **No ejecutado** (sin release publicada) | [seguridad#11, comentario 7590972848](https://github.com/DysTelefonica/seguridad/issues/11#issuecomment-7590972848) |

Se pidió vendorizar en él la versión corregida de la herramienta (`team-skills@9c8e0def`, `AllowZeroLength`; [seguridad#37, comentario 7612674286](https://github.com/DysTelefonica/seguridad/issues/37#issuecomment-7612674286)). Si ya se hizo: **sin verificar**.

## Dependencias con otras aplicaciones

- **Lanzadera:** Seguridad solo lee `TbUsuariosAplicaciones` (cuerpo de Lanzadera#66); no depende de #66.
- **Cola de correo (#1741):** su front ya es tolerante (seguridad#10, cerrada).
- No se ha localizado otra dependencia: **sin verificar** más allá de la ficha de fase 0.

## Relevo

**Para la sesión de la aplicación:**
1. Vendorizar la herramienta común corregida en `Deploy-2026-001-Backend.ps1`, con la línea de origen y el test del hash (seguridad#37, comentario 7612674286).
2. Pedir la pasada de la D1 completa a la sesión de saneamiento sobre `a2w_seguridad`, con el binario de 2026-001.rc1.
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
