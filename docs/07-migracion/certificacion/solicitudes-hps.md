# Solicitudes HPS · certificación y relevo

> **Estado al 2026-12-14:** certificada · la versión 2026-003 (D1 v5 sobre `746b51c`) está en producción desde hoy sin script de backend; la limpieza opcional de #11 y #16 queda en manos del propietario.

Fuente de cada dato entre paréntesis. Lo que no se ha podido comprobar figura como **sin verificar**.

## Versiones

| Entorno | Versión (tag) | Commit | Desde | Fuente |
|---|---|---|---|---|
| Producción | 2026-003 | `c8c61308` | 2026-12-14 | Sesión HPS_SOLICITUDES, 2026-12-14; [release 2026-003](https://github.com/DysTelefonica/HPS_SOLICITUDES/releases/tag/2026-003) (publicada 08:37 UTC) |
| PRUEBAS | **sin verificar** | — | — | Ninguna fuente consultada lo recoge |
| Ciclo en curso | Ninguno abierto (2026-003 cerrado con la PR #119) | — | — | Sesión HPS_SOLICITUDES, 2026-12-14 |

Versión anterior publicada: `v2026-002` (2026-11-28, gh release list). UAT del ciclo 2026-003 aceptada el 2026-12-14 ([HPS_SOLICITUDES#96, comentario 7692549990](https://github.com/DysTelefonica/HPS_SOLICITUDES/issues/96#issuecomment-7692549990)).

## Certificación (D1)

| Campo | Valor |
|---|---|
| Issue de la D1 | HPS_SOLICITUDES#62 (cerrada); umbrella #106 (cerrada); recertificación #116 (abierta) |
| Criterios | v5; el 2026-12-10 pasaron a v6 y la aplicación «sigue certificada» ([comentario 7587976887](https://github.com/DysTelefonica/HPS_SOLICITUDES/issues/62#issuecomment-7587976887)) |
| Referencia certificada | `746b51c` (HPS_SOLICITUDES#108) |
| Resultado PostgreSQL | 192/192 (`dysflow-a0b2d8f9`) |
| Resultado Access | 195/195 (`dysflow-c438ea65`) |
| Matriz | [access2web-blueprint#2008](https://github.com/DysTelefonica/access2web-blueprint/issues/2008) (fusionada) |
| Veredicto | Certificada, 2026-12-07 ([HPS_SOLICITUDES#62](https://github.com/DysTelefonica/HPS_SOLICITUDES/issues/62#issuecomment-7485195483); [#106](https://github.com/DysTelefonica/HPS_SOLICITUDES/issues/106#issuecomment-7485431321)) |

**Qué cubre:** las diez comprobaciones del contrato D1 v5 (#92) y la lista completa de expedientes (#96); log por pid: solo `msysconf` (notas de la release 2026-003; `saneamiento-por-aplicacion.json`).
**Qué no cubre:** las comprobaciones añadidas el 2026-12-10 (umbrella #116, abierta).

## Backends

| Backend (nombre lógico) | Rol | Vínculos relevantes | Estado del saneamiento |
|---|---|---|---|
| `Solicitudes_HPS_datos.accdb` | Propio | 10 vínculos (HPS_SOLICITUDES#7). Las tablas de Lanzadera se leen por los vínculos del backend con `getdb()`; no hay `getdbLanzadera()` ni conexión directa a `Lanzadera_Datos` (sesión HPS_SOLICITUDES, 2026-12-14) | #8 satisfecha: la auditoría de la copia de producción del 2026-12-14 muestra los cuatro vínculos con clave primaria (misma sesión). El vínculo `TbExpedientes1` se retiró en producción el 2026-12-10 (dato de la sesión de saneamiento; sin enlace de issue) |
| `HPST.accdb` | Compartido con HPS; esta aplicación escribe `TbUsuarios`, `TbUsuariosEntidades`, `TbUsuariosHistoricos` y `TbMotivoHPS` | HPS_SOLICITUDES#5 | Abierta; `TbUsuariosEntidades` es una caché aplanada que se retira (`catalogo-accionables.md`, SHO-S4 y CLS-M1) |

## Pendiente de saneamiento

| Elemento | Issue | Estado | ¿Bloquea el despliegue del front? | Quién lo aplica |
|---|---|---|---|---|
| Vínculos que ninguna aplicación usa | HPS_SOLICITUDES#11 | Abierta (gh); limpieza opcional | No | Sesión de la aplicación (script PS 5.1) |
| Cuarentena de 2 tablas huérfanas | HPS_SOLICITUDES#16 | Abierta (gh); limpieza opcional | No | Sesión de la aplicación (script PS 5.1) |
| Vínculos que el front usa por código | HPS_SOLICITUDES#8 | Abierta en gh; verificada en la copia de producción | No | — |
| Datos reales de HPS en lugar de `TbUsuariosEntidades` | HPS_SOLICITUDES#1 | Abierta (gh) | Sin verificar | Sesión de la aplicación |
| `IDCorreo` tolerante | HPS_SOLICITUDES#2 | Cerrada (2026-12-02); el backend `#2/#1741` va después de los once fronts tolerantes (`fase-1/plan-aplicacion.md:78-84`) | No | Blueprint (#1741) |
| Resto de la umbrella #37 (#4, #5, #7, #10, #14, #15, #47, #48, #49) | Varias | Abiertas (gh) | Sin verificar | Sesión de la aplicación |

## Scripts

| Script | Fichero sobre el que actúa | Orden | PRUEBAS | Producción | Evidencia |
|---|---|---|---|---|---|
| Ninguno requerido para 2026-003 | — | — | — | Ciclo cerrado sin script de backend | Sesión HPS_SOLICITUDES, 2026-12-14 |
| Opcional, por escribir (#11 y #16) | `Solicitudes_HPS_datos.accdb` | Copia → #11 → #16 → segunda pasada «NADA QUE HACER» | No existe | No existe | Sesión HPS_SOLICITUDES, 2026-12-14; regla (c), `hallazgos-saneamiento.md:527` |

## Dependencias con otras aplicaciones

- **Lanzadera#66 no afecta:** en la tag 2026-003 no hay escrituras en `TbUsuariosAplicaciones` ni en `TbUsuariosAplicacionesPermisos`; solo lecturas en `constructor.bas:94-188`, `Mod_DatosUAT.bas:124-126` y `TestHelper.bas:265` (sesión HPS_SOLICITUDES, 2026-12-14).
- **HPS:** comparte cuatro tablas de `HPST.accdb`; van en la misma tanda (`plan-aplicacion.md:101`).
- **Cola de correo:** el backend #1741 se aplica después de los once fronts tolerantes; el de Solicitudes HPS ya lo es (HPS_SOLICITUDES#2).

## Relevo

**Para la sesión de la aplicación:**
1. Si el propietario quiere #11 y #16, escribir un script PS 5.1 versionado con simulacro, copia verificada y segunda pasada «NADA QUE HACER» (regla (c), `hallazgos-saneamiento.md:527`).
2. Responder a la recertificación #116 en su ciclo.
3. Mantener #8 como verificada y cerrarla según su criterio.

**Para el propietario:**
1. Decidir si #11 y #16 se aplican. Si sí: copia de `Solicitudes_HPS_datos.accdb`, después #11, después #16.
2. Aplicar el backend de `IDCorreo` (#2/#1741) solo cuando los once fronts tolerantes estén instalados.

**No hacer todavía:**
- No ejecutar ningún script antes ni después del despliegue de 2026-003: no hace falta.
- No cambiar el orden copia → #11 → #16.
- No esperar a #8: no bloquea.

## Registro

| Fecha | Hecho | Fuente |
|---|---|---|
| 2026-12-07 | D1 v5 certificada sobre `746b51c` | HPS_SOLICITUDES#106, comentario 7485431321 |
| 2026-12-10 | Criterios v6; sigue certificada; abre #116 | HPS_SOLICITUDES#62, comentario 7587976887 |
| 2026-12-14 | UAT aceptada; 2026-003 publicada y en producción, sin script de backend | HPS_SOLICITUDES#96, comentario 7692549990; sesión HPS_SOLICITUDES |
