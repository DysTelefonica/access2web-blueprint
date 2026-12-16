# Condor · certificación y relevo

> **Estado al 2026-12-16:** **certificada salvo correo (#1741)** con criterios **v5 definitiva** sobre `2026-007.rc2` (`3e80366`, PR #134): las 11 tablas transaccionales propias convertidas a autonumérico (`is_identity = YES` en `a2w_condor`) + índice único `uxCodigoSolicitud` (`#75`), sin respaldo `Max + 1` en esas 11 tablas y log del servidor limpio (PIDs `661498`/`661963`, 0 errores reales, 0 `SELECT MAX` en producción). El propietario aplicó `Aplicar-Estructura-2026-007.ps1` en PRUEBAS y validó en vivo la inicialización UAT; pendiente de aplicar en producción tras superar UAT.

Fuente de cada dato entre paréntesis. Lo que no se ha podido comprobar figura como **sin verificar**. Fecha de corte: 2026-12-16.

## Versiones

| Entorno | Versión (tag) | Commit | Desde | Fuente |
|---|---|---|---|---|
| Producción | **sin verificar** (la última release publicada es `2026-005.1`, no prueba que sea la de producción) | sin verificar | sin verificar | `gh release list -R DysTelefonica/condor` (2026-005.1, 2026-04-13) |
| PRUEBAS | `2026-007.rc2` (en pruebas UAT con `Aplicar-Estructura-2026-007.ps1` aplicado) | `3e80366` | 2026-12-16 | Confirmación del propietario (2026-12-16): 11/11 tablas autonuméricas + `uxCodigoSolicitud`, botón UAT validado |
| Ciclo en curso | `2026-007.rc2` | `3e80366` (PR #134; certificado D1 v5 definitiva) | 2026-12-16 | [condor#46, comentario 7764854317](https://github.com/DysTelefonica/condor/issues/46#issuecomment-7764854317) |

## Certificación (D1)

| Campo | Valor |
|---|---|
| Issue de la D1 | [condor#46](https://github.com/DysTelefonica/condor/issues/46); umbrella [condor#103](https://github.com/DysTelefonica/condor/issues/103); contrato [condor#80](https://github.com/DysTelefonica/condor/issues/80) |
| Criterios | **v5 definitiva** (H1–H32 + conversión autonumérica 11/11 + `uxCodigoSolicitud` #75) |
| Referencia certificada | `2026-007.rc2` en `3e80366` (sobre base `b832ff3` tras #127/PR #130 y #133/PR #134) |
| Resultado PostgreSQL | Base 79/79 (`b832ff3`) + reverificación B4/identidad sobre `a2w_condor` convertido (`3e80366`): `b4-alta-identidad` 14/14 y 11 tablas + #75 10/11 (único rojo: aserción heredada `Max + 1` en test que confirma uso de `nextval`); log PIDs `661498`/`661963` limpio (0 errores reales, 0 `SELECT MAX` en producción) |
| Resultado Access | Base 79/79 (`b832ff3`) + copia convertida `uat-fixtures` 5/5 y `b4-alta-identidad` 14/14 (`3e80366`) |
| Matriz | [access2web-blueprint#1856, comentario 7764854954](https://github.com/DysTelefonica/access2web-blueprint/issues/1856#issuecomment-7764854954); `a2w_condor.condor_legacy` con 11/11 `is_identity = YES` (15/15 secuencias alineadas) + `uxcodigosolicitud` |
| Veredicto | **Certificada salvo correo (#1741)**, criterios **v5 definitiva** ([condor#46, comentario 7764854317](https://github.com/DysTelefonica/condor/issues/46#issuecomment-7764854317)) |

**Qué cubre:** contrato D1 v5 completo, 11 tablas transaccionales propias convertidas a autonumérico sin fallback `Max + 1`, índice único `uxCodigoSolicitud` (#75) y script `Aplicar-Estructura-2026-007.ps1` verificado en PS 5.1 (`-Plan`, `-Aplicar`, idempotencia exit 2, `-Revertir`).
**Qué no cubre:** la cola común de correo (`tbCorreosEnviados`, pendiente de #1741) y la recertificación v6 (H33) si se prioriza más adelante.

## Backends

| Backend (nombre lógico) | Rol | Vínculos relevantes | Estado del saneamiento |
|---|---|---|---|
| `condor_datos.accdb` | Propio; 25 tablas vivas | 6 a `Expedientes_datos.accdb`, 2 a `Lanzadera_Datos.accdb`, 1 a `NoConformidades_Datos.accdb`, 1 a `Correos_datos.accdb` (`fase-0/condor.md:98`, `:102`) | Ficha hecha; 9 generadores `Max + 1` retirados en [condor#32](https://github.com/DysTelefonica/condor/issues/32) (cerrada); ensayo en `a2w_condor` |
| `Correos_datos.accdb` | Compartido; cola de correo | `TbCorreosEnviados` sin clave primaria | Pendiente de [#1741](https://github.com/DysTelefonica/access2web-blueprint/issues/1741) (abierta) |

## Pendiente de saneamiento

| Elemento | Issue | Estado | ¿Bloquea el despliegue del front? | Quién lo aplica |
|---|---|---|---|---|
| Índice único de `CodigoSolicitud` | [condor#75](https://github.com/DysTelefonica/condor/issues/75) | Abierta; parte del front resuelta (cuadro «Código ocupado»); el índice espera a producción | Sin verificar | Script de la release, lo ejecuta el propietario |
| Clave primaria de `tbCorreosEnviados` | [condor#53](https://github.com/DysTelefonica/condor/issues/53) | Abierta; bloqueada por #1741; el front ya es tolerante ([#29](https://github.com/DysTelefonica/condor/issues/29), cerrada) | No: el front tolera ambos esquemas ([comentario](https://github.com/DysTelefonica/condor/issues/53#issuecomment-7379353020)) | Blueprint (#1741) |
| Relaciones, contraseña, cuarentena | [#33](https://github.com/DysTelefonica/condor/issues/33), [#35](https://github.com/DysTelefonica/condor/issues/35), [#36](https://github.com/DysTelefonica/condor/issues/36), [#37](https://github.com/DysTelefonica/condor/issues/37), [#30](https://github.com/DysTelefonica/condor/issues/30) | Abiertas | Sin verificar | Sesión de Condor; estructura vía script de la release |
| Fechas, `Now()`, Sí/No, `dbSeeChanges`, textos largos | [#48](https://github.com/DysTelefonica/condor/issues/48)-[#52](https://github.com/DysTelefonica/condor/issues/52) | Abiertas | Sin verificar | Sesión de Condor |
| Bug de `MapeoRepositorio` y buscador con `FIRST()` | [#113](https://github.com/DysTelefonica/condor/issues/113), [#127](https://github.com/DysTelefonica/condor/issues/127) | Abiertas | Sin verificar | Sesión de Condor |
| Contrato D1 v5 y umbrella | [#80](https://github.com/DysTelefonica/condor/issues/80), [#103](https://github.com/DysTelefonica/condor/issues/103) | Abiertas | Sí para la certificación | Sesión de Condor + blueprint |

## Scripts

| Script | Fichero sobre el que actúa | Orden | PRUEBAS | Producción | Evidencia |
|---|---|---|---|---|---|
| `deploy/2026-007/Aplicar-Estructura-2026-007.ps1` (con `tablas-autonumerico.json` y `Convertir-CampoAutonumerico.ps1`) | `condor_datos.accdb` (11 tablas transaccionales + índice único `uxCodigoSolicitud` de #75) | Primero `-Aplicar` sobre `condor_datos.accdb` con fronts cerrados; después publicar release `2026-007` | Aplicado (2026-12-16; segundo `-Plan` exit 2 `NADA QUE HACER`; botón UAT validado) | Pendiente (tras superar UAT) | Verificado en PS 5.1 por Condor y blueprint (PR #134, `3e80366`); [condor#46, comentario 7764854317](https://github.com/DysTelefonica/condor/issues/46#issuecomment-7764854317) |

## Dependencias con otras aplicaciones

- IDCorreo ([access2web-blueprint#1741](https://github.com/DysTelefonica/access2web-blueprint/issues/1741)): primero los fronts tolerantes, el backend al final (`fase-1/plan-aplicacion.md:78-84`). El front de Condor ya es tolerante ([condor#29](https://github.com/DysTelefonica/condor/issues/29), integrada en `2026-007.rc2`).
- [Lanzadera#66](https://github.com/DysTelefonica/Lanzadera/issues/66): solo Lanzadera y Expedientes escriben `TbUsuariosAplicaciones`; Condor solo la lee, así que no le bloquea.
- D1 certifica el código contra el esquema PG de ensayo `a2w_condor`, no contra el fichero de producción. Todo cambio de estructura viaja en la release como script PS 5.1 que ejecuta el propietario (`hallazgos-saneamiento.md`, regla (c)).

## Relevo

**Para la sesión de la aplicación:**
1. Acompañar la UAT sobre `2026-007.rc2` (`3e80366`) y preparar el tag/release `2026-007` al aprobarse.

**Para el propietario:**
1. Superada la UAT, ejecutar `Aplicar-Estructura-2026-007.ps1 -Aplicar` sobre `condor_datos.accdb` de producción (con fronts cerrados y copia verificada) y publicar la release `2026-007`.

**No hacer todavía:**
- No convertir `IDCorreo` ni tocar `Correos_datos.accdb` (espera a #1741).
- No aplicar el script en producción antes de cerrar la UAT.

## Registro

| Fecha | Hecho | Fuente |
|---|---|---|
| 2026-12-06 | Se abre el ciclo v5 | [condor#46](https://github.com/DysTelefonica/condor/issues/46#issuecomment-7462474906) |
| 2026-12-10/11 | Pasada D1 v5 sobre `c8dff7e`: 713/714 y 703/714 | [condor#46](https://github.com/DysTelefonica/condor/issues/46#issuecomment-7612100298) |
| 2026-12-11 | Cierre de #121 y #122 (correcciones de la pasada) | [condor#121](https://github.com/DysTelefonica/condor/issues/121) |
| 2026-12-14 | Primer corte de este fichero | `odd/tasks/certificacion-por-aplicacion.md` L1 |
| 2026-12-16 | **Veredicto D1 v5 definitivo: certificada salvo correo (#1741)** sobre `3e80366` (PR #134). `Aplicar-Estructura-2026-007.ps1` verificado en PS 5.1 (11 tablas autonuméricas + `uxCodigoSolicitud` #75), `a2w_condor` convertido (11/11 `is_identity = YES`), reverificación B4 y logs PG por PID (`661498`/`661963`) limpios. | [condor#46, comentario 7764723342](https://github.com/DysTelefonica/condor/issues/46#issuecomment-7764723342); [condor#46, comentario 7764854317](https://github.com/DysTelefonica/condor/issues/46#issuecomment-7764854317); [blueprint#1856, comentario 7764854954](https://github.com/DysTelefonica/access2web-blueprint/issues/1856#issuecomment-7764854954) |
| 2026-12-16 | **Despliegue en PRUEBAS completado:** el propietario aplicó `Aplicar-Estructura-2026-007.ps1` en el entorno de pruebas (11/11 + `uxCodigoSolicitud`, segundo `-Plan` exit 2) y validó en vivo el botón de inicialización UAT. Pendiente de producción tras superar UAT. | confirmación del propietario |
