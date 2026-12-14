# Automatización (servidor) · certificación y relevo

> **Estado al 2026-12-14:** en certificación · sin D1; se certifica script a script con el mismo rigor que un front mientras se reescribe de VBS a PowerShell (v4.0.0, candidata rc2 publicada el 2026-12-11); el servidor de aplicaciones tiene hecha la parte 1 de su UAT de infraestructura.

Fuente de cada dato entre paréntesis. Lo que no se ha podido comprobar figura como **sin verificar**. Fecha de corte: 2026-12-14; consulta a GitHub el mismo día. El repositorio `Automatizacion` es privado: sus enlaces solo los abre quien tenga acceso.

## Versiones

| Entorno | Versión (tag) | Commit | Desde | Fuente |
|---|---|---|---|---|
| Producción | **sin verificar**. La última versión estable publicada es `v3.3.0` | `e1da899` (tag `v3.3.0`) | 2026-11-30 (publicación) | [release v3.3.0](https://github.com/DysTelefonica/Automatizacion/releases/tag/v3.3.0); no declara que sea la de producción |
| PRUEBAS | sin verificar | sin verificar | sin verificar | Ninguna fuente consultada la declara |
| Ciclo en curso | `v4.0.0-rc2` (pre-release; no activa ningún paso) | `3cb4c1a` | 2026-12-11 | [release v4.0.0-rc2](https://github.com/DysTelefonica/Automatizacion/releases/tag/v4.0.0-rc2); [v4.0.0-rc1](https://github.com/DysTelefonica/Automatizacion/releases/tag/v4.0.0-rc1) (2026-12-11) |

Mientras exista un `.vbs`, lo instalado sigue en VBS: cada paso `.ps1` se activa con su kit (notas de la rc2).

## Certificación (D1)

| Campo | Valor |
|---|---|
| Issue de la D1 | [Automatizacion#82](https://github.com/DysTelefonica/Automatizacion/issues/82) (paraguas); contrato D1 en [#83](https://github.com/DysTelefonica/Automatizacion/issues/83); reescritura en [#85](https://github.com/DysTelefonica/Automatizacion/issues/85) |
| Criterios | Contrato escrito con v4 ([comentario](https://github.com/DysTelefonica/Automatizacion/issues/82#issuecomment-7406484289)); vigentes v6 |
| Referencia certificada | Ninguna |
| Resultado PostgreSQL | Sin resultado: la batería Pester contra `a2w_automatizacion` no consta |
| Resultado Access | Sin resultado |
| Matriz | Ensayo propio `a2w_automatizacion`, sin `Tareas_datos1` (decisión 31); recarga con el ERD del 2026-12-09: sin verificar |
| Veredicto | Ninguno (JSON de seguimiento: «pendiente», [saneamiento-por-aplicacion.json](../seguimiento/saneamiento-por-aplicacion.json)) |

**Qué cubre:** nada certificado.
**Qué cubrirá:** los `.ps1` que escriben en la cola común `Correos_datos.TbCorreosEnviados`; `Tareas_datos1` queda fuera (coexistencia, no se certifica contra PG) ([#82](https://github.com/DysTelefonica/Automatizacion/issues/82#issuecomment-7420303310)).
**Qué no cubre:** el acceso directo a PostgreSQL (hoy ACE/OLEDB sobre cascarones; requiere D95, ibid. [#82](https://github.com/DysTelefonica/Automatizacion/issues/82#issuecomment-7406484289)).

## Backends

| Backend (nombre lógico) | Rol | Vínculos relevantes | Estado del saneamiento |
|---|---|---|---|
| `Correos_datos.accdb` | Cola común; Automatización marca `FechaEnvio` y la vacía (`EnviarCorreoNoEnviado`) | Apertura directa, sin vínculos ([plan-aplicacion.md](../fase-1/plan-aplicacion.md), bloque A) | Pendiente de [#1741](https://github.com/DysTelefonica/access2web-blueprint/issues/1741); la cola tiene filas con `IDCorreo` nulo ([comentario](https://github.com/DysTelefonica/access2web-blueprint/issues/1741#issuecomment-7593973807)) |
| `Tareas_datos1` | Cola y marcas propias; 6 productores (Max+1 si la columna no es autonumérica) | Se retira con la migración (decisión 31); no se retira antes de la v4.0.0 ([#82](https://github.com/DysTelefonica/Automatizacion/issues/82#issuecomment-7420303310)) | Fuera de la D1 |
| `NoConformidades_Datos.accdb` | Escribe `TbNCARAvisos` | `TbNCARAvisos.ID` no autonumérico ([No_conformidades#233](https://github.com/DysTelefonica/No_conformidades/issues/233)) | Ver [no-conformidades.md](no-conformidades.md) |
| `Expedientes_datos.accdb` | Escribe `TbE2ECola` y `TbExpedientes.HashUltimaExportacion` (`.ps1`) | Apertura directa | `OrdinalE2E` fuera de la conversión ([catálogo](../fase-0/catalogo-accionables.md#consumidores-en-automatización-1808)) |
| `Lanzadera_Datos.accdb` y otros hasta ocho backends | Lectura (p. ej. `TbUsuariosAplicacionesTareas`) | Ver [catálogo](../fase-0/catalogo-accionables.md#consumidores-en-automatización-1808) | La lista completa de los ocho: sin verificar; inventario B8 abierto ([#74](https://github.com/DysTelefonica/Automatizacion/issues/74)) |

## Pendiente de saneamiento

| Elemento | Issue | Estado | ¿Bloquea el despliegue? | Quién lo aplica |
|---|---|---|---|---|
| Inventario de aperturas, rutas, vínculos y SQL (B6-B9) | [#74](https://github.com/DysTelefonica/Automatizacion/issues/74) | Abierta | Bloquea la D1 | Sesión de la aplicación |
| Contrato D1: ALIKE, Sí/No, lectura de H8 | [#83](https://github.com/DysTelefonica/Automatizacion/issues/83) | Abierta | Bloquea la D1 | Sesión de la aplicación |
| Reescritura a PowerShell, solo `.ps1` (v4.0.0) | [#85](https://github.com/DysTelefonica/Automatizacion/issues/85) | Abierta, rc2 publicada | Sin verificar | Sesión de la aplicación |
| Los productores `.ps1` escriben en la cola común solo con #1741 hecha | [#82](https://github.com/DysTelefonica/Automatizacion/issues/82#issuecomment-7420303310) | Condición | **Sí** | Blueprint (#1741) |
| `TbAutomatizacionTareas` en `Correos_datos` (T5d): blueprint la objeta; en espera | [#85](https://github.com/DysTelefonica/Automatizacion/issues/85#issuecomment-7420380436) | Sin decidir | Sin verificar | Propietario decide |
| Comprobaciones 4 y 5 de la UAT del servidor (primer arranque de Access con la cuenta de servicio) | [blueprint#2048](https://github.com/DysTelefonica/access2web-blueprint/issues/2048) (cerrada el 2026-12-11) | Si se completaron: sin verificar | Sin verificar | Propietario |

## Scripts

| Script | Fichero sobre el que actúa | Orden | PRUEBAS | Producción | Evidencia |
|---|---|---|---|---|---|
| DDL de despliegue de `TbAutomatizacionTareas` (T5d), versionado | `Correos_datos.accdb` | Después de #1741 y de la decisión del propietario | No ejecutado (sin verificar) | No ejecutado (sin verificar) | [#82](https://github.com/DysTelefonica/Automatizacion/issues/82#issuecomment-7420303310): «solo con un DDL de despliegue versionado» |
| Conversión de IDs (p. ej. `TbNCARAvisos.ID`) | `NoConformidades_Datos.accdb` | Propiedad de No Conformidades, no de Automatización | — | — | [No_conformidades#233](https://github.com/DysTelefonica/No_conformidades/issues/233) |

Los kits de instalación de la v4.0.0 son despliegue de aplicación, no cambios de estructura de un backend.

## Dependencias con otras aplicaciones

- **IDCorreo (#1741):** [Automatizacion#53](https://github.com/DysTelefonica/Automatizacion/issues/53) (cerrada) era requisito previo; el backend va al final, tras los once fronts tolerantes ([plan-aplicacion.md:78-84](../fase-1/plan-aplicacion.md)). Los productores `.ps1` esperan a #1741.
- **Lanzadera#66:** solo Lanzadera y Expedientes escriben `TbUsuariosAplicaciones`; Automatización no la escribe (el inventario solo cita lecturas de `TbUsuariosAplicacionesTareas` y ninguna escritura en `Lanzadera_Datos`, [#82](https://github.com/DysTelefonica/Automatizacion/issues/82#issuecomment-7406484289)). No le bloquea.
- **Emisor de la cola común:** el `.ps1` de `EnviarCorreoNoEnviado` vaciará toda la cola común ([#82](https://github.com/DysTelefonica/Automatizacion/issues/82#issuecomment-7420303310)), de modo que los fronts que encolan correo dependen de él.
- **Esquema del ensayo, no producción:** la estructura nueva de cualquier backend viaja como script PS 5.1 en la release de su aplicación ([hallazgos-saneamiento.md](../hallazgos-saneamiento.md), regla (c)).

## Relevo

**Para la sesión de la aplicación:**
1. Completar el inventario #74 y publicar la lista de los ocho backends y de las tablas sin clave primaria.
2. Pasar B2 (apertura única) y B5 (literal de fecha) antes que el resto ([#82](https://github.com/DysTelefonica/Automatizacion/issues/82#issuecomment-7406484289), «Orden recomendado»).
3. Reescribir productor a productor, sin retirar el `.vbs` antes de que su `.ps1` pase B1-B12 y D1.
4. Informar de `MAIL-MARK-ERROR` por filas con `IDCorreo` nulo a blueprint ([#1741](https://github.com/DysTelefonica/access2web-blueprint/issues/1741#issuecomment-7593973807)).

**Para el propietario:**
1. Resolver T5d (`TbAutomatizacionTareas` frente a marcas en archivo).
2. Primer arranque de Access con la cuenta de servicio del servidor de aplicaciones, por escritorio remoto, para cerrar las comprobaciones 4 y 5 (el JSON de seguimiento lo daba por pendiente el 2026-12-10).
3. Indicar la versión en producción (v3.3.0 es solo la última estable publicada).

**No hacer todavía:**
- No activar ningún paso `.ps1` de escritura en la cola común antes de que #1741 esté hecha.
- No retirar `Tareas_datos1` de producción antes de instalar la v4.0.0 y sustituir los seis productores.
- No renombrar tablas que el doctor lista sin pausar antes las tareas: el doctor falla si falta una ([plan-aplicacion.md](../fase-1/plan-aplicacion.md), paso 8).

## Registro

| Fecha | Hecho | Fuente |
|---|---|---|
| 2026-12-04 | Contrato D1 de Automatización: ocho backends, dos colas | [#82](https://github.com/DysTelefonica/Automatizacion/issues/82#issuecomment-7406484289) |
| 2026-12-04 | Decisión 31: `Tareas_datos1` sale de la D1 | [#82](https://github.com/DysTelefonica/Automatizacion/issues/82#issuecomment-7420303310) |
| 2026-12-11 | Publicadas v4.0.0-rc1 y rc2; cerrada la UAT de infraestructura, parte 1 | [rc2](https://github.com/DysTelefonica/Automatizacion/releases/tag/v4.0.0-rc2), [#2048](https://github.com/DysTelefonica/access2web-blueprint/issues/2048) |
| 2026-12-14 | Primera redacción de este fichero | — |
