# Condor · certificación y relevo

> **Estado al 2026-12-14:** en certificación · la pasada D1 v5 completa sobre `c8dff7e` (rc2) terminó con `.accdb` 713/714 y PostgreSQL 703/714; sin veredicto; las correcciones de los rojos (#121, #122) constan cerradas el 2026-12-11 y la repetición de baterías queda **sin verificar** ([condor#46](https://github.com/DysTelefonica/condor/issues/46#issuecomment-7612100298), [condor#121](https://github.com/DysTelefonica/condor/issues/121)).

Fuente de cada dato entre paréntesis. Lo que no se ha podido comprobar figura como **sin verificar**.

## Versiones

| Entorno | Versión (tag) | Commit | Desde | Fuente |
|---|---|---|---|---|
| Producción | **sin verificar** (la última release publicada es `2026-005.1`, no prueba que sea la de producción) | sin verificar | sin verificar | `gh release list -R DysTelefonica/condor` (2026-005.1, 2026-04-13) |
| PRUEBAS | sin verificar | sin verificar | sin verificar | ninguna fuente consultada lo declara |
| Ciclo en curso | `2026-007.rc2` | `c8dff7e` (certificado en la pasada) | 2026-12-10 | [condor#46, comentario del 2026-12-11](https://github.com/DysTelefonica/condor/issues/46#issuecomment-7612100298); `fase-0/condor.md:4` (base de análisis `2026-007.rc1`) |

## Certificación (D1)

| Campo | Valor |
|---|---|
| Issue de la D1 | [condor#46](https://github.com/DysTelefonica/condor/issues/46); umbrella [condor#103](https://github.com/DysTelefonica/condor/issues/103); contrato [condor#80](https://github.com/DysTelefonica/condor/issues/80) |
| Criterios | v5 (H1-H32) para el ciclo; la versión 6 rige desde el 2026-12-10 ([No_conformidades#223, nota](https://github.com/DysTelefonica/No_conformidades/issues/223#issuecomment-7587972037)); si Condor debe pasar a v6: **sin verificar** |
| Referencia certificada | `2026-007.rc2` en `c8dff7e`, binario compilado desde ese SHA ([condor#46](https://github.com/DysTelefonica/condor/issues/46#issuecomment-7579507465)) |
| Resultado PostgreSQL | 703/714 en `a2w_condor` ([condor#46](https://github.com/DysTelefonica/condor/issues/46#issuecomment-7612100298)) |
| Resultado Access | 713/714; el único rojo es una limitación del arnés (falta una plantilla en la copia temporal del front) (misma fuente) |
| Matriz | [access2web-blueprint#1856](https://github.com/DysTelefonica/access2web-blueprint/issues/1856) (citada en el acuerdo de [condor#46](https://github.com/DysTelefonica/condor/issues/46#issuecomment-7579507465)); su contenido actual: **sin verificar** |
| Veredicto | Ninguno. El log del servidor por pid lo lee blueprint; los fallos ocultos hallados constan en [condor#121](https://github.com/DysTelefonica/condor/issues/121) y [condor#122](https://github.com/DysTelefonica/condor/issues/122) (`seguimiento/saneamiento-por-aplicacion.json`, entrada Condor) |

**Qué cubre:** 714 procedimientos únicos de 65 de los 92 manifiestos, en 14 lotes y en las dos mitades ([condor#46](https://github.com/DysTelefonica/condor/issues/46#issuecomment-7612100298)).
**Qué no cubre:** 27 manifiestos excluidos (solo código o estructura, arranque, helpers puros y tres que hacen DDL sobre el sandbox); los motivos irán en el informe, aún no publicado (misma fuente). Sin la conversión a autonumérico ni el script de producción (véase «Scripts»).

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
| Script de estructura de la release (PS 5.1; incluye `Convertir-CampoAutonumerico.ps1` y el índice de #75) | `condor_datos.accdb` | Tras certificar B4 sobre el esquema convertido | Sin verificar | Sin verificar | Regla (c) de `hallazgos-saneamiento.md`; existencia del script de Condor: **sin verificar** |

## Dependencias con otras aplicaciones

- IDCorreo ([access2web-blueprint#1741](https://github.com/DysTelefonica/access2web-blueprint/issues/1741)): primero los fronts tolerantes, el backend al final (`fase-1/plan-aplicacion.md:78-84`). El front de Condor ya es tolerante ([condor#29](https://github.com/DysTelefonica/condor/issues/29), integrada en `2026-007.rc2`).
- [Lanzadera#66](https://github.com/DysTelefonica/Lanzadera/issues/66): solo Lanzadera y Expedientes escriben `TbUsuariosAplicaciones`; Condor solo la lee, así que no le bloquea.
- D1 certifica el código contra el esquema PG de ensayo `a2w_condor`, no contra el fichero de producción. Todo cambio de estructura viaja en la release como script PS 5.1 que ejecuta el propietario (`hallazgos-saneamiento.md`, regla (c)).

## Relevo

**Para la sesión de la aplicación:**
1. Confirmar en [condor#46](https://github.com/DysTelefonica/condor/issues/46) que los arreglos de #121 y #122 están en la rama y repetir las baterías afectadas sobre el SHA nuevo, enviando run id, pid y ventana UTC.
2. Cerrar [#113](https://github.com/DysTelefonica/condor/issues/113) y [#127](https://github.com/DysTelefonica/condor/issues/127) antes de la pasada de veredicto.
3. Preparar la lista de IDs no autonuméricos con su único escritor y el script de la release (regla de flota).

**Para el propietario:**
1. Ejecutar el script de estructura de la release en PRUEBAS y después en producción (PS 5.1, pide la contraseña del backend), cuando exista y esté certificado. Fichero: `condor_datos.accdb`.
2. Decidir sobre #75 (índice único) tras la consulta de duplicados en producción.

**No hacer todavía:**
- No convertir `IDCorreo` ni tocar `Correos_datos.accdb` (espera a #1741).
- No desplegar en producción sin veredicto D1 ni sin el script en la release.
- No cambiar estructura en copias de prueba compartidas.

## Registro

| Fecha | Hecho | Fuente |
|---|---|---|
| 2026-12-06 | Se abre el ciclo v5 | [condor#46](https://github.com/DysTelefonica/condor/issues/46#issuecomment-7462474906) |
| 2026-12-10/11 | Pasada D1 v5 sobre `c8dff7e`: 713/714 y 703/714 | [condor#46](https://github.com/DysTelefonica/condor/issues/46#issuecomment-7612100298) |
| 2026-12-11 | Cierre de #121 y #122 (correcciones de la pasada) | [condor#121](https://github.com/DysTelefonica/condor/issues/121) |
| 2026-12-14 | Primer corte de este fichero | `odd/tasks/certificacion-por-aplicacion.md` L1 |
