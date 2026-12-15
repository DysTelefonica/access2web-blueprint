# AGEDYS Técnico · certificación y relevo

> **Estado al 2026-12-15:** **certificada salvo correo (#1741)** con criterios v5 sobre `2026-003.rc1` `fa46f4c`: PostgreSQL 472/472 y Access 502/502. El ensayo lleva la clave de `TbLog` aplicada a mano (plan B), porque la recarga canónica no pudo arrancar en el equipo de la sesión.

Fuente de cada dato entre paréntesis. Lo que no se ha podido comprobar figura como **sin verificar**. Fecha de corte: 2026-12-14; consulta a GitHub el mismo día.

## Versiones

| Entorno | Versión (tag) | Commit | Desde | Fuente |
|---|---|---|---|---|
| Producción | **sin verificar** (la ficha recoge que el propietario declaró «Ver. Servidor 2026-002»; GitHub solo tiene la release 2026-001) | sin verificar | sin verificar | [ficha fase 0](../fase-0/agedys-tecnico.md), «Base de análisis»; [release 2026-001](https://github.com/DysTelefonica/AGEDYS/releases/tag/2026-001) (2026-05-12) |
| PRUEBAS | sin verificar | sin verificar | sin verificar | Ninguna fuente consultada la declara |
| Ciclo en curso | `2026-003.rc1` (rama `release/2026-003.rc1`, sin release) | `fa46f4c` (certificado en la D1 v5; incluye T8 #147, F5 #148 y #149) | 2026-12-15 | [AGEDYS#69, comentario 7739820519](https://github.com/DysTelefonica/AGEDYS/issues/69#issuecomment-7739820519) |

`main` está en `350896d`, sin cambios desde la ficha de fase 0 (consulta a GitHub, 2026-12-14).

## Certificación (D1)

| Campo | Valor |
|---|---|
| Issue de la D1 | [AGEDYS#69](https://github.com/DysTelefonica/AGEDYS/issues/69); ciclo v5 en [#104](https://github.com/DysTelefonica/AGEDYS/issues/104); contrato en [#84](https://github.com/DysTelefonica/AGEDYS/issues/84) |
| Criterios | v5 (abierta en [#69](https://github.com/DysTelefonica/AGEDYS/issues/69#issuecomment-7462397123)); vigentes v6, recertificación pendiente |
| Referencia certificada | `2026-003.rc1` `fa46f4c` |
| Resultado PostgreSQL | 472/472 en `a2w_agedys` (manifiestos `pasada-pg-1..6`, front sin tablas vinculadas); log del servidor con 2 `23505` esperados (tests negativos de T15) y cola de correo limpia |
| Resultado Access | Puerta de UAT 502/502; manifiestos de fuera de la pasada 128/133, y los 5 rojos (rutas antiguas en tests) corregidos y repetidos 21/21 |
| Matriz | `a2w_agedys` recargada el 2026-12-04 ([comentario](https://github.com/DysTelefonica/AGEDYS/issues/69#issuecomment-7404870520)); recarga con el ERD del 2026-12-09: sin verificar |
| Veredicto | **Certificada salvo correo (#1741)**, criterios v5 ([AGEDYS#69, comentario 7739820519](https://github.com/DysTelefonica/AGEDYS/issues/69#issuecomment-7739820519)). Constancia: el ensayo lleva la clave de `tblog` aplicada a mano (plan B), no por recarga canónica |

**Qué cubre:** el contrato D1 v5 completo sobre `fa46f4c`, en PostgreSQL y en `.accdb`.
**Qué no cubre:** la recertificación con los criterios v6 (pendiente, después de la UAT) y el correo (#1741). La comprobación 10 (H26) sí está cubierta: el front ya no ejecuta SQL guardada (T5 de #104, AGEDYS PR #141); tests `Test_D1v5Consultas` (manifiesto `d1v5-consultas-pg`) y `Test_F4b/F4c/F4aExportarExcel_Prado_SinVinculo`, incluidos en 472/472 y 502/502.

## Backends

| Backend (nombre lógico) | Rol | Vínculos relevantes | Estado del saneamiento |
|---|---|---|---|
| `AGEDYS_DATOS.accdb` | Backend propio, compartido con AGEDYS ECO | 101 de los 127 vínculos del front ([ficha](../fase-0/agedys-tecnico.md)); el front pasa a `getdb()` en #72 | 11 tablas sin clave primaria ([#7](https://github.com/DysTelefonica/AGEDYS/issues/7)), 57 huérfanas ([#21](https://github.com/DysTelefonica/AGEDYS/issues/21)), Max + 1 ([#11](https://github.com/DysTelefonica/AGEDYS/issues/11)); las tres abiertas |
| `Expedientes_datos.accdb` | De Expedientes; consumido (11 tablas) | Vínculo | `TbExpedientesAnualidades` única, DEC-21 ([#6](https://github.com/DysTelefonica/AGEDYS/issues/6), abierta) |
| `Lanzadera_Datos.accdb` | De Lanzadera; consumido | `TbUsuariosAplicaciones`, `TbUsuariosAplicacionesPermisos` (vínculo y código) | Ver [Lanzadera#66](https://github.com/DysTelefonica/Lanzadera/issues/66) |
| `Correos_datos.accdb` | Cola común; consumida | `TbCorreosEnviados` | Pendiente de [#1741](https://github.com/DysTelefonica/access2web-blueprint/issues/1741) |
| `AGEDO20_Datos.accdb`, `Registro_Ent_Salida_Datos.accdb`, `Registro_Datos.accdb`, `Gestion_Riesgos_Datos.accdb` | Consumidos | Vínculos (ficha) | Ver sus ficheros; AGEDO20 es una aplicación fuera de la flota y sin repositorio |

## Pendiente de saneamiento

| Elemento | Issue | Estado | ¿Bloquea el despliegue del front? | Quién lo aplica |
|---|---|---|---|---|
| Veredicto D1 v5 | [#104](https://github.com/DysTelefonica/AGEDYS/issues/104) / [#69](https://github.com/DysTelefonica/AGEDYS/issues/69) | Abiertas | No al front en producción; sí a la UAT con PG | Sesión de la aplicación y blueprint |
| Front sin tablas vinculadas | [#72](https://github.com/DysTelefonica/AGEDYS/issues/72) | Abierta | Bloquea la certificación (decisión del propietario, [2026-12-01](https://github.com/DysTelefonica/AGEDYS/issues/69#issuecomment-7317765179)) | Sesión de la aplicación |
| IDCorreo tolerante | [#5](https://github.com/DysTelefonica/AGEDYS/issues/5) | Abierta; hecho en la RC1, falta UAT | **Sí** a #1741 | Sesión de la aplicación |
| Consultas guardadas contra PG | [#85](https://github.com/DysTelefonica/AGEDYS/issues/85), [#19](https://github.com/DysTelefonica/AGEDYS/issues/19) | Abiertas | Sin verificar | Sesión de la aplicación |
| Defectos hallados al certificar (por ejemplo #138, #139, #142) | [AGEDYS#138](https://github.com/DysTelefonica/AGEDYS/issues/138) y otras | Abiertas (2026-12-11) | Sin verificar | Sesión de la aplicación |
| Credenciales literales, vínculos sobrantes, abridores | [#8](https://github.com/DysTelefonica/AGEDYS/issues/8), [#15](https://github.com/DysTelefonica/AGEDYS/issues/15), [#17](https://github.com/DysTelefonica/AGEDYS/issues/17) | Cerradas | No | Hecho |

## Scripts

| Script | Fichero sobre el que actúa | Orden | PRUEBAS | Producción | Evidencia |
|---|---|---|---|---|---|
| Ninguno declarado | — | — | — | — | Ni #104 ni #69 enumeran uno. Inventario de IDs no autonuméricos y escritores de `AGEDYS_DATOS.accdb`: **sin verificar**. DEC-21 (`TbExpedientesAnualidades`) exige ventana con copia verificada de ese backend ([plan-aplicacion.md](../fase-1/plan-aplicacion.md), «DEC-21 en AGEDYS») |

## Dependencias con otras aplicaciones

- **IDCorreo (#1741):** fronts tolerantes primero, backend al final ([plan-aplicacion.md:78-84](../fase-1/plan-aplicacion.md)). Técnico guarda `IDCorreo` en otra tabla; la rc ya detecta si la columna es autonumérica ([AGEDYS#5](https://github.com/DysTelefonica/AGEDYS/issues/5#issuecomment-7244645847)).
- **Lanzadera#66:** solo Lanzadera y Expedientes escriben `TbUsuariosAplicaciones`; Técnico la lee y no se ve bloqueado.
- **D1 contra el esquema del ensayo:** certifica el código frente a PG, no el fichero de producción; la estructura viaja como script PS 5.1 en la release, que ejecuta el propietario ([hallazgos-saneamiento.md](../hallazgos-saneamiento.md), regla (c)).
- **AGEDYS ECO:** comparte `AGEDYS_DATOS.accdb` ([agedys-eco.md](agedys-eco.md)).

## Relevo

**Para la sesión de la aplicación:**
1. Terminar #72 (F4c) y publicar el resultado de la batería v5 en #69, con el commit y el log por pid.
2. Pasar la UAT de la RC1 y publicar la versión tolerante (#5).
3. Pedir a blueprint la recarga con el ERD del 2026-12-09 ([#104, adenda](https://github.com/DysTelefonica/AGEDYS/issues/104#issuecomment-7587857528)).
4. Si hay conversión de IDs, entregar su script PS 5.1 dentro de la release.

**Para el propietario:**
1. Decir qué versión corre hoy en producción (se declaró 2026-002; GitHub solo tiene 2026-001).
2. Con la release 2026-003 o posterior: sustituir el front (subir `VersionAplicacion`); sin script de estructura previsto por ahora.

**No hacer todavía:**
- No aplicar #1741 hasta que los once fronts tolerantes estén instalados.
- No ejecutar DEC-21 ni cuarentenas en `AGEDYS_DATOS.accdb` sin copia verificada y sin coordinar con ECO.
- No dar la aplicación por lista para UAT con PG: no tiene veredicto.

## Registro

| Fecha | Hecho | Fuente |
|---|---|---|
| 2026-12-01 | El propietario fija: no certificar hasta que el front trabaje solo por `getdb()` | [#69](https://github.com/DysTelefonica/AGEDYS/issues/69#issuecomment-7317765179) |
| 2026-12-04 | Recarga de `a2w_agedys` | [#69](https://github.com/DysTelefonica/AGEDYS/issues/69#issuecomment-7404870520) |
| 2026-12-06 | Se abre el ciclo v5 y la pasada D1 sobre `2026-003.rc1` | [#69](https://github.com/DysTelefonica/AGEDYS/issues/69#issuecomment-7462698193) |
| 2026-12-10 | Regla de flota: scripts de estructura en PS 5.1 | [#104](https://github.com/DysTelefonica/AGEDYS/issues/104#issuecomment-7597632075) |
| 2026-12-14 | Primera redacción de este fichero | — |
| 2026-12-15 | Decisión del propietario sobre `TbLog` (B9), aplicada en sus backends de producción y de datos de prueba: duplicados guardados en `TbLog_Duplicados`, borrado el apunte posterior de cada par y clave primaria sobre `ID` sin autonumérico (el código no cambia: `DameID` + `AddNew`). Comprobado en la copia de producción del 14-12: clave en `ID`, 0 duplicados, 0 nulos. En el ensayo, `agedys_legacy.tblog` (19.749 filas, 6 `id` duplicados) sigue sin clave y deja 23 rojos. Saneamiento indica a la sesión AGEDYS que recargue `a2w_agedys` desde el backend ya corregido (decisión de 2026-12-04) y repita la pasada. El front de rc1 (`3300e28`) ya no tiene tablas vinculadas. | mensaje de la sesión AGEDYS; [#104](https://github.com/DysTelefonica/AGEDYS/issues/104) |
| 2026-12-15 | **Veredicto D1 v5: certificada salvo correo (#1741)** sobre `fa46f4c`: PostgreSQL 472/472 y Access 502/502. Ensayo con plan B: transacción en `a2w_agedys` (`DELETE 6` y `ADD PRIMARY KEY` `tblog_pkey`, 19.743 filas) y `RefreshLink` de `TbLog`. La recarga canónica no arrancó porque falta la copia de referencia de los backends en el equipo de la sesión. | [AGEDYS#69, comentario 7739820519](https://github.com/DysTelefonica/AGEDYS/issues/69#issuecomment-7739820519); mensaje de la sesión AGEDYS |
| 2026-12-15 | Comprobación 10 (H26) confirmada como cubierta por T5 de #104 (AGEDYS PR #141). Recertificación v6, después de la UAT, cuando la priorice el propietario. | mensaje de la sesión AGEDYS |
