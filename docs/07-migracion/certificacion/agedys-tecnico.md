# AGEDYS Técnico · certificación y relevo

> **Estado al 2026-12-16:** **certificada salvo correo (#1741)** con criterios **v6 definitiva** sobre `2026-003` (`053d6f0`, PR #154): sin fallback `Max + 1` en sus 7 tablas (`modAltaAutonumerica`), H33 (clasificación de error `3155` por SQLSTATE `23505`/`23503`) verificada, ensayo `a2w_agedys` con las 17 columnas `is_identity = YES` y log del servidor limpio (PID `684796`, 0 errores reales, 0 `SELECT MAX`). El propietario aplicó `Paso-Estructura-2026-003.ps1` en producción sobre `AGEDYS_DATOS.accdb` (17/17 tablas convertidas, 2 relaciones preservadas, segunda pasada «nada que hacer») y publicó la release `2026-003` junto con `AGEDYS ECO 2026-008`.

Fuente de cada dato entre paréntesis. Lo que no se ha podido comprobar figura como **sin verificar**. Fecha de corte: 2026-12-16.

## Versiones

| Entorno | Versión (tag) | Commit | Desde | Fuente |
|---|---|---|---|---|
| Producción | `2026-003` | `053d6f0` (PR #154, con estructura autonumérica 17/17 aplicada) | 2026-12-16 | Confirmación del propietario (2026-12-16); veredicto v6 en [AGEDYS#69, comentario 7770224095](https://github.com/DysTelefonica/AGEDYS/issues/69#issuecomment-7770224095) |
| PRUEBAS | `2026-003.rc1` | `053d6f0` | 2026-12-16 | Validado con copia de `AGEDYS_DATOS.accdb` convertida (17/17) |
| Ciclo en curso | Ninguno (release `2026-003` publicada) | `053d6f0` | 2026-12-16 | [AGEDYS#69, comentario 7770224095](https://github.com/DysTelefonica/AGEDYS/issues/69#issuecomment-7770224095) |

`main` está en `350896d`, sin cambios desde la ficha de fase 0 (consulta a GitHub, 2026-12-14).

## Certificación (D1)

| Campo | Valor |
|---|---|
| Issue de la D1 | [AGEDYS#69](https://github.com/DysTelefonica/AGEDYS/issues/69); ciclo v5 en [#104](https://github.com/DysTelefonica/AGEDYS/issues/104); contrato en [#84](https://github.com/DysTelefonica/AGEDYS/issues/84) |
| Criterios | **v6 definitiva** (H1–H33 + conversión autonumérica 17/17 en `AGEDYS_DATOS.accdb`) |
| Referencia certificada | `2026-003` (`053d6f0`, PR #154; sobre base v5 `fa46f4c`) |
| Resultado PostgreSQL | Base v5 472/472 + pasada v6 identidad/H33 8/8 en verde (`dysflow-a4c19318-abe0-429d-aaed-021089aa402a`, PID PG `684796`, 12:05–12:08 UTC): `INSERT ... RETURNING`, 0 errores reales, 0 `SELECT MAX` |
| Resultado Access | Puerta de UAT 502/502 + `ids-autonumericos` 6/6 y regresión 204/204 en verde |
| Matriz | [access2web-blueprint#1856, comentario 7770225140](https://github.com/DysTelefonica/access2web-blueprint/issues/1856#issuecomment-7770225140); `a2w_agedys.agedys_legacy` con 17/17 columnas `is_identity = YES` y secuencias alineadas |
| Veredicto | **Certificada salvo correo (#1741)**, criterios **v6 definitiva** ([AGEDYS#69, comentario 7770224095](https://github.com/DysTelefonica/AGEDYS/issues/69#issuecomment-7770224095)) |

**Qué cubre:** el contrato D1 v6 completo (H1–H33, sin tablas vinculadas, sin fallback `Max + 1` en las 7 tablas propias de Técnico, H33 por SQLSTATE `23505`/`23503`, `Paso-Estructura-2026-003.ps1` probado con Pester 20/20 y aplicado en producción).
**Qué no cubre:** la cola común de correo (`TbCorreosEnviados`, pendiente de #1741).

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
| `scripts/release-2026-003/Paso-Estructura-2026-003.ps1` (con `scripts/vendor/Convertir-CampoAutonumerico.ps1`) | `AGEDYS_DATOS.accdb` (17 tablas: 5 solo Técnico, 2 compartidas, 10 solo ECO) | Primero `-Aplicar` sobre `AGEDYS_DATOS.accdb` con todos los fronts cerrados; después publicar fronts `AGEDYS 2026-003` y `AGEDYS_ECO 2026-008` | Aplicado (2026-12-16) | Aplicado (2026-12-16, 17/17 convertidas, 2 relaciones preservadas, segunda pasada «nada que hacer») | Pester 20/20 en PS 5.1; revisión cruzada con ECO; ejecución del propietario en producción con copia verificada |

## Dependencias con otras aplicaciones

- **IDCorreo (#1741):** fronts tolerantes primero, backend al final ([plan-aplicacion.md:78-84](../fase-1/plan-aplicacion.md)). Técnico guarda `IDCorreo` en otra tabla; la rc ya detecta si la columna es autonumérica ([AGEDYS#5](https://github.com/DysTelefonica/AGEDYS/issues/5#issuecomment-7244645847)).
- **Lanzadera#66:** solo Lanzadera y Expedientes escriben `TbUsuariosAplicaciones`; Técnico la lee y no se ve bloqueado.
- **D1 contra el esquema del ensayo:** certifica el código frente a PG, no el fichero de producción; la estructura viaja como script PS 5.1 en la release, que ejecuta el propietario ([hallazgos-saneamiento.md](../hallazgos-saneamiento.md), regla (c)).
- **AGEDYS ECO:** comparte `AGEDYS_DATOS.accdb` ([agedys-eco.md](agedys-eco.md)).

## Relevo

**Para la sesión de la aplicación:**
1. Sin bloqueos de certificación D1 v6; siguiente hito compartido es #1741 (`TbCorreosEnviados`) cuando todos los fronts tolerantes estén en producción.

**Para el propietario:**
1. Release `2026-003` publicada en producción junto con `AGEDYS_ECO 2026-008` tras aplicar `Paso-Estructura-2026-003.ps1` (17/17 tablas autonuméricas).
2. Tras validar en producción, decidir cuándo retirar las 17 tablas de respaldo `zzBAJA_<Tabla>` en `AGEDYS_DATOS.accdb`.

**No hacer todavía:**
- No aplicar #1741 hasta que los once fronts tolerantes estén instalados.
- No ejecutar DEC-21 ni cuarentenas en `AGEDYS_DATOS.accdb` sin copia verificada y sin coordinar con ECO.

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
| 2026-12-16 | **Veredicto D1 v6 definitivo: certificada salvo correo (#1741)** sobre `053d6f0` (PR #154). Script consolidado `Paso-Estructura-2026-003.ps1` (17 tablas, Pester 20/20, revisado con ECO), `a2w_agedys` con 17/17 `is_identity = YES`, pasada PG 8/8 en verde y log PID `684796` limpio (0 errores, 0 `SELECT MAX`). | [AGEDYS#69, comentario 7770224095](https://github.com/DysTelefonica/AGEDYS/issues/69#issuecomment-7770224095); [blueprint#1856, comentario 7770225140](https://github.com/DysTelefonica/access2web-blueprint/issues/1856#issuecomment-7770225140) |
| 2026-12-16 | **Paso a producción completado:** el propietario aplicó `Paso-Estructura-2026-003.ps1` en `AGEDYS_DATOS.accdb` de producción (17/17 convertidas, 2 relaciones preservadas, segunda pasada «nada que hacer») y publicó `AGEDYS 2026-003` junto con `AGEDYS_ECO 2026-008`. Copia local de referencia revinculada (37/37 vínculos locales OK). | confirmación del propietario |
