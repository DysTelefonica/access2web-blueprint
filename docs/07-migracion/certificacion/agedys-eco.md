# AGEDYS ECO · certificación y relevo

> **Estado al 2026-12-16:** **certificada salvo correo (#1741)** con criterios **v6 definitiva** sobre `2026-008` (`6ffceee`): pasada completa PG 171/171 en `a2w_agedys_eco` (con las 17 identidades), sin fallback `Max + 1` en las 12 tablas de `AGEDYS_DATOS.accdb` (`modAltaAutonumerica`), H33 (error `3155`/`3146` por SQLSTATE `23505`/`23503`) verificada y log del servidor limpio (PID `691704`, 8.215 sentencias, 0 errores reales, 0 `SELECT MAX` para IDs). El propietario aplicó el script consolidado `Paso-Estructura-2026-003.ps1` en producción sobre `AGEDYS_DATOS.accdb` (17/17) y publicó la release `2026-008` junto con `AGEDYS Técnico 2026-003`.

Fuente de cada dato entre paréntesis. Lo que no se ha podido comprobar figura como **sin verificar**. Fecha de corte: 2026-12-16.

## Versiones

| Entorno | Versión (tag) | Commit | Desde | Fuente |
|---|---|---|---|---|
| Producción | `2026-008` | `6ffceee` (con estructura autonumérica 17/17 aplicada) | 2026-12-16 | Confirmación del propietario (2026-12-16); veredicto v6 en [AGEDYS_ECO#78, comentario 7774338415](https://github.com/DysTelefonica/AGEDYS_ECO/issues/78#issuecomment-7774338415) |
| PRUEBAS | `2026-008.rc1` | `6ffceee` | 2026-12-16 | Validado sobre `AGEDYS_DATOS.accdb` convertido (17/17) |
| Ciclo en curso | Ninguno (release `2026-008` publicada) | `6ffceee` | 2026-12-16 | [AGEDYS_ECO#78, comentario 7774338415](https://github.com/DysTelefonica/AGEDYS_ECO/issues/78#issuecomment-7774338415) |

## Certificación (D1)

| Campo | Valor |
|---|---|
| Issue de la D1 | [AGEDYS_ECO#78](https://github.com/DysTelefonica/AGEDYS_ECO/issues/78) (D1) y [#99](https://github.com/DysTelefonica/AGEDYS_ECO/issues/99) (ciclo v5); contrato v5 en [#77](https://github.com/DysTelefonica/AGEDYS_ECO/issues/77) |
| Criterios | **v6 definitiva** (H1–H33 + conversión autonumérica 17/17 en `AGEDYS_DATOS.accdb`) |
| Referencia certificada | `2026-008` (`6ffceee`, paridad con AGEDYS Técnico `053d6f0`) |
| Resultado PostgreSQL | 171/171 en `a2w_agedys_eco` (`dysflow-a73fd952-b318-4389-9691-886beeb37778`, PID PG `691704`, 13:03–13:34 UTC): 8.215 sentencias, 0 errores reales, 0 `SELECT MAX` para IDs |
| Resultado Access | v4: 134/134; v6 validado en copia convertida (17/17) |
| Matriz | [access2web-blueprint#1856, comentario 7774339282](https://github.com/DysTelefonica/access2web-blueprint/issues/1856#issuecomment-7774339282); `a2w_agedys_eco.agedys_legacy` con 17/17 columnas `is_identity = YES` y secuencias alineadas |
| Veredicto | **Certificada salvo correo (#1741)**, criterios **v6 definitiva** ([AGEDYS_ECO#78, comentario 7774338415](https://github.com/DysTelefonica/AGEDYS_ECO/issues/78#issuecomment-7774338415)) |

**Qué cubre:** el contrato D1 v6 completo sobre `6ffceee` (171/171 en PG, alta estricta sin fallback `Max + 1` en las 12 tablas de `AGEDYS_DATOS.accdb`, H33 por SQLSTATE `23505`/`23503`, `TbCorreosEnviados` y `TbSalidas_RES` en vía tolerante `AltaConID_Nueva`).
**Qué no cubre:** la cola común de correo (`TbCorreosEnviados`, pendiente de #1741).

## Backends

| Backend (nombre lógico) | Rol | Vínculos relevantes | Estado del saneamiento |
|---|---|---|---|
| `AGEDYS_DATOS.accdb` | Backend propio, compartido con AGEDYS Técnico | El front de ECO no tiene tablas vinculadas; accede por `getdb()` ([ficha](../fase-0/agedys-eco.md)) | 57 tablas huérfanas por poner en cuarentena ([AGEDYS#21](https://github.com/DysTelefonica/AGEDYS/issues/21)); 10 sin clave primaria según [avance](../seguimiento/saneamiento-por-aplicacion.json) |
| `Correos_datos.accdb` | Cola común de correo; consumida | `TbCorreosEnviados` sin clave primaria (B9) | Pendiente de [#1741](https://github.com/DysTelefonica/access2web-blueprint/issues/1741) (abierta) |
| `Registro_Ent_Salida_Datos.accdb` | De Registro; ECO es consumidor ([REGISTROS#4](https://github.com/DysTelefonica/REGISTROS/issues/4)) | `TbSalidas_RES` | Acceso unificado ([AGEDYS_ECO#14](https://github.com/DysTelefonica/AGEDYS_ECO/issues/14), cerrada) |
| `Expedientes_datos.accdb`, `Lanzadera_Datos.accdb`, `AGEDO20_Datos.accdb` y otros 6 de la recarga | Consumidos | 11 backends cargados en el ensayo ([informe v4](https://github.com/DysTelefonica/AGEDYS_ECO/issues/78#issuecomment-7415157152)) | Ver sus propios ficheros |

## Pendiente de saneamiento

| Elemento | Issue | Estado | ¿Bloquea el despliegue del front? | Quién lo aplica |
|---|---|---|---|---|
| Veredicto D1 v5 (y v6) | [#99](https://github.com/DysTelefonica/AGEDYS_ECO/issues/99) | Abierta | No al front ya en producción; sí a la UAT con PG | Sesión de la aplicación y blueprint |
| IDCorreo tolerante | [#12](https://github.com/DysTelefonica/AGEDYS_ECO/issues/12) | Abierta | **Sí** a #1741 (fronts primero, backend último) | Sesión de la aplicación |
| Dos generadores Max + 1 | [#22](https://github.com/DysTelefonica/AGEDYS_ECO/issues/22) | Abierta | Sin verificar | Sesión de la aplicación |
| 43 tablas declaradas en PostgreSQL | [#21](https://github.com/DysTelefonica/AGEDYS_ECO/issues/21) | Abierta | Sin verificar | Blueprint |
| `TbExpedientesAnualidades` única; códigos de compras; matriz de la Lanzadera | [#13](https://github.com/DysTelefonica/AGEDYS_ECO/issues/13), [#11](https://github.com/DysTelefonica/AGEDYS_ECO/issues/11), [#28](https://github.com/DysTelefonica/AGEDYS_ECO/issues/28) | Abiertas | Sin verificar | Sesión de la aplicación |
| Exportación de la consulta 3 (N+1 por ODBC, ~100 s) | [#101](https://github.com/DysTelefonica/AGEDYS_ECO/issues/101) | Abierta | Sin verificar | Sesión de la aplicación |

## Scripts

| Script | Fichero sobre el que actúa | Orden | PRUEBAS | Producción | Evidencia |
|---|---|---|---|---|---|
| `AGEDYS/scripts/release-2026-003/Paso-Estructura-2026-003.ps1` (script consolidado con Técnico) | `AGEDYS_DATOS.accdb` (17 tablas: 5 solo Técnico, 2 compartidas, 10 solo ECO) | Primero `-Aplicar` sobre `AGEDYS_DATOS.accdb` con todos los fronts cerrados; después publicar `AGEDYS 2026-003` y `AGEDYS_ECO 2026-008` | Aplicado (2026-12-16) | Aplicado (2026-12-16, 17/17 convertidas, 2 relaciones preservadas, segunda pasada «nada que hacer») | Revisado y aprobado por ECO; Pester 20/20 en PS 5.1; ejecución del propietario en producción con copia verificada |

## Dependencias con otras aplicaciones

- **IDCorreo ([#1741](https://github.com/DysTelefonica/access2web-blueprint/issues/1741)):** primero los fronts tolerantes, el backend al final ([plan-aplicacion.md:78-84](../fase-1/plan-aplicacion.md)). ECO está entre los tres que guardan `IDCorreo` en otra tabla; su issue (#12) sigue abierta.
- **Lanzadera#66 (`TbUsuariosAplicaciones.ID`):** solo escriben Lanzadera y Expedientes; ECO no la escribe, de modo que no le bloquea ([Lanzadera#66](https://github.com/DysTelefonica/Lanzadera/issues/66)). Que ECO solo la lea: sin verificar.
- **`AGEDYS_DATOS.accdb`:** lo comparte con AGEDYS Técnico; cualquier cambio estructural se coordina con su ficha (`agedys-tecnico.md`). Que ambos escriban las mismas tablas: sin verificar.
- **`Correos_datos.accdb`:** la cola es común a once fronts y a Automatización (ficha `automatizacion.md`).

## Relevo

**Para la sesión de la aplicación:**
1. Sin bloqueos de certificación D1 v6; siguiente hito compartido es #1741 (`TbCorreosEnviados`) cuando todos los fronts tolerantes estén en producción.

**Para el propietario:**
1. Release `2026-008` publicada en producción junto con `AGEDYS Técnico 2026-003` tras aplicar `Paso-Estructura-2026-003.ps1` (17/17 tablas autonuméricas).
2. Tras validar en producción, decidir cuándo retirar las 17 tablas de respaldo `zzBAJA_<Tabla>` en `AGEDYS_DATOS.accdb`.

**No hacer todavía:**
- No aplicar #1741 en producción hasta que los once fronts tolerantes estén instalados.
- No mover a cuarentena tablas de `AGEDYS_DATOS.accdb` sin coordinar con AGEDYS Técnico (comparten backend).

## Registro

| Fecha | Hecho | Fuente |
|---|---|---|
| 2026-12-04 | D1 v4: certificada salvo correo, 128/136 PG y 134/134 Access | [#78](https://github.com/DysTelefonica/AGEDYS_ECO/issues/78#issuecomment-7415157152) |
| 2026-12-06 | Release 2026-007 en producción (SQL con comillas) | [release](https://github.com/DysTelefonica/AGEDYS_ECO/releases/tag/2026-007) |
| 2026-12-07 | Batería D1 v5: 165/165 sobre `464ffdf` | [#78](https://github.com/DysTelefonica/AGEDYS_ECO/issues/78#issuecomment-7481010035) |
| 2026-12-10 | Regla de flota: scripts de estructura en PS 5.1 | [#99](https://github.com/DysTelefonica/AGEDYS_ECO/issues/99#issuecomment-7597635330) |
| 2026-12-14 | Primera redacción de este fichero | — |
| 2026-12-16 | **Veredicto D1 v6 definitivo: certificada salvo correo (#1741)** sobre `6ffceee`. Pasada completa PG 171/171 en `a2w_agedys_eco` (17/17 `is_identity = YES`), log PID `691704` limpio (8.215 sentencias, 0 errores, 0 `SELECT MAX` para IDs), alta estricta sin fallback `Max + 1` en las 12 tablas de `AGEDYS_DATOS.accdb` + H33. | [AGEDYS_ECO#78, comentario 7774338415](https://github.com/DysTelefonica/AGEDYS_ECO/issues/78#issuecomment-7774338415); [blueprint#1856, comentario 7774339282](https://github.com/DysTelefonica/access2web-blueprint/issues/1856#issuecomment-7774339282) |
| 2026-12-16 | **Paso a producción completado:** el propietario aplicó `Paso-Estructura-2026-003.ps1` en `AGEDYS_DATOS.accdb` de producción (17/17) y publicó `AGEDYS_ECO 2026-008` junto con `AGEDYS Técnico 2026-003`. | confirmación del propietario |
