# AGEDYS ECO · certificación y relevo

> **Estado al 2026-12-14:** en certificación · con los criterios v4 obtuvo «certificada salvo correo» (2026-12-04) y pasó a «por revisar (H22-H32)»; la batería v5 dio 165/165 el 2026-12-07, pero no consta veredicto v5 publicado.

Fuente de cada dato entre paréntesis. Lo que no se ha podido comprobar figura como **sin verificar**. Fecha de corte: 2026-12-14; consulta a GitHub el mismo día.

## Versiones

| Entorno | Versión (tag) | Commit | Desde | Fuente |
|---|---|---|---|---|
| Producción | 2026-007 | `a6c4692` (merge de `2026-007.rc1` a `main`) | 2026-12-06 | [release 2026-007](https://github.com/DysTelefonica/AGEDYS_ECO/releases/tag/2026-007): «ya la he puesto en producción», UAT aprobada |
| PRUEBAS | sin verificar | sin verificar | sin verificar | Ninguna fuente consultada la declara |
| Ciclo en curso | `2026-008.rc1` (sin tag ni release) | `464ffdf` (batería v5) | 2026-12-06 | [AGEDYS_ECO#78](https://github.com/DysTelefonica/AGEDYS_ECO/issues/78#issuecomment-7462572780), [batería](https://github.com/DysTelefonica/AGEDYS_ECO/issues/78#issuecomment-7479847532) |

## Certificación (D1)

| Campo | Valor |
|---|---|
| Issue de la D1 | [AGEDYS_ECO#78](https://github.com/DysTelefonica/AGEDYS_ECO/issues/78) (D1) y [#99](https://github.com/DysTelefonica/AGEDYS_ECO/issues/99) (ciclo v5); contrato v5 en [#77](https://github.com/DysTelefonica/AGEDYS_ECO/issues/77) |
| Criterios | v4 (informe de 2026-12-04); vigentes: v6 ([hallazgos-saneamiento.md](../hallazgos-saneamiento.md), apartado «Versiones de los criterios») |
| Referencia certificada | v4: `fac339c` (rama `2026-006.rc1`); v5 medida: `464ffdf` (`2026-008.rc1`) |
| Resultado PostgreSQL | v4: 128/136, con 8 rojos excluidos por B9 (`TbCorreosEnviados`, #1741). v5: 165/165 |
| Resultado Access | v4: 134/134. v5: sin verificar (no consta en la fuente consultada) |
| Matriz | Base `a2w_agedys_eco` ([informe v4](https://github.com/DysTelefonica/AGEDYS_ECO/issues/78#issuecomment-7415157152)) |
| Veredicto | v4: certificada salvo correo; v5: **sin verificar**, el último comentario de #78 anuncia la lectura del log por pid «a continuación» ([comentario](https://github.com/DysTelefonica/AGEDYS_ECO/issues/78#issuecomment-7481010035)) y no hay otro posterior |

**Qué cubre:** la 2026-006.rc1 (v4) y la batería de 165 pruebas sobre `464ffdf` (v5, ya con `SqlTextoLiteral` de la 2026-007).
**Qué no cubre:** el correo (la cola común no tiene todavía el esquema final de #1741); las conversiones de columnas posteriores; ningún veredicto v5 ni v6 (H33, 2026-12-10).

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
| Ninguno declarado para ECO | — | — | — | — | Ni las notas de la 2026-007 ("Migraciones y configuración. Ninguna") ni #99 enumeran uno. Inventario de IDs no autonuméricos y escritores: **sin verificar** (regla (a) de [hallazgos-saneamiento.md](../hallazgos-saneamiento.md)) |

## Dependencias con otras aplicaciones

- **IDCorreo ([#1741](https://github.com/DysTelefonica/access2web-blueprint/issues/1741)):** primero los fronts tolerantes, el backend al final ([plan-aplicacion.md:78-84](../fase-1/plan-aplicacion.md)). ECO está entre los tres que guardan `IDCorreo` en otra tabla; su issue (#12) sigue abierta.
- **Lanzadera#66 (`TbUsuariosAplicaciones.ID`):** solo escriben Lanzadera y Expedientes; ECO no la escribe, de modo que no le bloquea ([Lanzadera#66](https://github.com/DysTelefonica/Lanzadera/issues/66)). Que ECO solo la lea: sin verificar.
- **`AGEDYS_DATOS.accdb`:** lo comparte con AGEDYS Técnico; cualquier cambio estructural se coordina con [su fichero](agedys-tecnico.md). Que ambos escriban las mismas tablas: sin verificar.
- **`Correos_datos.accdb`:** la cola es común a once fronts y a Automatización ([automatizacion.md](automatizacion.md)).

## Relevo

**Para la sesión de la aplicación:**
1. Publicar en #78/#99 el veredicto v5 con la lectura del log por pid, o decir qué falta ([comentario](https://github.com/DysTelefonica/AGEDYS_ECO/issues/78#issuecomment-7481010035)).
2. Cerrar #12 (IDCorreo tolerante) en la próxima versión; es requisito de #1741.
3. Pedir a blueprint la recarga con el ERD del 2026-12-09 ([#99, adenda](https://github.com/DysTelefonica/AGEDYS_ECO/issues/99#issuecomment-7587858440)) y repetir lo que exija v6 (H33).
4. Preparar, si hay conversiones de ID, su script PS 5.1 dentro de la release (regla (c), [hallazgos-saneamiento.md](../hallazgos-saneamiento.md)).

**Para el propietario:**
1. Cuando haya release con estructura nueva: ejecutar el script PS 5.1 versionado, en PRUEBAS y después en producción, con copia verificada, sobre el backend afectado (hoy sin script ni fichero designado). Es el propietario quien lo ejecuta.
2. Hasta entonces, ninguna acción de estructura sobre `AGEDYS_DATOS.accdb`.

**No hacer todavía:**
- No aplicar #1741 en producción hasta que los once fronts tolerantes estén instalados.
- No mover a cuarentena tablas de `AGEDYS_DATOS.accdb` sin coordinar con AGEDYS Técnico (comparten backend).
- No dar la D1 por certificada con v5/v6: el veredicto no consta.

## Registro

| Fecha | Hecho | Fuente |
|---|---|---|
| 2026-12-04 | D1 v4: certificada salvo correo, 128/136 PG y 134/134 Access | [#78](https://github.com/DysTelefonica/AGEDYS_ECO/issues/78#issuecomment-7415157152) |
| 2026-12-06 | Release 2026-007 en producción (SQL con comillas) | [release](https://github.com/DysTelefonica/AGEDYS_ECO/releases/tag/2026-007) |
| 2026-12-07 | Batería D1 v5: 165/165 sobre `464ffdf` | [#78](https://github.com/DysTelefonica/AGEDYS_ECO/issues/78#issuecomment-7481010035) |
| 2026-12-10 | Regla de flota: scripts de estructura en PS 5.1 | [#99](https://github.com/DysTelefonica/AGEDYS_ECO/issues/99#issuecomment-7597635330) |
| 2026-12-14 | Primera redacción de este fichero | — |
