# Gestión de Riesgos · certificación y relevo

> **Estado al 2026-12-14:** bloqueada · D1 v5 del 2026-12-07 «no certificada» (rojos de producto en B4, B6 y probable B10); la rama de correcciones sigue en curso y falta la conversión a autonumérico antes de la pasada completa ([GESTION_RIESGOS#357](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/357#issuecomment-7486385554), [#363](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/363#issuecomment-7596726529)).

Fuente de cada dato entre paréntesis. Lo que no se ha podido comprobar figura como **sin verificar**.

## Versiones

| Entorno | Versión (tag) | Commit | Desde | Fuente |
|---|---|---|---|---|
| Producción | **sin verificar** (la última release publicada es `2026-007.5`, no prueba que sea la de producción) | sin verificar | sin verificar | `gh release list -R DysTelefonica/GESTION_RIESGOS` (2026-007.5, 2026-07-23) |
| PRUEBAS | sin verificar | sin verificar | sin verificar | ninguna fuente consultada lo declara |
| Ciclo en curso | `2026-008.2.rc1` | `2fa4b9e` (certificado en el informe); correcciones sobre `bdfaa49` | 2026-12-07 | [GESTION_RIESGOS#357](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/357#issuecomment-7486385554); [#363](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/363#issuecomment-7596726529) |

`main` (`8cd4b31`) no tiene arnés; la línea vigente es la rc1 (informe de #357).

## Certificación (D1)

| Campo | Valor |
|---|---|
| Issue de la D1 | [GESTION_RIESGOS#357](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/357); umbrella [#363](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/363); contrato [#359](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/359) (abiertas) |
| Criterios | v5; la versión 6 rige desde el 2026-12-10 ([nota en No_conformidades#223](https://github.com/DysTelefonica/No_conformidades/issues/223#issuecomment-7587972037)); su aplicación a esta app: **sin verificar** |
| Referencia certificada | Ninguna. Informe sobre `origin/2026-008.2.rc1` `2fa4b9e`; repetición de los tests afectados sobre `bdfaa49` |
| Resultado PostgreSQL | 77/125 en verde sobre `bdfaa49`, con el log limpio (`seguimiento/saneamiento-por-aplicacion.json`, entrada Gestión de Riesgos); informe original: dos rojos confirmados (B4, B6) y uno probable (B10/H22) |
| Resultado Access | Sin verificar (el informe no lo cifra en el fragmento consultado) |
| Matriz | [access2web-blueprint#1856](https://github.com/DysTelefonica/access2web-blueprint/issues/1856); contenido actual: **sin verificar** |
| Veredicto | No certificada (2026-12-07) ([informe](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/357#issuecomment-7486385554)) |

**Qué cubre:** el informe y la repetición parcial de los tests afectados; recarga de `a2w_gestionriesgos` con el ERD del 2026-12-09 y la cola de correo renumerada (`cola_final`, [#363](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/363#issuecomment-7596726529)).
**Qué no cubre:** «esa repetición no sirve para el veredicto»: falta una pasada completa en `.accdb` y PG sobre un mismo SHA y la conversión a autonumérico de las tablas de las que solo escribe esta aplicación (misma fuente).

## Backends

| Backend (nombre lógico) | Rol | Vínculos relevantes | Estado del saneamiento |
|---|---|---|---|
| `Gestion_Riesgos_Datos.accdb` | Propio; 78 tablas (64 propias, 14 vinculadas) y 35 consultas guardadas | 4 a `Expedientes_datos.accdb`, 3 a `Lanzadera_Datos.accdb`, 3 a `AGEDYS_DATOS.accdb`, 2 a `AGEDO20_Datos.accdb`, 1 a `NoConformidades_Datos.accdb`, 1 a `Correos_datos.accdb` (`fase-0/gestion-riesgos.md:73-86`) | Ninguna de las 10 issues de saneamiento cerrada (`avance.md`, sección Gestión de Riesgos); ensayo en `a2w_gestionriesgos` |

## Pendiente de saneamiento

| Elemento | Issue | Estado | ¿Bloquea el despliegue del front? | Quién lo aplica |
|---|---|---|---|---|
| `IDCorreo` tolerante | [#338](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/338) | Abierta | Sí para #1741: guarda `IDCorreo` en otra tabla (`fase-1/plan-aplicacion.md:78-84`) | Sesión de la aplicación |
| `Max + 1` (`DameID`) en 22 tablas | [#343](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/343) | Abierta | Sí para el veredicto (conversión en el mismo ciclo, [#363](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/363#issuecomment-7596726529)) | Script de la release; lo ejecuta el propietario |
| `TbRiesgosNC.ID` | [#373](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/373) | Abierta; fuera del script de la aplicación (escriben ella y No Conformidades) | Sin verificar | Coordinado con No Conformidades |
| Claves primarias (5 tablas), vínculos sobrantes (5), referencias rotas (13) | [#339](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/339), [#340](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/340), [#341](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/341) | Abiertas | Sin verificar | Script de la release / sesión |
| Contraseña, texto, aislamiento, fechas `#`, cuarentena (30 tablas), consultas | [#342](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/342), [#344](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/344)-[#348](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/348) | Abiertas | Sin verificar | Sesión de la aplicación |
| Errores de UAT de la rc1 (correo, materialización, histórico, publicación, error 3022) | [#382](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/382)-[#388](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/388) | Abiertas el 2026-12-14; su relación con la D1: **sin verificar** | Sin verificar | Sesión de la aplicación |

## Scripts

| Script | Fichero sobre el que actúa | Orden | PRUEBAS | Producción | Evidencia |
|---|---|---|---|---|---|
| Script de paso a producción del backend (PS 5.1) | `Gestion_Riesgos_Datos.accdb` | 1) terminar script; 2) convertir copia de pruebas (simulacro, real, segunda ejecución); 3) lista a blueprint; 4) pasada completa; 5) veredicto | Sin verificar | Sin verificar | Orden propuesto en [#363](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/363#issuecomment-7596726529); rama `feat/paso-produccion-backend` citada en [#373](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/373); estado del script: **sin verificar** |

## Dependencias con otras aplicaciones

- IDCorreo ([#1741](https://github.com/DysTelefonica/access2web-blueprint/issues/1741), abierta): primero los fronts tolerantes y después el backend (`fase-1/plan-aplicacion.md:78-84`); [#338](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/338) está entre los primeros por guardar `IDCorreo`.
- [Lanzadera#66](https://github.com/DysTelefonica/Lanzadera/issues/66): solo Lanzadera y Expedientes escriben `TbUsuariosAplicaciones`; esta aplicación solo la lee (`fase-0/gestion-riesgos.md:54`) y no se ve bloqueada.
- D1 certifica el código contra el esquema PG `a2w_gestionriesgos`, no contra el fichero de producción; la estructura viaja en la release como script PS 5.1 del propietario (regla (c)).
- `TbRiesgosNC` compartida con No Conformidades ([#373](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/373)).

## Relevo

**Para la sesión de la aplicación:**
1. Terminar el script de producción del backend y convertir con él la copia de pruebas Access (simulacro, ejecución real, segunda ejecución «nada que hacer»).
2. Enviar a blueprint la lista de tablas convertidas para que aplique la misma identidad en `a2w_gestionriesgos`.
3. Pasada completa en `.accdb` y PG sobre un único SHA, con run id, pid y ventana UTC en [#363](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/363).

**Para el propietario:**
1. Ejecutar el script de estructura al desplegar (PS 5.1, pide la contraseña del backend) sobre `Gestion_Riesgos_Datos.accdb`, primero en PRUEBAS y luego en producción, cuando la D1 esté emitida.

**No hacer todavía:**
- No convertir `TbRiesgosNC.ID` dentro del script de la aplicación ([#373](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/373)).
- No tocar `Correos_datos.accdb` (espera a #1741).
- No usar la repetición sobre `bdfaa49` como veredicto.

## Registro

| Fecha | Hecho | Fuente |
|---|---|---|
| 2026-12-07 | Informe D1 v5: no certificada | [#357](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/357#issuecomment-7486385554) |
| 2026-12-10 | Recarga de `a2w_gestionriesgos` y orden de la pasada completa | [#363](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/363#issuecomment-7596726529) |
| 2026-12-14 | Primer corte de este fichero; abiertas las incidencias de UAT #382-#388 | `odd/tasks/certificacion-por-aplicacion.md` L1 |
| 2026-12-17 | **Veredicto D1 v6: certificada**, con reservas no bloqueantes, sobre `d985702` (`2026-008.2.rc1`, PR #405). Access 71/71 y PG 429/431; los 2 rojos (b26 y b63) son de entorno y precondición. #395 y H33 resueltos. Log del servidor leído por PID: 0 errores reales, 0 rojos ocultos, sin Max+1 en producción; el cuelgue de b21 es del cliente. Secuencia de `tbanexos.idanexo` corregida en el ensayo. Reservas: fixtures de test con Max+1 (`Test_Subcontratistas`, `Test_PublicabilidadEdicion`), `Test_UATCalidad` escribiendo en el backend de certificación y el cuelgue intermitente del cliente. | [GESTION_RIESGOS#357, comentario 7816848198](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/357#issuecomment-7816848198) |
