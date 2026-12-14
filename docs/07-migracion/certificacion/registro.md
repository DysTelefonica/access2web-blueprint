# Registro · certificación y relevo

> **Estado al 2026-12-14:** sin empezar · ciclo D1 v5 abierto el 2026-12-06 pero sin pasada ni informe publicados; las 20 issues de saneamiento siguen abiertas y la aplicación nunca ha tenido veredicto D1 ([REGISTROS#23](https://github.com/DysTelefonica/REGISTROS/issues/23#issuecomment-7462471900)).

Fuente de cada dato entre paréntesis. Lo que no se ha podido comprobar figura como **sin verificar**.

## Versiones

| Entorno | Versión (tag) | Commit | Desde | Fuente |
|---|---|---|---|---|
| Producción | **sin verificar** (la única release es `2025-001`; el README declara esa versión, pero no que sea la de producción) | `44f36d3774a4870e7f70d8c8aa71710965f61411` (tag `2025-001`) | sin verificar | `fase-0/registros.md:4`, `:14-15`; `gh release list -R DysTelefonica/REGISTROS` (2025-001, 2026-10-24) |
| PRUEBAS | sin verificar | sin verificar | sin verificar | ninguna fuente consultada lo declara |
| Ciclo en curso | Ninguna rama `rc` ni etiqueta posterior a `2025-001` en la fecha de la ficha | — | — | `fase-0/registros.md:15` (a 2026-11); si hoy existe una rc: **sin verificar** |

## Certificación (D1)

| Campo | Valor |
|---|---|
| Issue de la D1 | [REGISTROS#23](https://github.com/DysTelefonica/REGISTROS/issues/23) (abierta); umbrella [#31](https://github.com/DysTelefonica/REGISTROS/issues/31); contrato [#27](https://github.com/DysTelefonica/REGISTROS/issues/27) |
| Criterios | v5 (H1-H32) abiertos el 2026-12-06; la versión 6 rige desde el 2026-12-10 ([nota](https://github.com/DysTelefonica/No_conformidades/issues/223#issuecomment-7587972037)); aplicación a esta app: **sin verificar** |
| Referencia certificada | Ninguna |
| Resultado PostgreSQL | Sin pasada (`seguimiento/saneamiento-por-aplicacion.json`: «ciclo v5 abierto el 2026-12-06: D1 completa») |
| Resultado Access | Sin pasada |
| Matriz | [access2web-blueprint#1856](https://github.com/DysTelefonica/access2web-blueprint/issues/1856); contenido actual: **sin verificar** |
| Veredicto | Ninguno («no tiene veredicto D1 todavía», [#23](https://github.com/DysTelefonica/REGISTROS/issues/23#issuecomment-7462471900)) |

**Qué cubre:** nada todavía; el ensayo `a2w_registro` se cargó con 0 diferencias de recuento el 2026-12-01 (`odd/tasks/1854-pg-ensayo-legacy.md`, L14, junto a las otras ocho bases).
**Qué no cubre:** todo el contrato v5 y el arnés del front; la base de pruebas figura «sin medir» (`saneamiento-por-aplicacion.json`).

## Backends

| Backend (nombre lógico) | Rol | Vínculos relevantes | Estado del saneamiento |
|---|---|---|---|
| `Registro_Ent_Salida_Datos.accdb` | Propio; 11 tablas propias y 1 vinculada | `Salidas` → `Registro_Datos.accdb` (`fase-0/registros.md:30`, `:137`); `TbEntradas_RES` y `TbSalidas_RES` las vinculan AGEDYS TEC, AGEDYS ECO y AGEDO (`:203`) | Fichas y 20 issues abiertas ([REGISTROS#1](https://github.com/DysTelefonica/REGISTROS/issues/1)-[#21](https://github.com/DysTelefonica/REGISTROS/issues/21)) |
| `Registro_Datos.accdb` | Backend de «RegistroAntiguo» (otra aplicación del catálogo); 5 tablas | Ninguno (`fase-0/registros.md:31`, `:174`) | Destino por decidir ([#9](https://github.com/DysTelefonica/REGISTROS/issues/9)); cuarentena de 3 tablas ([#21](https://github.com/DysTelefonica/REGISTROS/issues/21)) |
| `AGEDYS_DATOS.accdb`, `Lanzadera_Datos.accdb`, `Correos_datos.accdb` | Ajenos; el front los vincula | `TbExpedientes`/`TbProyectos`, `TbUsuariosAplicaciones` y permisos y `TbConexionesRegistro`, `TbCorreosEnviados` (`fase-0/registros.md:83-88`) | No son de esta aplicación |

## Pendiente de saneamiento

| Elemento | Issue | Estado | ¿Bloquea el despliegue del front? | Quién lo aplica |
|---|---|---|---|---|
| Front tolerante a autonumérico y conversión de `TbSalidas_RES.IDSalida` | [#22](https://github.com/DysTelefonica/REGISTROS/issues/22) | Abierta; AGEDYS ECO ya es tolerante, hay más de un escritor | Sí para convertir la columna: antes han de ser tolerantes todos los escritores ([#22](https://github.com/DysTelefonica/REGISTROS/issues/22)) | Coordinado; script de la release |
| `IDCorreo` | [#2](https://github.com/DysTelefonica/REGISTROS/issues/2) | Abierta | Sí para #1741: bloque A, todos los fronts tolerantes primero (`fase-1/plan-aplicacion.md:78-84`) | Sesión de la aplicación |
| `Max + 1` y claves primarias | [#5](https://github.com/DysTelefonica/REGISTROS/issues/5), [#6](https://github.com/DysTelefonica/REGISTROS/issues/6) | Abiertas | Sin verificar | Sesión / script de la release |
| Referencias rotas, vínculos que faltan, `RowSource` | [#7](https://github.com/DysTelefonica/REGISTROS/issues/7), [#8](https://github.com/DysTelefonica/REGISTROS/issues/8), [#10](https://github.com/DysTelefonica/REGISTROS/issues/10) | Abiertas | Sin verificar | Sesión de la aplicación |
| Credencial literal, rutas, aislamiento dev/producción | [#13](https://github.com/DysTelefonica/REGISTROS/issues/13), [#16](https://github.com/DysTelefonica/REGISTROS/issues/16), [#17](https://github.com/DysTelefonica/REGISTROS/issues/17) | Abiertas | Sin verificar | Sesión de la aplicación |
| Cuarentena, renombrado `Tb*_RES`, consultas, aperturas en Lanzadera | [#1](https://github.com/DysTelefonica/REGISTROS/issues/1), [#3](https://github.com/DysTelefonica/REGISTROS/issues/3), [#4](https://github.com/DysTelefonica/REGISTROS/issues/4), [#11](https://github.com/DysTelefonica/REGISTROS/issues/11)-[#12](https://github.com/DysTelefonica/REGISTROS/issues/12), [#14](https://github.com/DysTelefonica/REGISTROS/issues/14)-[#15](https://github.com/DysTelefonica/REGISTROS/issues/15), [#18](https://github.com/DysTelefonica/REGISTROS/issues/18)-[#21](https://github.com/DysTelefonica/REGISTROS/issues/21) | Abiertas | Sin verificar | Sesión de la aplicación |

## Scripts

| Script | Fichero sobre el que actúa | Orden | PRUEBAS | Producción | Evidencia |
|---|---|---|---|---|---|
| Script de estructura de la release (PS 5.1; autonumérico y cuarentena) | `Registro_Ent_Salida_Datos.accdb` | Tras el inventario de escritores y la certificación de B4 | Sin verificar | Sin verificar | Regla (c) de `hallazgos-saneamiento.md`; no consta script publicado: **sin verificar** |

## Dependencias con otras aplicaciones

- IDCorreo ([#1741](https://github.com/DysTelefonica/access2web-blueprint/issues/1741)): primero los fronts tolerantes, después el backend (`fase-1/plan-aplicacion.md:78-84`); [REGISTROS#2](https://github.com/DysTelefonica/REGISTROS/issues/2) sigue abierta.
- [Lanzadera#66](https://github.com/DysTelefonica/Lanzadera/issues/66): solo Lanzadera y Expedientes escriben `TbUsuariosAplicaciones`; Registro solo la lee y no se ve bloqueada.
- `TbSalidas_RES` y `TbEntradas_RES`: las escriben también AGEDYS ECO y AGEDYS TEC; cualquier cambio de estructura se coordina con ellas ([#22](https://github.com/DysTelefonica/REGISTROS/issues/22), `fase-0/registros.md:203`).
- D1 certifica el código contra el esquema PG `a2w_registro`, no contra el fichero de producción; la estructura viaja en la release como script PS 5.1 del propietario (regla (c)).

## Relevo

**Para la sesión de la aplicación:**
1. Decidir la rama del ciclo (rc) y declararla en [REGISTROS#31](https://github.com/DysTelefonica/REGISTROS/issues/31).
2. Hacer el front tolerante a autonumérico (`AltaConID`) y publicar una versión con `IDCorreo` tolerante ([#2](https://github.com/DysTelefonica/REGISTROS/issues/2), [#22](https://github.com/DysTelefonica/REGISTROS/issues/22)).
3. Montar el arnés y la D1 completa v5; pedir a blueprint la recarga de `a2w_registro` cuando Access esté cerrado.

**Para el propietario:**
1. Nada que ejecutar todavía: no hay script de release de Registro. Cuando exista, ejecutarlo en PS 5.1 sobre `Registro_Ent_Salida_Datos.accdb`, primero en PRUEBAS.
2. Decidir el destino de `Registro_Datos.accdb` ([#9](https://github.com/DysTelefonica/REGISTROS/issues/9)).

**No hacer todavía:**
- No convertir `TbSalidas_RES.IDSalida` hasta que todos los escritores sean tolerantes y estén en producción.
- No poner en cuarentena tablas sin cruzar los vínculos de todos los backends de la referencia (`hallazgos-saneamiento.md`, concreción del 2026-12-11).
- No borrar datos con los recuentos de la ficha: son de copias de desarrollo (`fase-0/registros.md:5`).

## Registro

| Fecha | Hecho | Fuente |
|---|---|---|
| 2026-12-01 | `a2w_registro` cargada con 0 diferencias | `odd/tasks/1854-pg-ensayo-legacy.md` L14 |
| 2026-12-06 | Se abre el ciclo v5; sin veredicto D1 | [REGISTROS#23](https://github.com/DysTelefonica/REGISTROS/issues/23#issuecomment-7462471900) |
| 2026-12-14 | Primer corte de este fichero | `odd/tasks/certificacion-por-aplicacion.md` L1 |
