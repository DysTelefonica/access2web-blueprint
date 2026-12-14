# Brass · certificación y relevo

> **Estado al 2026-12-14:** sin empezar · ninguna de sus siete issues de saneamiento está cerrada, no hay veredicto D1 y no consta ninguna batería; el ciclo v5 (D1 completa) está abierto desde el 2026-12-06.

Fuente de cada dato entre paréntesis. Lo que no se ha podido comprobar figura como **sin verificar**. Fecha de corte: 2026-12-14; consulta a GitHub el mismo día.

## Versiones

| Entorno | Versión (tag) | Commit | Desde | Fuente |
|---|---|---|---|---|
| Producción | **sin verificar**. La última release publicada es `2026-003` (tag `v2026.003`) | `8c51a45` (tag `v2026.003`) | 2026-05-07 (publicación de la release) | [gh release list](https://github.com/DysTelefonica/BRASS/releases); no declara que sea la de producción |
| PRUEBAS | sin verificar | sin verificar | sin verificar | Ninguna fuente consultada la declara |
| Ciclo en curso | `2026-004` (tag sin release publicada; rama `2026-004.rc1`) | tag `2026-004` en `3f77d58`; la ficha estudió `cb27951` de la RC1 | tag sobre el commit de 2026-10-14 | [ficha fase 0](../fase-0/brass.md), «Base de análisis»; [saneamiento-por-aplicacion.json](../seguimiento/saneamiento-por-aplicacion.json): «versión 2026-004 por publicar» |

La UAT de la 2026-004.rc1 figuraba pendiente en la ficha (`docs/brass/roadmap.md:53`, citado allí); su estado actual: sin verificar.

## Certificación (D1)

| Campo | Valor |
|---|---|
| Issue de la D1 | [BRASS#15](https://github.com/DysTelefonica/BRASS/issues/15); ciclo v5 en [#22](https://github.com/DysTelefonica/BRASS/issues/22); contrato en [#18](https://github.com/DysTelefonica/BRASS/issues/18) |
| Criterios | Sin informe. Ciclo abierto con v5 ([#15](https://github.com/DysTelefonica/BRASS/issues/15#issuecomment-7462401761)); vigentes v6 |
| Referencia certificada | Ninguna |
| Resultado PostgreSQL | Sin resultado publicado |
| Resultado Access | Sin resultado publicado |
| Matriz | Carpeta de ensayo prevista con 3 backends y 94 recuentos verificados ([#15](https://github.com/DysTelefonica/BRASS/issues/15), cuerpo); recarga con el ERD del 2026-12-09: sin verificar |
| Veredicto | Ninguno. El único comentario de #15 es la apertura del ciclo v5 y dice que «no tiene veredicto D1» |

**Qué cubre:** nada certificado.
**Qué no cubre:** todo. Brass es la única aplicación de la flota con combos y listas unidos a datos por `RowSource` (la ficha confirma que no hay formularios con `RecordSource`), de modo que la medición D1 sobre esas pantallas está sin hacer.

## Backends

| Backend (nombre lógico) | Rol | Vínculos relevantes | Estado del saneamiento |
|---|---|---|---|
| `Gestion_Brass_Gestion_Datos.accdb` | Backend propio: 57 tablas propias, 28 relaciones, 0 consultas guardadas | 57 vínculos del front, con credencial en la cadena de conexión ([ficha](../fase-0/brass.md)) | 5 tablas sin clave primaria ([#9](https://github.com/DysTelefonica/BRASS/issues/9)), 7 huérfanas ([#12](https://github.com/DysTelefonica/BRASS/issues/12)), referencias a tablas inexistentes ([#7](https://github.com/DysTelefonica/BRASS/issues/7)); todas abiertas |
| `Lanzadera_Datos.accdb` | De Lanzadera; consumida por código | `TbUsuariosAplicaciones` (`Constructor.bas:44-45, 71`), `TbUsuariosAplicacionesPermisos`, `TbAplicacionesAperturas` ([ficha](../fase-0/brass.md)) | Ver [lanzadera.md](lanzadera.md) |
| Tercer backend de la carpeta de ensayo | Sin verificar cuál es | Sin verificar | Sin verificar |

## Pendiente de saneamiento

| Elemento | Issue | Estado | ¿Bloquea el despliegue del front? | Quién lo aplica |
|---|---|---|---|---|
| Credencial literal en el código (`Variables Globales.bas:573`) | [BRASS#10](https://github.com/DysTelefonica/BRASS/issues/10) | Abierta | Bloquea la certificación (B3); sobre el despliegue: sin verificar | Sesión de la aplicación |
| El front no escribe en producción desde desarrollo | [#11](https://github.com/DysTelefonica/BRASS/issues/11) | Abierta | Sin verificar | Sesión de la aplicación |
| Cuarentena de 7 tablas huérfanas | [#12](https://github.com/DysTelefonica/BRASS/issues/12) | Abierta | No (va al final, tras publicar el front) | Propietario, con script PS 5.1 |
| Clave primaria en 5 tablas auxiliares | [#9](https://github.com/DysTelefonica/BRASS/issues/9) | Abierta | Sin verificar | Propietario, con script PS 5.1 |
| 4 tablas en el front | [#8](https://github.com/DysTelefonica/BRASS/issues/8) | Abierta | Sin verificar | Sesión de la aplicación |
| Código dormido de aperturas; tablas inexistentes | [#6](https://github.com/DysTelefonica/BRASS/issues/6), [#7](https://github.com/DysTelefonica/BRASS/issues/7) | Abiertas | No | Sesión de la aplicación |
| Contrato D1 v5 y ciclo | [#18](https://github.com/DysTelefonica/BRASS/issues/18), [#22](https://github.com/DysTelefonica/BRASS/issues/22) | Abiertas | No | Sesión de la aplicación y blueprint |

## Scripts

| Script | Fichero sobre el que actúa | Orden | PRUEBAS | Producción | Evidencia |
|---|---|---|---|---|---|
| Ninguno declarado | — | — | — | — | Ni #22 ni #15 enumeran uno. Lo previsto (claves primarias y cuarentena sobre `Gestion_Brass_Gestion_Datos.accdb`) viajaría como script PS 5.1 en la release (regla (c), [hallazgos-saneamiento.md](../hallazgos-saneamiento.md)); su inventario de IDs y escritores: **sin verificar** |

## Dependencias con otras aplicaciones

- **IDCorreo (#1741):** Brass no escribe en la cola común ([saneamiento-por-aplicacion.json](../seguimiento/saneamiento-por-aplicacion.json): «no escribe»); no está entre los once fronts tolerantes ([plan-aplicacion.md:78-84](../fase-1/plan-aplicacion.md)). El correo de Brass lo encola el script `BRASS.vbs` de Automatización ([automatizacion.md](automatizacion.md)).
- **Lanzadera#66:** solo Lanzadera y Expedientes escriben `TbUsuariosAplicaciones`; la ficha la lista como tabla que Brass consume (`Constructor.bas:44-45, 71`); que la escriba: sin verificar. Al no ser Lanzadera ni Expedientes, no se ve bloqueado ([ficha](../fase-0/brass.md)).
- **D1 contra el esquema del ensayo, no contra el fichero de producción:** la estructura nueva viaja como script PS 5.1 en la release y lo ejecuta el propietario (regla (c)).
- **Automatización:** `BRASS.ps1` en la v4.0.0-rc2 sustituye a `BRASS.vbs` cuando se active ([release](https://github.com/DysTelefonica/Automatizacion/releases/tag/v4.0.0-rc2)).

## Relevo

**Para la sesión de la aplicación:**
1. Declarar la versión que corre en producción y publicar la 2026-004 o decir qué la retiene.
2. Retirar la credencial literal (#10) y comprobar que el front no escribe en producción desde desarrollo (#11): requisitos de la D1.
3. Pedir a blueprint la recarga con el ERD del 2026-12-09 ([#22, adenda](https://github.com/DysTelefonica/BRASS/issues/22#issuecomment-7587859230)) y empezar el inventario estático del contrato (#18).
4. Pasar la batería D1 completa y publicar el informe en #15.

**Para el propietario:**
1. Indicar la versión en producción de Brass (hoy sin verificar).
2. Cuando exista release con estructura: ejecutar el script PS 5.1 sobre `Gestion_Brass_Gestion_Datos.accdb` en PRUEBAS y después en producción, con copia verificada; hoy no hay script.

**No hacer todavía:**
- No poner en cuarentena las 7 tablas (#12) antes de comprobar sus consumidores, incluidas las tablas vinculadas de otros backends (concreción del 2026-12-11 en [hallazgos-saneamiento.md](../hallazgos-saneamiento.md)).
- No dar Brass por lista para UAT con PG: no tiene veredicto.
- No cambiar `getdb()` para certificar: el D1 se pasa sin modificarlo.

## Registro

| Fecha | Hecho | Fuente |
|---|---|---|
| 2026-12-06 | Se abre el ciclo v5; sin veredicto D1 | [#15](https://github.com/DysTelefonica/BRASS/issues/15#issuecomment-7462401761) |
| 2026-12-10 | Regla de flota: scripts de estructura en PS 5.1 | [#22](https://github.com/DysTelefonica/BRASS/issues/22#issuecomment-7597641027) |
| 2026-12-14 | Primera redacción de este fichero | — |
