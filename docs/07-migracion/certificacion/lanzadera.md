# Lanzadera · certificación y relevo

> **Estado al 2026-12-14:** certificada con reservas · la producción (2026-022) y la rc 2026-023.rc1 (`1349ecd`) están certificadas con criterios v6; el script de backend de 2026-023 no puede aplicarse hasta que Expedientes entregue y certifique #368.

Fuente de cada dato entre paréntesis. Lo que no se ha podido comprobar figura como **sin verificar**.

## Versiones

| Entorno | Versión (tag) | Commit | Desde | Fuente |
|---|---|---|---|---|
| Producción | 2026-022 | Front en `07e4233`; SHA del tag: **sin verificar** (las notas dicen «pendiente» al redactarse) | 2026-12-11 (release 08:08 UTC; backend aplicado 08:28:57) | [Release 2026-022](https://github.com/DysTelefonica/Lanzadera/releases/tag/2026-022), apartado «Procedencia» |
| PRUEBAS | **sin verificar** (versión del front). Backend: `Deploy-2026-023-Backend.ps1` simulado el 2026-12-14, sin cambios | — | — | [Lanzadera#66, comentario del 2026-12-14](https://github.com/DysTelefonica/Lanzadera/issues/66#issuecomment-7691728517) |
| Ciclo en curso | 2026-023.rc1 (rama; sin tag) | `1349ecd` | 2026-12-11 (PR #71-#74 fusionadas) | [Lanzadera#66, comentario 7623021607](https://github.com/DysTelefonica/Lanzadera/issues/66#issuecomment-7623021607) |

El número 2026-022 lo fijó el mantenedor sobre la rama integrada `2026-013.rc1` (release 2026-022, «Procedencia»). El JSON de seguimiento aún habla de «tag 2026-013 sin publicar» (`saneamiento-por-aplicacion.json`, Lanzadera, `certificacion.detalle`): está desfasado.

## Certificación (D1)

| Campo | Valor |
|---|---|
| Issue de la D1 | Lanzadera#52 (cerrada 2026-12-10); umbrella Lanzadera#58 (cerrada 2026-12-10) |
| Criterios | v6 |
| Referencia certificada | `07e4233` (2026-013.rc1, producción) y `1349ecd` (2026-023.rc1, sobre el esquema convertido) |
| Resultado PostgreSQL | 79/79 sobre `07e4233`; 80/80 sobre `1349ecd` (`dysflow-da67c05c`) |
| Resultado Access | 79/79 sobre `07e4233`; 80/80 sobre `1349ecd` (`dysflow-6ca973c6`) |
| Matriz | access2web-blueprint#2064 (`09eff16`), citada en Lanzadera#58 |
| Veredicto | Certificada, criterios v6, 2026-12-10 ([Lanzadera#52](https://github.com/DysTelefonica/Lanzadera/issues/52#issuecomment-7601224927)); rc 2026-023.rc1 certificada el 2026-12-11 ([Lanzadera#66](https://github.com/DysTelefonica/Lanzadera/issues/66#issuecomment-7622998961)) |

**Qué cubre:** el código del front de ambas versiones contra `a2w_lanzadera`; en la rc, el esquema convertido (`tbusuariosaplicaciones.id` identity, 10 tablas de #24 retiradas) tras aplicar `Deploy-2026-023-Backend.ps1` en las 16 bases `a2w_*` con `lanzadera_legacy` (Lanzadera#66, comentario 7622998961). Log por pid: solo `msysconf` (`saneamiento-por-aplicacion.json`, Lanzadera, `certificacion.detalle`).
**Qué no cubre:** la conversión de `TbUsuariosAplicaciones.ID` en producción, que no se ha ejecutado, y el alta de Expedientes en esa tabla (Expedientes#368).

## Backends

| Backend (nombre lógico) | Rol | Vínculos relevantes | Estado del saneamiento |
|---|---|---|---|
| `Lanzadera_Datos.accdb` | Propio: identidad, permisos y aplicaciones de toda la flota | 35 tablas propias y 1 vinculada: `TbCorreosEnviados`, de `Correos_datos.accdb` (`fase-0/lanzadera-datos.md`, «Resumen») | Producción: 13 tablas en `zzBAJA_`, `TbAplicaciones.IDAplicacion` autonumérico y `RecibeInformeBrass` (release 2026-022). Falta `TbUsuariosAplicaciones.ID` (Integer de 16 bits; hay que ampliarlo a Long y luego a autonumérico) |
| `AGEDO20_Datos.accdb` (fuera de la flota) | Vincula `tbUsuarios` y `TbUsuariosAplicaciones` de `Lanzadera_Datos.accdb` | El vínculo a `tbUsuarios` está roto en producción desde el 2026-12-11; el propietario lo dejó así porque AGEDO20 no se usa ([Lanzadera#34](https://github.com/DysTelefonica/Lanzadera/issues/34#issuecomment-7616637585)) | Sin acción |

## Pendiente de saneamiento

| Elemento | Issue | Estado | ¿Bloquea el despliegue del front? | Quién lo aplica |
|---|---|---|---|---|
| Conversión coordinada de `TbUsuariosAplicaciones.ID` | Lanzadera#66 | Abierta; parte de Lanzadera hecha y certificada | No el front; sí el script de backend | Propietario (script); sesión de saneamiento coordina |
| Alta de usuario de Expedientes por `AltaConID` | Expedientes#368 | Abierta, sin PR (gh, 2026-12-14) | Bloquea Lanzadera#66 | Sesión de Expedientes |
| Retirar registro de conexiones y aperturas | Lanzadera#25 | Abierta (gh) | Sin verificar | Sesión de la aplicación |
| Credenciales fuera del código / vida de conexiones | Lanzadera#29, #30 | Abiertas (gh) | Sin verificar | Sesión de la aplicación |
| Resueltas el 2026-12-11 | Lanzadera#28, #31, #32, #34 | Cerradas (gh) | — | — |

## Scripts

| Script | Fichero sobre el que actúa | Orden | PRUEBAS | Producción | Evidencia |
|---|---|---|---|---|---|
| `Deploy-2026-013-Backend.ps1` (#34, #28, #68; renombró `tbUsuarios` a `zzBAJA_tbUsuarios`) | `Lanzadera_Datos.accdb` | 1.º (antes del front 2026-022) | Aplicado 2026-12-14 (17 cambios, `errores=0`, segunda pasada «NADA QUE HACER») | Aplicado 2026-12-11 08:28:57, 17 cambios, `errores=0`, segunda pasada «NADA QUE HACER»; copia `Lanzadera_Datos.bak-20261211-082901.accdb` | Release 2026-022, «Procedencia» |
| `Deploy-2026-023-Backend.ps1` (#24 y `TbUsuariosAplicaciones.ID` Integer → Long → autonumérico) | `Lanzadera_Datos.accdb` | En tres pasadas: simulación, `-Aplicar`, «NADA QUE HACER» | Solo simulación (2026-12-14): #24 ya en cuarentena, #66a y #66b por cambiar, `errores=0` | **No aplicado** | [Lanzadera#66](https://github.com/DysTelefonica/Lanzadera/issues/66#issuecomment-7691728517) |

## Dependencias con otras aplicaciones

- **Expedientes:** única dependencia bloqueante. Su producción es 2026-011 (`b570d3a`), que sigue dando altas con `Max + 1` y `ID_MAXIMO = 32767` (Lanzadera#66, comentario 7691728517).
- Solo leen `TbUsuariosAplicaciones` las demás aplicaciones y Automatización (cuerpo de Lanzadera#66, «Evidencia de escritores»). Solicitudes HPS no escribe en ella (sesión HPS_SOLICITUDES, 2026-12-14).
- Automatización debe leer `RecibeInformeBrass` como `<> 0` (release 2026-022, «Cambios incompatibles»).

## Relevo

**Para la sesión de la aplicación:**
1. Esperar el aviso de la sesión de saneamiento antes de ejecutar nada de `Deploy-2026-023-Backend.ps1` (Lanzadera#66, comentario 7692469843).
2. Mantener `2026-023.rc1` en `1349ecd`; cualquier cambio de código exige recertificar.
3. Decidir el resto de #25, #29 y #30 en ciclos posteriores.

**Para el propietario:**
1. Cuando haya en PRUEBAS y en producción una versión de Expedientes con #368 certificada: ejecutar `Deploy-2026-023-Backend.ps1` sobre `Lanzadera_Datos.accdb` en las tres pasadas (simulación, `-Aplicar`, «NADA QUE HACER»). El orden entre PRUEBAS y producción lo fija el aviso de la sesión de saneamiento.
2. Tras la producción, llevar el backend a la carpeta local para cerrar el círculo (`hallazgos-saneamiento.md:530`).
3. ~~Confirmar si `Deploy-2026-013-Backend.ps1` se ejecutó en PRUEBAS.~~ Hecho: aplicado el 2026-12-14.

**No hacer todavía:**
- No aplicar `-Aplicar` de `Deploy-2026-023-Backend.ps1` ni en PRUEBAS ni en producción (Lanzadera#66, 2026-12-14).
- No borrar las tablas `zzBAJA_`: antes, revisar los vínculos de los demás backends (`hallazgos-saneamiento.md:528`).

## Registro

| Fecha | Hecho | Fuente |
|---|---|---|
| 2026-12-10 | D1 v6 certificada sobre `07e4233` (79/79 y 79/79) | Lanzadera#52, comentario 7601224927 |
| 2026-12-11 | Release 2026-022 publicada; `Deploy-2026-013-Backend.ps1` aplicado en producción | Release 2026-022 |
| 2026-12-11 | rc 2026-023.rc1 (`1349ecd`) certificada, criterios v6, 80/80 y 80/80 | Lanzadera#66, comentario 7622998961 |
| 2026-12-14 | Simulación en PRUEBAS; `-Aplicar` en espera de Expedientes#368 | Lanzadera#66, comentarios 7691728517 y 7692469843 |
| 2026-12-14 | `Deploy-2026-013-Backend.ps1` aplicado en PRUEBAS (17 cambiados, 0 errores; segunda pasada «NADA QUE HACER»). PRUEBAS queda igual que producción en lo de 2026-022. Único vínculo roto: `tbUsuarios` de `AGEDO20_Datos.accdb`, ya conocido y aceptado. | [coordinación Lanzadera#66](coordinacion-lanzadera-66.md) |
| 2026-12-14 | `Deploy-2026-023-Backend.ps1` aplicado en **PRODUCCIÓN** (12 cambiados, 0 errores, segunda pasada «NADA QUE HACER»; `TbUsuariosAplicaciones.ID` autonumérico, máximo 220). Fronts nuevos pendientes de publicar. | [coordinación Lanzadera#66](coordinacion-lanzadera-66.md) |
| 2026-12-14 | Release 2026-023 publicada (rc `0158a7c`, tag de marcha atrás `prod-before-2026-023-2026-12-14`). El front está en producción según el propietario; la prueba de humo está pendiente. | [coordinación Lanzadera#66](coordinacion-lanzadera-66.md) |
| 2026-12-14 | Prueba de humo en producción con el front 2026-023: ID 223, `FechaAlta` correcta, registro de prueba borrado. Lanzadera#66 cerrado en producción por parte de Lanzadera. | [coordinación Lanzadera#66](coordinacion-lanzadera-66.md) |
| 2026-12-14 | Lanzadera#66 cerrada: script y front 2026-023 en producción y PRUEBAS. | [coordinación Lanzadera#66](coordinacion-lanzadera-66.md) |
