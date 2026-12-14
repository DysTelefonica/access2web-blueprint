# Coordinación · conversión de `TbUsuariosAplicaciones.ID` a autonumérico (Lanzadera#66)

> **Coordina:** sesión de saneamiento (blueprint), por encargo del propietario (2026-12-14).
> **Estado al 2026-12-14 (noche):** **producción convertida y con los dos fronts tolerantes publicados** (Expedientes 2026-012 y Lanzadera 2026-023). Parte de Expedientes: HECHA. Pendiente: las dos pruebas de humo en producción e igualar PRUEBAS (script y fronts).

## Regla

Primero todos los escritores tienen que tolerar el autonumérico y estar desplegados; solo después se convierte la columna (Lanzadera#66; mismo patrón que access2web-blueprint#1741, `docs/07-migracion/fase-1/plan-aplicacion.md:78-84`). Escriben en la tabla **Lanzadera** y **Expedientes**. Las demás aplicaciones solo la leen (Lanzadera#66; inventario del 2026-12-14; HPS_SOLICITUDES lo confirmó con `git grep` sobre su tag 2026-003).

## Situación de partida

| Pieza | Estado | Fuente |
|---|---|---|
| Lanzadera 2026-023.rc1 (`1349ecd`) | Certificada (criterios v6). `Usuario.Registrar` usa `AltaConID`. | Lanzadera#66, issuecomment-7622998961 |
| `Deploy-2026-023-Backend.ps1` | Hace #24 (cuarentena de 10 tablas), `ID` Integer→Long y Long→Autonumérico. Simulación en PRUEBAS el 2026-12-14: #24 ya hecho, 2 cambios pendientes, errores=0. **No aplicado.** | sesión Lanzadera, 2026-12-14 |
| `Deploy-2026-013-Backend.ps1` (#34/#28/#68) | Aplicado en producción y, **desde el 2026-12-14, también en PRUEBAS** (17 cambiados, 0 errores; segunda pasada «NADA QUE HACER»). Ver Registro. | ejecución del propietario, 2026-12-14 |
| Expedientes en producción | 2026-011 (`b570d3a`): `SiguienteId` Max+1 e `ID_MAXIMO = 32767` (`modUsuarioRegistradoHelper.bas:37`, `:152-157`, `:510-513`). | Expedientes#368; sesión Expedientes |
| Expedientes#368 | Abierta, sin PR ni rc. **Único bloqueante.** | Expedientes#368 |

## Plan

| Paso | Qué | Quién | Condición para empezar | Estado |
|---|---|---|---|---|
| 0 | Comprobar si `Deploy-2026-013-Backend.ps1` está aplicado en PRUEBAS: ejecutarlo **solo en simulación** contra PRUEBAS. «NADA QUE HACER» significa aplicado; si lista cambios, se informa y **no** se aplica sin orden. | propietario (la sesión de Lanzadera no llega a la carpeta de PRUEBAS) | ya | **pedido al propietario**: `.\Deploy-2026-013-Backend.ps1 -Entorno PRUEBAS`, sin `-Aplicar` |
| 1 | Implementar Expedientes#368: alta por `AltaConID` (.accdb) y receta T11 (`nextval`) en ODBC; quitar `ID_MAXIMO`; `Integer`→`Long`; inventario de columnas, relaciones (#290) y variables. | sesión Expedientes | ya | **hecho**: rc 2026-012.rc1 = `9607760` (PR #371) |
| 2 | rc de Expedientes con #368 y D1 ampliada (requisitos abajo). | sesión Expedientes | paso 1 | **hecho** |
| 3 | Validación de la D1 ampliada por saneamiento. | saneamiento | paso 2 | **hecho**: CERTIFICADA (Expedientes#368, issuecomment-7707132616) |
| 4 | PRUEBAS: front de Expedientes (rc con #368) → front de Lanzadera 2026-023. | propietario | pasos 0 y 3 | pendiente |
| 5 | PRUEBAS: `Deploy-2026-023-Backend.ps1` en tres pasadas (simulación, `-Aplicar`, «NADA QUE HACER»). **No se ejecuta Migracion24.** Después, comprobaciones B4 y alta de prueba desde los dos fronts. | propietario | aviso de saneamiento tras el paso 4 | pendiente |
| 6 | Producción: release de Expedientes (tag) → front de Expedientes → front de Lanzadera 2026-023. | propietario | paso 5 limpio | pendiente |
| 7 | Producción: `Deploy-2026-023-Backend.ps1` en tres pasadas, B4 y alta de prueba. | propietario | aviso de saneamiento tras el paso 6 | pendiente |
| 8 | Cierre: referencias (tags, commits, salidas de las tres pasadas por entorno) en Lanzadera#66, Expedientes#368 y las fichas de certificación. | saneamiento | paso 7 | pendiente |

## Requisitos de la D1 ampliada de Expedientes (paso 2)

1. Tag o commit de la rc y binario compilado.
2. Suite `usuarios-registrados` en verde sobre `.accdb` y sobre PostgreSQL **con la columna convertida** (Long autonumérico en `.accdb`, identity en PG), y **también con la columna todavía Integer**, porque la rc llega a producción antes de la conversión.
3. Las tres pruebas B4: el alta devuelve el ID de su propia fila; dos altas seguidas reciben IDs distintos; un alta deshecha con rollback no deja fila. En PG, un equivalente del rollback que no dependa de `dbDenyWrite` (#356).
4. Inventario de #368 y confirmación de que `ID_MAXIMO` desaparece.
5. Los dos caminos de alta (`ComandoNuevoTecnico` en `Form_FormExpedienteEntidades.cls:1138-1149` y Gestor de Entidades → Usuarios Registrados → Alta en `Form_FormUsuariosRegistradosGestion.cls:63-74`) pasan por el mismo `InsertarUsuario`: una prueba por camino o evidencia de que comparten el helper.

## Que no quede ningún front antiguo de Expedientes en producción

La Lanzadera legacy controla la versión del front **solo cuando la aplicación se abre desde ella**: compara `VersionAplicacion` del `.ini` local con la del servidor y, si cambia, copia el `.accde` (`Aplicacion.cls`, `HayCambioDeVersion`, en `1349ecd` y 2026-022). No hay registro central de la versión de cada usuario. Condiciones para convertir en producción:

1. Publicar Expedientes 2026-012 **subiendo `VersionAplicacion`** en el `.ini` del servidor.
2. El front de Expedientes **no** rechaza la apertura directa (`Variables Globales.bas:353-366`, `Form_frmSplash.cls:57-62`). Añadir el rechazo en una rc2 no cubriría el riesgo, porque el front 2026-011 ya publicado no lo tendría. Decisión: sin rc2; el riesgo se cubre con la ventana y el aviso.
3. Ventana de conversión con aviso a los usuarios y todos los fronts cerrados. El script se niega si existe `Lanzadera_Datos.laccdb`.

Riesgo residual si falla el punto 2: un front antiguo abierto directamente seguiría usando `Max+1`. En `.accdb` se acepta y adelanta la semilla; el riesgo es una colisión con un alta concurrente, no un fallo seguro.

## Cómo se ejecuta el script

Siempre en **Windows PowerShell 5.1 de 64 bits**, nunca en PowerShell 7: la herramienta común se niega con el código 2.

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Deploy-2026-023-Backend.ps1 -Entorno PRUEBAS            # o -Backend '<ruta>'; simulación
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Deploy-2026-023-Backend.ps1 -Entorno PRUEBAS -Aplicar   # aplicar
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Deploy-2026-023-Backend.ps1 -Entorno PRUEBAS -Aplicar   # debe decir «NADA QUE HACER»
```

## No hacer todavía

- No aplicar `Deploy-2026-023-Backend.ps1` con `-Aplicar` en ningún entorno.
- No ejecutar Migracion24.
- No ejecutar el script de Seguridad en PRUEBAS (orden vigente de la sesión de Lanzadera).

## Registro

| Fecha | Hecho | Fuente |
|---|---|---|
| 2026-12-14 | El propietario, por la sesión de Lanzadera, encarga la coordinación a saneamiento. | mensaje de la sesión Lanzadera (correlación 91b29611…) |
| 2026-12-14 | Saneamiento confirma a Expedientes que la D1 de 2026-011 (Expedientes#341) no cubrió esta alta y fija los requisitos de la D1 ampliada. | mensaje a la sesión Expedientes (ab13940e) |
| 2026-12-14 | Expedientes abre la rc 2026-012.rc1 desde `20679d8` (rama `feat/368-alta-con-id`, especificación `odd/tasks/368-alta-con-id.md`). El alta pasa a `AltaConID` con `p_EnTransaccionDelLlamador`, y en ODBC usa el asset de `AltaConID` (#2066), equivalente a T11. Las pruebas B4 se hacen en `.accdb` con la columna Integer y con la columna Long autonumérica, y después en `a2w_*` con identity, incluido un rollback que no depende de `dbDenyWrite`. Se compromete a no desplegar sin la validación. | mensaje de la sesión Expedientes (correlación 1678f5ec…) |
| 2026-12-14 | Lanzadera acata las órdenes: no despliega 2026-023, no aplica `Deploy-2026-023-Backend.ps1`, no toca Migracion24 y deja la rc en `1349ecd`. No llega a la carpeta de PRUEBAS, así que el paso 0 pasa al propietario, en el servidor y solo en simulación. | mensaje de la sesión Lanzadera (correlación 00cc3fa8…) |
| 2026-12-14 | Paso 0: la simulación de `Deploy-2026-013-Backend.ps1` contra PRUEBAS da 17 objetos por cambiar, 0 hechos y 0 errores. No se cambió nada. PRUEBAS no tiene el backend de producción. | salida literal reenviada por la sesión Lanzadera (correlación 499b29d7…) |
| 2026-12-14 | El propietario confirma que el front de Lanzadera en PRUEBAS es la 2026-022 (igual que producción) y decide aplicar `Deploy-2026-013-Backend.ps1` en PRUEBAS: `-Aplicar` y después una segunda pasada que debe dar «NADA QUE HACER». | decisión del propietario en la sesión de saneamiento |
| 2026-12-14 | `Deploy-2026-013-Backend.ps1` aplicado en PRUEBAS por el propietario. Primera pasada (10:47): copia de seguridad previa; #34: 13 tablas a `zzBAJA_`; #28: `TbAplicaciones.IDAplicacion` a autonumérico (27 filas, máximo 301, IDs conservados, comprobación posterior OK); #68: columna `RecibeInformeBrass` y 2 altas. Resultado: 17 cambiados, 0 errores. Segunda pasada (10:48): «NADA QUE HACER», 17 ya hechos, 0 errores. Foto de antes y después con solo lectura: `TbAplicaciones` con las mismas filas, la misma suma de IDs y el mismo máximo; 24 tablas `zzBAJA_`; único vínculo roto, el conocido y aceptado `tbUsuarios` de `AGEDO20_Datos.accdb`. **Paso 0 cerrado.** | mensaje de la sesión Lanzadera (correlación e5c19c8b…) |
| 2026-12-14 | Expedientes entrega la rc 2026-012.rc1 (`9607760`, binario SHA-256 `cbd0b659…b174`). El alta pasa por `AltaConID` v1.2.0 y desaparecen `SiguienteId` e `ID_MAXIMO`. Resultados: usuarios registrados 51/51 en `.accdb` con Integer y 53/53 en PG con identity; las tres B4 en verde en Integer, Long autonumérico y PG. Hallazgo corregido: por ODBC no se ve el DEFAULT de tres columnas Sí/No obligatorias, así que el alta las asigna a False. | Expedientes#368, issuecomment-7702720753 |
| 2026-12-14 | Validación de saneamiento: cumplen los requisitos 1, 3, 4 y 5; el 2 cumple a medias. Para emitir la D1 se piden la suite `usuarios-registrados` entera con Long autonumérico en `.accdb` y `tests.vba.all` repetida tras el arreglo de los Sí/No. Se pide a Lanzadera que confirme que su `Usuario.Registrar` no depende de esos DEFAULT. Se anota para la fase 4 que la secuencia del ensayo está en torno a 1.000.000.000 y debe quedar en Max(Id) en el traslado. | mensajes de saneamiento a las sesiones Expedientes y Lanzadera |
| 2026-12-14 | Lanzadera confirma que `Usuario.Registrar` (2026-023.rc1, `1349ecd`) asigna explícitamente las seis columnas Sí/No obligatorias (`Usuario.cls:1461-1490`), corregido en el ciclo 2026-022 (PR #62). Lo cubren `Test_ContratoD1v5_B4_RegistrarDosUsuariosSinColision`, `..._B9_UsuarioPermisosYTareasExplicitos` y `..._B4_AltaUsuarioRevertidaNoDejaFila` en su pasada PG. No hace falta un test nuevo antes de PRUEBAS. | mensaje de la sesión Lanzadera (correlación 1a2b3263…) |
| 2026-12-14 | Expedientes: `tests.vba.all.json` completo en `.accdb` sobre `9607760` da 530/530 (run `dysflow-d511a607`). Queda pendiente la suite `usuarios-registrados` con Long autonumérico: la conversión de la copia sandbox de `Lanzadera_Datos.accdb` la hace el propietario (la sesión no puede cambiar el diseño de bases). Propuesta: ejecutar `Deploy-2026-023-Backend.ps1` contra esa copia, que además ensaya el script real. | mensaje de la sesión Expedientes (correlación a92a70a9…) |
| 2026-12-14 | Ensayo de `Deploy-2026-023-Backend.ps1 -Backend` sobre la copia sandbox que usan los tests de Expedientes. #24: 10 tablas ya en cuarentena. #66a: el campo ya es Long (la revisión previa en solo lectura lo vio Integer; origen sin verificar). #66b falla en el simulacro de la herramienta común con «código 2». Resumen: 11 ya hechos, 1 error; `-Aplicar` se rechaza sin cambiar nada. **El despliegue de #66 en PRUEBAS queda en espera** hasta el diagnóstico de Lanzadera. | salida del propietario, 2026-12-14 17:12 |
| 2026-12-14 | Diagnóstico de Lanzadera: el código 2 se debe a ejecutar en PowerShell 7. El simulacro con `powershell.exe` 5.1 de 64 bits sobre la misma copia da EXIT=0 (192 filas, máximo 218, 2 relaciones, 0 nulos, 0 duplicados). No es un defecto del script; en PRUEBAS el encadenado #66a→#66b ya simulaba sin errores. Decisión de saneamiento: comprobar la edición al arrancar queda para un ciclo posterior, para no mover el SHA certificado `1349ecd`. Se relanza el ensayo con `powershell.exe`. | mensaje de la sesión Lanzadera (correlación 0cdfe673…) |
| 2026-12-14 | Lanzadera abre Lanzadera#77 (los scripts de despliegue comprobarán Windows PowerShell 5.1 de 64 bits al arrancar), para un ciclo posterior; `1349ecd` no se toca. | mensaje de la sesión Lanzadera (correlación 2b2f9bf1…) |
| 2026-12-14 | Expedientes informa de 51/51 en `usuarios-registrados` contra el sandbox (run `dysflow-df5079aa`). **No se acepta para la D1**: el campo es Long pero no autonumérico (lectura DAO de Lanzadera; el ensayo no aplicó nada y no hay `.bak`). Se repetirá tras el ensayo con `powershell.exe`, comprobando el autonumérico con DAO (`dbAutoIncrField`) o con un alta sin Id. | mensajes de las sesiones Expedientes y Lanzadera |
| 2026-12-14 | Ensayo relanzado por el propietario con `powershell.exe` sobre la copia sandbox: conversión hecha a las 17:49 (192 filas, máximo 218, 2 relaciones, IDs conservados, comprobación posterior OK) y copia de seguridad previa junto al fichero. Lectura DAO de Lanzadera: Long y autonumérico, índice único `Id` y PK `CorreoUsuario`. **El script 2026-023 funciona de punta a punta sobre una copia.** Falta la salida literal de la segunda pasada («NADA QUE HACER»), sin verificar. Expedientes repite su suite contra esta copia. | mensaje de la sesión Lanzadera (correlación f8842a9c…), log de la herramienta |
| 2026-12-14 | Ejecución (a) válida: `usuarios-registrados` 51/51 con Long autonumérico (run `dysflow-cb928ef4`; DAO: Type 4, Attributes 17, dbAutoIncrField). **D1 ampliada emitida: CERTIFICADA** sobre `9607760`. Se autoriza el paso 2 (front de Expedientes en PRUEBAS) y se pregunta a Lanzadera cómo garantizar en producción que no queda ningún front antiguo de Expedientes en uso antes de convertir. Copia sandbox pendiente de restaurar desde `Lanzadera_Datos.bak-20261214-174943.accdb`. | Expedientes#368, issuecomment-7707132616 |
| 2026-12-14 | Lanzadera describe el control de versión del front: solo actúa al abrir desde la Lanzadera, a partir de `VersionAplicacion` del `.ini`; no hay registro central y `TbAplicacionesAperturas` no se escribe desde 2026-014. Se pide a Expedientes que confirme si su front rechaza la apertura directa y que suba `VersionAplicacion` al publicar. | mensaje de la sesión Lanzadera (correlación 3c19a928…) |
| 2026-12-14 | Copia sandbox restaurada por saneamiento desde `Lanzadera_Datos.bak-20261214-174943.accdb` (SHA-256 idéntico). La convertida se conserva como `Lanzadera_Datos.convertida-20261214.accdb`. Nota: la copia de seguridad recoge el estado previo al script, que ya tenía el campo en Long por un cambio manual, así que el sandbox queda en Long sin autonumérico, no en el Integer original. | saneamiento |
| 2026-12-14 | Expedientes: el front no rechaza la apertura directa; sin rc2. `VersionAplicacion=2026-012` subida en el `.ini` de la rc (PR #372, rc en `d2fd561`; el binario sigue siendo el certificado, SHA-256 `cbd0b659…b174`, así que la D1 ampliada sigue valiendo). El propietario publica en PRUEBAS el front y el `.ini` del servidor y hace un alta de prueba. Riesgo residual aceptado: un front 2026-011 abierto directamente por un administrador podría chocar por concurrencia hasta que todos tengan 2026-012, igual que hoy; en PG identity (fase 4) ya no debería estar en uso. | mensaje de la sesión Expedientes (correlación aeaa173d…) |
| 2026-12-14 | **El propietario aplica `Deploy-2026-023-Backend.ps1 -Entorno PRODUCCION` (18:23-18:24), con nadie conectado y antes de los fronts.** Simulacro: 12 por cambiar, 0 errores. `-Aplicar`: copia de seguridad previa; #24, #66a y #66b hechos; 194 filas, máximo 220, 2 relaciones, IDs conservados; comprobación posterior OK; 12 cambiados, 0 errores. Segunda pasada: «NADA QUE HACER». | aviso del propietario transmitido por la sesión Expedientes (correlación 7c02ba3f…) |
| 2026-12-14 | Nuevo orden de saneamiento: 1) release 2026-012 de Expedientes y publicación en producción, con smoke B4 (Id > 220); 2) release 2026-023 de Lanzadera y publicación, con smoke B4; 3) PRUEBAS, con los fronts nuevos y después el script en tres pasadas. Hasta publicar, no dar altas de usuarios con los fronts antiguos: Jet acepta el Id explícito y sube la semilla, pero queda el riesgo de choque por concurrencia. Se pide a Lanzadera revisar si el front 2026-022 tiene otras rutas sensibles al tipo del ID. | saneamiento |
| 2026-12-14 | Expedientes publica la **release 2026-012**: tag sobre `main` `ca83fc1`, con el mismo binario certificado (SHA-256 `cbd0b659…b174`) y `VersionAplicacion=2026-012`. Pasos para el propietario: copiar el front y el `.ini` al servidor de producción, hacer un alta de prueba (`prueba368@…`) que debe recibir un Id mayor que 220 y borrar después ese usuario y su permiso. Pendiente de su resultado. | mensaje de la sesión Expedientes (correlación e68d4517…); release https://github.com/DysTelefonica/Expedientes/releases/tag/2026-012 |
| 2026-12-14 | Lanzadera publica la **release 2026-023**: tag sobre `main` = rc `0158a7c`, sin diferencias; tag de marcha atrás `prod-before-2026-023-2026-12-14` → `7485502`; front SHA-256 `41fc5f34…1696`. El propietario la publica en producción, según la sesión Lanzadera. Revisión del front 2026-022 con el ID en Long autonumérico: ninguna ruta falla. El ID se maneja como String, la única escritura es la del alta y Jet la acepta, así que solo queda el riesgo de concurrencia. Pruebas de humo en producción de los dos fronts: pendientes. | mensaje de la sesión Lanzadera (correlación 470f8fab…) |
| 2026-12-14 | El propietario confirma que el front de Expedientes 2026-012 está publicado en producción (`VersionAplicacion=2026-012`). **Los dos fronts tolerantes ya están en producción.** Pendiente: las dos pruebas de humo, con Id mayor que 220 y distinto en cada front y borrado del usuario de prueba; después, igualar PRUEBAS. | mensaje de la sesión Expedientes (correlación 0a1dbbeb…) |
| 2026-12-14 | El propietario confirma producción completa: backend convertido y fronts Expedientes 2026-012 y Lanzadera 2026-023 publicados. Expedientes da por terminada su parte. | propietario; mensaje de la sesión Expedientes (correlación 5e1077e3…) |
| 2026-12-14 | Prueba de humo de Expedientes en producción hecha, según el propietario. Id asignado: **sin verificar** (no se ha comunicado). Prueba de humo de Lanzadera: sin confirmar. Expedientes no tiene trabajo pendiente en #66. | mensaje de la sesión Expedientes (correlación 1c8712b6…) |
| 2026-12-14 | Prueba de humo de **Lanzadera** en producción: un alta por `Usuario.Registrar` recibe **ID 222**, siendo 220 el máximo tras la conversión (el 221 sería, previsiblemente, la prueba de Expedientes; sin verificar). Borrado verificado: 0 filas en las cuatro tablas. **Hallazgo a investigar:** la lectura del usuario de prueba mostró `FechaAlta` vacía, aunque `Usuario.Registrar` pasa `Now()` a `AltaConID`. Se autoriza a Lanzadera una consulta de solo lectura sobre las últimas altas y, si se confirma, issue y corrección en un ciclo propio. | mensaje de la sesión Lanzadera (correlación a3d10c3a…) |
