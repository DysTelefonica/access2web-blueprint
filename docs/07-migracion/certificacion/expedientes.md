# Expedientes · certificación y relevo

> **Estado al 2026-12-14 (noche):** certificada · producción 2026-012 (`ca83fc1`) con #368, cuya D1 ampliada está certificada sobre la columna convertida. **Parte de Expedientes en Lanzadera#66: HECHA.** Pendiente del propietario: prueba de humo en producción e igualar PRUEBAS.

Fuente de cada dato entre paréntesis. Lo que no se ha podido comprobar figura como **sin verificar**.

## Versiones

| Entorno | Versión (tag) | Commit | Desde | Fuente |
|---|---|---|---|---|
| Producción | 2026-011 | `b570d3a` | 2026-12-11 (paso de producción ejecutado por el propietario) | [Expedientes#341, comentario 7613554228](https://github.com/DysTelefonica/Expedientes/issues/341#issuecomment-7613554228); [Lanzadera#66, comentario 7691728517](https://github.com/DysTelefonica/Lanzadera/issues/66#issuecomment-7691728517) |
| PRUEBAS | **sin verificar** (versión del front y estado del backend) | — | — | Ninguna fuente consultada lo recoge |
| Producción (desde 2026-12-14) | 2026-012 | `ca83fc1` (binario SHA-256 `cbd0b659…b174`) | 2026-12-14 | https://github.com/DysTelefonica/Expedientes/releases/tag/2026-012 |

Release publicada: [2026-011](https://github.com/DysTelefonica/Expedientes/releases/tag/2026-011), 2026-12-11 07:22 UTC (gh release list).

## Certificación (D1)

| Campo | Valor |
|---|---|
| Issue de la D1 | Expedientes#341 (abierta); umbrella #351 (abierta); recertificación #361 (abierta); contrato #345 (abierta) |
| Criterios | v5 |
| Referencia certificada | `3b61715` (Expedientes#360), extendida a la rc `847a499` y, por delta, a la tag 2026-011 (`b570d3a`); binario compilado desde `e951034` |
| Resultado PostgreSQL | 416/416 tests de datos (sobre `3b61715`) |
| Resultado Access | 523/523 (sobre `3b61715`) |
| Matriz | Sin verificar: no se ha localizado el comentario de la matriz de Expedientes |
| Veredicto | Certificada; D1 definitiva sobre 2026-011 el 2026-12-11 ([comentario 7613554228](https://github.com/DysTelefonica/Expedientes/issues/341#issuecomment-7613554228)); previa del 2026-12-10 ([comentario 7579766698](https://github.com/DysTelefonica/Expedientes/issues/341#issuecomment-7579766698)) |

Las cifras 416/416 y 523/523 proceden de `saneamiento-por-aplicacion.json` (Expedientes, `certificacion.detalle`), no de los comentarios leídos.

**Qué cubre:** el delta `847a499..b570d3a` (20 commits): retira `modMigracion289` y `modSaneamientoVinculos` del front, `Expedientes.ini` pasa a 2026-011 y `modSaneamientoDDL.bas` es idéntico al certificado; no cambia el código de usuario (Expedientes#341, comentario 7613554228).
**Qué no cubre:** la columna `TbUsuariosAplicaciones.ID`, que era Integer, y su alta (`InsertarUsuario`, `src/modules/modUsuarioRegistradoHelper.bas:152-165`; Expedientes#368). La D1 de ese alta requiere ampliar la certificación sobre una rc nueva.

## Backends

| Backend (nombre lógico) | Rol | Vínculos relevantes | Estado del saneamiento |
|---|---|---|---|
| `Expedientes_datos.accdb` | Propio | 24 vínculos en la ficha de fase 0: AGEDYS (15), Riesgos (3), Lanzadera (2), HPST (2), Correos (1), No Conformidades (1) (`fase-0/expedientes.md:92`) | Producción transformada el 2026-12-11: 12 identificadores de catálogo autonumérico; `TbComunicados`, `TbResponsablesExpedientes` y `TbExpedientes1` retiradas; 109 TableDefs y 494 expedientes ([Expedientes#286](https://github.com/DysTelefonica/Expedientes/issues/286#issuecomment-7614017358)) |

## Pendiente de saneamiento

| Elemento | Issue | Estado | ¿Bloquea el despliegue del front? | Quién lo aplica |
|---|---|---|---|---|
| Alta de usuario registrado por `AltaConID` | Expedientes#368 | **Hecho**: rc `9607760`, D1 ampliada certificada, release 2026-012 en producción | — | Sesión de Expedientes |
| Cierre del círculo de 2026-011 (refrescar la referencia y recargar `a2w_expedientes`) | Expedientes#341 | **Sin verificar** si se hizo; el 2026-12-11 seguía pendiente | No | Sesión de saneamiento |
| Paso de 2026-011 como script PS 5.1 | Expedientes#351 | Se pidió una propuesta el 2026-12-10; respuesta **sin verificar** | No | Sesión de Expedientes |
| Claves primarias, integridad, cuarentenas | Expedientes#283, #290, #292, #293, #294 | Abiertas (gh) | Sin verificar | Sesión de Expedientes |
| `IDCorreo` tolerante | Expedientes#279 | Abierta (`avance.md`, bloque A) | Sin verificar | Sesión de Expedientes |

## Scripts

| Script | Fichero sobre el que actúa | Orden | PRUEBAS | Producción | Evidencia |
|---|---|---|---|---|---|
| `scripts/paso-produccion-2026-011.ps1` | `Expedientes_datos.accdb` | Con la release 2026-011 | **sin verificar** | Ejecutado 2026-12-11: simulacro sin errores, «HECHO», comprobación OK, segunda ejecución «nada que hacer»; copia `Expedientes_datos.bak-20261211-081109.accdb` | Expedientes#341, comentario 7613554228 |
| `scripts/paso-produccion-2026-013.ps1` (rama `2026-013.rc1`, validado en `e0f5af1`; `516cb0e` solo cambia un comentario) | `Expedientes_datos.accdb` | Con la release 2026-013, con Expedientes cerrado | No ejecutado | No ejecutado | Validado por saneamiento el 2026-12-17 en una copia temporal de la referencia: simulacro sin errores (paso 1: cuarentena de 23 objetos de #293/#294, sin `TbJefaturas`; paso 2: `TbExpedientesRespCalidad` 210 filas y `TbExpedientesRespSeguridad` 269, 0 huérfanos), «HECHO» con comprobación OK y segunda corrida «nada que hacer» |

## Dependencias con otras aplicaciones

- **Lanzadera:** `TbUsuariosAplicaciones` la escriben Lanzadera y Expedientes; Lanzadera#66 espera a #368 (cuerpo de Lanzadera#66).
- **Solicitudes HPS y HPS** leen `Expedientes_datos.accdb` por vínculos; el vínculo `TbExpedientes1` ya no existe en el backend de producción (Expedientes#286, comentario 7614017358).
- **AGEDYS:** `TbExpedientesAnualidades` única en `Expedientes_datos` (`plan-aplicacion.md:99`, DEC-21).

## Relevo

**Para la sesión de la aplicación:**
1. Implementar #368: `InsertarUsuario` por `modAltaConID.AltaConID`, tolerante a Integer y a autonumérico; tests B4 en `.accdb` y PostgreSQL; inventario de variables `As Integer` que deban ser `As Long` (Expedientes#368).
2. Abrir una rc nueva y pedir a la sesión de saneamiento la ampliación de la D1.
3. Responder a la petición de Expedientes#351 sobre el paso en PS 5.1.

**Para el propietario:**
1. Desplegar esa rc, certificada, en PRUEBAS y en producción; la fecha la decide el propietario (Lanzadera#66, comentario 7691728517). Sin script de backend en este paso.
2. Después, ejecutar `Deploy-2026-023-Backend.ps1` de Lanzadera (ver `lanzadera.md`).

**No hacer todavía:**
- No ejecutar `-Aplicar` de `Deploy-2026-023-Backend.ps1` mientras 2026-011 siga en producción.
- No convertir `TbUsuariosAplicaciones.ID` desde Expedientes: la conversión es coordinada y la lidera la sesión de saneamiento.
- No borrar las tablas `zzBAJA_` creadas por #289.

## Registro

| Fecha | Hecho | Fuente |
|---|---|---|
| 2026-11-27 | Release 2026-010: doce identificadores autonumérico en producción | `fase-1/plan-aplicacion.md:121-130` |
| 2026-12-10 | D1 v5 certificada sobre `3b61715` | Expedientes#341, comentario 7579766698 |
| 2026-12-11 | 2026-011 en producción; D1 definitiva | Expedientes#341, comentario 7613554228 |
| 2026-12-14 | #368 abierta y sin PR; sigue bloqueando Lanzadera#66 | gh; Lanzadera#66, comentario 7692469843 |
| 2026-12-14 | rc 2026-012.rc1 (`9607760`) con #368 entregada para la D1 ampliada; validación en curso (ver [coordinación](coordinacion-lanzadera-66.md)). | Expedientes#368, issuecomment-7702720753 |
| 2026-12-14 | **D1 ampliada CERTIFICADA** sobre la rc 2026-012.rc1 (`9607760`) para Lanzadera#66: usuarios registrados 51/51 con Integer y con Long autonumérico, 53/53 en PG con identity; suite completa 530/530. Autorizado el despliegue del front en PRUEBAS. | Expedientes#368, issuecomment-7707132616 |
| 2026-12-14 | Release 2026-012 publicada en GitHub (`ca83fc1`, binario certificado). Publicación en producción y prueba de humo pendientes del propietario. | https://github.com/DysTelefonica/Expedientes/releases/tag/2026-012 |
| 2026-12-14 | Front 2026-012 publicado en producción. Prueba de humo pendiente. | [coordinación Lanzadera#66](coordinacion-lanzadera-66.md) |
| 2026-12-14 | **Parte de Expedientes en Lanzadera#66: HECHA**: #368 implementada, D1 ampliada certificada (Integer 51/51, Long autonumérico 51/51, suite completa 530/530, PG 53/53), release 2026-012 en producción sobre el backend ya convertido. Pendiente del propietario: prueba de humo, publicar en PRUEBAS e igualar PRUEBAS con el script. La copia sandbox ya la restauró saneamiento. | mensaje de la sesión Expedientes (correlación 5e1077e3…) |
| 2026-12-14 | Front 2026-012 publicado en producción y PRUEBAS; Lanzadera#66 cerrada. Pendiente: evidencia de la prueba de humo en producción y cerrar Expedientes#368. | [coordinación Lanzadera#66](coordinacion-lanzadera-66.md) |
| 2026-12-14 | Prueba de humo en producción hecha por el propietario con el front 2026-012: correcta y usuario de prueba borrado (coherente con el hueco del ID 221). | confirmación del propietario |
| 2026-12-15 | Expedientes web (repositorio propio expedientes-web) pasa a su propio canal de trabajo. Contrato PostgreSQL en el repositorio (`docs/contrato-postgresql.md`): `expedientes_legacy` solo admite cambios aditivos, vigilados en CI; todo cambio en ese esquema se consulta antes a saneamiento. MVP de solo lectura publicado en el entorno de pruebas con búsqueda en árbol y cuestionario del catálogo de funciones (143 funciones reales de 185; una tramitadora lo está respondiendo). | expedientes-web PR #16, #22 y #23 |
| 2026-12-15 | Decisión del propietario: el MVP de Expedientes web puede escribir en tablas legacy de su base sintética (primero, colocar empresas en la pestaña Empresas). Las funciones compartidas con el legacy escriben exactamente lo que escribe el front de Access, con sus efectos en Expedientes. Los efectos sobre otras aplicaciones (`TbNoConformidades.JuridicaExp`, aviso a E2E) quedan pendientes de la convivencia. Contra datos reales hará falta certificar que el front de Access lee bien lo que escribe la web. | decisión del propietario; mensaje de saneamiento a la sesión expedientes-web |
| 2026-12-15 | Decisión de saneamiento sobre Expedientes web. Puede crear en su réplica `expedientes_legacy` las tablas que ya existen en el backend (`TbUltimoCambio`, `TbE2EEnlaces` y `TbE2ECola`), con la forma exacta del ensayo (`erd_to_ddl.py`). No cambia nada del legacy, solo completa la réplica. Eliminar se implementa con las comprobaciones propias de Expedientes. Las de otras aplicaciones (AGEDYS, Riesgos, HPS, No Conformidades) quedan detrás de un puerto, que en el MVP responde «sin dependencias», y su lectura real queda pendiente del diseño de la convivencia. La cola E2E no la procesa nadie en el MVP. | mensaje de saneamiento a la sesión expedientes-web |
| 2026-12-15 | Expedientes web completa su réplica: `tbultimocambio`, `tbe2eenlaces` y `tbe2ecola` en `expedientes_legacy`, con el DDL literal de `a2w_expedientes` (`pg_dump -s`). Un verificador independiente comprobó que columnas, secuencias, claves e índices son idénticos y que no cambia nada existente. Impacto en el legacy: ninguno. Estado del PR: MERGED (`49f5808`). | expedientes-web PR #31 |
| 2026-12-15 | Decisión de saneamiento sobre la identidad entre aplicaciones en Expedientes web. Para escribir `TbUltimoCambio` (por ID de la Lanzadera) y `TbConfMostrarEstado` (por `UsuarioRed`), la web mapea a cada persona con `expedientes.usuarios.id_lanzadera` y `usuario_red` (columnas nulas en el esquema propio de la web), expuestos por el puerto de identidad. En el MVP son sintéticos, en un rango reservado. Con la Lanzadera serán `TbUsuariosAplicaciones.ID` y `UsuarioRed`, que el contrato de identidad de la Lanzadera tendrá que ofrecer. En «Actuar como» se registra al sujeto. Si una persona no tiene mapeo, se omite el registro y queda una traza, como el legacy, que registra después del commit. También se autoriza `TbConfMostrarEstado` en la réplica, con el DDL literal de `a2w_expedientes`. | mensaje de saneamiento a la sesión expedientes-web |
| 2026-12-15 | Expedientes web alinea las claves ajenas de su réplica con `a2w_expedientes`: reemplaza 11 por las del ensayo (mismos nombres, `ON UPDATE CASCADE ON DELETE CASCADE`, incluida la cascada de `TbExpedientesJuridicas`, que el backend tiene: Attributes=4352) y quita las de hitos y modificados, que no existen en el backend. Desde ahora la referencia del contrato vigila también las claves ajenas. Impacto en el legacy: ninguno. Estado del PR: MERGED (`e15218c`). | expedientes-web PR #36 |
| 2026-12-15 | **La réplica de Expedientes web queda alineada con `a2w_expedientes`.** Comparación automática de sus 30 tablas propias contra el esquema completo del ensayo (`pg_dump -s`): 156 diferencias corregidas, 0 restantes (218 columnas, 41 restricciones, 144 índices y las secuencias). Solo se excluyen el orden de las columnas y las tablas que la réplica aún no crea. Lo confirmó un verificador independiente. Incluye índices únicos y `_ci` literales, `NOT NULL` del backend, la identidad quitada en 4 columnas que no son autonuméricas en la base real (la web asigna los ids como el legacy) y las columnas de caché E2E de `tbexpedientesconentidades`. `TbExpedientesHashE2E` no se crea: el legacy la eliminó en el Paso 5. Impacto en el legacy: ninguno. | expedientes-web PR #39 (`44c909a`) y #41 (`f0ceab2`) |
| 2026-12-15 | Expedientes web calca «Enlazar/Desvincular E2E»: enlaces, ordinal, caché de `TbExpedientesConEntidades` y criterio de búsqueda. La inserción en `TbE2ECola` queda detrás de un puerto que en el MVP no escribe, porque la web aún no tiene el exportador JSON canónico ni el hash FNV-1a32. **Requisito previo de la convivencia:** contra datos reales no se enlaza desde la web hasta que se porte el exportador (EXP-169, con `TbDatosEconomicosExpedientes` en la réplica). | expedientes-web issue #42; mensaje de saneamiento |
| 2026-12-16 | Expedientes web empieza el formulario completo del expediente (`Form_FormExpediente` y sus subformularios). Decisiones de saneamiento: `TbCambios` y `tbexpedientesanexos` se crean con el DDL literal del ensayo cuando hagan falta. Anexos van detrás de un puerto «almacén de anexos»: en el MVP, un volumen local; en la convivencia, el mismo recurso compartido que usa el Access, con el formato de datos del legacy y validación de los ficheros en el servidor. Las escrituras en otras aplicaciones (`TbNoConformidades.JuridicaExp`, `TbProyectos_Riesgos.CadenaNombreAutorizados`) van detrás del puerto «efectos en otras aplicaciones», cuyo adaptador real se diseña con saneamiento, No Conformidades y Riesgos (#45). El aviso a E2E (`HashActual`) se suma a #42. Los tres son **requisitos previos de la convivencia**. | expedientes-web issues #42 y #45; PR #44; mensaje de saneamiento |
| 2026-12-16 | Expedientes web porta `RegistrarExpEntidades` completo: todos los ámbitos; si falta la fila, la crea entera. Desde ahora usa los títulos reales de estado (`ColEstadosTitulo`, los que guarda `tbexpedientes.estado` en el ensayo) en lugar de identificadores inventados. Defectos del legacy corregidos en la web, mismo formato y para corregir en el legacy por otra vía: `cadenajps` incluía responsables que no eran jefes de proyecto. Dependencias e incoherencias anotadas: la fecha de `cadenahitos` depende de la configuración regional es-ES, y el catálogo `tbestados` no coincide con los textos de `tbexpedientes.estado`. Todo en `docs/defectos-legacy.md` del repositorio web. | expedientes-web PR #47 (`2d0c099`) y #48 (`4d41d6f`) |
| 2026-12-17 | **Varios responsables de calidad y de seguridad por expediente** (decisión del propietario, release 2026-013). Tablas nuevas `TbExpedientesRespCalidad` y `TbExpedientesRespSeguridad` (ID autonumérico, `IDExpediente`, `IDUsuario`, `EsPrincipal` Sí/No; índice único; borrado en cascada). `TbExpedientes.IDResponsableCalidad` e `IDResponsableSeguridad` se mantienen y guardan al principal; el primero es principal automáticamente, desde el segundo se elige y «Hacer principal» avisa y sustituye. La exportación E2E sigue igual detrás de un interruptor apagado. L.Ejecución sale solo de la pantalla. Las dos tablas ya están en `a2w_expedientes` (210 y 266 filas). Issues de adaptación con interruptor en cada consumidor: condor#135, GESTION_RIESGOS#406, No_conformidades#260, HPS#116, Automatizacion#107 y expedientes-web#71. | Mensajes de la sesión de Expedientes y de saneamiento |
| 2026-12-17 | `TbJefaturas` no se pone en cuarentena: tiene un uso previsto (jefaturas por tipo de expediente para E2E). Sale del paso 1 del script. | Expedientes#293 |
| 2026-12-18 | **Expedientes web, Fase 2 certificada** sobre `3e62e2c` (main de expedientes-web). Recorrido versionado de escrituras por la API contra `a2w_expedientes_webcert` (copia de `a2w_expedientes` con la marca `expedientes.base_comun`): 326/326 (alta AM, lote, basado e individual; registrar; entidades; suministradores; hitos; modificados; cambiar tipo; E2E; eliminar; secuencias; filas previas intactas). Log del servidor por sesión (`application_name` `expedientes-web-cert`): 0 errores, 0 esperas de bloqueo, 0 DDL sobre `*_legacy`; los 19 `INSERT` en `expedientes_legacy` dejan el ID a la identidad; los `SELECT max` son comprobaciones del recorrido. El recorrido destapó un rojo oculto, ya corregido: los responsables se guardaban con el ID interno de la web y no con `TbUsuariosAplicaciones.ID` (expedientes-web#86, PR #87). Regla: la web no ejecuta DDL en `*_legacy`; solo migra su esquema `expedientes` (rama de migraciones separada; la cadena de la réplica falla cerrada en la base común). Evidencia funcional en bases desechables: Vitest 1223/1223 y UAT 90/91 (AU02 intermitente). Pendiente para la convivencia: #42 (`TbE2ECola` y `HashActual`), dependencias externas al eliminar, #45 y #71. | Mensajes de la sesión de expedientes-web y de saneamiento |
