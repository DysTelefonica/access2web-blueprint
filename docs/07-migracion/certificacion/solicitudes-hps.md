# Solicitudes HPS · certificación y relevo

> **Estado al 2026-12-19:** certificada D1 v6 · el ciclo 2026-004 está certificado sobre `dd055d85`. Producción sigue en 2026-003 hasta que el propietario haga la UAT, publique la release y ejecute el script de backend.

Fuente de cada dato entre paréntesis. Lo que no se ha podido comprobar figura como **sin verificar**.

## Versiones

| Entorno | Versión (tag) | Commit | Desde | Fuente |
|---|---|---|---|---|
| Producción | 2026-003 | `c8c61308` | 2026-12-14 | Sesión HPS_SOLICITUDES, 2026-12-14; [release 2026-003](https://github.com/DysTelefonica/HPS_SOLICITUDES/releases/tag/2026-003) (publicada 08:37 UTC) |
| PRUEBAS | **sin verificar** | — | — | Ninguna fuente consultada lo recoge |
| Ciclo en curso | 2026-004 (rc, sin publicar) | `dd055d85` | — | Rama `feat/2026-004-script-backend`; veredicto en HPS_SOLICITUDES#116 |

Versión anterior publicada: `v2026-002` (2026-11-28, gh release list). UAT del ciclo 2026-003 aceptada el 2026-12-14 ([HPS_SOLICITUDES#96, comentario 7692549990](https://github.com/DysTelefonica/HPS_SOLICITUDES/issues/96#issuecomment-7692549990)).

## Certificación (D1)

| Campo | Valor |
|---|---|
| Issue de la D1 | HPS_SOLICITUDES#116 ([veredicto](https://github.com/DysTelefonica/HPS_SOLICITUDES/issues/116#issuecomment-7867386146)) |
| Criterios | v6 |
| Referencia certificada | `dd055d85c1f32128e630cf9d08bb0e6e0bc04055` (binario `Solicitudes_HPS.accdb`, sha256 `7e4d96983a61e1d0a935c15e3b6da5ce70c65e8da77cc1e708e94c72f0db7f6b`) |
| Resultado PostgreSQL | 217/217 (`dysflow-ff2bb328`, runner 47724, 2026-12-19 12:24:47–12:47:55 UTC) |
| Resultado Access | 220/220 (`dysflow-0af74db7`, runner 44540, 2026-12-19 11:56:39–12:23:06 UTC) |
| Matriz | [access2web-blueprint#1856, comentario 7867386971](https://github.com/DysTelefonica/access2web-blueprint/issues/1856#issuecomment-7867386971) |
| Veredicto | Certificada sin reservas, 2026-12-19. La conversión de la cola de correo es un asunto de toda la flota (#1741) y se acepta como tolerancia |

**Qué cubre:**
- Las comprobaciones v6, incluidas las de la umbrella #116.
- **B4** sobre las seis tablas convertidas: todas las altas de producción toman el ID de `nextval`, sin ningún `MAX`.
- **H33:** las claves duplicadas y ajenas se clasifican por SQLSTATE.
- **El log por pid** solo muestra `msysconf` y los errores que las pruebas provocan a propósito (23503 y 23505).
- **#99:** ningún `DIAGNOSTICO_3059` real en las dos mitades.
- **El módulo `modAltaConID`** es idéntico al de team-skills `main` `a90c84b`.

**Certificación anterior:** D1 v5 sobre `746b51c`, con 192/192 en PG y 195/195 en Access (HPS_SOLICITUDES#62 y #106, 2026-12-07).

## Backends

| Backend (nombre lógico) | Rol | Vínculos relevantes | Estado del saneamiento |
|---|---|---|---|
| `Solicitudes_HPS_datos.accdb` | Propio | 10 vínculos (HPS_SOLICITUDES#7). Las tablas de Lanzadera se leen por los vínculos del backend con `getdb()`; no hay `getdbLanzadera()` ni conexión directa a `Lanzadera_Datos` (sesión HPS_SOLICITUDES, 2026-12-14) | Con 2026-004:<ul><li>**Seis tablas pasan a autonumérico:** `TbSolicitudes`, `TbJustificaciones`, `TbLogsGeneral`, `TbResponsables`, `TbConfiguracion` y `TbUltimoCambio`.</li><li>**Pasan a la cuarentena `zzBAJA_`** tres tablas locales («Copia de TbExpedientes», `TbLogs` y `TbHPSGrado`) y cinco vínculos (`TbExpedientesLugaresEjecucion`, `TbHPSEquivalencia`, `TbHPS`, `TbHPSGrado1` y `TbUsuariosEntidades`).</li><li>**Se añade `TbConfiguracion.CorreoAdministrador`** (Texto, 255). El script se niega a aplicar si el campo quedaría vacío.</li><li>**No se convierten** `TbSolicitudesFechas`, que es 1:1 con su clave ajena, ni `TbCorreosEnviados`, que va con #1741.</li></ul> |
| `HPST.accdb` | Compartido con HPS. Esta aplicación escribe `TbUsuarios`, `TbUsuariosHistoricos` y `TbMotivoHPS` | HPS_SOLICITUDES#5 (cerrada: tablas con dos escritores, HPS y Solicitudes) | `TbUsuarios.ID` ya es autonumérico desde HPS 2026-007. La siembra cubre el máximo de las dos tablas de usuarios. Con 2026-004 deja de leerse `TbUsuariosEntidades`, que queda en cuarentena |

## Pendiente de saneamiento

| Elemento | Issue | Estado | ¿Bloquea el despliegue del front? | Quién lo aplica |
|---|---|---|---|---|
| Vínculos que ninguna aplicación usa | HPS_SOLICITUDES#11 | Abierta (gh); limpieza opcional | No | Sesión de la aplicación (script PS 5.1) |
| Cuarentena de 2 tablas huérfanas | HPS_SOLICITUDES#16 | Abierta (gh); limpieza opcional | No | Sesión de la aplicación (script PS 5.1) |
| Vínculos que el front usa por código | HPS_SOLICITUDES#8 | Abierta en gh; verificada en la copia de producción | No | — |
| Conversión de la cola de correo (`TbCorreosEnviados.IDCorreo`) | access2web-blueprint#1741 | Asunto de toda la flota; el front es tolerante a las dos formas (probado en la D1 de 2026-004) | No | Blueprint (#1741) |
| Envío de correo bloqueado por la cola común | HPS_SOLICITUDES#10 | Fuera del ciclo: depende de #1741 | No | Sesión de la aplicación |

## Scripts

| Script | Fichero sobre el que actúa | Orden | PRUEBAS | Producción | Evidencia |
|---|---|---|---|---|---|
| `db/deploy/Deploy-SolicitudesProduccion.ps1` (repositorio HPS_SOLICITUDES) | `Solicitudes_HPS_datos.accdb` | Copia → identidades → cuarentena → `CorreoAdministrador` → segunda pasada «nada que hacer» | Aplicado en el sandbox, con la segunda pasada «nada que hacer» | Pendiente: lo ejecuta el propietario con `-CorreoAdministrador` | Pester 18/18 en PS 5.1. El simulacro sobre la copia de producción del 14-12 da 15 cambios. H34 está comprobado sobre la forma de producción con una copia temporal revinculada: 0 bloqueos (sesión HPS_SOLICITUDES, 2026-12-18) |
| Opcional, por escribir (#11 y #16) | `Solicitudes_HPS_datos.accdb` | Copia → #11 → #16 → segunda pasada «NADA QUE HACER» | No existe | No existe | Sesión HPS_SOLICITUDES, 2026-12-14; regla (c), `hallazgos-saneamiento.md:527` |

## Dependencias con otras aplicaciones

- **Lanzadera#66 no afecta:** en la tag 2026-003 no hay escrituras en `TbUsuariosAplicaciones` ni en `TbUsuariosAplicacionesPermisos`; solo lecturas en `constructor.bas:94-188`, `Mod_DatosUAT.bas:124-126` y `TestHelper.bas:265` (sesión HPS_SOLICITUDES, 2026-12-14).
- **HPS:** comparte tablas de `HPST.accdb`, y HPS 2026-007 ya está en producción con `TbUsuarios` autonumérico. Cuando 2026-004 esté en producción, HPS#33 podrá retirar `TbUsuariosEntidades`.
- **Cola de correo:** el backend #1741 se aplica después de los once fronts tolerantes; el de Solicitudes HPS ya lo es (HPS_SOLICITUDES#2, probado en las dos formas en la D1 de 2026-004).
- **team-skills:** el contrato H22 del módulo común de altas (un Sí/No vacío contra PostgreSQL) está abierto en team-skills#2118. No es una reserva para esta aplicación: ningún llamador puede mandar Empty.

## Relevo

**Para el propietario:**
1. Fusionar la PR de 2026-004 a `main`.
2. Hacer la UAT, que incluye:
   - el arranque del Runtime de 64 bits sobre la imagen Citrix con Office instalado;
   - la prueba con dos sesiones a la vez (carpetas temporales por sesión, #49).
3. Publicar la release.
4. Ejecutar `Deploy-SolicitudesProduccion.ps1` en producción con `-CorreoAdministrador`. Antes, el simulacro; después, la segunda pasada «nada que hacer».
5. Cambiar las contraseñas que estaban en claro en `config_produccion.ini`, que el código ya no lee.

**Para SANEAMIENTO, después del paso a producción:** comprobar la copia local con el script de producción y revincularla (`Revincular-Local.ps1`).

**No hacer todavía:**
- No ejecutar #11 y #16 sin la decisión del propietario.
- No convertir `TbCorreosEnviados` fuera de #1741.

## Registro

| Fecha | Hecho | Fuente |
|---|---|---|
| 2026-12-07 | D1 v5 certificada sobre `746b51c` | HPS_SOLICITUDES#106, comentario 7485431321 |
| 2026-12-10 | Criterios v6; sigue certificada; abre #116 | HPS_SOLICITUDES#62, comentario 7587976887 |
| 2026-12-14 | UAT aceptada; 2026-003 publicada y en producción, sin script de backend | HPS_SOLICITUDES#96, comentario 7692549990; sesión HPS_SOLICITUDES |
| 2026-12-19 | D1 v6 de 2026-004 certificada, 437/437, sobre `dd055d85`. Decisiones registradas en el veredicto:<ul><li>**Excel:** la referencia se mantiene por decisión del propietario, porque Citrix tendrá Microsoft 365. Riesgo aceptado: sin Excel, el proyecto no arranca. El test comprueba que no hay ningún tipo de Excel con enlace temprano.</li><li>**AltaYesNoEmpty:** el comportamiento queda fijado por motor; el contrato de flota está en team-skills#2118.</li><li>**#99:** cerrada con evidencia.</li><li>**FormWeb:** se sustituye por el navegador del sistema.</li><li>**Ficheros temporales:** carpetas por sesión (#49).</li><li>**Correo:** el envío SMTP directo se sustituye por la cola.</li><li>**`config_produccion.ini`:** el código ya no lee sus contraseñas.</li></ul> | [HPS_SOLICITUDES#116, comentario 7867386146](https://github.com/DysTelefonica/HPS_SOLICITUDES/issues/116#issuecomment-7867386146) |
