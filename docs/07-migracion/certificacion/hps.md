# HPS · certificación y relevo

> **Estado al 2026-12-14:** certificada · D1 v5 sobre `c6928b9` en la rc 2026-006.rc1; la release 2026-006 no se ha publicado y su despliegue exige antes aplicar el esquema de subcontratas a `HPST.accdb`.

Fuente de cada dato entre paréntesis. Lo que no se ha podido comprobar figura como **sin verificar**.

## Versiones

| Entorno | Versión (tag) | Commit | Desde | Fuente |
|---|---|---|---|---|
| Producción | 2026-005 (última publicada); que sea la que corre en producción: **sin verificar** | `4761aef` (tag, según la ficha de fase 0) | 2026-10-26 | [Release 2026-005](https://github.com/DysTelefonica/HPS/releases/tag/2026-005); `fase-0/hps.md` («Base de análisis») |
| PRUEBAS | **sin verificar** | — | — | Ninguna fuente consultada lo recoge |
| Ciclo en curso | 2026-006.rc1 (rama; sin tag) | `c6928b9` es la referencia certificada (HPS#91) | — | [HPS#86, comentario 7527753699](https://github.com/DysTelefonica/HPS/issues/86#issuecomment-7527753699) |

## Certificación (D1)

| Campo | Valor |
|---|---|
| Issue de la D1 | HPS#78 (abierta); contrato #81 (cerrada); umbrella #86 (cerrada 2026-12-08); recertificación #99 (abierta) |
| Criterios | v5; el 2026-12-10 pasaron a v6 y la aplicación «sigue certificada» ([HPS#78, comentario 7587976076](https://github.com/DysTelefonica/HPS/issues/78#issuecomment-7587976076)) |
| Referencia certificada | `c6928b9` (PR #91, en 2026-006.rc1) |
| Resultado PostgreSQL | 332/332 |
| Resultado Access | `Test_D1v5*_Access` 10/10 sobre un backend temporal |
| Matriz | **Sin verificar**: no se ha localizado el comentario de la matriz de HPS |
| Veredicto | Certificada, criterios v5, sin «salvo correo»; informe en [HPS#78, comentario 7527742803](https://github.com/DysTelefonica/HPS/issues/78#issuecomment-7527742803); ratificada el 2026-12-09 ([comentario 7549120344](https://github.com/DysTelefonica/HPS/issues/78#issuecomment-7549120344)) |

**Qué cubre:** el código de la rc contra `a2w_hps`; log por pid: solo `msysconf` (HPS#78, comentario 7549120344).
**Qué no cubre:** la pasada `dysflow-81704088` (288/332) contra la copia local de `HPST.accdb` no cuenta como evidencia: faltaba el esquema de subcontratas y 9 vínculos no eran alcanzables (misma fuente). Tampoco las comprobaciones añadidas el 2026-12-10 (umbrella #99).

## Backends

| Backend (nombre lógico) | Rol | Vínculos relevantes | Estado del saneamiento |
|---|---|---|---|
| `HPST.accdb` | Propio; lo comparte Solicitudes HPS | El front vincula 5 tablas: 2 a `Expedientes_datos.accdb` y 3 a `HPST.accdb` (HPS#54 las retira); `HPST.accdb` vincula 4 tablas de `Expedientes_datos.accdb`, 2 de `Solicitudes_HPS_datos.accdb`, 2 de `Lanzadera_Datos.accdb` y 1 de `Correos_datos.accdb` (`fase-0/hps.md:29,104`) | Producción todavía sin el esquema de subcontratas (índices `PK_`/`UX_`/`FK_`, `Required`, PK de `TbHPSSubcontratas`) según HPS#78, comentario 7549120344 |

## Pendiente de saneamiento

| Elemento | Issue | Estado | ¿Bloquea el despliegue del front? | Quién lo aplica |
|---|---|---|---|---|
| Esquema de subcontratas en producción | HPS#98 | Cerrada 2026-12-11 (PR #101, `78eefc1`) | **Sí**: debe ir antes de distribuir el front | Propietario, con `Deploy-HpsProduccion.ps1` |
| Cachés del front, `TbUsuariosEntidades`, `Max + 1`, vínculos y credenciales | HPS#31, #33, #53, #54, #55 | Abiertas (gh) | Sin verificar | Sesión de la aplicación |
| Vínculos de HPST, ramas muertas, referencias y cuarentenas | HPS#56-#62 | Abiertas (gh) | Sin verificar | Sesión de la aplicación |
| `IDCorreo` tolerante | HPS#52 | Abierta (gh) | Sin verificar; el backend #1741 espera a los once fronts | Sesión de la aplicación |
| Recertificación de las comprobaciones añadidas | HPS#99 | Abierta | No | Sesión de saneamiento |

## Scripts

| Script | Fichero sobre el que actúa | Orden | PRUEBAS | Producción | Evidencia |
|---|---|---|---|---|---|
| `db/deploy/Deploy-HpsProduccion.ps1` (PS 5.1, idempotente; sustituyó al `.bas` pedido en HPS#98) | `HPST.accdb` | Antes de distribuir el front 2026-006 | **sin verificar** | **No ejecutado**; la release 2026-006 no está publicada (gh) | [HPS#98, comentario 7617629065](https://github.com/DysTelefonica/HPS/issues/98#issuecomment-7617629065); HPS#78, comentario 7549120344 |

Las notas de la release deben llevar los comandos literales, la comprobación y la reversión (regla (c), `hallazgos-saneamiento.md:527`); si ya las llevan: **sin verificar**.

## Dependencias con otras aplicaciones

- **Solicitudes HPS:** comparten cuatro tablas de `HPST.accdb`; van en la misma tanda (`fase-1/plan-aplicacion.md:101`).
- **Expedientes:** HPS vincula tablas de `Expedientes_datos.accdb`; el vínculo `TbExpedientes1` ya no existe allí (Expedientes#286, comentario 7614017358).
- **Lanzadera:** `HPST.accdb` vincula `TbUsuariosAplicaciones` y `TbUsuariosAplicacionesPermisos`; HPS solo lee (cuerpo de Lanzadera#66).
- **Cola de correo (#1741):** el backend va tras los once fronts tolerantes (`fase-1/plan-aplicacion.md:78-84`).

## Relevo

**Para la sesión de la aplicación:**
1. Publicar la release 2026-006 con `Deploy-HpsProduccion.ps1` como paso previo al front, con simulacro, copia verificada, comprobación y reversión en las notas.
2. Probar el script contra una copia que lleve los vínculos de `HPST.accdb` alcanzables.
3. Atender HPS#99 y los refactors abiertos en ciclos posteriores.

**Para el propietario:**
1. Con el front aún sin distribuir: copia de `HPST.accdb`, simulacro, ejecución real y segunda pasada «NADA QUE HACER» de `Deploy-HpsProduccion.ps1`; después, distribuir 2026-006.
2. Tras la ejecución, llevar el backend a la carpeta local para cerrar el círculo (`hallazgos-saneamiento.md:530`).

**No hacer todavía:**
- No distribuir el front 2026-006 sin haber aplicado el esquema de subcontratas.
- No dar por buena la pasada 288/332 de la copia local.
- No aplicar el backend de `IDCorreo` (#1741) hasta tener los once fronts tolerantes.

## Registro

| Fecha | Hecho | Fuente |
|---|---|---|
| 2026-12-08 | D1 v5 certificada, 332/332 sobre `c6928b9` | HPS#86, comentario 7527753699 |
| 2026-12-09 | Ratificación; condición de la release (esquema de subcontratas) | HPS#78, comentario 7549120344 |
| 2026-12-10 | Criterios v6; sigue certificada | HPS#78, comentario 7587976076 |
| 2026-12-11 | `Deploy-HpsProduccion.ps1` entregado (PR #101) | HPS#98, comentario 7617629065 |
| 2026-12-16 | `gelCadenaContratistas` deja de leer `TbExpedientesConEntidades` (#108, PR #110). Es el requisito para que Expedientes deje de mantener esa caché (Expedientes#373). Sin release publicada todavía. | HPS PR #110 |
| 2026-12-17 | Producción en 2026-006 (publicada el 2026-12-14). Incidente: «El expediente ha de tener al menos un contratista» al grabar usuarios, porque faltaba el vínculo `TbExpedientesSuministradores` en el `HPST.accdb` de producción tras pasar a un solo `getdb()`. El propietario lo vinculó; #107 (PR #109) propaga el error real. Hallazgo de flota H34. La 2026-006 no lleva #108 (PR #110 está solo en 2026-007.rc1), así que en producción HPS sigue leyendo `TbExpedientesConEntidades`. | Resumen de la sesión de HPS; HPS#107 |
| 2026-12-17 | **Veredicto D1 v6: certificada** sobre `58a77ff0` (`2026-007.rc1`; incremental `dcee745a`). PG 362/362 contra `a2w_hps` con identidad en 6 tablas (HR-12, HPS#53): `tbusuarios` (contador por encima del máximo de usuarios e histórico), observaciones y anexos actuales e históricos, y anexos SICA; `tbusuarioshistoricos.id` sin identidad, a propósito. Log del servidor leído por PID: 0 errores reales (el 23505 `SICA9990` es el test de colisión), 0 rojos ocultos, sin Max+1, secuencias correctas y sin restos de fixtures. Script `Deploy-HpsProduccion.ps1 -Release 2026-007` (Pester 86/86), con renombrado reversible del vínculo `TbExpedientesConEntidades`. Aviso de datos: el usuario 538 tiene `f_concesion = 0201-09-05` en `tbhps`. | [HPS#99, comentario 7820864648](https://github.com/DysTelefonica/HPS/issues/99#issuecomment-7820864648) |
| 2026-12-18 | **HPS 2026-007 en producción.** UAT 11/11 en PRUEBAS. Release [2026-007](https://github.com/DysTelefonica/HPS/releases/tag/2026-007) (tag `2501c49`, PR #124); el delta desde `dcee745` solo toca documentación (D1 definitiva sobre el tag). El propietario ejecutó `Deploy-HpsProduccion.ps1 -Release 2026-007` en PRUEBAS y en producción. Cierre del círculo: copia de producción en `C:\00repos\datos\HPST.accdb`; simulacro «nada que hacer» (6 tablas autonuméricas, contador de `TbUsuarios` 921 por encima del máximo de ambas tablas, vínculo `zzBAJA_TbExpedientesConEntidades`); 11 vínculos revinculados al entorno local con 0 errores. Desbloquea Expedientes#373. | [HPS#99](https://github.com/DysTelefonica/HPS/issues/99); sesión de HPS |
