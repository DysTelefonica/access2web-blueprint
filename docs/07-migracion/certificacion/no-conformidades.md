# No Conformidades · certificación y relevo

> **Estado al 2026-12-14:** certificada (D1 definitiva, criterios v5, release 2026-011) · en producción desde el 2026-12-09; la recertificación con criterios v6 está abierta en [No_conformidades#257](https://github.com/DysTelefonica/No_conformidades/issues/257).

Fuente de cada dato entre paréntesis. Lo que no se ha podido comprobar figura como **sin verificar**.

## Versiones

| Entorno | Versión (tag) | Commit | Desde | Fuente |
|---|---|---|---|---|
| Producción | `2026-011` | `e178571e1776ec9b42d112974e729148312798d0` (veredicto); las notas indican `7dd7e41` más las notas de la release | 2026-12-09 («front puesto en producción el 2026-12-09») | [release 2026-011](https://github.com/DysTelefonica/No_conformidades/releases/tag/2026-011); [veredicto](https://github.com/DysTelefonica/No_conformidades/issues/223#issuecomment-7563756858) |
| PRUEBAS | **sin verificar** (las notas dicen que la cuarentena de 2026-010 «ya está aplicada en los tres entornos», sin citar versión) | sin verificar | sin verificar | notas de la release 2026-011 |
| Ciclo en curso | ninguno de código; solo la recertificación #257 | — | — | [No_conformidades#257](https://github.com/DysTelefonica/No_conformidades/issues/257) |

Releases previas: `2026-010` (`fff60cc`, 2026-12-08) y `2026-009.1` (2026-11-30) (`gh release list -R DysTelefonica/No_conformidades`).

## Certificación (D1)

| Campo | Valor |
|---|---|
| Issue de la D1 | [No_conformidades#223](https://github.com/DysTelefonica/No_conformidades/issues/223) (cerrada); umbrella [#241](https://github.com/DysTelefonica/No_conformidades/issues/241) (cerrada); contrato [#232](https://github.com/DysTelefonica/No_conformidades/issues/232) (cerrada) |
| Criterios | v5; los criterios pasan a v6 el 2026-12-10 y la aplicación «sigue certificada» ([nota](https://github.com/DysTelefonica/No_conformidades/issues/223#issuecomment-7587972037)) |
| Referencia certificada | Tag `2026-011`, `e178571` (definitiva); antes, tag `2026-010`, `fff60cc` ([veredicto 2026-010](https://github.com/DysTelefonica/No_conformidades/issues/223#issuecomment-7514115137)); v5 original `ee1296f` ([#241](https://github.com/DysTelefonica/No_conformidades/issues/241#issuecomment-7480092222)) |
| Resultado PostgreSQL | Contrato v5 50/50 (en `.accdb` y PG, #232); delta de 2026-011: `seguimiento-249` 8/8, `seguimiento-248` 1/1, `Test_CertV5_B10_*` 3/3 |
| Resultado Access | Batería `.accdb` 440/440 sobre el front de `7dd7e41` ([release 2026-011](https://github.com/DysTelefonica/No_conformidades/releases/tag/2026-011)) |
| Matriz | [access2web-blueprint#2004](https://github.com/DysTelefonica/access2web-blueprint/pull/2004) (citada en [#241](https://github.com/DysTelefonica/No_conformidades/issues/241#issuecomment-7480092222)) |
| Veredicto | Certificada, definitiva, criterios v5, sobre 2026-011 ([comentario del 2026-12-09](https://github.com/DysTelefonica/No_conformidades/issues/223#issuecomment-7563756858)) |

**Qué cubre:** el contrato v5 y el delta de 2026-011 (comillas en literales B10, error de renombrado); log del servidor leído por pid con solo `msysconf` como `ERROR:`.
**Qué no cubre:** lo añadido por v6 y las concreciones del 2026-12-10, pendiente en [#257](https://github.com/DysTelefonica/No_conformidades/issues/257): H33 (clasificar el 3155 por SQLSTATE), lectura del log buscando rojos escondidos, B4 sobre secuencias (H27/H28) y compatibilidad con el servidor de aplicaciones (ADR D96, pendiente de definir). Tampoco `TbNCARAvisos.ID` (#233).

## Backends

| Backend (nombre lógico) | Rol | Vínculos relevantes | Estado del saneamiento |
|---|---|---|---|
| `NoConformidades_Datos.accdb` | Propio; 36 tablas locales y 11 vinculadas | 4 a `Expedientes_datos.accdb`, 4 a `Gestion_Riesgos_Datos.accdb`, 2 a `Lanzadera_Datos.accdb`, 1 a `Correos_datos.accdb` (`fase-0/no-conformidades.md:79`) | Cuarentena aplicada: 17 tablas del backend y `TbTipologiaAux` del front ([#197](https://github.com/DysTelefonica/No_conformidades/issues/197), [#198](https://github.com/DysTelefonica/No_conformidades/issues/198), cerradas; aplicada «en los tres entornos» según las notas de 2026-011) |
| `Gestion_Riesgos_Datos.accdb` | Ajeno; `TbRiesgosNC` la escribe esta aplicación | Escritura por vínculo (`fase-0/no-conformidades.md:62`) | Dueño por registrar ([#190](https://github.com/DysTelefonica/No_conformidades/issues/190), abierta); conversión coordinada en [GESTION_RIESGOS#373](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/373) |

## Pendiente de saneamiento

| Elemento | Issue | Estado | ¿Bloquea el despliegue del front? | Quién lo aplica |
|---|---|---|---|---|
| `TbNCARAvisos.ID` a autonumérico | [#233](https://github.com/DysTelefonica/No_conformidades/issues/233) | Abierta; el escritor de Automatización calcula `Max+1` | No consta; sin verificar | Coordinado con Automatización; script de la release |
| Dueño de `TbRiesgosNC` y `TbCorreosEnviados` | [#190](https://github.com/DysTelefonica/No_conformidades/issues/190) | Abierta | Sin verificar | Sesión de la aplicación y de Gestión de Riesgos |
| Anexos de auditoría, mayúsculas, `TbConfiguracionBackends` | [#191](https://github.com/DysTelefonica/No_conformidades/issues/191), [#195](https://github.com/DysTelefonica/No_conformidades/issues/195), [#196](https://github.com/DysTelefonica/No_conformidades/issues/196) | Abiertas (aplazadas a la refactorización final en la ficha, `fase-0/no-conformidades.md:141-142`) | No (`saneamiento-por-aplicacion.json`: «Nada de la certificación») | Sesión de la aplicación |
| Error 3059 en sesión larga | [#228](https://github.com/DysTelefonica/No_conformidades/issues/228) | Abierta (2026-12-01) | Sin verificar | Sesión de la aplicación |
| Contraseña VBA en claro en `backends.json` | [#183](https://github.com/DysTelefonica/No_conformidades/issues/183) | Abierta; la rotación sigue abierta (notas de 2026-011) | Sin verificar | Propietario |
| Recertificación v6 | [#257](https://github.com/DysTelefonica/No_conformidades/issues/257) | Abierta | No: la aplicación sigue certificada | Sesión de la aplicación + blueprint |

## Scripts

| Script | Fichero sobre el que actúa | Orden | PRUEBAS | Producción | Evidencia |
|---|---|---|---|---|---|
| Cuarentena de tablas (`modCuarentenaTablas`, de 2026-010) | `NoConformidades_Datos.accdb` y el front | Después de distribuir el front | Aplicada («tres entornos») | Aplicada («tres entornos»; la fecha concreta: **sin verificar**) | Notas de la release 2026-011; [veredicto 2026-010](https://github.com/DysTelefonica/No_conformidades/issues/223#issuecomment-7514115137) |
| Conversión de IDs a autonumérico (PS 5.1) | `NoConformidades_Datos.accdb` | En la recertificación o el siguiente ciclo (`hallazgos-saneamiento.md`, «Aplicaciones ya certificadas») | Sin verificar | Sin verificar | No consta script publicado |

## Dependencias con otras aplicaciones

- IDCorreo ([#1741](https://github.com/DysTelefonica/access2web-blueprint/issues/1741)): el front ya es tolerante ([No_conformidades#186](https://github.com/DysTelefonica/No_conformidades/issues/186), cerrada); falta el backend, al final (`fase-1/plan-aplicacion.md:78-84`).
- [Lanzadera#66](https://github.com/DysTelefonica/Lanzadera/issues/66): solo Lanzadera y Expedientes escriben `TbUsuariosAplicaciones`; esta aplicación solo la lee y no se ve bloqueada.
- D1 certifica el código contra el esquema PG `a2w_noconformidades`, no contra el fichero de producción; la estructura viaja en la release como script PS 5.1 del propietario (regla (c)).
- `TbRiesgosNC`: la escriben esta aplicación y Gestión de Riesgos ([GESTION_RIESGOS#373](https://github.com/DysTelefonica/GESTION_RIESGOS/issues/373)).

## Relevo

**Para la sesión de la aplicación:**
1. Atender [#257](https://github.com/DysTelefonica/No_conformidades/issues/257): tests de H33 (clave duplicada y clave ajena) y envío de run id, pid y ventana UTC para la lectura del log por blueprint.
2. Resolver #233 junto a Automatización antes de convertir `TbNCARAvisos.ID`.
3. Apuntar el front de `main` a `NoConformidades-local` antes de pasar tests (condición del veredicto 2026-010).

**Para el propietario:**
1. Sin acción pendiente conocida para 2026-011. Rotar la contraseña VBA ([#183](https://github.com/DysTelefonica/No_conformidades/issues/183)) cuando se decida.

**No hacer todavía:**
- No convertir `TbRiesgosNC.ID` ni `TbNCARAvisos.ID` en producción sin coordinación.
- No tocar `Correos_datos.accdb` hasta [#1741](https://github.com/DysTelefonica/access2web-blueprint/issues/1741).
- No cambiar estructura en copias de prueba compartidas.

## Registro

| Fecha | Hecho | Fuente |
|---|---|---|
| 2026-12-07 | Certificada, criterios v5 (`ee1296f`) | [No_conformidades#241](https://github.com/DysTelefonica/No_conformidades/issues/241#issuecomment-7480092222) |
| 2026-12-08 | D1 definitiva sobre 2026-010 | [No_conformidades#223](https://github.com/DysTelefonica/No_conformidades/issues/223#issuecomment-7514115137) |
| 2026-12-09 | D1 definitiva sobre 2026-011; front en producción | [No_conformidades#223](https://github.com/DysTelefonica/No_conformidades/issues/223#issuecomment-7563756858) |
| 2026-12-10 | Criterios v6; se abre la recertificación #257 | [No_conformidades#223](https://github.com/DysTelefonica/No_conformidades/issues/223#issuecomment-7587972037) |
| 2026-12-14 | Primer corte de este fichero | `odd/tasks/certificacion-por-aplicacion.md` L1 |
