---
name: a2w-catalogo-funcionalidades
description: 'Trigger: catálogo de funcionalidades, inventario de funciones, inventariar formularios, qué se queda y qué se depreca, respuestas de los usuarios, descargar mis respuestas, versión técnica, versión para usuarios, trazabilidad legacy a web, ficha de especificación, capacidad web, requisitos y escenarios, pantallas de una capacidad, identificadores EXP-nnn, catalogo_funcionalidades. Procedimiento para inventariar las funciones de una aplicación Access, recoger la decisión de los usuarios y dejar cada capacidad que se queda lista para construirse en la web: especificación, datos, pantallas y trazabilidad. Skill propia de este repositorio; no se propaga a team-skills.'
license: Apache-2.0
metadata:
  author: ardelperal
  version: "1.0"
  last_verified: 2026-12-11
  language: es
---

# Catálogo de funcionalidades: de Access a la futura web

## §1 Activation

Cargue esta skill cuando vaya a inventariar las funciones de una aplicación Access, a generar o regenerar el catálogo para usuarios, a procesar las respuestas «Descargar mis respuestas», o a documentar una función que se queda para construirla en la web. Es propia de este repositorio.

Propósito, en tres capas (palabras del propietario, 2026-12-11):

| Capa | Estado | Alcance de esta skill |
| --- | --- | --- |
| 1. **Datos** | Ya definidos por la fase de saneamiento: el PostgreSQL certificado (`a2w_<app>`, esquemas `<app>_legacy`). | Nunca rediseña tablas: solo asocia los datos de cada función a ese esquema y señala los huecos. |
| 2. **Funcionalidad** | Solo lo que los usuarios mantienen en el HTML que se les entrega. | Esta skill: inventario, decisión, especificación y trazabilidad. |
| 3. **UI/UX y DX** | Última fase, pantalla a pantalla con los usuarios, sobre lo que se quede. | Fuera de alcance: otra skill y otro paso. Esta skill entrega la estructura de cada pantalla como encargo. |

Cargue antes `skills/coexistence-migration/SKILL.md` y la skill `codegraph-usage` (recorrido del código con menos tokens). Para el esquema y la recarga, `skills/a2w-saneamiento-certificacion/SKILL.md`.

## §2 Hard Rules

- **HR-1** No copie ni imprima ningún secreto (contraseñas, cadenas de conexión, tokens) hallado en el código; repórtelo como hallazgo a la sesión de la aplicación.
- **HR-2** No renumere nunca un identificador publicado `<PREFIJO>-NNN`: una función nueva recibe el siguiente número; una retirada permanece marcada como retirada.
- **HR-3** No inventaríe desde `main` ni desde una copia local: la fuente es una etiqueta de release y se registra con su commit.
- **HR-4** No omita formularios: recorra todos, incluidos subformularios, diálogos e inalcanzables, y marque la alcanzabilidad.
- **HR-5** No decida usted un desacuerdo, un «No lo sé» ni una función sin respuesta: los eleva al propietario con las respuestas literales.
- **HR-6** No escriba a mano en `openspec/specs/` ni cree cambios de OpenSpec: esta skill solo deja el material para cuando se abran.
- **HR-7** No rediseñe ni proponga tablas: un dato sin correspondencia en el esquema certificado se registra como hueco para el ciclo de saneamiento.
- **HR-8** No elija aspecto visual: la especificación de pantalla es de estructura (campos, acciones, estados, mensajes), nunca de diseño.
- **HR-9** No escriba scripts ni esquemas nuevos desde esta skill; lo que falte va a `references/pendientes.md`.
- **HR-10** No guarde datos personales de los usuarios más allá del nombre que ellos escribieron; ante la duda, pregunte al propietario antes de confirmarlos.
- **HR-11** Ejecute `gh` con el perfil del administrador de la sesión (`GH_TOKEN= GITHUB_TOKEN=`), trabaje en un worktree y fusione por `governed-merge.yml`.

## §3 Decision Gates

| Condition | Action |
| --- | --- |
| No hay etiqueta de release de la aplicación | Detenerse; pedir al propietario la etiqueta a inventariar. |
| El generador no produce la versión técnica | Es una tarea pendiente (`references/pendientes.md`); no la escriba a mano. |
| Un fichero de respuestas no casa con los campos de `catalogo.js` | No lo consolide; repórtelo con el nombre del fichero. |
| Una función tiene respuestas contradictorias | Estado «desacuerdo»; elévela al propietario. |
| Una función no tiene respuesta | Estado «sin respuesta»; no se especifica ni se depreca. |
| Una función se deprecia | Registrar quién, cuándo y fuente; no se especifica. |
| Un dato de una función no existe en `<app>_legacy` | Hueco registrado en la ficha; no se propone tabla. |
| La función exige un rol que Lanzadera no define | Pregunta abierta en la ficha para el propietario. |
| El código muestra un secreto | Apartarlo, no copiarlo, informar a la sesión de la aplicación. |

## §4 Execution Steps

### Fase 1. Inventario por aplicación

1. Fije la etiqueta y su commit; extraiga el código fuente exportado del front en una carpeta propia.
2. Con CodeGraph primero, y lecturas dirigidas como respaldo, recorra formulario a formulario. Por cada función anote los campos de `references/campos-inventario.md`.
3. Escriba `docs/07-migracion/catalogo/<app>.json` con la forma del inventario existente (`expedientes.json`).

### Fase 2. Versión para usuarios

1. `python scripts/catalogo_funcionalidades.py <app>` escribe `docs/07-migracion/catalogo/<app>-usuarios.html`; un test comprueba que el publicado coincide con el generado.
2. La versión técnica hoy solo existe como artefacto de diseño (`design/catalogo-funcionalidades-expedientes/01-version-tecnica.html`); queda pendiente de generador.

### Fase 3. Respuestas

1. Guarde cada fichero devuelto en `docs/07-migracion/catalogo/respuestas/<app>/`.
2. Valide los campos `app`, `usuario`, `fecha_descarga` y `respuestas[{id, decision, comentario}]` frente a `docs/07-migracion/catalogo/catalogo.js`.
3. Consolide por identificador: se queda, se depreca, desacuerdo o sin respuesta, con quién y sus comentarios. La consolidación no tiene script (pendiente).
4. Eleve al propietario los desacuerdos y los «No lo sé».

### Fase 4. Documentación para la web

Por cada función que se queda, con el formato de `references/ficha-capacidad.md`:

1. **Capacidades.** Agrupe las funciones en capacidades web (una capacidad = un futuro cambio de OpenSpec). Ordénelas por prioridad de usuario (cuántos la mantienen, frecuencia en los comentarios) y por dependencias entre capacidades.
2. **Especificación.** Requisitos y escenarios GIVEN/WHEN/THEN con la forma de `openspec/changes/expedientes-web-migration/specs/`, derivados del código: comportamiento actual, reglas de negocio, validaciones y mensajes exactos, casos límite y criterios de aceptación.
3. **Datos.** Tabla y columna legacy → tabla y columna de `<app>_legacy` (convención de `scripts/pg-ensayo/README.md`), lectura o escritura, y huecos.
4. **Roles** que la usan y referencias del código legacy (`ruta:línea`) para quien construya.
5. **Pantallas** de la capacidad, a nivel de estructura (`references/ficha-capacidad.md`), con sus preguntas de diseño abiertas.
6. **Matriz** `docs/07-migracion/catalogo/<app>/matriz.md` (`references/matriz-trazabilidad.md`), incluidas las funciones depreciadas con quién y cuándo.

Ubicación: una ficha por capacidad en `docs/07-migracion/catalogo/<app>/capacidades/<capacidad>.md`. Los usuarios elegirán el diseño de cada pantalla en un paso y una skill posteriores; la matriz reserva el campo para registrarlo.

## §5 Output Contract

| Key | Type | Description |
| --- | --- | --- |
| `app` | string | Aplicación tratada. |
| `phase` | `"inventario" \| "usuarios" \| "respuestas" \| "web"` | Fase ejecutada. |
| `source_tag` | string | Etiqueta y commit del código inventariado, o `none`. |
| `inventory_path` | string | Ruta del JSON del inventario, o `none`. |
| `functions_total` | number | Funciones del inventario. |
| `unreachable` | string[] | Identificadores sin alcanzabilidad desde la navegación, o vacío. |
| `secret_findings` | string[] | Hallazgos de secretos (sin valor) enviados a la sesión de la app, o vacío. |
| `answers` | object | Conteo por estado: queda, depreca, desacuerdo, sin_respuesta. |
| `escalated` | string[] | Identificadores elevados al propietario, o vacío. |
| `capabilities` | string[] | Capacidades con su orden de prioridad, o vacío. |
| `matrix_path` | string | Ruta de la matriz, o `none`. |
| `data_gaps` | string[] | Datos sin correspondencia en el esquema certificado, o vacío. |
| `open_design_questions` | string[] | Preguntas abiertas para la fase de UI/UX, o vacío. |
| `pending_tasks` | string[] | Tareas pendientes planteadas (`references/pendientes.md`), o vacío. |

## §6 Anti-patterns

| Symptom | Fix |
| --- | --- |
| Inventariar solo lo alcanzable desde el menú | Recorrer todos los formularios y marcar la alcanzabilidad. |
| Renumerar los EXP tras retirar una función | Mantener el id y marcarla retirada. |
| Escribir la versión técnica a mano | Plantear el generador como tarea pendiente. |
| Resolver un desacuerdo por mayoría | Elevarlo al propietario. |
| Proponer una tabla nueva para un dato sin sitio | Registrar el hueco para el saneamiento. |
| Describir colores o disposición visual en la ficha | Limitarse a estructura, campos, estados y mensajes. |
| Especificar una función depreciada «por si acaso» | Registrarla como depreciada y no migrarla. |
| Copiar la cadena de conexión que aparece en el código | Informar sin valor a la sesión de la aplicación. |

## §7 References

- `references/campos-inventario.md`, `references/ficha-capacidad.md`, `references/matriz-trazabilidad.md`, `references/pendientes.md`.
- `scripts/catalogo_funcionalidades.py`, `docs/07-migracion/catalogo/` (inventario, `catalogo.js`, ejemplo `expedientes.json`) y la sección «Catálogo de funcionalidades» de `DOCS.md`.
- `openspec/changes/expedientes-web-migration/` (forma de los requisitos), `docs/07-migracion/matriz-legacy-a-web.md`, `docs/07-migracion/epica-coexistencia-postgresql.md`.
- `scripts/pg-ensayo/README.md` y `docs/decisions/2026-11-05-d93-dos-esquemas-por-aplicacion.md` (esquemas `<app>_legacy`).
- `design/system.md`: sistema visual, que se aplica en la fase de UI/UX, no aquí.
