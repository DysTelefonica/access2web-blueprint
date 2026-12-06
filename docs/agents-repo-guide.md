---
description: access2web-blueprint — monorepo del blueprint de migración Access/VBA→web + MVP Lanzadera Python hexagonal.
globs: *
alwaysApply: true
---

[← Back to README](../README.md)

# access2web-blueprint — Agent Skills Index
> **Procedencia.** Este documento vivía en `AGENTS.md` y se retiró de ahí al
> adoptar el patrón de CI (HR-55: el `AGENTS.md` de un consumer es título +
> bloque propagado + una sola sección local). El contenido se conserva
> verbatim; su destino natural es este documento, no el `AGENTS.md`.

> **Índice de referencia del registro de skills.** Este documento es el índice de
> referencia del registro de skills del repositorio: las tablas de aquí son la
> puerta de entrada del contribuyente. El registro generado —
> `.atl/skill-registry.md`, refrescado con `gentle-ai skill-registry refresh` —
> es la fuente de verdad de descubrimiento (`AGENTS.md` §«Skill Registry
> Protocol»); este índice no lo sustituye, lo señala.

When working on this project, load the relevant skill(s) BEFORE writing any code or docs.

> **Las skills de este proyecto viven en [`skills/`](../skills/README.md), versionadas con el código.** Instálelas con `scripts/install-skills.sh` (o `.ps1` en Windows). Fuera de ahí sólo puede asumirse instalado `gentle-ai` y `engram`.
>
> La disciplina documental (tono, nombres, formato, plantillas, anti-patrones) vive en `skills/documentation-alan-style/`. Su contrato es la única referencia; `CONTRIBUTING.md` y los documentos de `docs/` la aplican.

El flujo operativo del repositorio vive en [`ci-pattern-flow.md`](ci-pattern-flow.md). Es un documento generado: no lo edite a mano; regenérelo con `ci-pattern adoption generate-doc`.

## How to Use

1. Revise la columna «Trigger» para localizar las skills aplicables a la tarea actual.
2. Cargue la skill leyendo el archivo `SKILL.md` en la ruta indicada (mediante la herramienta `read` o el symlink correspondiente).
3. Aplique todos los patrones y reglas de la skill cargada.
4. Cuando varias skills apliquen a la vez, pueden combinarse.

## Mandatory skills

These skills are **mandatory** — load them before any work in their scope:

| Skill | Mandatory for |
|---|---|
| **`branch-pr`** | **Any** commit, PR creation, or merge to `main`. Conventional commits, PR pequeño y reversible. En el merge, **sin** `--delete-branch`: la rama remota se conserva; lo que se limpia es el worktree local (`git worktree remove <path>`). Vive en `~/.config/opencode/skills/branch-pr/SKILL.md` (distribuida por `gentle-ai`). |
| **`worktree-reorg-per-project`** | **Any** worktree op en este repo: `git worktree add`, `git worktree move`, `git worktree remove`, `git worktree prune`, pre-PR cleanup, fresh project setup. El layout canónico es main en la raíz del proyecto + container hermano `<project>-worktrees\` con linked WTs adentro (v2.0). v1 está deprecated — si el proyecto está en v1, migrar a v2 antes de trabajar. Vive en `~/.config/opencode/skills/worktree-reorg-per-project/SKILL.md`. Author: ardelperal. |
| **`architecture-guardrails`** | **Any** cambio estructural en `app/`, `tests/` u `openspec/`; al proponer una decisión arquitectónica nueva (D-<n>); al llegar al repo por primera vez; al extender o contradecir una D-<n> existente. Operacionaliza el front-door a [`architecture.md`](architecture.md) como single source of truth. Skill hermana de `documentation-alan-style`: esa prescribe cómo se escribe, esta prescribe qué se debe saber antes de escribir. Vive en este repo: `skills/architecture-guardrails/SKILL.md`. Author: ardelperal. |
| **`a2w-issue-flow`** | **Any** issue de access2web: tomarla, abrir su PR, mergear, cadenas, `size:exception` y limpieza. Aplica la orden permanente de `AGENTS.md` (sin roles; el administrador que lleva la sesión, con su `gh`). Vive en este repo. |
| **`coexistence-migration`** | **Any** trabajo de migración o de modelo de datos, adaptadores de PostgreSQL o DDL, backends Access legacy, o al crear o triar issues de migración. Recoge la coexistencia progresiva (épica `docs/07-migracion/epica-coexistencia-postgresql.md`, #1545), la D92 (`docs/decisions/2026-11-04-d92-tablas-con-forma-legacy-compartidas.md`, #1547), el protocolo de huérfanas y la convención de etiquetas `estrategia:coexistencia`, `coexistencia:ajuste` y `coexistencia:obsoleta`. Vive en este repo: `skills/coexistence-migration/SKILL.md`. Author: ardelperal. |
| **`documentation-alan-style`** | **Any** redacción o revisión de `README.md`, `AGENTS.md`, `DOCS.md`, `CODEBASE-GUIDE.md`, `CONTRIBUTING.md`, `CHANGELOG.md`, `epic.md` o `walkthrough-*.json`. Plantillas en `references/templates/`. Vive en este repo: `skills/documentation-alan-style/SKILL.md`. |
| **`repository-delivery-governance`** | **Any** auditoría o cambio de CI/CD, política de issues o PRs, labels, branch protection, rulesets, permisos de merge, artefactos, despliegue o rollback. Vive en `~/.agents/skills/repository-delivery-governance/SKILL.md`, distribuida por `DysTelefonica/team-skills`. Si falta, deténgase y sincronice el catálogo antes de trabajar. La política específica de este repo prevalece sobre su baseline portable. |
| **`gentle-ai-ai-slop-discipline`** | **Any** implementación de PR (código, tests, docs). Carga la skill **antes** de escribir la primera línea y **antes** de pedir `size:exception` o merged. Las 4 preguntas self-check y las 3 firmas de AI-slop son el gate que el AI pasa sobre su propio diff antes de notificar al humano. Sin este gate, los AI-invented tests, los `object` types como placeholder, los duck-typed `hasattr` checks, y los comentarios que duplican la autoridad existente pasan como código permanente. Vive en `~/.agents/skills/gentle-ai-ai-slop-discipline/SKILL.md` (distribuida por `gentle-ai`). |

## Project-context skills

| Skill | Trigger | Path |
|---|---|---|
| `branch-pr` | Crear / abrir / preparar un PR. | `~/.config/opencode/skills/branch-pr/SKILL.md` (gentle-ai) |
| `work-unit-commits` | Partir un cambio en commits revisables; chained PRs; mantener tests+docs con código. | `~/.config/opencode/skills/work-unit-commits/SKILL.md` (gentle-ai) |
| `issue-creation` | Crear, redactar, triar o aprobar un issue del repo actual. | `~/.config/opencode/skills/issue-creation/SKILL.md` (gentle-ai) |
| `chained-pr` | PRs sobre 400 líneas, stacked PRs, review slices. | `~/.config/opencode/skills/chained-pr/SKILL.md` (gentle-ai) |
| `documentation-alan-style` | Redactar o revisar docs raíz, `epic.md`, `walkthrough-*.json`. | `skills/documentation-alan-style/SKILL.md` (este repo) |
| `architecture-guardrails` | Cambios estructurales en `app/`, `tests/`, `openspec/`; decisiones D-<n>. | `skills/architecture-guardrails/SKILL.md` (este repo) |
| `a2w-issue-flow` | Llevar una issue de punta a punta: PR, CI, merge gobernado, cadenas y limpieza. | `skills/a2w-issue-flow/SKILL.md` (este repo) |
| `a2w-local-dev` | Probar una issue en local: stack por issue, tests, integración, e2e y `make verify`, igual en Linux que en WSL. | `skills/a2w-local-dev/SKILL.md` (este repo) |
| `a2w-seguimiento-semanal` | Informe semanal para la gerencia: avance del hito, retrasos, bloqueos, riesgos y decisiones. | `skills/a2w-seguimiento-semanal/SKILL.md` (este repo) |
| `coexistence-migration` | Migración, modelo de datos, adaptadores de PostgreSQL o DDL, backends legacy, issues de migración. | `skills/coexistence-migration/SKILL.md` (este repo) |
| `lanzadera-testing-strategy` | Clasificar test nuevo en Categoría 1–5; revisar capa de un test; decidir mock vs. fake; debate sobre `auth_bypass`. | `skills/lanzadera-testing-strategy/SKILL.md` (este repo) |
| `repository-delivery-governance` | Auditar o cambiar CI/CD, issues, PRs, labels, protección de ramas, permisos de merge, artefactos, despliegue o rollback. | `~/.agents/skills/repository-delivery-governance/SKILL.md` (`DysTelefonica/team-skills`) |

## Skills del saneamiento a PostgreSQL

Se cargan cuando el trabajo toca una aplicación Access que se sanea, se certifica o recibe features
nuevas. Vienen del catálogo (`DysTelefonica/team-skills`); este repo es de tipo `web` y no las
propaga, así que se resuelven por nombre en el catálogo.

| Skill | Trigger | Path |
|---|---|---|
| `access-saneamiento-postgresql` | sanear una aplicación Access, compatibilidad con PostgreSQL, preparar el legacy para el entorno de destino, legacy en Windows Server con Citrix, backend PostgreSQL de forma legacy por ODBC, certificar contra PostgreSQL, matriz de preparación por aplicación, las 22 comprobaciones | `skills/access-saneamiento-postgresql/SKILL.md` (catálogo `DysTelefonica/team-skills`) |
| `access-alta-con-id` | alta de una fila con ID calculado antes del alta, `Max + 1`, `DMax + 1`, `DameID`, campo autonumérico `dbAutoIncrField`, comprobación B4 del saneamiento | `skills/access-alta-con-id/SKILL.md` (catálogo `DysTelefonica/team-skills`) |
| `access-ids-autonumericos` | convertir un campo a autonumérico, tabla numerada con `DameID`, reconstruir una tabla conservando los IDs, `Convertir-CampoAutonumerico` | `skills/access-ids-autonumericos/SKILL.md` (catálogo `DysTelefonica/team-skills`) |
| `access-sql-fechas-portables` | literal de fecha en el SQL de VBA, `SqlFechaIso`, fechas con `#`, `Date()` o `Now()` dentro del SQL | `skills/access-sql-fechas-portables/SKILL.md` (catálogo `DysTelefonica/team-skills`) |

**Puerta del trabajo nuevo.** Una feature o un fix nuevo no puede romper la certificación D1 de su
aplicación: tabla nueva con clave primaria e ID autonumérico, altas por `AltaConID`, fechas del SQL
con `SqlFechaIso`, `ALIKE` en vez de `LIKE` con comodines, `dbSeeChanges` al editar y paso de
despliegue con su DDL de PostgreSQL; después, recertificación contra la base de ensayo `a2w_<app>`.
La puerta completa es la skill `access-cambio-compatible-postgresql`
(`DysTelefonica/team-skills#1902`). Los criterios de certificación y el registro de hallazgos están
en [`docs/07-migracion/hallazgos-saneamiento.md`](07-migracion/hallazgos-saneamiento.md).

## Cross-cutting skills

| Skill | Trigger | Origen |
|---|---|---|
| `telefonica-brand-design` | Cualquier UI Mistica (design tokens, brand, layout). | Gentleman-Programming/mistica |
| `frontend-design` | Diseño UI distintivo (no AI defaults: cream/serif/terracotta; near-black/acid-green; broadsheet/hairline). | Gentleman-Programming |
| `dysflow-usage` | Cualquier uso de dysflow MCP (analyze_form_ui, map_form_behavior, verify_form_bindings, etc.). | Gentleman-Programming |
| `dysflow-arnes` | Hard rules de dysflow (HR-1..HR-14) y anti-patterns (AP-1..AP-12). | Gentleman-Programming |
| `maintainer-prompt-drafter` | Estructurar prompts para el mantenedor de dysflow u otro tool externo. | Gentleman-Programming |
| `access-vba-tdd` | Tests TDD en Access/VBA. | Gentleman-Programming |
| `access-form-ui-builder` | Perceive → act → verify loop para forms Access. | Gentleman-Programming |
| `gentle-ai-ai-slop-discipline` | Cualquier implementación de PR — código, tests, docs. Pre-submission self-review obligatorio antes de pushear o pedir `size:exception`. | gentle-ai |

> Nota: "Alan canonical examples omit YAML; this template includes it for opencode/Claude/Cursor scope filtering. Drop YAML only for byte-exact match with the AGENTS.md de Alan."

## Hard rule — `CONTRIBUTING.md` es vinculante

Lea [`../CONTRIBUTING.md`](../CONTRIBUTING.md) **antes** de crear un issue, una rama, un commit o un PR. Sus convenciones no son recomendaciones: el workflow `ci` las comprueba y rechaza el PR cuando no se cumplen.

| Gate | Comprueba | Si se ignora |
|---|---|---|
| Ruleset del host | Patrón `<tipo>/<slug>` (gentle-ai, sin número de issue) sobre la rama | Hay que renombrar la rama antes de pedir review |
| `.agents/skills/ci-pattern/assets/pr-size/check_pr_size.py` | 400 líneas (`additions + deletions`) | Hay que partir el PR |
| `scripts/check_workflows.py` | Actions fijadas por SHA de 40 hex; un `concurrency.group` por job | El workflow se rechaza |

Consecuencias operativas:

1. **El issue se enlaza en el cuerpo del PR con `Closes #N` (o `Refs #N` para no cerrar).** La trazabilidad vive en el cuerpo, no en el nombre de la rama.
2. **Dimensione el trabajo al redactar el issue, no al abrir el PR.** Estime el alcance en el propio issue y, si no cabe en 400 líneas, deje escrito ahí el troceado: qué entra en cada PR y en qué orden. Un issue que no dice cómo se entrega delega esa decisión al final, que es justo cuando la salida cómoda es la excepción.
3. **Si no cabe en 400 líneas, hay tres salidas y `size:exception` es la última.** Primero partir por unidad de trabajo; si las partes dependen entre sí, encadenar PRs (cada rama parte de la anterior); y sólo cuando partir la PR dejaría `main` roto, pedir `size:exception` al mantenedor respondiendo las 4 preguntas de `AGENTS.md` §F.7. El orden y el motivo están en `CONTRIBUTING.md`.
4. **Al integrar, conserve la rama remota.** Se integra con `--squash` y se limpia el worktree local con `git worktree remove <ruta>`. El motivo está en `CONTRIBUTING.md`.
5. **Verifique en local antes de empujar.** `make` no está disponible en Git Bash en Windows; invoque los scripts con `python scripts/<nombre>.py`.

### Alcance: este repositorio no es un proyecto Access

El producto de este repositorio es una aplicación web en Python. El material Access que contiene —los `*.accdb` de la raíz, `.dysflow/` y los `.cls` bajo `data/` e `inputs/`— es **entrada de migración en sólo lectura**. No es producto y no se mantiene: se lee para reemplazarlo.

Su sola presencia activa los triggers de las skills de dominio Access (`dysflow-*`, `access-*`, `vba-*`), pensadas para los proyectos legacy. En este repositorio:

- **Aplican** únicamente al leer o analizar ese material de entrada.
- **No aplican** al escribir producto: código, tests, documentación o workflows.

Ninguna convención de Access o VBA gobierna `app/`, `docs/`, `scripts/`, `.github/` ni `openspec/`. Ahí manda `CONTRIBUTING.md` y este documento.

### Skills: qué se puede asumir instalado

`gentle-ai` distribuye 26 skills con su instalación, entre ellas `branch-pr`, `chained-pr`, `work-unit-commits`, `issue-creation` y la suite `sdd-*`. Quien tenga el harness las tiene, así que este documento puede referenciarlas.

El resto es configuración personal y **no está garantizada** para todo el equipo:

| Skill | Origen |
|---|---|
| `branch-pr` | `gentle-ai` — garantizada |
| `worktree-reorg-per-project` | personal — no garantizada; además describe el layout de disco de un desarrollador, no una convención del proyecto |
| `estado-planificacion-update` | personal — no garantizada |
| `deterministic-quality-harness` | personal — no garantizada. La ruta `.opencode/skills/` que se cita más abajo **no existe en este repositorio** |
| `repository-delivery-governance` | `DysTelefonica/team-skills` — obligatoria en su scope; si falta, deténgase y sincronice el catálogo antes de trabajar |
| `telefonica-brand-design`, `frontend-design`, `dysflow-*`, `access-*` | externas — no garantizadas |

Regla: una convención obligatoria de este repositorio no puede vivir sólo en una skill personal. Si es obligatoria, su contenido va en `CONTRIBUTING.md`, en `docs/` o en [`skills/`](../skills/README.md), versionado dentro del repositorio. `repository-delivery-governance` aporta el método portable de auditoría; no sustituye esas fuentes locales.

Las entradas marcadas como personales se trasladan o se retiran en las entregas siguientes de #167. El contrato de `skills/` y las instrucciones de instalación para un colaborador nuevo están en [`../skills/README.md`](../skills/README.md).

## Mandatory reads before contributing

Antes de tocar `app/`, `tests/`, `openspec/`, `docs/architecture.md`, o de proponer una decisión arquitectónica nueva, lea en este orden:

1. [`CODEBASE-GUIDE.md`](CODEBASE-GUIDE.md) — overview + ownership + reading path.
2. [`architecture.md`](architecture.md) — fuente de verdad única de la arquitectura (capas hexagonales, decisiones D-<n> cross-cutting vigentes y obsoletas, patrones transversales).
3. Los gates de calidad: los 14 `scripts/check_*.py` y los 5 workflows que los invocan.
4. [`../CONTRIBUTING.md`](../CONTRIBUTING.md) — workflow + label system + convention multi-app.
5. Si el cambio pertenece a un OpenSpec change vivo, su `openspec/changes/<change>/design.md`.
6. Si toca una app específica, su `docs/03-aplicaciones/<app>/epic.md`.

Este orden lo operacionaliza la skill **`architecture-guardrails`** (§Hard Rules §1). Saltarse cualquier paso deja a la IA operando contra arquitectura obsoleta.

## Hard rule del CI — ningún CI rojo se integra

`main` tiene branch protection desde el 2026-09-09, tras hacer público el
repositorio en GitHub Free. La protección se aplica también a administradores.

El CI corre una vez en la PR contra la cabeza actual: `required` y
`pr-gate` deben estar en verde antes de fusionar. Sin `strict` ni
cola de merge, una PR que ya pasó el CI se integra aunque quede atrás de `main`
(no hay que sincronizar la rama con `main` a mano). La red de seguridad tras el
merge es el mismo workflow `ci` en `push` a `main` y un `schedule` diario.
Todas las conversaciones deben estar resueltas. El job `required` agrega
(`needs:`) la suite pesada y falla cerrado ante cualquier job faltante, en
`failure`, o en un `skipped` no permitido para ese evento (gate
`required-jobs` del canon). El contexto `pr-gate` lo publica el
workflow H1 en `pull_request_target` sobre la cabeza del PR (#1461). No permite
force-push ni borrar la rama.

Todo job alcanzable desde un PR público usa un runner hospedado por GitHub. El
gate `check_workflows.py` rechaza etiquetas propias o dinámicas en esa ruta;
un job que solo invoca un reusable workflow (`uses:`) no declara `runs-on` y
está exento de ese check puntual — el reusable workflow invocado sigue esa
misma regla cuando se lo analiza por su cuenta.

`merge-ready` fue retirado (issue #702): quedaba completamente superado por
`required`, que sí bloquea el merge.

Comprobaciones antes de lanzar el merge gobernado:

1. Verifique que `required` y `pr-gate` pertenecen al último SHA del PR.
2. Compruebe que las conversaciones están resueltas.
3. Si un check falla por una dependencia externa, abra un issue y corrija el
   bloqueo antes de integrar. No eluda la protección.
4. Integre con merge commit (no squash, práctica real del historial de `main`) y conserve la rama remota.

Refuerza esta disciplina con `gentle-ai review status --cwd <repo>` antes de mergear.

## Hard rule — flujo de entrega y merge gobernado

Toda entrega pasa por una issue canónica y un PR; el merge lo lanza el administrador que lleva la sesión, con su propio `gh`, por el merge gobernado (orden permanente de `AGENTS.md`).

- **Issue.** El formulario canónico (`.github/ISSUE_TEMPLATE/issue-canonical.yml`) recomienda seis secciones: `Problema y contexto`, `Evidencia verificable`, `Alcance y no objetivos`, `Criterios de aceptación`, `Plan de validación` y `Dependencias y riesgos`. `status:approved` puede ponerla cualquiera, agentes incluidos, y ningún gate la exige (`DysTelefonica/team-skills#1093`, R1/R2).
- **Rama.** `<tipo>/<slug>` con el patrón de gentle-ai (`feat|fix|chore|docs|style|refactor|perf|test|build|ci|revert`), sin número de issue; lo aplica el ruleset del host. La trazabilidad vive en el cuerpo del PR con `Closes #N`.
- **PR.** El cuerpo sigue la plantilla del repositorio: `Closes #N` o `Refs #N`; `Chain Context` y la sección de tests que prueban el cierre son ayudas y su ausencia avisa, pero no bloquea (#1093 R3/HR-53). Si el diff supera las 400 líneas, el administrador que lleva la sesión pone la etiqueta `size:exception` tras responder las 4 preguntas de la plantilla de PR.
- **Checks requeridos.** `required` y `pr-gate` deben estar en verde en la PR antes de fusionar. Sin `strict` ni cola de merge, una PR que ya pasó el CI se integra aunque quede atrás de `main` (no hay que sincronizar la rama con `main` a mano); la red de seguridad tras el merge es el mismo `ci` en `push` a `main` y un `schedule` diario.
- **Merge.** Lo lanza el administrador que lleva la sesión (o el agente con su perfil) con `gh workflow run governed-merge.yml -f pr=<N> -f sha=<sha>` (`<sha>`: la cabeza revisada de la PR, 40 hex); el workflow verifica el contrato y fusiona con su `GITHUB_TOKEN` (#1770). El ruleset `main-maintainers-and-admins-merge` exige un PR y los checks `required` y `pr-gate` en verde; los roles admin y maintain conservan la excepción. Nunca `--admin`.
- **Rama remota.** Se conserva tras el merge; nunca se borra.
- **Documentación.** Vive en el repositorio, bajo `docs/`.

## Refuerzo

Si una IA escribe código o documentos en este repositorio sin cargar las skills pertinentes, trabaja a ciegas. Las skills son la single source of truth para «cómo se hace X en este proyecto». Cargue primero, escriba después.

### Ciclo de refactor de una app (estado-planificacion-update)

La skill `estado-planificacion-update` cubre el ciclo completo de vida de un refactor y exige mantener el HTML vivo en cada paso. Reglas mínimas:

1. **Estudio inicial** (cargar `access-vba-capability-docs`): tras el primer walkthrough de forms, abrir `estado-planificacion-NEW_<fecha>.html` con la tabla de apps en estudio, RAG 🟢 / 🟡 / 🔴 por app, y los gaps identificados.
2. **Propuesta OpenSpec** (`/sdd-new`): cuando arranca el change, añadir al HTML la sección "Próximos pasos" con la propuesta, los PRs iniciales y el chain strategy decidido.
3. **Durante la planificación** (`sdd-spec`, `sdd-design`, `sdd-tasks`): cada cierre de fase refresca el HTML con la sección correspondiente, los gaps cerrados y los que quedan abiertos, el forecast de carga de revisión y el plan de PRs.
4. **Ejecución** (`sdd-apply`): cada PR cerrado actualiza el Gantt, la columna RAG de la tabla de PRs y el motivo del cambio. La cadena visual stack → PRs → plan debe quedar coherente.
5. **Verificación y archivo** (`sdd-verify`, `sdd-archive`): el HTML final muestra todos los PRs en verde, los gaps cerrados y el cierre del ciclo. Se commitea junto al último PR.

El archivo `estado-planificacion-*.html` es la single source of truth visual del avance para los jefes. Cuando un agente entra al repo, debe leer el HTML más reciente antes de proponer cambios.

## Hard rule — Anti-AI-slop disciplina (recomendada, no gateada por código)

Toda implementación de un PR (código, tests, docs, configuración) pasa por la disciplina de la skill `gentle-ai-ai-slop-discipline` antes de pushear la rama o pedir `size:exception`. La disciplina existe y la cargan los agentes; ningún script del repositorio la verifica. La secuencia sigue siendo:

1. **Cargar la skill primero.** Antes de la primera línea del diff, leer `~/.agents/skills/gentle-ai-ai-slop-discipline/SKILL.md` en su versión actual. La skill lleva changelog; saltarse la versión vigente es saltarse la disciplina.
2. **Pasar las 4 preguntas self-check.** Para cada archivo nuevo o modificado, responder: ¿está en los acceptance scenarios del issue? ¿el humano puede defender cada línea como decisión propia? ¿duplica autoridad existente? ¿se va de scope? Si cualquier respuesta es «no» o «no sé», STOP. Reescribir antes de continuar.
3. **Detectar las 3 firmas.** Prose paralelo que duplica autoridad. Claims amplios sin contrato testeable. Tests que verifican objetos AI-invented en lugar del dominio real. Cada firma detectada es deuda permanente: remover antes de commitear.
4. **Pre-submission self-review.** Releer el diff completo. Para cada línea fuera del scope del issue: ¿por qué está aquí? Si no hay respuesta, va fuera.
5. **AI-slop self-defense con el humano.** Antes de pushear, presentar al humano 1-3 líneas random del diff y preguntar: «¿podés defender esta línea como decisión tuya, no de la IA?». Si no, la línea se elimina.

**Excepción a la disciplina**: edición trivial puramente pasiva (typo fix, formato, link roto). Documentar en el commit por qué no aplica.

> Esta sección se queda como disciplina del agente, no como gate del CI. Ningún código de este repositorio rechaza PRs por AI-slop: quien opera con IA debe autorregularse.

[← Back to README](../README.md) · [Next: ../DOCS.md →](../DOCS.md)

