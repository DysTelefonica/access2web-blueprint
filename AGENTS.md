# access2web-blueprint

<!-- personal-skills:slice:access2web-blueprint @ va959d5e -->
# slices/partials/web.md

## Manera de trabajar en proyectos web

> Aplica a todo `primary_type: web` del catálogo `team-skills`. Las invariantes de ciclo de vida de PR aquí enunciadas se complementan con las skills universalmente activas, con `propagate-team-skills.ps1` del catálogo para la mecánica de distribución y con el fragmento del consumer para las convenciones del proyecto concreto.
>
> Este partial enuncia invariantes. Los procedimientos asociados viven en sus skills respectivas — no se duplican aquí.

### Arranque (invariante)

- **Ningún trabajo empieza sin sincronizar la rama base.** Antes de leer, decidir o tocar un fichero: `git fetch origin && git switch <active_branch> && git pull --ff-only` y, justo después, `ci-pattern checkout-sync`. Un checkout atrasado muestra gobernanza, CI y skills que **ya no rigen**. Si sale 1, seguir la instrucción que imprime (en la base, `git pull --ff-only`; en una rama de trabajo, `git merge origin/<base>`). Si sale 2, no puede medir: no empezar hasta sincronizar. Es un control local y sin red: no es un gate de CI ni bloquea pushes.
- **Señal de alarma, no conclusión.** Si un documento o fichero citado por la gobernanza del consumer **parece no existir**, o **contradice** el modelo vigente, la lectura correcta es "estoy en un checkout atrasado": sincronizar y volver a mirar. Nunca "el repo tiene un hueco" ni "la regla cambió sin avisar".
- **Gobernanza viva, no copiada.** Las issues se leen del tracker (`gh issue view <n>`), nunca de una copia pegada; el `AGENTS.md` y el documento de flujo del consumer se leen **en el SHA sincronizado**.
- **El workspace del runner de CI no es un clon de desarrollo.** Se trabaja en un worktree o clon propio (ver §Worktree y rama remota).
- **Una copia global de skill desactualizada tapa la del repo** (ver §Carga de skills): si una skill del repo contradice a la global, gana la del repo, y la global está pidiendo actualización.

### Skill Registry Protocol (obligatorio)

La tabla de skills del `AGENTS.md` del consumer es un subconjunto curado; el registro generado — `.atl/skill-registry.md`, refrescado por la skill `skill-registry` (`gentle-ai skill-registry refresh`) — es la fuente de verdad de descubrimiento. Una regla que existe y está indexada pero que ninguna sesión carga no gobierna nada: este protocolo convierte el índice en despacho.

1. **leer** — antes de escribir o revisar código, CI o documentación, lea `.atl/skill-registry.md` (o el índice de skills del repo).
2. **contrastar** — contraste la tarea contra la columna `Trigger / description` de las skills candidatas.
3. **cargar** — lea íntegros los `SKILL.md` que matcheen antes de actuar.
4. **delegar** — al delegar a un subagente, pase las rutas exactas de los `SKILL.md` bajo un encabezado `## Skills to load before work` en la tarea. Un nombre en prosa no basta: el subagente no debe tener que adivinar ni redescubrir (eso produce el degradado `fallback-registry`).
5. **GAP** — si ninguna skill matchea y la tarea toca CI/PRs, releases, la flota de runners o la adopción de un repositorio nuevo, es un gap de orquestación: dígalo explícitamente en vez de proceder de memoria.

- **Deriva índice/registro.** La tabla del `AGENTS.md` es la puerta del contribuyente; el registro es la verdad operativa. Que una skill no aparezca en la tabla no autoriza concluir «no aplica»: autoriza buscarla en el registro (`skill-registry` / `gentle-ai skill-registry refresh`).
- **Frescura del registro.** Si `.atl/skill-registry.md` es anterior al último cambio de skills, está stale: refresque el registro antes de delegar.

### Forma del ciclo

- Toda issue es **atómica**: la cambia una persona, la cierra un PR (o varias si encadenadas vía `chained-pr` cuando la diff supera el presupuesto).
- **Toda issue nace con 6 secciones canónicas en el cuerpo**, que son la plantilla canónica del repo: los seis encabezados H3, exactos, en este orden:
  1. `### Problema y contexto`
  2. `### Evidencia verificable`
  3. `### Alcance y no objetivos`
  4. `### Criterios de aceptación`
  5. `### Plan de validación`
  6. `### Dependencias y riesgos`

  Las seis secciones son **convención, no puerta**: ningún
  gate valida el cuerpo de la issue. El flujo de PR bloquea por tres cosas:
  que la PR enlace una issue, el tamaño (~400 líneas, `size:exception`) y
  que los commits sean convencionales; HR-53 («Tests que prueban el
  cierre») y HR-64 avisan. Escribirlas bien sigue siendo trabajo del
  agente: una issue sin contexto ni criterios pierde la trazabilidad
  aunque ningún gate la cobre.
  La receta canónica es
  `gh issue create --title "<título>" --body-file <cuerpo-de-la-issue.md> --label type:<tipo>`
  (donde `type:<tipo>` sale del host-contract del consumer), o el formulario
  de GitHub `.github/ISSUE_TEMPLATE/<feature>.yml` que ya lleva los seis
  campos como controles. El doc operativo generado por `ci-pattern adoption
  generate-doc` enuncia el comando exacto para el consumer.
- Toda issue aprobada tiene una **rama propia** con el nombre `<tipo>/<nº issue>-<kebab-slug>`, validado por el **ruleset del host** que aplica la regex de `P01_branch_name_pattern`, o por el gate `assets/branch-name/check_branch_name.py` del patrón cuando el host no declara rulesets (mecánica del HR-29 y HR-31).
- Toda rama se desarrolla en un **worktree dedicado** bajo el layout canónico de `worktree-reorg-per-project` (sibling-container `<project>-worktrees/<nº issue>-<tema>/`); el comando literal es `git worktree add ../<repo>-worktrees/<nº>-<tema> -b <rama-nueva>` y la limpieza usa la misma ruta. Excepción opt-in por repositorio: solo si el repo lo pidió y pasó el A/B de sus propios gates, el worktree puede crearse en `<repo>/.wt/<nº>-<tema>` con `wt-new`; por defecto no se usa.
- Toda PR apunta a `main`. Los repos web no tienen rama de integración: `staging`, `develop` o `release/*` no reciben PR ni se mergean a `main`; lo reutilizable se recupera con `git cherry-pick` en una rama nueva desde `main`. Preproducción y UAT son entornos que despliegan desde `main`, no ramas.

### Presupuesto de revisión

- Toda PR se mantiene bajo el **presupuesto de revisión de 400 líneas** (`additions + deletions`), comprobado en CI por la regla A1 de `assets/pr-contract/check_pr_contract.py` del patrón (HR-33), el único check de tamaño, con una sola cuenta; `assets/pr-size/check_pr_size.py` es la medida local.
- 400 líneas es **techo de revisión, no techo de tamaño**: a partir de esa cifra la revisión pasa de atenta a vistazo. La justificación completa vive en el `CONTRIBUTING.md` de cada consumer; este partial la enuncia sin duplicar.
- **Lectura obligatoria antes de abrir una PR:** el `CONTRIBUTING.md` del consumer (HR-71). Recoge cómo se aplica aquí el flujo del catálogo: issue primero, asistencia de IA declarada en el cuerpo, etiquetas, presupuesto, commits por unidad, comprobaciones previas y automáticas, enlace a la issue. Sin `CONTRIBUTING.md` el gate `docs_manifest` falla cerrado en fase 5.
- La única excepción al presupuesto es la **etiqueta `size:exception`**. El campo `size-exception-reason:` del cuerpo del PR **no existe**, y `SIZE_EXCEPTION_APPROVER` tampoco: la regla A1 lee la etiqueta del PR y no comprueba quién la puso.
- La etiqueta `size:exception` la decide y la aplica **el administrador que lleva la sesión**, y solo cuando partir el PR rompería `main` (no por tests, refactor o cambio menor). Antes de aplicarla, el agente responde las cuatro preguntas de `## Excepción de tamaño` en el cuerpo de la PR; sin las cuatro respuestas la etiqueta no se aplica.
- **Borrar siempre es divisible.** Retirar tests, código muerto o configuración nunca justifica `size:exception`: se borra por trozos de ≤400 líneas, aunque sea dentro del mismo fichero, dejando `main` en verde entre trozos; lo que comparten los trozos (helpers, fixtures) se borra en el último.
- Cuando la diff supera el presupuesto, el orden de escape es: (1) partir por unidad de trabajo, (2) encadenar PRs vía `chained-pr`, (3) `size:exception` (la decide el administrador que lleva la sesión) como último recurso. Si la excepción se vuelve habitual, el problema está en el troceado del issue, no en el presupuesto.

### Evidencia e2e por PR (invariante)

- **Toda PR que toque una superficie de UI añade o actualiza al menos un flujo
  e2e de navegador.** El flujo entra por la navegación real del consumer (no
  por llamadas directas a funciones internas) y vive en el directorio e2e que
  el consumer declare en su política de CI (p. ej. `tests/e2e_ci/`).
- **La exención es explícita y está justificada.** Solo se concede con una
  sección dedicada (`## Exención e2e` por defecto; el matching es tilde-
  tolerant y también acepta `## Exencion e2e`) en el cuerpo de la PR con la
  razón escrita; una sección vacía no exonera nada.
- **El control es detectivo y parametrizado.** El gate `e2e-evidence` del
  patrón (copia instalada en `.agents/skills/ci-pattern/assets/e2e-evidence/`)
  lee como datos del consumer los globs de UI, la lista blanca de rutas no-UI,
  el directorio de flujos y la sección de exención. Se distribuye como asset
  copiado y **nunca invoca la CLI del patrón como subproceso**. Falla cerrado:
  sin UI detectada no aplica; con UI sin flujo y sin exención, rojo.
- Donde el consumer no ejecute el gate en el job de PR, la invariante la
  sostiene el agente que lleva la issue: una PR con UI sin evidencia ni exención
  justificada no está lista para mergear.

### Auditoría del coste del test

- **Cuando una comprobación cara detecta un defecto, se busca el test barato
  que lo habría visto antes.** Son caras el E2E de navegador, la ejecución
  full-stack y el CI posterior al merge. El agente deja registrados en la PR, o
  en una issue: el fallo, su causa raíz y el test más barato que lo habría
  detectado (unitario, de integración, estático o de contrato). Si solo lo puede
  ver un navegador, lo dice con el motivo.
- **El test barato se añade o queda en una issue.** El agente lo añade en la
  misma PR, o abre una issue con él. El mismo tipo de defecto no debe costar otra
  vuelta de E2E.
- La regla de detalle está en `web-tdd-philosophy` (regla 11).

### Worktree y rama remota

El ciclo de vida de una feature es único y se apoya siempre en la **rama activa
declarada** para ese consumer (`fleet/registry.json`), nunca en una base impuesta
a mano:

1. **Arranque.** Worktree dedicado y rama propia desde la rama activa
   actualizada, no desde el checkout compartido.
2. **Sincronización.** La rama se pone al día con la base solo cuando hace
   falta: conflicto (`DIRTY`), el mismo fichero de `.github/workflows/`
   cambiado en las dos, o `merge_freshness: required` (`governed-delivery`
   §«Disciplina local»). Entonces, `git fetch origin` y `git merge
   origin/<active_branch>` **dentro de la rama de feature** —nunca el merge en
   sentido inverso, nunca rebase, `--amend` ni force-push—; resuelva los
   conflictos y repita el preflight y las pruebas aplicables sobre el resultado
   integrado.
3. **Entrega.** Push normal y PR hacia la `<active_branch>` (o actualización del
   PR existente). Si una sincronización cambia la rama, repita las
   comprobaciones: un verde anterior a la integración no es evidencia del
   resultado nuevo.
4. **Merge y limpieza.** El merge lo lanza el agente que lleva la issue, con el
   perfil del administrador que lleva la sesión, por el merge gobernado y con la CI en verde
   (`governed-delivery` regla 2), y nunca con `--admin`. Solo después del merge verificado y sin cambios pendientes, retirar el
   **worktree local** y la **rama local** con `safe_cleanup` (ver `ci-pattern`
   `assets/runner-controls/safe_cleanup.py`, invocado desde `worktree-reorg-per-project`
   Phase 3). `safe_cleanup` falla cerrado si la punta no esta preservada (no
   coincide con el remoto, no es ancestro de la base activa, ni coincide con la
   cabeza de una PR mergeada). La **rama remota se conserva siempre**: nunca
   `git push origin --delete <rama>` ni `--delete-branch`.

   **Definición de hecho**. Una unidad de trabajo está terminada
   cuando su PR está mergeada **y**, inmediatamente después, su worktree local
   y su rama local están borrados. El worktree local se borra con
   `git worktree remove <path>` seguido de `git worktree prune` (mecánica en
   `worktree-reorg-per-project` Phase 3). La rama local se borra con
   `git branch -D <rama>` **solo si su punta es la de la PR mergeada o ya está
   en la rama activa**; si quedan commits sin subir, no se borra: se suben a
   una PR o se escalan al responsable. La limpieza no se aplaza: forma parte de la entrega. Si
   algo no es borrable de forma segura, `safe-merge` lo deja como
   `CLEANUP PENDING` en vez de forzar el borrado.

El procedimiento detallado —comandos exactos y condiciones de «hecho»— vive en
la skill de día a día del consumer y en su documento operativo generado; este
partial solo enuncia la invariante y no lo duplica.


### Origen de la imagen de producción (invariante)

Donde la imagen se construye y se despliega fuera del CI (registro inalcanzable
desde el CI, despliegue con `oc`), **producción se despliega solo desde una imagen
cuyo contenido casa con el manifiesto de un tag de release en `main`**.

- **Se construye desde el tag publicado, nunca desde una copia local.**
  `build_release_image.py` del asset `image-provenance` clona el tag en limpio,
  rechaza tag ausente, fuera de `main` o árbol distinto del contenido git, y pone
  `org.opencontainers.image.revision` = commit del tag.
- **Se despliega solo tras el gate.** `image_provenance.py gate` compara el árbol
  de la imagen con el manifiesto que el workflow de release subió a la GitHub
  Release y muestra el diff frente a la imagen en ejecución. Cualquier diferencia,
  incluida una que solo afecte a los finales de línea, rechaza el despliegue; un
  resultado no medible también (exit 2).
- **El parámetro vive en el repositorio**: `.github/image-provenance.json` (árbol
  desplegable, exclusiones, imagen, repositorio, clúster). Su existencia activa el
  job `provenance` del workflow de release.
- Quien tenga permisos de `oc` puede saltarse el gate; hacerlo es un acto explícito
  que se documenta en la issue del despliegue, nunca un atajo.

### Propiedad de recursos de contenedores (invariante)

La máquina donde trabaja un agente puede ser la misma que sirve producción.
Un agente solo para o borra los contenedores, volúmenes y redes que haya creado
él mismo dentro de la tarea en curso, y los reconoce por su prefijo.

- **El nombre no autoriza el borrado.** `docker rm`, `docker stop` y
  `docker volume rm` se aplican únicamente sobre recursos con el prefijo de la
  tarea. Que un nombre parezca de prueba no es una licencia para borrarlo.
- **Los recursos protegidos son intocables.** Nunca se tocan los que llevan
  etiqueta de protección, los de la plataforma (Coolify o su proxy) ni los de
  los runners.
- **La producción se identifica sola por disciplina del agente.** El gate
  `check_docker_ownership.py` solo enforça la **etiqueta de protección**
  (`apap.protect=true` por defecto, parametrizable por consumer): recorre
  `protect_labels` y rechaza el borrado de cualquier recurso que la lleve,
  sea de producción o no. El **patrón `*-prod-*`** en el nombre y el
  **volumen con nombre** —nunca anónimo— son disciplina del agente que el
  gate no verifica; siguen siendo obligatorios como convención operativa.
- **Los barridos automáticos excluyen la etiqueta.** Todo reaper de recursos
  huérfanos deja fuera lo etiquetado como protegido; limpiar no es borrado
  preventivo.

### Disciplina de revisión

- El CI corre **una vez, en la PR**: no hay `strict` ni cola de merge, y la rama base puede avanzar durante la vida del PR sin invalidar los checks. La red de seguridad después del merge es el workflow de `push` a `main` más un nightly diario. El merge gobernado lo aplica con `merge_freshness` en `.github/host-contract.json`: ausente u `off` (por defecto), un PR atrasado con los checks requeridos en verde se fusiona sin actualizar la rama, y el CI que despacha `post_merge_dispatch` verifica el árbol fusionado (sin `post_merge_dispatch` el atraso sigue bloqueando); `required` solo para el consumer cuyo deploy compara el árbol fusionado con el revisado. Con cualquier valor, si la PR y la base cambiaron el mismo fichero de `.github/workflows/`, hay que actualizar la rama: `GITHUB_TOKEN` no puede escribir workflows. Con `off`, fuera de ese caso y de un conflicto (`DIRTY`), no se fusiona `main` en la rama ni se pulsa «Update branch»: cada push nuevo repite la CI entera (`governed-delivery`, §«Disciplina local»). Mientras el perfil pre-release esté activo (`primary_type: web` hasta la primera release), rigen sus reglas: no hay re-ejecución tras la fusión, y la red post-merge pasa a ser la canalización nocturna sobre la cabeza de main (ver «Perfil pre-release»).
- **Rojo en CI pisa todo el merge.** Nadie lanza el merge con ningún check rojo, ni siquiera si el rojo parece trivial. Complemento técnico: `repository-delivery-governance` HR-7 + `deterministic-quality-harness` HR-1 fail-loud atajan el escenario cuando hay branch protection automatizada.
- **El agente no usa `--admin` ni fuerza el merge.** El merge lo lanza el administrador que lleva la sesión por el merge gobernado y con la CI en verde (HR-50), y la regla anterior es inseparable del bypass: el agente que detecte un merge bloqueado por checks rojos, por la protección del ruleset o por un SHA desactualizado **lo corrige o lo deja documentado** en la issue o en el PR, nunca aplica `--admin`, `--force` ni equivalente en CLI; y, por la API, nunca envía `merge_method: admin` ni `sha` distinto al verificado por CI. El job de merge gobernado del consumer (HR-50, `assets/runner-controls/check_governed_merge.py`) aplica `merge` o `squash` con la identidad del workflow sobre el SHA verificado, sin bandera admin; si una PR exige admin para entrar, el flujo está roto y se arregla el flujo, no se salta.
- El job `merge-ready` signal-only que consulta `mergeable` y `reviewDecision` está retirado (no cazaba defectos): sin `strict` ni cola de merge, la barrera la aplica el ruleset del host y la red de seguridad post-merge (`push` a `main` + nightly diario), y replicarla en CI duplicaba la señal sin añadir garantía.
- Cuando el CI rojo es por **infra** (runner colgado, red, secret rotado), abrir issue bloqueante de CI y enlazarla desde el PR; no embutir la fix infra en el PR del feature salvo que sea ≤30 LOC y se cierre en el día.

### Anti-slop y atribución

- Anti-slop y anti-sobreingeniería de IA se delegan a la skill del catálogo `ai-slop-discipline` (comprobación antes de escribir, firmas del slop, límite de delegación para subagentes). El partial no redefine la disciplina — el consumer que adopte la skill la aplica automáticamente antes de cualquier cambio.
- **Sin atribución de IA en commits**: no se añade `Co-Authored-By: ... <AI>` ni equivalente.
- **Autor con cuenta de GitHub**: el agente no firma los commits con una identidad propia (`pi-agent <pi-agent@local>`); usa la de la persona que lo dirige (`git config user.name`/`user.email` con un correo verificado o el noreply de la cuenta, y sin `GIT_AUTHOR_*`/`GIT_COMMITTER_*` que la sustituyan). `pr-contract` lo mide (HR-84 de `ci-pattern`).
- Mensajes de commit en conventional commits. Castellano peninsular formal (usted) en artefactos documentales raíz; inglés en código, comentarios, mensajes de commit y PR bodies.

### CodeGraph preflight (cuando aplique)

- Si el consumer tiene índice CodeGraph (`.codegraph/` presente), el workflow sigue la skill `codegraph-usage`, que instala CodeGraph: `codegraph init` antes del primer edit, `codegraph_explore` antes de cualquier grep/read/glob amplio. No se reinventa aquí.
- Si el consumer no soporta CodeGraph, el preflight se omite sin romper invariante — la regla es "usar CodeGraph cuando esté disponible", no "requerir CodeGraph siempre".

### `ci-pattern` — a demanda, salvo `governance: ci-pattern` en el registro

- Por defecto, `ci-pattern` — **a demanda, no se carga por defecto.** El patrón de gobierno de CI (gates deterministas, presupuesto de revisión, evidencia por SHA, cadenas de PRs, protocolo de adopción/porting) no llega a este repositorio por propagación ni debe asumirse presente ni vendorizarse. Se invoca por CLI cuando la tarea sea adoptar el patrón en un repositorio nuevo o auditar el CI: `ci-pattern verify|status|params validate|manifest show`, con el contrato en `references/cli-spec.md` de la skill.
- Excepción: si `fleet/registry.json` declara `governance: ci-pattern` para el repo, la skill SÍ llega propagada — partial de gobierno dentro del bloque del slice y copia en `.agents/skills/ci-pattern/`, con las skills declaradas en `fleet/governance-tiers.json`. Vendorizarla a mano en `skills/` sigue prohibido.

### Divergencias documentadas (no son invariantes)

Estas decisiones quedan a la flota / consumer; el partial las registra para que las revisiones no las traten como incumplimientos.

- **Merge strategy.** `--squash` o `--no-ff`, ambos válidos (la rama remota se conserva, ver §Worktree y rama remota).
- **Etiqueta `size:exception`.** La decide el administrador que lleva la sesión cuando partir el PR rompería `main`; el campo `size-exception-reason:` está retirado.
- **Rama base única.** Todo aterriza en `main`, antes y después del MVP.
- **Convención multi-app.** Si el consumer migra varias apps, el prefijo de issue/commit es decisión propia; el commit debe identificar el scope de cualquier manera.



### Carga de skills (orden de resolución)

Al buscar una skill de este catálogo, resuelva en este orden:

1. Por nombre. La ruta física la decide el agente (opencode | claude
   | codex | cursor | pi) y, en el caso de Pi, la variable
   `PI_CODING_AGENT_DIR`. La separación entre los cinco destinos
   compartidos del catálogo y la ruta reservada a skills exclusivas
   de Pi (HR-12) está documentada en la skill `skill-propagation`.
2. Repo: `.agents/skills/` del consumer, materializada desde `.team-skills.yaml` por el propagador del catálogo (`scripts/propagate-team-skills.ps1` de `team-skills`, vía rama `skill-fleet/<name>`).
3. Catálogo: `skills/<nombre>/SKILL.md` de `team-skills`.

Referencias por nombre en prosa; ruta absoluta exacta en la delegación: al pasar una tarea a un subagente, copie la ruta del `SKILL.md` desde el registro bajo `## Skills to load before work` (ver §Skill Registry Protocol). La regla anti-ruta-absoluta gobierna el texto de skills y docs — las rutas varían por máquina — no la delegación, donde la ruta exacta es obligatoria. Nota de precedencia: pi nativo conserva la primera copia encontrada (gana la global), mientras que el registry de gentle-pi prefiere la copia del repo; una copia global desactualizada tapa la del repo en pi, así que las copias globales deben seguir al catálogo. Si una skill citada en este partial no resuelve en ninguno de los tres niveles, repórtelo: falta declararla en `.team-skills.yaml` del consumer.

### Perfil pre-release

Este perfil rige todo proyecto con `primary_type: web` hasta su primera release. Lo fija el dueño (HR-14). Un proyecto lo declara con un fichero versionado, `.github/prerelease.json`, con dos campos: `enabled` (booleano, obligatorio) y `schema_version` (opcional, entero >= 1; si falta vale 1). El validador vive en el tier de gobierno ci-pattern: un consumer web lo ejecuta, con el tier instalado, con `python <ci-pattern>/assets/prerelease/check_prerelease_profile.py <fichero>`; sale con 0 si la declaración es válida y con 2 nombrando cada campo inválido. La forma completa de las reglas y las entregas pendientes están en `ci-pattern/references/prerelease-profile.md`.

Reglas del perfil:

1. **Día, cada PR ordinario.** Solo los gates baratos: lint, typecheck, tests unitarios, pr-gate, los ficheros e2e propios del PR y la seguridad de dependencias cuando cambian las dependencias. La integración y la ruta de actualización corren solo si el PR toca SQL o migraciones. Se fusiona en cuanto está en verde: sin deploy, sin job caro y sin re-ejecución tras la fusión.
2. **Noche, una sola canalización sobre la cabeza de main.** Se construye la imagen y se ejecutan todos los checks caros: e2e completo, integración, ruta de actualización, Trivy y el escaneo de seguridad profundo. Se despliega a producción solo si todos están en verde sobre el mismo SHA.
3. **Noche en rojo.** No hay deploy. Se abre una issue de máxima prioridad por cada job en rojo, y esos arreglos van antes que cualquier trabajo nuevo. La canalización nocturna se vuelve a lanzar a mano el mismo día, en cuanto esté en verde. Objetivo: al menos un deploy exitoso al día.
4. **Migraciones y DDL.** Un deploy con migración o DDL espera siempre a una copia de seguridad verificada. La canalización nocturna nunca aplica por sí sola una migración pendiente.
5. **Cadenas.** Como máximo tres eslabones abiertos, y cada uno se fusiona en cuanto está en verde. Un script abre cada eslabón con la etiqueta y `Refs #N`; solo la punta lleva `Closes #N`.
6. **Nada redundante.** Ningún check corre dos veces sobre el mismo código el mismo día (PR, después push a main, después cron). Si un check es caro, corre de noche.
7. **Fin del perfil.** El perfil deja de aplicarse en la primera release del proyecto. Al llegar la primera release, el proyecto pasa a su perfil normal (decisión del dueño).

**Regla dura del dueño.** Mientras la canalización nocturna esté en rojo, no se trabaja ni se fusiona ninguna issue salvo las que arreglan ese rojo. La línea se para hasta que la ejecución nocturna salga en verde y se despliegue. Esta regla rige ya desde ahora; además, el merge gobernado la hará cumplir de forma automática.

**Reglas adicionales del dueño.**

- Todo paso con una regla fija es un script versionado y con tests, nunca un turno del modelo.
- Toda automatización sale con sus tests escritos antes que el código, y el `.sh` del runner tiene modo de ensayo.
- Una noche en rojo se vuelve a lanzar el mismo día hasta que el deploy a producción salga bien.
- El runner nocturno se aprovisiona con un `.sh` idempotente que vive en team-skills o en infra, nunca en el repositorio del consumer.
- Todo PR que toque la canalización nocturna hace una ejecución nocturna de ensayo antes de fusionarse.

**Alcance de las relajaciones de cadena.** Las reglas de contexto de cadena (la tabla de contexto obligatoria) y de re-ejecución de CI tras un retarget se relajan solo mientras el perfil está activo: no se exige la tabla, y no se vuelve a ejecutar CI tras un retarget cuando la cabeza no ha cambiado. Fuera del perfil, ambas reglas rigen sin cambios.



## Antes de actuar

Este archivo solo orienta: las reglas completas, con su motivo, viven en
las skills. Cargue la que corresponda antes de actuar.

| Si va a… | Skill | Ruta instalada |
| --- | --- | --- |
| cualquier cambio (obligatorio) | `ai-slop-discipline` | `.agents/skills/ai-slop-discipline/SKILL.md` |
| aprobar una issue, actualizar rama, abrir PR, encadenar, pedir merge | `governed-delivery` | `.agents/skills/governed-delivery/SKILL.md` |
| auditar o endurecer la gobernanza del repo (políticas, etiquetas, protección) | `repository-delivery-governance` | `.agents/skills/repository-delivery-governance/SKILL.md` |
| adoptar o auditar el patrón, tocar CI o HRs | `ci-pattern` | `.agents/skills/ci-pattern/SKILL.md` |
| preflight y calidad determinista | `deterministic-quality-harness` | `.agents/skills/deterministic-quality-harness/SKILL.md` |
| trabajar en worktrees | `worktree-reorg-per-project` | `.agents/skills/worktree-reorg-per-project/SKILL.md` |

Invariantes, sin excepción: nada directo a la rama protegida; sin
rebase, `--amend` ni force-push sobre ramas publicadas (HR-54); el merge
lo lanza el agente que lleva la issue, con el perfil del administrador que lleva la sesión,
por el camino gobernado, con la CI en verde y nunca con `--admin`; sin
nombres propios — solo rutas instaladas. El detective post-push y
el guard de force-push abren el incidente.

<!-- ci-pattern:hr-block:begin -->

<!-- ci-pattern:hr-block:end -->

<!-- ci-pattern-agents:begin -->
## Flujo operativo y mandato de no invención

Bloque gobernado: no lo edite a mano; se regenera desde el patrón.
Antes de actuar, lea la parte del flujo operativo de la situación. Si un paso,
comando, etiqueta o dato que necesita no está en este documento, NO lo invente:
deténgase y pregunte en la issue o al administrador que lleva la sesión.

| Situación | Qué leer antes de actuar |
| --- | --- |
| Crear una issue | Sección 1 (formulario, duplicados, aprobación) |
| Crear una rama | Sección 2 (regex y forma del nombre) |
| Sincronizar la rama de feature con la base | Sección 10, etapa 5 (integración por merge, nunca rebase) |
| Escribir commits | Sección 3 (convención y unidades de trabajo) |
| Abrir un pull request | Sección 4 (cuerpo, etiqueta, presupuesto) |
| Encadenar PRs | Sección 4 (cadena: `chain:partial`, `Refs #N`, punta) |
| Consultar checks | Sección 5 (tabla de checks y recetas de recuperación) |
| Pedir un merge | Sección 6 y la etapa 9 del ciclo de vida |
| Registrar un incidente de producción | Sección 8 (los cuatro niveles: post-mortem, registro operativo, secretos, datos personales) |
| Reportar una fricción | Sección 9 |
| Cualquier paso del ciclo | Sección 10 (ciclo de vida completo) |

**Mandato de no invención:** si un paso, comando, etiqueta o dato que necesita
no está documentado en el flujo operativo, no lo invente: deténgase y
pregunte en la issue o al administrador que lleva la sesión.

## Dónde vive la documentación

Toda la documentación de este proyecto vive en este mismo repositorio, bajo `docs/`
por materia; los post-mortems en `docs/postmortems/<AAAA-MM-DD>-<slug>.md`.
Fuera del repositorio, y sin copia en él, quedan solo los secretos, los
backups, los datos en bruto y el material privado. Nunca ubique documentación
en una ruta absoluta o externa al repositorio (HR-48): el gate de la fase 5 la
rechaza. Detalle: la sección «Dónde vive la documentación» del flujo operativo.
## Dónde trabajar

Antes de actuar, vaya al documento de su situación; no deduzca dónde va el trabajo.

| Si vas a… | Lee… |
| --- | --- |
| Cambiar código o buscar dónde va algo nuevo | `docs/CODEBASE-GUIDE.md` y, desde ella, la página de `docs/codebase/` del área que toque |
| Abrir un pull request | la checklist de su tipo de cambio en `docs/codebase/maintainer-playbook.md` |
| Proponer o cambiar algo que quizá ya se decidió | `docs/decisions/README.md`: consulte antes si ya se rechazó, sustituyó o aplazó |
| Crear un módulo o importar entre módulos | `docs/architecture.md`: árbol de módulos, capas y dependencias permitidas, antes de añadir un módulo o un import entre capas |
| Dudar de si algo existe en el repositorio | las páginas «No existe en este repo» de `docs/codebase/`, antes de inventar código |
| Abrir un pull request | `CONTRIBUTING.md` antes de abrir la PR (issue primero, asistencia de IA, presupuesto, checks) |
<!-- ci-pattern-agents:end -->

# Fragment access2web-blueprint — convenciones operacionales del repo

Este fragment SOBREESCRIBE / AMPLÍA las reglas del partial `web` con convenciones específicas de este consumer. Si una regla entra en conflicto con el partial, prevalece este fragment por ser consumer-specific. Las reglas del partial no se duplican aquí; este fragment solo añade lo que el partial no cubre.

## §F.1 Capas de documentación del repo

La documentación tiene tres capas.

| Capa | Ubicación | Quién la mantiene |
|---|---|---|
| Narrativa del producto | `README.md`, `AGENTS.md`, `DOCS.md`, `CODEBASE-GUIDE.md`, `CONTRIBUTING.md`, `CHANGELOG.md`, `docs/` | Una persona, cuando cambia el enfoque |
| Contrato vivo de capacidades | `openspec/specs/` | La fase `archive` lo genera mecánicamente |
| Historia del porqué | `openspec/changes/archive/` | Inmutable. Nadie la escribe. |

Nunca redactar a mano en `openspec/specs/`. Esa capa se genera al archivar un change; escribirla directamente rompe la trazabilidad.

## §F.2 Front-door de lectura

Antes de tocar `app/`, `tests/`, `openspec/`, `docs/architecture.md`, o de proponer una decisión arquitectónica nueva (D-<n>), leer en este orden:

1. `AGENTS.md` — alcance del repo y skills disponibles
2. `CODEBASE-GUIDE.md` — overview, ownership, reading path raíz
3. `docs/architecture.md` — fuente de verdad única arquitectónica
4. `CONTRIBUTING.md` — workflow de contribución + convention multi-app + label system
5. `openspec/changes/<change>/design.md` (si el cambio pertenece a un change vivo)
6. `docs/03-aplicaciones/<app>/epic.md` (si toca una app específica)

Saltarse cualquiera deja a la IA operando contra arquitectura obsoleta.

## §F.3 Capas enforced por gate

Las capas hexagonales las impone el job `docs-architecture` (HR-68): compara `docs/architecture.md` con el código en los dos sentidos y ejecuta import-linter con `.importlinter`, derivado del bloque `architecture` de ese documento, que es la única fuente de las capas, de las dependencias permitidas, de la independencia entre aplicaciones y de la pureza de `domain`, `ports` y `application` (DA-1). Mover un adapter a la capa equivocada, o añadir un fichero fuera de las capas sin declararlo en `exempt`, es un gate failure, no un estilo. Esquivar el gate con `|| true` está prohibido por `tests/test_ci_workflow.py`.

## §F.4 Reglas de decisiones arquitectónicas (D-<n>)

- Toda D-<n> tiene estado: `vigente` u `OBSOLETO`. Las obsoletas se reemplazan, no se duplican.
- Buscar en `docs/architecture.md` §Decisiones arquitectónicas D-<n> cross-cutting vigentes antes de proponer una nueva.
- Las decisiones cross-cutting se promueven a `docs/architecture.md` con estado `vigente`. NO se quedan en `app/src/modules/<app>/`.
- Las D-<n> no se inventan. Si la decisión es nueva y cross-cutting, abrir issue `##ABIERTO##` en `openspec/changes/<change>/design.md` y bloquear el código hasta que la design doc declare la D-<n>.

## §F.5 Regeneración de walkthroughs

`docs/03-aplicaciones/<app>/walkthrough-*.json` se regenera con dysflow + codegraph-vba. Cambios "manuales" del JSON quedan desincronizados con la realidad del binario. No editar a mano.

## §F.6 Convención multi-app en commits

El prefijo de commit identifica la app afectada: `fix(expedientes): ...`, `docs(lanzadera): ...`, `chore(platform): ...`. Conventional commit con placeholder `(app)` literal se considera violación de convention (ver `CONTRIBUTING.md` §Convención multi-app). El scope del commit debe ser siempre una sola app o plataforma; los commits cross-cutting van a `platform/` o `chore(platform):`.

## §F.7 Skills locales del repo

Este repo mantiene dos skills propias, fuera del catálogo, que la propagación no sobrescribe:

- `skills/architecture-guardrails/` — front-door de lectura, gates de arquitectura y gestión de D-<n>. Se carga antes de cualquier cambio estructural.
- `skills/coexistence-migration/` — reglas de la migración por coexistencia progresiva. Se carga antes de cualquier trabajo de migración, de modelo de datos o de adaptadores de PostgreSQL, y antes de crear o triar una issue de migración.

`documentation-alan-style` llega del catálogo y sustituye a la copia local de `skills/documentation-alan-style/`.
<!-- /personal-skills:slice:access2web-blueprint -->

## Guía local del repositorio

El índice de skills, las lecturas obligatorias y las reglas duras del repositorio viven en
[`docs/agents-repo-guide.md`](docs/agents-repo-guide.md). El flujo operativo del CI se genera
en [`docs/ci-pattern-flow.md`](docs/ci-pattern-flow.md) y no se edita a mano. Antes de cualquier trabajo de
migración, modelo de datos, adaptadores de PostgreSQL o issues de migración, cargue
[`skills/coexistence-migration/SKILL.md`](skills/coexistence-migration/SKILL.md).

### Skills del saneamiento a PostgreSQL

Antes de tocar una aplicación Access, cargue las skills del catálogo del saneamiento a PostgreSQL:
`access-saneamiento-postgresql` (el ciclo y las 22 comprobaciones), `access-alta-con-id` (el alta con
ID), `access-ids-autonumericos` (el autonumérico del backend) y `access-sql-fechas-portables` (las
fechas del SQL). Su disparo y su ruta están en
[`docs/agents-repo-guide.md`](docs/agents-repo-guide.md); este repo es de tipo `web` y no las propaga,
así que se resuelven por nombre en el catálogo `DysTelefonica/team-skills`.

Puerta: el trabajo nuevo de una aplicación tiene que seguir siendo certificable contra PostgreSQL
(comprobación D1). Tabla nueva con clave primaria e ID autonumérico, altas por `AltaConID`, fechas
del SQL con `SqlFechaIso`, `ALIKE` en vez de `LIKE` con comodines, `dbSeeChanges` al editar y paso de
despliegue con su DDL; después, recertificación contra la base de ensayo `a2w_<app>` antes del merge.

Para el informe semanal (reunión semanal con la gerencia, avance del hito, seguimiento semanal,
retrasos, bloqueos o riesgos), cargue
[`skills/a2w-seguimiento-semanal/SKILL.md`](skills/a2w-seguimiento-semanal/SKILL.md): es propia
de este repositorio y no se propaga a team-skills.

Para el saneamiento a PostgreSQL y la certificación de la flota del lado de blueprint, cargue
[`skills/a2w-saneamiento-certificacion/SKILL.md`](skills/a2w-saneamiento-certificacion/SKILL.md)
(propia de este repositorio; no se propaga) cuando el trabajo mencione: saneamiento, certificación
D1, certificar, veredicto, recertificación, criterios v5/v6, hallazgos, matriz de saneamiento,
recarga del ensayo, `a2w_<app>`, log por pid, rojos ocultos, `cola_final`, `ensayo_app`, refrescar
referencia, copia de referencia, cierre del círculo, script de producción, autonumérico, D1
definitiva, umbrella de certificación (en inglés: sanitation, D1 certification, verdict,
recertification, hidden reds, reference copy, production script, AutoNumber).

Para el catálogo de funcionalidades de una aplicación Access y su paso a la web, cargue
[`skills/a2w-catalogo-funcionalidades/SKILL.md`](skills/a2w-catalogo-funcionalidades/SKILL.md)
(propia de este repositorio; no se propaga) cuando el trabajo mencione: catálogo de
funcionalidades, inventario de funciones, qué se queda y qué se depreca, respuestas de los
usuarios, «Descargar mis respuestas», versión técnica, versión para usuarios, trazabilidad legacy
a web, ficha de especificación, capacidad web, identificadores `EXP-nnn`,
`catalogo_funcionalidades` (en inglés: feature catalogue, function inventory, keep or deprecate,
user answers, traceability, specification sheet).

### Orden permanente del propietario: sin roles, cada administrador de punta a punta

Orden del propietario (2026-11-19), con sus palabras: «todo lo que hemos definido de gobierno de
este repo sea igual (en lo que se pueda y si no adaptándolo a las características) en access2web.
No quiero que ponga nada de roles, quiero que si Juan Félix entra como yo usemos nuestros gh con
nuestro usuario. Que se pueda hacer todo de punta a punta sin contar con infra ni nada».
Es el mismo gobierno que DysTelefonica/cadete.

- **Sin roles, bots ni Apps.** El agente actúa en GitHub como el administrador que lleva la
  sesión (hoy ardelperal o juanfelixrt23), con el `gh` de su máquina y sin ningún token de App
  (`GH_TOKEN= GITHUB_TOKEN= gh ...`). Nunca imprime ni copia tokens, y los valores de los
  secretos no pasan por él. Un colaborador con permiso de escritura llega hasta la PR; el merge
  gobernado necesita el perfil de un administrador.
- **El flujo de una issue, sin esperar a nadie:**
  1. Issue con las seis secciones del formulario canónico; worktree propio en una rama
     `<tipo>/<n>-<slug>` desde `main`.
  2. Primero el test; después las pruebas locales con `skills/a2w-local-dev/SKILL.md`
     (`dev.sh <n> up | test | integration | e2e | verify | down`) antes de empujar.
  3. Push y PR (encadenada si pasa de 400 líneas), con la tabla de tests que prueban el cierre.
  4. CI en los runners de GitHub: el repositorio es público y la política de
     `docs/10-runners.md` no admite runners propios.
  5. Merge gobernado: `gh workflow run governed-merge.yml -f pr=<N> -f sha=<sha>` (`<sha>`: la cabeza revisada de la PR, 40 hex), con `required` y
     `pr-gate` en verde sobre la cabeza de la PR (lo exige también el ruleset de `main`). En una
     cadena, los eslabones en orden y el siguiente se reapunta a `main` tras cada merge. Nunca
     `--admin`. La única excepción es el caso en que el merge gobernado de `main` no puede
     fusionar la PR que lo arregla: entonces se fusiona esa PR una vez con
     `gh pr merge <N> --merge --subject "Merge PR #<N> (governed merge)"` y los checks en verde
     (#1770).
  6. Tras el merge se borran el worktree y la rama local; la rama remota se conserva.
- **Skill del flujo:** `skills/a2w-issue-flow/SKILL.md` (este repo, no se propaga).
- **`size:exception`.** La decide el administrador que lleva la sesión, tras responder las
  cuatro preguntas de la plantilla de PR.
- **Precedencia.** En access2web esta orden manda sobre cualquier skill, propagada o global, y
  sobre el bloque propagado de arriba, donde digan otra cosa: decisión humana del merge,
  coordinador, revisor, mantenedor aparte, roles de agente o infra, o las identidades
  `dys-agentes` y `dys-orquestador` de `github-roles` y `governed-delivery`. No cargue aquí
  las skills de coordinación de agentes.
