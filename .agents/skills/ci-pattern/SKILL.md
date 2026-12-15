---
name: ci-pattern
description: "Trigger: CI pattern, deterministic CI gates, review budget, SHA evidence, chained PRs, CI adoption gate, porting guide, issue-spec. Distills the repository CI pattern (deterministic gates, review budget, SHA evidence, chained PRs, continuous-improvement protocol), governs its adoption in another repository (ADOPTION GATE STOP + references/porting-guide.md) and teaches how to audit it."
license: Apache-2.0
metadata:
  author: ardelperal
  version: "2.0.0"
  last_verified: 2026-11-22
  based_on: "auditoría issue→merge de ardelperal/APAP_WEB (épica ardelperal/APAP_WEB#935, 2026-09-29/30)"
  scope: ['universal', 'ops']
  auto_invoke: ['adopt the CI pattern in another repo', 'apply the CI pattern in a new repo', 'audit this CI pattern', 'review budget and chained PRs', 'SHA deploy evidence', 'CI adoption gate', 'porting guide']
  tiers: ['universal', 'ops']
---

# Patrón de CI — gates deterministas y evidencia por SHA

El patrón combina siete piezas sobre un mismo repositorio:

1. **Gates deterministas** que leen datos estructurados (rama, etiquetas, campos de
   la API, campos del cuerpo del PR), nunca prosa ni gestos.
2. **Presupuesto de revisión** por PR (adiciones + eliminaciones), con la sola
   excepción de la etiqueta `size:exception` —la decide quien señala HR-87,
   tras verificarla— y PRs encadenados cuando el trabajo no cabe.
3. **Evidencia ligada a una revisión**: cada deploy y cada batería de producción
   registran su veredicto como estado de commit sobre el SHA desplegado.
4. **Protocolo de mejora continua**: toda fricción se registra con evidencia, se
   arregla por el pipeline y se destila en regla; la recurrencia dispara
   automatización.
5. **Release con evidencia**: releases como tags semver anotados, hotfix con
   bump de PATCH y deploy inmediato, y post-mortem blameless tras todo
   incidente de producción (HR-19 a HR-21).
6. **Gobernanza de orquestación**: toolchains pineadas para medir y suite
   aislada del entorno local (HR-26, HR-28).

El catálogo destilado y el veredicto de gates viven en `references/`; los parámetros portables, en `assets/parameters.md`. La ubicación actual de los scripts de implementación de referencia se declara en `assets/parameters.md`.

**Frontera de alcance.** Este patrón cubre el gobierno de CI del repositorio: gates
deterministas, presupuesto de revisión, evidencia por SHA, cadena de PRs, release y post-mortem. La autoridad de review —desarrollo dirigido por recibos (RDD): linajes, recibos, rondas de jueces, sobres de consentimiento, presupuestos de corrección y acknowledgement— es capacidad del harness `gentle-ai`; este patrón la asume instalada
y no la re-implementa ni la documenta como propia. La memoria persistente es capacidad
de `engram`. Son los únicos dos harnesses externos que el patrón presupone.

## §1 Activation

### GATE DE ADOPCIÓN (STOP)

Antes de aplicar este patrón en un repositorio NUEVO: completar `references/porting-guide.md`
fase por fase (inventario read-only → auditoría del mecanismo de propagación REAL →
aislamiento de entorno → gobierno viejo y nuevo en el MISMO PR → contratos cableados →
primer PR real como acceptance test). El checklist es determinista: cada fase cierra
con el gate `ci-pattern adoption check --phase N` = 0 (HR-45, HR-46) y la IA no decide
el orden ni cuándo ha terminado. Sin ese checklist completado y verificado: NO se
delega trabajo, NO se toca el repo destino, NO se abre PR. Excepción: ninguna.

Anclaje: la adopción en Cadete (2026-09-30/10-01) aplicó el patrón sin el
checklist y produjo 18 fallos falsos de batería, 3 diagnósticos erróneos
(issue ardelperal/APAP_WEB#1130 cerrada con corrección), 5 prescripciones
rotas, una premisa de propagación falsa y una colisión de shared-checkout
(post-mortem: `docs/postmortems/2026-09-30-ci-pattern-adoption-cadete.md` en
`ardelperal/APAP_WEB`). Este gate existe para que ese modo de fallo sea
estructuralmente imposible.

Cargue esta skill cuando:

- Vaya a **adoptar o auditar este patrón de CI en otro repositorio** (inventario de gates, medición, instalación, validación real).
- Abra, espere o revise **PRs bajo este patrón**: etiquetas al crear, presupuesto, cadena de PRs, cierre de issue, merge con evidencia.
- Deba **clasificar un rojo de CI** o decidir entre push, rerun o dispatch.
- Toque **evidencia de deploy**: estados por SHA, smoke de producción, baterías.
- Vaya a **destilar una fricción nueva** en regla del playbook.
- Deba **delegar u orquestar trabajo concurrente** entre actores (worktrees por
  actor, esperas de CI, verificación en vivo de prescripciones).
- Deba **cortar un release o un hotfix** (tag semver, notas de release,
  playbook de deploy por release).
- Toque un **incidente de producción** (issue, fix, deploy inmediato,
  post-mortem blameless, action items como issues).

No la cargue cuando:

- Escriba tests de aplicación o decida su capa (eso es la skill local de testing
  del consumer, parámetro 12).
- Toque auth, CSRF o secretos de la aplicación (eso es la skill local de
  seguridad del consumer, parámetro 12).
- Ejecute la batería e2e de producción (eso es el runbook e2e del consumer,
  parámetro 11; esta skill solo gobierna cómo se registra el veredicto).

Fuentes normativas:

- `references/fricciones.md` — catálogo destilado con antídoto.
- `references/porting-guide.md` — checklist de pre-vuelo de la adopción, fase
  por fase; su cumplimiento es lo que el GATE DE ADOPCIÓN exige.
- `references/gate-verdicts.md` — veredicto por gate con evidencia.
- `references/integrated-tree-evidence.md` — evidencia de que el árbol integrado es el árbol probado.
- `references/benchmark-gentle-ai.md` — ideas contrastadas de otro CI.
- `assets/parameters.md` — los parámetros que se extraen por repo.
- `references/incidents.md` — ejemplo destilado de hotfix y
  post-mortem blameless sobre un incidente real.

## Uso desde una IA — CLI `assets/bin/ci-pattern`

El adoptador/verificador determinista del patrón vive en `assets/bin/ci-pattern`
(relativo a la raíz de la skill; se resuelve igual en el catálogo canónico
`DysTelefonica/team-skills` y en cualquier mirror). Su contrato normativo es
`references/cli-spec.md`: §1 lista cada comando con su contrato y sus códigos
de salida, y §9 da la receta completa de uso (el flujo de comandos, sus
variantes y las frases de disparo). Su salida está diseñada para ser leída por
un agente (terse, estructurada, accionable).

## §2 Hard Rules

- **HR-1 — Los gates `MUST` leer datos estructurados** (nombre de rama, etiquetas,
  campos de la API, campos del cuerpo del PR) y `MUST NOT` deducir nada de prosa,
  gestos ni etiquetas aplicadas tarde. (evidencia: R2; fricciones F-004, B4; gate: `assets/branch-name/check_branch_name.py`, que lee el nombre de rama como dato: la regex es el parámetro P01, el nombre completo `MUST` casar con ella, una rama fuera de la convención avisa sin bloquear —team-skills#1093, R10— y una entrada vacía o ilegible sale 2)
- **HR-3 — Un gate `MUST` fallar en voz alta cuando no ha medido** y `MUST NOT`
  imprimir «OK» sin ejecución real detrás. (evidencia: R4; fricción A9; gate:
  `assets/workflow-policy/check_workflow_policy.py`)
- **HR-4 — Todo job que gatea el merge `MUST` tener paridad local: cada comando
  que el CI ejecuta en ese job, con las mismas opciones/flags que el CI le
  pasa, se reproduce desde el punto de entrada local declarado en la política,
  con los comandos CI-only declarados como datos de excepción con `reason`
  (fail-closed: un comando CI-only sin excepción declarada, o ejecutado con
  opciones/flags distintas a las que el local declara, es violación)**; el
  autor `MUST` ejecutar el punto de entrada completo antes de cada push.
  Complemento (#865): el subcomando ``ci-pattern pr preflight`` corre los
  veredictos de governance (rama, cuerpo, enlace a la issue,
  HR-64 y ``adoption check --phase 5``) reusando los gates en
  proceso antes del push, sin red cuando no se pasa ``--issue`` ni
  ``--with-adoption``. Complemento (#917): cada exclusión puede declarar
  ``requires`` (capacidades de un vocabulario cerrado: ``docker``, ``runner``,
  ``network``, ``credentials``) y la política declara ``local.capabilities``
  con lo que tiene el entorno local; el gate falla si el entrypoint local
  ejecuta un comando que exige una capacidad no declarada. Declarar
  ``requires`` no exime de ``side`` ni de ``reason``.
  (evidencia: R5; F-001, B3; friccion F1 #396; enmienda
  DysTelefonica/team-skills#156, #396, #865; gate:
  `assets/local-ci-parity/check_local_ci_parity.py` y módulo
  `assets/bin/pr_preflight.py`)
- **HR-6 — Las etiquetas del PR `MUST` aplicarse en el comando de creación**
  (higiene del autor): aplicadas tarde, alguien tiene que reejecutar o empujar
  para que el gate lea el dato nuevo, y esa higiene `MUST NOT` tratarse como
  evaluación del gate — lo que se evaluó fue el PR sin las etiquetas (HR-31).
  (playbook regla 2)
- **HR-7 — Solo el PR punta de una cadena `MUST` llevar `Closes #<issue>`**; los
  intermedios llevan `Refs` más la etiqueta de cadena, la rama se nombra
  `<tipo>/<N>-<slug>`, el autor `MUST` verificar `closingIssuesReferences` tras
  crear el PR y `MUST NOT` escribir palabras de cierre en el título. Desde #1172
  el gate lo AVISA y no bloquea; el enlace a la issue lo sigue exigiendo HR-54.5.
  Desde #1190, una cadena nueva (`- chain:` en la punta) avisa de los `Refs` sin `Closes`. (R2; B11; playbook reglas 3-4)
- **HR-10 — La evidencia de deploy o batería `MUST` registrarse sobre el SHA de la
  revisión desplegada** (estado de commit por SHA) y `MUST NOT` colgar de una
  variable global ni de la rama por defecto. (R6; ardelperal/APAP_WEB#1082; gate: `assets/deploy-evidence/check_deploy_evidence.py`, que lee la política y exige que cada job de evidencia declarado la publique con una expresión de SHA explícita; HR-18 cubre su estado vacío)
- **HR-11 — Toda fricción `MUST` registrarse con evidencia (PR, issue, run o
  `fichero:línea`)**, arreglarse por el pipeline normal y destilarse en regla con
  su ternario completo; la segunda ocurrencia `MUST` disparar automatización, no
  otro arreglo manual. Cuando lo que falla es la propia skill en un consumer,
  el registro viaja a `DysTelefonica/team-skills` con `report-friction`
  (clasificación explícita, saneado y deduplicación por huella; el comentario de
  ocurrencia lleva el recuento y la segunda ocurrencia marca la etiqueta no
  protegida `friction:recurrent`). (R14; protocolo de mejora continua)
- **HR-13 — Los mensajes de un gate `MUST` describir la causa real** y, cuando el
  fallo depende de un dato que el autor no puede corregir, `MUST` decirlo y ofrecer
  una vía manual auditable. (R10; B4, B11)
- **HR-14 — Los commits `MUST` ser conventional y sin atribución de IA**:
  regla del contrato raíz del repo destino (`AGENTS.md`); este patrón no la
  duplica — el gate `assets/pr-contract/check_pr_contract.py` la aplica. Un
  commit de merge no se juzga por el asunto conventional —la regla mide los
  commits de trabajo, no la sincronía—, porque la disciplina de cadenas manda
  sincronizar con `git merge origin/main` y nunca con rebase (#333).
  Los patrones de atribución se casan con límite izquierdo: la marca no puede
  ir pegada a un carácter de palabra ni a un guion, de modo que una palabra que
  *contiene* el patrón —«regenerated with», «No-Co-Authored-By:»— no es
  atribución, y el trailer real —solo o tras un emoji— sí lo es. El límite se
  aplica al compilar cada patrón, no a cada cadena, así que la lista
  `ai_attribution_patterns` que declara cada consumer queda cubierta sin editar
  su política. Los tres marcadores por defecto se listan en el ejemplo de
  política del asset, no aquí: citarlos en prosa los arrastra a los mensajes de
  commit, que es exactamente lo que este gate mide (#944).
  La asistencia de IA se declara en el cuerpo del PR, en la sección `## Asistencia de IA`
  (no vacía; «ninguna» vale): la comprueba el gate como `ai_disclosure` (#876). Desde
  #1093 (R9) es un aviso: sin la sección el PR avisa y no sale en rojo.
  (COL3; regla del repo)
- **HR-15 — Los ratchets `MUST` ser shrink-only** (rechazan lo nuevo, aceptan el
  inventario actual, regeneran baseline con un comando). Toda entrada de gate
  que un PR puede editar (baseline, policy file, allowlist) `MUST` compararse
  contra la copia de la rama base, y toda relajación — una cifra que sube o
  una entrada añadida a un manifest declarado — `MUST` llevar un campo de
  datos explícito con motivo y referencia, validado por el propio gate, y
  `MUST NOT` aceptarse sin él; en cadenas, la baseline sube en el slice
  aditivo y baja en el que consume, el slice aditivo lleva el mismo campo de
  relajación, y el fixture que un slice necesita `MUST` viajar en ese slice.
  Los hallazgos llevan la misma lógica: lo que el PR no añade no bloquea (#1172).
  (T2; playbook regla 12; team-skills#135; fricciones D3; gate:
  `assets/ratchet/check_ratchet.py`; para baselines declaradas como
  constantes en los scripts de gate: `assets/ratchet/check_baseline_relaxation.py`,
  `assets/required-suites/check_required_suites.py` para las suites obligatorias y sus aceptaciones sin ejecutar; team-skills#974)
- **HR-16 — Las huellas de secretos y las baselines de gates `MUST` anclarse a
  identificadores estables** (SHA de contenido o ruta), nunca a números de línea
  mutables que rompen el gate en el primer reordenado. (seguimiento
  ardelperal/APAP_WEB#1112; gate: `assets/ratchet/check_ratchet.py`)
- **HR-18 — Una medición degenerada no es un pase.** Un gate `MUST NOT` dar verde en silencio sobre un sujeto vacío: o sale 2 (fallo cerrado) o declara el estado vacío con una línea que lo nombra. Lo aplican el readback del host, cuando el contrato no declara nada que verificar y los snapshots no muestran nada (`main()` de `assets/host-readback/check_host_drift.py`, sale 2), y la evidencia de deploy, cuando `evidence_jobs` está vacío: sale 0 con una línea que dice que el repo no tiene deploys (`main()` de `assets/deploy-evidence/check_deploy_evidence.py`, rama de `evidence_jobs` vacío). (gate: `assets/host-readback/check_host_drift.py`, `assets/deploy-evidence/check_deploy_evidence.py`)
- **HR-19 — Todo release `MUST` ser un tag semver anotado** (`vMAJOR.MINOR.PATCH`)
  con GitHub Release asociada y marcada `Latest`; los prereleases
  (`vX.Y.Z-rc.N`) `MUST` quedar excluidos de la estable (`v*-*`), y las notas de
  release `MUST` ser concisas (qué cambió + enlace al issue o post-mortem), sin
  enterrar nunca la causa raíz del incidente. (incidente de pérdida de datos;
  `references/incidents.md`; gates del tag y de su CI en verde:
  `assets/release-gate/check_release_tag.py`, `assets/release-gate/check_release_ci.py`)
- **HR-20 — Todo hotfix `MUST` aterrizar primero en main** y salir como bump de
  PATCH con deploy inmediato tras el merge; el fix `MUST NOT` vivir solo en una
  rama paralela ni esperar al próximo release regular. (incidente de pérdida de
  datos; `references/incidents.md`; gates del ancestro y de la CI del tag:
  `assets/release-gate/check_release_tag.py`, `assets/release-gate/check_release_ci.py`)
- **HR-21 — Todo incidente de producción `MUST` cerrar con post-mortem
  blameless** en la ruta de post-mortems del consumer (parámetro 9;
  secciones: Timeline UTC / Impact / Root cause / What worked / What failed),
  con causas de sistema y nunca de personas, y cada action item `MUST`
  abrirse como issue de GitHub con owner. **Incidente** es un fallo observado en
  producción (caída, degradación, pérdida o corrupción de datos, explotación) o
  un defecto propio que llegó a producción; **no** lo es el hotfix preventivo por
  un aviso externo o por el fin de soporte de un componente **sin fallo
  observado**: no exige post-mortem y se traza en la issue `type:bug` y en las
  notas, que citan el aviso (`references/incidents.md`; decisión del dueño,
  2026-10-23). La excepción pide las dos condiciones a la vez: con explotación o
  degradación hay incidente y post-mortem. La trazabilidad del incidente `MUST`
  repartirse en **cuatro niveles enlazados por identificadores** —ID de
  incidente, número de ticket, SHA, ejecución de CI, issues, PRs y nombres de
  sistemas; identificadores sí, contenido de datos personales no—: **(1) el
  post-mortem**, con el qué pasó y sus identificadores; **(2) el registro
  operativo**, con el detalle técnico que hace falta para seguir atendiendo
  los tickets abiertos (IPs, hostnames, comandos, logs, cronología fina y el
  siguiente paso de cada ticket) en la ruta que declara el consumer (parámetro
  24; por defecto, el mismo repositorio en
  `docs/incidents/<AAAA-MM-DD>-<slug>.md`, y un repositorio de operaciones
  aparte es opcional); **(3) los secretos** —credenciales y tokens— en el
  gestor de secretos declarado (parámetro 25), nunca en git, ni siquiera en un
  repositorio privado; y **(4) los datos personales y las conversaciones con
  terceros**, que se quedan en el sistema de tickets y se referencian por su
  número. La evidencia `MUST` citarse con su `sha256` y su ubicación de acceso
  controlado, y lo redactado `MUST` marcarse de forma explícita (`[IP interna
  redactada]`), nunca borrarse en silencio. El gate de la fase 5 `MUST`
  bloquear secretos y datos personales en el post-mortem y en el registro
  operativo, y la evidencia declarada sin hash ni ubicación; las IPs, los
  hostnames y los comandos internos están permitidos (el repositorio es
  privado y lo ven las mismas personas). (canon del sector, precedente GitLab
  2017; `references/incidents.md`; decisión del operador, 2026-10-06;
  DysTelefonica/team-skills#322; gate: `assets/bin/ci-pattern adoption check --phase 5`; alerta de liveness: `assets/gate-liveness/check_gate_liveness.py`, que comprueba que un gate fail-closed bloqueado dispara un aviso con umbral de horas y que cada gate de `required_jobs` tiene su job, para que una parada no pase días sin señal)
- **HR-26 — Todo gate que compara números `MUST` medir con la toolchain
  versionada que lo juzga en CI** (pin de versiones en la stack de medición o
  re-medición por la toolchain del juez) y `MUST NOT` comparar una medición
  local con un baseline producido por otra versión: cobertura y baselines no
  son comparables entre toolchains. (baseline local 11503 vs runner 11559 por
  xdebug sin pinear; gate: `assets/workflow-policy/check_workflow_policy.py`)
- **HR-28 — El entorno de la suite `MUST` aislar del `.env` local del
  desarrollador, y el gate de aislamiento `MUST` declarar su dominio y fallar
  fuera de él**: un `.env` gitignored en la raíz filtra sus variables
  (p. ej. `APAP_*`) a `Settings` y rompe tests solo en local; si el
  aislamiento no existe todavía, los rojos ambientales `MUST` documentarse
  como fallo de entorno, nunca como defecto de código. El gate declara
  además las extensiones que escanea (`DOMAIN_EXTENSIONS`: `.sh`, `.py`) y
  `MUST` fallar en voz alta, nombrándolos, si el árbol de suites contiene
  ficheros de CÓDIGO de otro lenguaje que el contrato no excluya
  explícitamente (`excluded_extensions` del allowlist versionado): un sujeto
  incompleto no es un pase, y ampliar el dominio con un escáner nuevo `MUST`
  hacerse ADEMÁS de ese fallo, nunca en su lugar. Las menciones literales de `.env` que son DATO (fixtures que escriben un
  `.env` en tmp_path, aserciones sobre `.gitignore`) se declaran por fichero
  en `dotenv_data_files` con motivo, y esa exención solo cubre la mención:
  un cargador o una lectura de entorno sigue siendo hallazgo. Una exención
  que ya no hace falta falla como `HR-28 STALE`. `templates.env` (acceso a
  atributo) y `postgresql://dotenv` no son lectura (DysTelefonica/team-skills#635).
  (5 rojos ambientales locales por el `.env` de la raíz, 2026-10-01;
  DysTelefonica/team-skills#315; gate: `assets/env-isolation/check_env_isolation.py`)
- **HR-29 — El agregador de jobs requeridos `MUST` verificar la paridad de los
  tres conjuntos que lo sostienen**: `jobs(workflow) − {agregador}`, el `needs`
  del agregador y el conjunto conocido por el evaluador `MUST` ser iguales; una
  clave de `needs` que el evaluador no conozca `MUST` contarse como violación y
  `MUST NOT` ignorarse, y un job excluido a propósito del agregado se declara
  como dato con su motivo, nunca por omisión. Al añadir, renombrar o eliminar un
  job, los tres conjuntos se actualizan en el mismo PR: un job cableado en
  `needs` y ausente del conjunto conocido, o añadido al workflow sin cablear,
  queda fuera de todo veredicto y el agregador sale limpio con un fallo real
  dentro. (team-skills#133; derivada de la lectura del código del agregador de
  origen, 2026-10-01; fricciones D1; gate: `assets/required-jobs/check_required_jobs.py`, que evalúa el agregador sobre `needs` y la política, y `assets/required-jobs/check_parity.py`, que compara los tres conjuntos)
- **HR-30 — Un nombre de check requerido `MUST` publicarse solo desde un evento
  que evalúa el PR**; en cualquier otro evento (`push`, `workflow_dispatch`,
  `schedule`) el job `MUST` publicar bajo otro nombre de contexto o fallar, y
  `MUST NOT` emitir éxito sin haber evaluado el PR: un verde requerido que no
  evaluó es un falso verde indistinguible del bueno y anula la protección de
  rama. (team-skills#134; derivada de la lectura del código de origen,
  2026-10-01; fricciones D2; gate: `assets/workflow-policy/check_workflow_policy.py`)
- **HR-31 — Un gate que lee datos mutables del PR o de la issue enlazada
  (cuerpo del PR, etiquetas, estado y etiquetas de la issue) `MUST` reejecutarse
  cuando esos datos cambian**, o su verde `MUST` invalidarse reevaluando el gate
  en el momento del merge. Límite honesto: un cambio en la issue enlazada no
  dispara eventos del PR en el host, así que para ese dato la reevaluación en el
  merge no es opcional — la regla `MUST NOT` prometer un disparador que no
  existe. Un verde que sobrevive a la edición del cuerpo o de una etiqueta no
  certifica nada. (team-skills#134; derivada de la lectura del código de origen,
  2026-10-01)
- **HR-32 — Todo control —gate, auditoría, workflow programado o control
  compensatorio— `MUST` tener un test de comportamiento que ejecute su lógica
  contra un fixture que viola la regla y observe el veredicto de fallo**; un
  test que solo comprueba subcadenas del fuente de un workflow o de un script
  `MUST NOT` contarse como evidencia del control, y un control compensatorio
  de una carencia del host `MUST` cumplir el mismo baremo que un gate. Los
  tests de cableado de workflow no se prohíben: dejan de contar como prueba
  del control. Extiende a los controles fuera del harness la exigencia de
  `deterministic-quality-harness` de observar cada gate saliendo con `1` ante
  una violación real; no la sustituye ni la copia. (team-skills#136; derivada
  de la lectura del código de origen, 2026-10-01; fricciones D7; gate: el
  test de comportamiento del propio control — ver
  `assets/audit-issue-to-merge.md` bloque 2, fila HR-32)
- **HR-33 — Toda exención de gate `MUST` concederse por identidad verificable**
  — actor verificado por el host **y** origen de la rama en el mismo
  repositorio que el gate juzga — y `MUST NOT` concederse por un prefijo de
  texto del nombre de rama ni por cualquier otro dato que el autor elige:
  nombrar la rama con el prefijo exento no puede bastar para saltarse el gate.
  Las ramas generadas por la plataforma (reversión, bots de actualización de
  dependencias, ramas de propagación) son un caso de la regla, no una excepción:
  se admiten porque actor y origen constan en la lista de datos del parámetro
  16, y la exención que un prefijo concede sin mirar el actor es una brecha, no
  una exención. La regla no nombra prefijos, bots ni ecosistemas concretos: son
  datos del parámetro 16. (team-skills#137; derivada de la lectura del código
  de origen, 2026-10-01; fricciones D8; gate:
  `assets/exemptions/check_exemptions.py`)
- **HR-34 — Toda regla de gobierno declarada en la documentación —etiqueta,
  nombre de check requerido, método de merge, ruleset y flag de protección—
  `MUST` contrastarse contra la API del host mediante un drift check de solo
  lectura y `MUST` clasificarse como `host-enforced` o `documented-only`**;
  la capacidad del host por área —`host_capabilities` (`available` o
  `unavailable` para `branch_protection`, `rulesets` y `required_checks`) en
  el contrato del host— es dato verificado por la relectura en ambas
  direcciones: el `403` de plan de un repo privado sin Pro se registra
  `unavailable` (evidencia, no error) y una contradicción es drift. La
  tercera clase `runner-enforced` designa un control que aplica un workflow
  que corre en un runner propio declarado —`runner.label` en el contrato del
  host— y que, ante una violación, actúa y deja evidencia; solo se acepta en
  un área cuya capacidad sea `unavailable`, exige fixture violador y receta
  HR-32, y una regla `runner-enforced` en un área que el host sí aplica —
  etiquetas y ajustes de merge— es drift;
  la regla sin enforcement en el host es `documented-only` y `MUST NOT`
  describirse como gate. El check compara el contrato declarado con
  instantáneas JSON de las respuestas de la API (la red queda fuera del
  ejecutable), nunca muta el host ni prueba una escritura para descubrir
  permisos, y ante instantánea ausente o ilegible falla en voz alta (HR-3).
  Los principios de clasificación y verificación en vivo son de
  `repository-delivery-governance`; esta skill aporta el paso de adopción y
  el ejecutable (`assets/host-readback/`). (team-skills#138; API del host
  de origen, 2026-10-01; fricciones D9; gate de la relectura: `assets/host-readback/check_host_drift.py`; controles `runner-enforced`: `assets/runner-controls/check_force_push_guard.py` (force-push y borrado de ramas protegidas), `assets/runner-controls/check_governed_merge.py` (merge gobernado), `assets/runner-controls/check_push_compliance.py` (detective post-push), `assets/runner-controls/check_push_backup.py` (auditor de respaldo con estado, #1940) y `assets/runner-controls/check_runner_binding.py` (binding entre la declaración y los workflows))

Cada HR de esta lista figura en este SKILL.md y su clase de enforcement y la
evidencia actual están registradas en el bloque 2 de
`assets/audit-issue-to-merge.md` (matriz de enforcement con la clase
`documented-only` / `locally-validated` / `CI-enforced` / `host-enforced` /
`manual` y la ruta del activo que la sostiene).

Las HR-7, HR-14, HR-31, HR-84 y HR-88 están gobernadas por el gate
`assets/pr-contract/check_pr_contract.py` (Closes
solo en la punta de cadena, excepciones como dato, commits convencionales
sin atribución de IA, re-ejecución en edited/labeled/unlabeled). HR-7 avisa de cada cierre y bloquea `Refs #N` con cierre del mismo `#N` desde #1613 (sustituye a #1172). La etiqueta `type:*` del PR dejó de ser gate (#1093, R1): la llevan los agentes por costumbre. Desde #1726 (HR-93) el tipo de la PR sale de su título convencional: la etiqueta es opcional y, si contradice el título, manda el título. La clave opcional `checks` de la política (`{comprobación: true|false}` sobre `closes`, `chain_context`, `issue_links`, `closure_tests`, `docs_evidence`, `budget`, `commits`, `ai_disclosure`, `commit_identity`, `deleted_tests`, `pr_title`) apaga comprobaciones sueltas para adoptar el contrato de forma incremental (DysTelefonica/team-skills#735): sin `checks` están todas activas; `chain_context`, `ai_disclosure`, `closure_tests` y `docs_evidence` son avisos desde #1093 (R3, R9, R1): no bloquean, y su clave solo apaga el aviso; un nombre desconocido, un valor no booleano o las once apagadas salen 2 (HR-3), y las apagadas se listan por `stderr`. El gate no ejecuta `git`: el workflow genera los datos del rango y se los pasa por fichero (`--changed-files`, `--numstat-file`, `--commits-file`, `--tracked-files`); cada comprobación activa exige el suyo y su ausencia sale 2 (DysTelefonica/team-skills#753). La excepción es `--diff-file` de HR-88: es aviso, y sin él la regla no se mide y lo dice por `stderr`. El cuerpo se lee **vivo por API** cuando se juzga el evento real de Actions (`--event-file` es `GITHUB_EVENT_PATH`, el payload es de un `pull_request` y hay `GITHUB_TOKEN` o `GH_TOKEN`): el payload queda congelado al abrir el PR y un PR editado después se juzgaría con el cuerpo viejo (#996). `PR_CONTRACT_USE_LIVE_API=0` es el opt-out, `=1` fuerza la API en cualquier caso, y con la API caída o rechazada el gate falla cerrado (exit 2). Quien invoca el gate con su propio fichero de evento (preflight local, propagador, parity) conserva la lectura del payload.

- **HR-39 — Un gate requerido por PR `MUST` ser función del diff y de entradas
  versionadas, y `MUST NOT` depender de un estado externo que cambia solo**
  (bases de avisos, registros, servicios): el gate cuyo veredicto depende de
  ese estado `MUST` ejecutarse de forma programada sobre la rama por defecto
  y, además, en los PRs que tocan los manifiestos relevantes —lista de rutas
  en datos, parámetro 22—; su rojo programado `MUST` abrir una issue con la
  evidencia y `MUST NOT` bloquear PRs que no tocan esos manifiestos.
  (gate: `assets/workflow-policy/check_workflow_policy.py` — la clave
  `state_dependent_gates` del policy file declara cada gate dependiente
  de estado con su `pr_workflow`, `pr_job`, `manifests`, `scheduled_workflow`,
  `command` y `alert_command`; gate: `assets/workflow-policy/tests/test_workflow_policy.py`;
  #396; cite DysTelefonica/team-skills#141; siete fallos del gate de avisos en
  cuatro ramas sin relación dentro de 80 minutos, 2026-09-29/10-01)
- **HR-40 — La entrada de revisión previa de todo gate de deploy o batería
  `MUST` resolverse desde lo realmente desplegado** (endpoint de salud con
  revisión, artefacto de release declarado o registro de deployment) y
  `MUST NOT` deducirse de heurísticas de listas de runs, índices de array o
  HEAD de la rama por defecto; si la fuente de resolución no está
  disponible, el gate `MUST` fallar en voz alta nombrándolo — nunca caer a
  un sustituto aproximado. (ardelperal / APAP_WEB#1221: el gate resolvió la
  revisión previa por head_sha `[0]` de la lista de runs / bloqueó todos
  los deploys; complementa HR-10 —dónde se registra el veredicto— sin
  duplicarla: esta fija cómo se resuelve la entrada; gate: `assets/deploy-review/check_deploy_policy.py`, que exige la fuente de resolución declarada y la exención de bootstrap simétrica entre contextos)
- **HR-41 — Toda exención de bootstrap (revisión desplegada antes de que
  existiera el contexto) `MUST` declararse como dato de política simétrica
  para TODOS los contextos requeridos del mismo gate**, y la admisión
  ad-hoc de la exención en un contexto y no en otro `MUST` tratarse como
  violación de la política, no como configuración. (asimetría observada
  entre `release/e2e-production` y `release/smoke-production`,
  ardelperal/APAP_WEB#1221; encaja en la política de exemption declarada en `assets/parameters.md`)
- **HR-42 — Todo paso de runbook que dependa de estado externo (filas de
  BD, usuarios sembrados, flags, secretos, DNS) `MUST` crearlo de forma
  idempotente o verificarlo fail-loud antes de usarlo, con el comando de
  verificación escrito en el propio runbook**, y una prosa del tipo «is
  confirmed seeded» sin comando detrás es un defecto del runbook, no un
  estado de producción. (runbook del gate de release asumía la fila
  `e2e@apap.local` que producción había perdido —
  ardelperal / APAP_WEB#1223; gobierna el runbook / complementa HR-3 / HR-13
  sin duplicarlas; gate: `assets/runbook-premises/check_runbook_premises.py`)
- **HR-43 — La salida de un agregador verde `MUST` listar los jobs saltados
  con el marcador que los autoriza**, y un agregador que no distinga medido
  de saltado `MUST` fallar: un verde agregado sobre un árbol donde jobs
  requeridos no midieron (carril docs-only, marcador fail-closed) sin
  publicar qué miembros midieron y cuáles saltaron es un falso verde
  indistinguible del real. (auditoría del CI de
  `ardelperal / APAP_WEB#1219` / clase F1; complementa HR-3 sin duplicarla)
- **HR-44 — Los fragmentos de changelog se consolidan en el PR de release, no en cada PR.**
  Toda edición material de una skill `SHOULD` dejar un fragmento válido en
  `changelog.d/` del propio skill (`type: patch`
  para reglas y evidencia, `type: minor` para piezas de ola, más una
  entrada; `type: major` para un cambio incompatible, con una línea
  `Migración: …` que diga qué tiene que hacer quien usa la skill: cambiar
  una ruta o un valor por defecto de un script que ejecuta una persona es
  incompatible). El PR no fija `metadata.version` ni `CHANGELOG.md`: el PR de
  release consolida los fragmentos pendientes y sube la versión (#665). Desde
  #1093 (R4) ningún gate bloquea el PR de trabajo por falta de fragmento: el
  consolidador valida cada fragmento pendiente en el PR de release y falla
  cerrado si uno es inválido. El script `check_changelog_fragment.py` se
  conserva para ejecutarlo a mano. Y una sync de espejo `MUST` partir de un SHA resuelto de la
  fuente (`fetch` + `rev-parse`) verificando el readback contra ese SHA —
  nunca contra un working tree. (la v0.3 ganó HR-29 / 30 / 31 sin bump / el
  espejo del consumer quedó desincronizado; segunda deriva por sync desde
  checkout atrasado: `ardelperal / APAP_WEB#1211`; gate: `assets/changelog-fragment/check_changelog_fragment.py`, que exige un fragmento nuevo y válido en cada skill con un cambio material)
- **HR-45 — La adopción del patrón se gobierna por contrato de datos y gate
  por fase**: el consumer declara su adopción en
  `.github/ci-pattern-adoption.json` (esquema versionado en `assets/adoption/`)
  y `ci-pattern adoption check (--phase N | --all) <repo>` verifica cada fase
  del porting-guide contra el árbol real; una adopción solo está completa
  cuando `--all` sale 0, ninguna fase pasa si la anterior no pasa, y `verify`
  la exige en verde cuando el contrato existe. `adopt` y `update` están
  retirados: la adopción la gobierna una IA con este contrato, no un
  scaffolder. (#276; gate: `assets/bin/ci-pattern adoption check`)
- **HR-46 — Todo artefacto de gobierno del destino que no venga del patrón
  `MUST` eliminarse en el PR de sustitución**: la adopción no conserva el
  gobierno original, ni en parte ni «en paralelo»; tras la fase 3 solo queda
  el gobierno del patrón. El gate de fase 3 ejecuta la comprobación —escanea
  el árbol con los globs de gobierno y las instantáneas del host
  (`branch-protection`, `rulesets`)— y falla nombrando cada artefacto
  residual o inventariado sin destino declarado. La identidad del patrón
  se verifica EN PROCESO contra el manifiesto de gobierno y sus rulesets
  salen de `.github/host-contract.json`: un gate de adopción NUNCA invoca
  `ci-pattern verify` ni `adoption check` como subproceso (verify ejecuta
  `adoption check` en proceso: el ciclo recursivo superó 1.300 procesos
  python y tumbó el VPS por OOM el 2026-10-05). Cualquier subproceso que
  esta CLI lance nace con `CI_PATTERN_NESTED=1`; si la marca ya está
  presente, `verify` y `adoption` fallan cerrados con exit 2.
  (decisión del operador, 2026-10-05; DysTelefonica/team-skills#277; gate:
  `assets/bin/ci-pattern adoption check --phase 3`)
- **HR-47 — El ciclo de vida documentado se comprueba con una prueba de recorrido**: una IA que solo dispone del documento operativo generado completa el ciclo issue → CI verde sobre un consumer de fixture con un `gh` simulado de forma real; los objetos creados (issue, rama, PR) pasan los gates del consumer y una receta corrupta (regex, etiqueta inexistente) hace fallar el recorrido. Vive en el repo del patrón (`testing/suites/ci-pattern-docs-walkthrough`), no en la skill: la ejecuta el CI del patrón. (#305)
- **HR-48 — Toda la documentación de un proyecto `MUST` vivir en su propio repositorio**, bajo `docs/` por materia y con rutas relativas al repo: los post-mortems en la ruta del parámetro 9 (`docs/postmortems/<AAAA-MM-DD>-<slug>.md`). Fuera del repositorio, y sin copia en él, quedan solo los secretos, los backups, los datos en bruto y el material privado. Una instrucción que mande documentación a una ruta absoluta o externa al repo (otra unidad, un recurso de red o un directorio de usuario) `MUST NOT` propagarse ni adoptarse: el gate de las fases 3 y 5 de `adoption check` la rechaza nombrando fichero y línea, y la sección «Dónde vive la documentación» del documento operativo —y del bloque de `AGENTS.md`— la emite el generador. Las convenciones compartidas entre proyectos viven en el catálogo de team-skills y se propagan; la documentación de cada proyecto, no. (decisión del operador, 2026-10-06; `DysTelefonica/cadete` `AGENTS.md` «Documentation location», DysTelefonica/team-skills#319; gate: `assets/bin/ci-pattern adoption check --phase 5` y `--phase 3`)

- **HR-53 — Toda issue se triagea por causa raíz antes de tocar código y se cierra contra un test con nombre.** La clasificación `MUST` ser exactamente una de cinco clases —(A) cubierta por un cambio en curso, nombrando el cambio y su test; (B) duplicada de una clase conocida, nombrando la issue canónica; (C) bug nuevo, asignado a su clúster de causa raíz; (D) feature; (E) poco clara, se pregunta al autor sin suponer—, y el juicio de clasificación, la unicidad de raíz y la prueba de sobreingeniería son `documented-only`, sin gate (HR-34). Dos o más issues con la misma raíz se resuelven con UN solo fix en la raíz que las cierra todas, cada una con su test con nombre. Un PR que cierra una issue `MUST` nombrar el test que demuestra el comportamiento corregido, y ese test `MUST` existir en el árbol: un «debería estar arreglado» no cierra nada. Si el cierre NO tiene test —documentación, configuración, texto—, la sección `MUST` declarar el encabezado estable «No aplica» y, debajo, la EVIDENCIA que cubre el cierre: la ruta de un fichero del repo versionado en git (un ADR, un registro de decisión, la página de documentación); esa evidencia no tiene que ser un fichero de test. «No aplica» solo vale si TODOS los ficheros cambiados del PR son no ejecutables: por defecto, `**/*.md`, `docs/**`, `.github/ISSUE_TEMPLATE/**` y `.github/PULL_REQUEST_TEMPLATE.md`; la política puede declarar otros patrones en `closure_not_applicable_paths`. Un workflow, un script o cualquier código ejecutable exige test, y el hallazgo nombra el fichero. Sin la lista de cambios (`--changed-files`) «No aplica» falla cerrado. Ninguna etiqueta exime de la sección: `type:docs` no exonera nada (#911, #918). Y una issue que mezcla dos fallos de los que solo se resuelve uno no se cierra —se comenta qué se resolvió y qué sigue pendiente—. Si el fix añade un estado, un verbo, un flag, un gate o una representación paralela de un dato existente, el PR `MUST` justificar por qué no basta con borrar o relajar algo. Un gate publicado sin el cambio que permite cumplirlo bloquea a todos sus consumers y es incidente, no fricción (HR-21). El mecanismo que describe una issue es una hipótesis y el síntoma es la evidencia: `MUST` reproducirse el síntoma antes de implementar, y un test escrito contra el mecanismo descrito que pasa en main sin cambios invalida el diagnóstico, no la issue. Desde #1093 R1 (decisión del dueño, 2026-10-23) el gate lo AVISA y no bloquea: la regla es `documented-only` (HR-34). (decisión del operador, 2026-10-06; DysTelefonica/team-skills#334; gate: `assets/pr-contract/check_pr_contract.py`)
- **HR-54 — La cadena de PRs se declara como dato y el enlace de la issue no admite mezclas.** Cada requisito es una entrada: el gate va entre paréntesis y lo que no tiene gate ejecutable es juicio en revisión (HR-34). Decisión del operador, 2026-10-06 (DysTelefonica/team-skills#333).
  - **HR-54.1 — Chain Context como dato.** Los PR que llevan `chain:partial` o cuya base es la rama por defecto (punta de cadena o PR suelto) `SHOULD` declarar la sección **Chain Context**; un PR suelto declara `position: 1/1`, `depends-on: none` y `follow-up: none`. Desde #1093 (R3) la falta de la sección y sus desvíos son avisos: el gate los imprime y no pone el PR en rojo; la sección sigue en la plantilla como ayuda, sin forma obligatoria. (gate: `assets/pr-contract/check_pr_contract.py`, aviso #1093 R3)
  - **HR-54.2 — Campos y marcador.** La sección lleva `chain`, `position` (N/M), `base`, `depends-on`, `follow-up`, `starts-at`, `ends-with` y `review-budget` (líneas añadidas + borradas / 400), y un diagrama con exactamente un `📍`. (gate: `check_pr_contract.py`, forma N/M y marcador único: avisa, #1093 R3)
  - **HR-54.3 — Base declarada.** `base` `SHOULD` coincidir con el `baseRefName` del PR. (gate: `check_pr_contract.py`, aviso #1093 R3)
  - **HR-54.4 — Sin issues de otro repositorio.** El cuerpo `MUST NOT` enlazar una issue de otro repositorio: el enlace apunta al repositorio del PR. (gate: `check_pr_contract.py`, bloquea)
  - **HR-54.5 — Enlace a una issue.** El PR `MUST` enlazar al menos una issue del propio repositorio con `Closes` o `Refs`. La etiqueta `status:approved`, el `type:*` de la issue y sus secciones ya no son gate: la PR bloquea por el enlace a la issue, el tamaño y los commits convencionales (#1093 R1/R2). (gate: `assets/issue-spec/check_issue_spec.py`; #913)
  - **HR-54.6 — Refs resuelven a issues.** Las `Refs` `MUST` resolver a una issue y no a una PR. Ya no se exige aprobación ni tipo (#1093 R1). (gate: `check_issue_spec.py`)
  - **HR-54.7 — Closes y Refs a la misma issue.** Cerrar y referenciar la MISMA issue a la vez (`Closes` junto a `Refs`) es válido y no produce ni fallo ni aviso: `issue-spec` lo deja pasar en silencio. El aviso lo añadió #787 y lo retiró después el commit `47f74411` (Refs #840, 2026-10-18). (gate: `check_issue_spec.py`)
  - **HR-54.8 — retirada (2026-10-23, #1093 R1).** Ya no hay lista `approvers` ni comprobación de quién puso `status:approved`; el gate no lee la línea de tiempo de la issue.
  - **HR-54.9 — Referencias al mismo repositorio.** `Refs` y `Closes` apuntan solo a issues del mismo repositorio, nunca a PRs; la PR de la que se depende va en `depends-on` de Chain Context. Las referencias dentro de spans de código o bloques no cuentan como closing keywords. (gate: `check_issue_spec.py`; #633)
  - **HR-54.10 — retirada (2026-10-23, #1093 R2).** Las secciones obligatorias del consumer (regla 7, `--required-sections`) ya no son gate.
  - **HR-54.11 — Presupuesto de revisión.** El presupuesto limita cómo se corta el trabajo, nunca el código: prohibido quitar comentarios, líneas en blanco, documentación o tests, o comprimir código para caber. Si ningún corte honesto cabe, se entrega el mejor y la etiqueta `size:exception` la decide quien señala HR-87 (el campo `size-exception-reason:` ya no existe); borrar un fichero íntegro es caso válido de esa excepción. Los lockfiles generados (`uv.lock`, `package-lock.json`, `pnpm-lock.yaml`, `poetry.lock`, `requirements*.lock`) no cuentan para el presupuesto: los escribe el gestor de paquetes, no quien abre la PR, y no se pueden partir (#1177). Tampoco cuentan los documentos de tarea de ODD, exactamente `odd/tasks/*.md` (no `odd/tasks/sub/`, ni `odd/handoffs/`, ni otra extensión), con la misma regla de renombrado (#1611), ni los ficheros que el `.gitattributes` de la BASE de la PR marca `linguist-generated` (la convención de GitHub, que ya los pliega en el diff): un inventario o un documento operativo regenerados con un comando no son trabajo de revisión, mientras que la documentación escrita a mano cuenta igual que el código, como en `Gentleman-Programming/gentle-ai` (#1440). El gate lee el `.gitattributes` de la base, nunca el de la PR, para que una PR no saque sus propias líneas declarándolas generadas, y un renombrado desde una ruta de autoría hacia una generada cuenta. La medida local cuenta lo mismo que A1 —las adiciones y eliminaciones que ve la API de GitHub— y avisa en voz alta cuando parte de las líneas contadas solo cambian el final de línea, para que el desvío se vea antes que en el rojo de CI (#1753). (gate: la regla A1 de `assets/pr-contract/check_pr_contract.py`, 400 líneas, el único check de tamaño en CI, con una sola cuenta (#1396); `assets/pr-size/check_pr_size.py` es medida local y no gate de CI; la honestidad del corte es juicio en revisión)
  - **HR-54.12 — Unidad de commit.** Cada commit es una unidad entregable (comportamiento con sus tests y su documentación), convertible en un PR de la cadena. El PR declara su frontera de reversión: qué desaparece al revertirlo. (juicio en revisión, sin gate)
  - **HR-54.13 — Sincronía con main.** Las ramas publicadas se sincronizan con `git merge origin/main`, nunca con rebase. Un PR solo está listo con CI verde sobre su último commit; si el consumer no ejecuta CI en PRs cuya base no es main, la receta documenta cómo forzarlo (push, no retarget). Una cadena en conflicto con main no declara lista su punta. (juicio en revisión, sin gate; regla 1 de `governed-delivery`) El propagador de la flota aplica esta regla de forma determinista: tras detectar el retarget del tramo 2 publica un commit normal que conserva el árbol y bloquea la cadena si los `required_checks` del contrato del consumer no están verdes sobre esa cabeza.
  - **HR-54.14 — Checks obligatorios reales.** Los checks obligatorios se leen de la política real del host (`required_checks` y su clase, #303), no de la costumbre. Si su obligatoriedad se desconoce, el PR no está listo para mergear. (juicio en revisión, sin gate)
  - **HR-54.15 — Rama tracker.** Con `tracker_branch` en el contrato del host, el detective post-push exige que el PR mergeado en una rama protegida tenga esa rama como cabeza; un `tracker_branch` vacío falla cerrado. (gate: `assets/runner-controls/check_push_compliance.py`; #333, regla 7). El auditor de respaldo con estado `assets/runner-controls/check_push_backup.py` audita `último SHA auditado..HEAD` con la misma lógica y falla cerrado sin estado (#1940)
  - **HR-54.16 — Modelo de cadena.** Hay dos caminos: apilada hacia main (cada PR con su base en el anterior; no exige contrato, y el orden y las bases solo se leen del cuerpo) o rama de feature con PR tracker en borrador (concentra la revisión y exige declarar su rama en el contrato del host). La elección es documented-only, sin gate (HR-34): se juzga en revisión.
- **HR-55 — El `AGENTS.md` de un consumer propagado es título + bloque propagado + como máximo una sección local.** Tras la adopción (#341), el fichero `MUST` constar de: una línea de título, el bloque entre marcas `personal-skills:slice:<consumer> @ v…` cuyo cuerpo, byte a byte, tiene el sha256 `slice_block_sha256` declarado en `.team-skills.yaml`, y —como mucho— UNA sección local `## ` después del cierre. Cualquier texto antes del bloque (que no sea el título), entre el cierre y la sección, o una segunda sección `MUST` moverse a `docs/` o a esa única sección local; los enlaces de la sección local `MUST` existir en el repo (incluidos los skills del tier en `.agents/skills/`). La activación NO es autoselección: depende de la declaración explícita `agents_md: "propagated"` en el contrato de adopción. Sin declaración, el gate informa en `stderr` que la estructura todavía no se exige y sale 0 (la adopción previa no se rompe); con declaración aplica completo, aunque el AGENTS no lleve el bloque. El fail-open de que ningún consumer se declare lo cierra por fuera el doctor de flota, que exige el bloque a todo consumer con `governance: ci-pattern` en el registro, aunque no lo declare. (decisión del operador, 2026-10-06; DysTelefonica/team-skills#341; gate: `assets/bin/ci-pattern` (`_check_agents_structure`, `adoption check --phase 3` / `--phase 5`) con fixtures en `assets/adoption/tests/test_adoption_check.py`)
- **HR-56 — Lo que compone la propagación no lleva nombres propios, rutas personales ni texto de mantenimiento.** Partials, fragmentos y bloques generados nombran roles («el administrador del repositorio», «el autor del PR»), nunca logins ni personas, y citan rutas instaladas (`.agents/skills/<skill>/…`), nunca `personal/<usuario>/…` ni rutas de usuario como `C:\Users\…` o `/home/…`. Las instrucciones de mantenimiento del catálogo viven entre `<!-- maintenance:begin -->` y `<!-- maintenance:end -->` y el compositor las excluye: lo que no se propaga no está sujeto al control. El gate `MUST` fallar nombrando `fichero:línea` ante cualquier login de `maintainers` en `fleet/registry.json`, ruta `personal/<x>/` o ruta de usuario en la región propagable; sin esa lista declarada el control falla también, porque sin dato no hay medición (HR-3). (decisión del usuario, 2026-10-07; DysTelefonica/team-skills#358; gate: `assets/bin/ci-pattern` (`_check_slice_content`), exclusión en `scripts/lib/compose-slice.ps1`, fixtures en `assets/adoption/tests/test_adoption_check.py`)
- **HR-57 — Una migración versionada ya en la rama base no se renombra, borra ni edita.** En consumers con migraciones SQL versionadas el runner registra las aplicadas por nombre de fichero: renombrar, mover, borrar o editar una migración ya aplicada hace que el próximo deploy re-ejecute su DDL o la pierda (#431). El gate compara el árbol de migraciones de HEAD contra la rama base (`--base`, `origin/main` por defecto) sobre `--migrations-dir` y `--pattern` declarados: **rename**, **delete** y **edit** son rojos; las migraciones nuevas requieren prefijo numérico **estrictamente mayor** al máximo de la base; los prefijos ya duplicados en la base se toleran, los nuevos duplicados se rechazan. **#2044: el número de una migración nueva se asigna al fusionar**: en la PR el fichero se llama `NNN_<slug>.sql` y el gate lo acepta; un `NNN_` en la rama base es rojo (significa que el paso de fusión no lo renombró). El paso de fusión del consumer renombra el placeholder al siguiente número libre con `assets/migrations-immutable/assign_migration_number.py` (`--base` = la rama base del PR, `--dry-run` para ensayar; si el destino ya existe, falla en vez de pisar). **Política de fusión (#2044):** una migración se fusiona cuando está lista, como cualquier PR; no se acumulan para el final ni se retienen hasta la release. Las aditivas (columna nula, índice, vista, tabla nueva) entran sin más; solo se retiene la que no es compatible hacia atrás (borra o renombra columnas o tablas, cambia un tipo, añade un NOT NULL sin default), y esa entra con su ensayo (HR-92 y el ensayo nocturno de HR-96). Exit codes: 0 limpio · 1 hallazgos · 2 fail-closed (no es git, dir ausente, patrón sin matches, base no resuelta). El gate se distribuye como asset copiado y `MUST NOT` invocar la CLI del patrón como subproceso (lección fork-bomb #342); el recursado se cierra por identidad con `CI_PATTERN_SMOKE_TESTS` (HR-45 / 46 / 48). (decisión del usuario, 2026-10-12; DysTelefonica/team-skills#431 y #2044; gate: `assets/migrations-immutable/check_migrations_immutable.py`, paso de fusión: `assets/migrations-immutable/assign_migration_number.py`, fixtures en `assets/migrations-immutable/tests/test_migrations_immutable.py`, `test_migrations_immutable_new.py`, `test_migrations_immutable_placeholder.py` y `test_assign_migration_number.py`)
- **HR-58 — Toda PR que toca una superficie de UI lleva su evidencia e2e o una exención justificada.** En consumers web, una PR que cambia UI sin flujo e2e degrada la promesa «cada cambio de UI trae su prueba de navegador» a una norma de revisión. El gate `MUST` detectar el cambio de UI por globs declarables (`--ui-glob`) menos una lista blanca de rutas no-UI (`--non-ui-prefix`, detección invertida), y exigir en el rango base..head un fichero de flujo e2e **añadido o actualizado** bajo `--e2e-dir` matcheando `--e2e-pattern`, o una sección de exención (`--exemption-section`) **no vacía** en el cuerpo de la PR (`--pr-body-file`): una sección vacía no exonera. Exit codes: 0 sin UI, con e2e o con exención justificada · 1 UI sin evidencia ni exención · 2 fail-closed (no es git, git falla, cuerpo inexistente). `--advise` (#1786) convierte el 1 en aviso por `stderr` con exit 0, con la misma semántica que `advise` en `checks` de pr-contract; sin la bandera la regla bloquea. El gate se distribuye como asset copiado y `MUST NOT` invocar la CLI del patrón como subproceso (lección fork-bomb #342); es detectivo —vale en repos privados Free sin protección de rama ni rulesets— y no usa funciones de pago del host. La invariante propagada vive en el partial `web.md` (§Evidencia e2e por PR). (decisión del usuario, 2026-10-12; DysTelefonica/team-skills#425, piloto ardelperal/APAP_WEB#1487; gate: `assets/e2e-evidence/check_e2e_evidence.py`, fixtures en `assets/e2e-evidence/tests/test_e2e_evidence.py`)
- **HR-59 — Una PR apunta a la rama por defecto, salvo una cadena declarada.** Una PR cuya base no es la rama por defecto `MUST` llevar la etiqueta de cadena (`chain:partial`) y tener como base el head de otra PR abierta. Si no, el gate la marca en rojo (`evaluate()` de `assets/merge-target/check_merge_target.py`): sin la etiqueta, o con una base que no es el head de ninguna PR abierta (cadena hacia una rama huésped o cerrada). Es la barrera que el host no ofrece en repos privados Free sin rulesets (DysTelefonica/team-skills#420). (gate: `assets/merge-target/check_merge_target.py`)
- **HR-61 — El perfil de runners se declara, gatea y mantiene en ci-pattern.yaml.** El parámetro `P51_runners_profile` (`hosted` default | `self-hosted` para repos privados Free) gobierna el pool de runners: con `self-hosted`, todo job de `pull_request` o `push` debe correr en el pool de `P52_runners_pool_labels` o tener una excepción `P53_hosted_exceptions` con motivo no vacío. Sin perfil declarado, el gate es inocuo (retrocompatibilidad). Un job `runs-on` dinámico (`${{... }}`) o sin `runs-on:` es hallazgo, no silencio. El gate es fail-closed (HR-3): `ci-pattern.yaml` ausente o P51 inválido → exit 2. (gate: `assets/runner-profile/check_runner_profile.py`). En `self-hosted`, un agente solo para o borra los recursos Docker que él mismo creó en la tarea, con su prefijo, y nunca los protegidos por el consumer, la plataforma o los runners: lo mide `assets/docker-ownership/check_docker_ownership.py` sobre la lista de recursos que declara querer tocar, y sale 2 ante una entrada inválida (HR-3)
- **HR-62 — La adopción del perfil self-hosted incluye guía ARM64 y alerta de consumo.** No es ejecutable en CI: documenta la compatibilidad del pool ARM64 (setup-python, setup-node, Playwright/Chromium, Postgres) y el snippet de alerta temprana de consumo de minutos hosted. (decisión del operador; guía en `references/runner-profile.md` y Fase 4 de porting-guide.md)
- **HR-63 — Todo consumer que declare `docs_map` en su contrato de adopción `MUST` tener un mapa del código hub+spokes** para que cualquier agente sepa de un vistazo dónde hacer su trabajo: un hub (`docs/CODEBASE-GUIDE.md`: modelo mental, tabla de páginas y ruta de lectura) y spokes (`docs/codebase/*.md`, con «Si necesitas X, lee/toca Y» y la regla de colocación; las páginas negativas listan bajo «No existe en este repo» rutas que NO pueden existir y el gate falla si aparecen) con plantillas en `assets/templates/docs/`. La fase 5 de `adoption check` exige el hub, que cada enlace del hub exista y que cada spoke esté enlazado desde el hub, ejecuta `assets/docs-codeguide/check_docs_codeguide.py` en proceso (cada ruta citada existe y cada módulo de cada raíz declarada está descrito; las raíces se declaran en `docs_map.code_roots` como lista de `{root, glob}` o, para una sola, con `code_root` y `code_glob`, nunca las dos formas), exige que todo directorio de primer nivel con código (ocultos y dependencias no cuentan) caiga dentro de alguna de esas raíces o figure en `docs_map.exclude_dirs` (#805: el rojo nombra el directorio) y exige que un workflow defina el job declarado en `docs_map.job` y que `.github/required-jobs-policy.json` lo liste en `required_jobs` (check requerido por PR). La activación es por declaración explícita, como `agents_md` en HR-55: sin ella avisa por `stderr` y sale 0, para no poner en rojo a los consumers existentes; una declaración incompleta falla nombrando la clave (HR-3). (decisión del dueño, 2026-10-17; DysTelefonica/team-skills#709, varias raíces #727; gate: `assets/bin/ci-pattern` (`_check_docs_map`, `adoption check --phase 5`) con fixtures en `assets/adoption/tests/test_docs_map.py`)
- **HR-64 — Todo PR que toca código cubierto por una página del mapa del código `MUST` tocar esa página o declarar en el cuerpo una sección «Documentación» no vacía con el motivo de no cambiarla**; esa sección o el diff son la evidencia. Las checklists por tipo de cambio viven en la guía de mantenimiento del consumer (`docs/codebase/maintainer-playbook.md`, registrada en el manifiesto de HR-70) y el cuerpo del PR enlaza la de su tipo, que es el de su título convencional (`type:<tipo>`, HR-93). El mapa «página → globs de código que cubre» y los enlaces a las checklists son dato declarado en `docs_evidence` de la política del gate, sin heurística; con la declaración presente pero inválida el gate sale 2 (HR-3), y sin declaración avisa por `stderr` y no falla. La sección vacía o solo con comentarios no exonera; que el motivo sea cierto y la página correcta es juicio de revisión, `documented-only` (HR-34). Desde #1093 R1 (decisión del dueño, 2026-10-23) el gate lo AVISA y no bloquea. (decisión del dueño, 2026-10-17; DysTelefonica/team-skills#710; gate: `assets/pr-contract/check_pr_contract.py` (`check_docs_evidence`), fixtures en `assets/pr-contract/tests/test_docs_evidence.py`)
- **HR-65 — Los comandos que la documentación manda ejecutar `MUST` extraerse y probarse, no enumerarse.** Con la declaración `docs_commands` en el contrato de adopción (`cli_name`, `cli_command`, `job`, y opcionalmente `executed_verbs`, `dry_run_flag`, `exclude`, `existence`), el job requerido `assets/docs-commands/run_docs_commands.py` extrae de `README.md`, `AGENTS.md` y `docs/**` los comandos que empiezan por el nombre de la CLI del consumer y los clasifica mecánicamente: `executed` (verbo seguro, sin placeholders ni shell compuesto, ejecutado en un directorio temporal), `parse-only` (con placeholders rellenos con un valor ficticio o verbo no seguro, ejecutado con `dry_run_flag`) y `presence-only` (shell compuesto o sin forma de probarlo sin efectos; contado para que el nivel sea visible). Un comando que el parser real rechaza es rojo con `fichero:línea`; extraer cero comandos falla (HR-3); `exclude` solo puede encoger (entrada obsoleta = `STALE`, HR-15). Con la declaración `existence` el gate comprueba además que lo que el comando documentado invoca **existe**: el script local que cita (`./scripts/x.sh`, que vale si existe resuelto desde el directorio del documento que lo cita, como los enlaces markdown, o desde la raíz del repo, desde donde se ejecuta un comando entre comillas invertidas: #1385), el target de `make` que cita (en el `Makefile` declarado, con los flags que la documentación le atribuye en la misma línea) y el ejecutable del `PATH` que `path_executables` declara permitido. La capa no ejecuta nada —solo mira ficheros, Makefile y `PATH`— y no depende de que la CLI esté en el runner: mide la existencia, no la forma (#1374). La fase 5 de `adoption check` valida la declaración y el job requerido pero **nunca ejecuta** los comandos ni la CLI del patrón como subproceso (lección #342); sin declaración avisa por `stderr` y sale 0. La declaración es la **fuente única**: el job la lee del bloque `docs_commands` de `.github/ci-pattern-adoption.json`; el `docs-commands.json` de la raíz que usaba antes queda obsoleto (aceptado por `--config` con aviso por `stderr`) y la fase 5 lo nombra mientras exista (#1020). (decisión del dueño, 2026-10-17; DysTelefonica/team-skills#711, a partir de `documented_invocation_test.go` de gentle-ai; capa de existencia: DysTelefonica/team-skills#1374; resolucion de la cita contra el directorio del documento: DysTelefonica/team-skills#1385; gate: `assets/docs-commands/check_docs_commands.py`, fixtures en `assets/docs-commands/tests/test_docs_commands.py`)
- **HR-66 — Los enlaces locales de `README.md`, `AGENTS.md` y `docs/**` `MUST` resolver, y la navegación del mapa `MUST` ser bidireccional.** Con la declaración `docs_links` en el contrato de adopción, la fase 5 de `adoption check` ejecuta `assets/docs-links/check_docs_links.py` en proceso: cada enlace local (con su `#ancla` en destinos Markdown) resuelve contra el directorio de su fichero, cada spoke enlaza al hub y el hub a cada spoke, los ficheros y frases retirados no reaparecen y la deuda heredada se declara en `baseline`, que solo puede encoger (una entrada que ya no coincide con un enlace roto es `STALE`). No cuentan las URLs con esquema, las anclas de la misma página ni los bloques cercados. Recorrer cero ficheros falla (HR-3); el job `docs-links` es un check requerido por PR (`docs_links.job`, en `required_jobs`). Sin declaración avisa por `stderr` y sale 0 (como `agents_md` en HR-55). Las URLs remotas no se comprueban (sin red). El job `docs-links` lee la misma declaración `docs_links` del contrato, que es la fuente única; el `docs-links.json` de la raíz queda obsoleto y la fase 5 lo nombra mientras exista (#1020). (decisión del dueño, 2026-10-17; DysTelefonica/team-skills#712; gate: `assets/bin/ci-pattern` (`_check_docs_links`, `adoption check --phase 5`) con fixtures en `assets/docs-links/tests/test_docs_links.py`)
- **HR-67 — Todo consumer que declare `docs_decisions` en su contrato de adopción `MUST` llevar un registro de decisiones en `docs/decisions/`.** Un fichero por decisión (`AAAA-MM-DD-<slug>.md`) y un índice `README.md`, registrado en el manifiesto de HR-70. Cada decisión declara `estado` (`adoptada`, `rechazada`, `sustituida` o `aplazada`), `fecha` ISO, quién `decide` y el `motivo`; una `sustituida` enlaza con `sustituida-por` a otra que existe (sin ciclos ni autorreferencia) y una `aplazada` declara su `revision`. Toda cita `decisión: <slug>` de `README.md`, `AGENTS.md` o `docs/` apunta a una decisión que existe, y el índice y el directorio no pueden divergir. La fase 5 de `adoption check` ejecuta `assets/docs-decisions/check_docs_decisions.py` en proceso y, con `docs_decisions.job`, exige el check requerido por PR. Un directorio sin decisiones falla (HR-3); sin declaración avisa por `stderr` y sale 0 (como `agents_md` en HR-55). Qué merece registrarse como decisión es juicio de revisión, `documented-only` (HR-34). (decisión del dueño, 2026-10-17; DysTelefonica/team-skills#713, a partir del libro de cierre de gentle-ai; gate: `assets/docs-decisions/check_docs_decisions.py`, fixtures en `assets/docs-decisions/tests/test_docs_decisions.py`)
- **HR-68 — Todo consumer que declare `architecture` en su contrato de adopción `MUST` tener un documento de arquitectura que no pueda mentir** (`docs/architecture.md`, registrado en el manifiesto de HR-70): una tabla «Árbol de módulos» con la ruta y la responsabilidad de cada módulo de primer nivel, y un bloque cercado `architecture` (JSON) con las capas, los módulos de cada una y las dependencias permitidas; lo no permitido está prohibido. La fase 5 de `adoption check` ejecuta `assets/docs-architecture/check_docs_architecture.py` en proceso: cada módulo descrito existe bajo algún code-root, cada módulo existente está descrito, cada módulo pertenece a exactamente una capa y cada capa tiene su regla; el rojo nombra el módulo y el sentido. Un lado vacío falla cerrado (HR-3). Las reglas de dependencia las impone el linter del stack (`architecture.stack`: `python` con import-linter, `typescript` con dependency-cruiser) leyendo ese mismo bloque: la configuración versionada (`architecture.linter_config`) se deriva de él y el gate falla si diverge, si el linter no está instalado o no analizó nada (HR-3) y si un import viola una regla, con `fichero:línea` y la regla incumplida. Un consumer sin linter de imports (p. ej. PHP) declara `architecture.stack: none` y omite `linter_config`: el árbol y las capas del documento se miden igual, pero las dependencias entre capas quedan `documented-only` (HR-34); `none` con `linter_config` falla por contradictorio (DysTelefonica/team-skills#805). Las capas pueden declararse por módulo (`modules`) o por patrón de ruta (`paths`, primera coincidencia y `exempt`), y los patrones se expanden a los paquetes concretos para el linter (#751). Los code-roots se declaran como en HR-63 (`code_roots` o `code_root` y `code_glob`). El job declarado en `architecture.job` es un check requerido por PR (`required_jobs`). Sin declaración avisa por `stderr` y sale 0 (como `agents_md` en HR-55). Qué capas tiene cada consumer es decisión suya y la registra según HR-67; que la responsabilidad descrita sea cierta es juicio de revisión, `documented-only` (HR-34). (decisión del dueño, 2026-10-17; DysTelefonica/team-skills#714; gate: `assets/bin/ci-pattern` (`_check_architecture`, `adoption check --phase 5`) y `assets/docs-architecture/check_docs_architecture.py`, fixtures en `assets/adoption/tests/test_architecture.py`, `assets/docs-architecture/tests/` y el recorrido de PR `test_pr_walkthrough.py`: un módulo nuevo sin tocar `docs/architecture.md`, o sin capa, deja el job rojo nombrándolo)
- **HR-69 — `AGENTS.md` `MUST` enrutar la documentación del código, y la tabla se genera, no se escribe.** El bloque gobernado `ci-pattern-agents` lleva, cuando el consumer declara `docs_manifest`, la tabla «Dónde trabajar» (Si vas a… → lee…) hacia el hub y el spoke que toque, las páginas «No existe en este repo», la checklist del tipo de cambio, el registro de decisiones y los demás documentos activados con `route` en el manifiesto de HR-70. Las filas salen del manifiesto y del contrato del consumer (`assets/docs-manifest/check_docs_manifest.py`, `routing_rows`), solo para los documentos que tiene activados; lista, contenido y enrutado no pueden divergir. El propagador compone el bloque por consumer dentro del slice, de modo que `slice_block_sha256` y la estructura de HR-55 se mantienen; sin `docs_manifest` el bloque es byte a byte el canónico. La fase 5 de `adoption check` falla si el bloque de `AGENTS.md` deriva de su regeneración (`ci-pattern adoption render-agents-block <repo>`) o si una ruta enrutada no existe en el repo. (decisión del dueño, 2026-10-17; DysTelefonica/team-skills#716; gate: `assets/bin/ci-pattern` (`_agents_block_for`, `_check_agents_block`, `adoption check --phase 5`), fixtures en `assets/adoption/tests/test_agents_routing.py`)
- **HR-70 — El Gobierno `MUST` tener una lista canónica de los documentos que debe haber y de lo que va dentro de cada uno.** `assets/docs-manifest/required-docs.json` declara por documento su ruta, para qué sirve, sus secciones obligatorias (títulos) y la HR que lo exige; las HR-63 a HR-69 registran en él su documento en vez de declarar el suyo aparte, y el enrutado de `AGENTS.md` se genera de este mismo manifiesto, de modo que lista, contenido y enrutado no pueden divergir. Con la declaración `docs_manifest` en el contrato de adopción, la fase 5 de `adoption check` exige que cada documento activado exista y que cada sección obligatoria exista como título Markdown y no esté vacía, y falla nombrando fichero y sección; un documento condicionado (`activated_by`) solo se exige si su declaración está activa. El consumer puede añadir documentos y secciones con `docs_manifest.extend` y nunca quitar los del canon (cualquier otra clave del contrato es hallazgo). Sin declaración avisa por `stderr` y sale 0 (como `agents_md` en HR-55); un manifiesto ilegible o inválido falla cerrado (HR-3). La calidad del texto es juicio de revisión, `documented-only` (HR-34). (decisión del dueño, 2026-10-17; DysTelefonica/team-skills#719; gate: `assets/bin/ci-pattern` (`_check_docs_manifest`, `adoption check --phase 5`) y `assets/docs-manifest/check_docs_manifest.py`, fixtures en `assets/docs-manifest/tests/test_docs_manifest.py`)
- **HR-71 — Todo consumer `primary_type: web` que active `docs_manifest` `MUST` llevar `CONTRIBUTING.md` con las secciones mínimas del manifiesto canónico.** El catálogo declara el documento en `assets/docs-manifest/required-docs.json` con `activated_by: "project_type:web"`; el gate (`_active`, `_resolve_project_type`) lee `project_type` del `.team-skills.yaml` del repo (lo escribe el propagador en cada corrida) y, según el valor, activa u omite la exigencia. Si el YAML falta, no se puede leer o no declara `project_type`, el gate falla cerrado (HR-3): emite un hallazgo HR-71 y activa el doc, de manera que la ausencia del fichero también se mide. La fase 0 sigue exigiendo que cada consumer con `CONTRIBUTING.md` declare en `phases[0].inventory` la entrada `{artifact: "CONTRIBUTING.md", disposition: "adopted", target: "CONTRIBUTING.md"}` para silenciar el hallazgo de «artefacto de gobierno sin entrada de inventario»; la fase 5 (HR-71) no basta sola. El catálogo **nunca** sobrescribe ni sella `CONTRIBUTING.md` en `.governance-manifest.json`: el contenido es del consumer y el gate solo mide existencia y secciones. Una plantilla canónica en `assets/templates/docs/CONTRIBUTING.md.tmpl` cubre las secciones mínimas; renombrar títulos en el consumer rompe el check. La calidad del texto es juicio de revisión, `documented-only` (HR-34). (decisión del dueño, 2026-11-06; DysTelefonica/team-skills#878, oleada 2 de #873; gate: `assets/bin/ci-pattern` (`_check_docs_manifest`, `adoption check --phase 5`) y `assets/docs-manifest/check_docs_manifest.py` (`_active`, `_resolve_project_type`, `routing_rows`), fixtures en `assets/docs-manifest/tests/test_docs_manifest.py` (`DocsManifestContributingTests`))
- **HR-72 — La identidad del gobierno `MUST` medirse en un pull request, no solo fuera de él.** La fase 3 comprueba los sellos `sha256` de `.governance-manifest.json` sobre los ficheros gobernados y el cableado de `P23_required_jobs` (HR-46); mientras su único `adoption check` en CI pedía `--phase 5`, nadie la ejecutaba en ningún PR y un fichero gobernado podía llegar a `main` sin re-sellarse, con el rojo apareciendo después y la corrección manual (`ardelperal/APAP_WEB#2327`, re-sellado a mano en `#2328`). Con la declaración `governance_seals` en el contrato de adopción la fase 3 exige un `job` de CI que la ejecute, que ese job exista como clave de `jobs:` en un workflow y que figure en `required_jobs` de `.github/required-jobs-policy.json`: la única vía de enforcement en un repositorio privado con plan Free, donde el host no ofrece ni protección de rama ni required checks y el único check exigido es el agregador `required` del propio CI del consumer. El job invoca la CLI como **comando de primer nivel**, nunca encadenada a otro gate (HR-46: el ciclo `verify`→`adoption` superó 1.300 procesos y tumbó el VPS por OOM el 2026-10-05), y publica su nombre de check solo desde el evento que evalúa el PR (HR-30). La activación es por declaración explícita, como `agents_md` en HR-55 y `docs_map` en HR-63: sin ella avisa a `stderr` y sale 0 para no romper la adopción previa; con declaración incompleta o con una clave que el canon no conoce, rojo nombrando la clave (HR-3). Con esto el control que vigilaba el cableado de los gates queda cableado él mismo: un job declarado y ausente del workflow hace rojo en el PR que lo declara. Desde #1172 (decisión del dueño, 2026-10-24) el mensaje del sello desalineado nombra el hash esperado, el encontrado y el comando `ci-pattern manifest seal <repo>`, y el job publica el manifiesto re-sellado como artefacto, sin push automático. (decisión del dueño, 2026-10-23; DysTelefonica/team-skills#1027; gate: `assets/bin/ci-pattern` (`_check_governance_seals`, `adoption check --phase 3`) con fixtures en `assets/adoption/tests/test_governance_seals.py`)
- **HR-73 — Un gate que puede correr en dos instancias `MUST` separar su cola por instancia: el grupo de `concurrency` no puede ser el mismo.** El mismo job puede ejecutarse en dos instancias: su workflow con disparador propio (`pull_request`) y el mismo fichero invocado con `workflow_call` desde otro workflow. GitHub guarda una sola petición pendiente por grupo de concurrencia y cancela la pendiente cuando llega otra, así que las dos instancias metidas en la misma cola compiten y una pierde su veredicto; si la que pierde es la llamada desde `ci.yml`, el agregador `required` lee `needs.pr-gate.result == 'cancelled'` como fallo y el pull request queda rojo sin defecto (DysTelefonica/access2web-blueprint#1371, run `ci` 40084048493 intento 1: job `pr-gate / pr-gate` cancelado a los 0 s, «Canceling since a higher priority waiting request for gate-pr-gate-1371 exists»; la primera ocurrencia ya la había pagado `cadete`, que la aisló con un grupo por run y renunció a la cola FIFO). El grupo separa las instancias cuando nombra `github.run_id`, o `github.workflow` si las instancias toman nombres distintos (dentro de un workflow reusable `github.workflow` es el del **caller**, no el del fichero reusable), o un `inputs.<x>` que cada caller rellene con un valor no vacío y distinto; la otra salida es una sola instancia, un reusable sin disparador directo. `cancel-in-progress: false` se mantiene: la regla no toca la cancelación en curso, solo exige que las instancias no compitan por la misma cola. El gate `assets/workflow-policy/check_workflow_policy.py` lo mide comparando los workflows analizados entre sí: un reusable solo cuenta como segunda instancia si su fichero está entre los `--workflow`, y sin prueba de la segunda instancia no se reporta nada. (decisión del dueño, 2026-10-24; DysTelefonica/team-skills#1145, con la contraparte en DysTelefonica/access2web-blueprint#1372; gate: `assets/workflow-policy/check_workflow_policy.py` (`check_instance_isolated_groups`), fixtures en `assets/workflow-policy/tests/test_workflow_policy.py` (`TestInstanceIsolatedGroups`)) Por la misma razón de coste, un job que solo mide el árbol (lint, nombre de rama, sellos de gobierno) `MUST` disparar solo cuando el árbol puede cambiar (`opened`, `synchronize`, `reopened`) y vivir fuera del workflow de contrato de PR, que es el único que lee el cuerpo y las etiquetas y por eso re-ejecuta con `edited`, `labeled` y `unlabeled`: dentro de ese workflow, cada edición del cuerpo o cambio de etiqueta repite el job sin que el árbol haya cambiado (`DysTelefonica/cadete`: 1,58 ejecuciones de `pr-gates` por commit, #1440; forma canónica: `references/porting-guide.md`, paso de HR-72; test: `assets/templates/tests/test_governance_seals_job.py`).
- **HR-74 — El consumer que mide el presupuesto A1 con el gate de contrato de PR `MUST` cablear el mapa de orígenes, y la fase 4 `MUST` medirlo.** Sin `--origins-file` el gate cuenta el árbol vendorizado (`.agents/skills/`) como líneas de autoría y la primera PR de propagación del catálogo revienta el presupuesto con un A1 que no es trabajo de quien abre la PR (`DysTelefonica/cadete#643`, run `40088680498`; #1133, #1149). La exigencia se deriva del contrato del consumer y no de una declaración nueva: el mapa hace falta cuando algún workflow invoca `check_pr_contract.py` y la política que ese gate recibe con `--policy-file` tiene la comprobación `budget` activa (sin `checks` están todas activas); el gate `pr-size` mide A1 por ruta (`counts_to_budget`) y no lo necesita, así que un consumer que solo lo ejecuta no recibe el hallazgo. Con el mapa exigido y sin cablear, la fase 4 falla nombrando el cableado que falta: el generador `assets/bin/origins_file.py` (`--output <mapa>`) y la bandera `--origins-file <mapa>`, con la plantilla canónica `assets/templates/.github/workflows/pr-contract.yml.tmpl`; una política ilegible no da verde (HR-3). El CI del consumer `MUST` ejecutar la fase 4 en cada PR (`adoption check --phase 4 pr-head`), como ya ejecuta la 5: sin esa ejecución la deriva del cableado no la ve ningún gate, y la propagación no lleva los workflows (#1359). (decisión del dueño, 2026-10-24; DysTelefonica/team-skills#1159; gate: `assets/bin/ci-pattern` (`_check_review_budget`, `adoption check --phase 4`) y `assets/adoption/review_budget.py`, con fixtures en `assets/adoption/tests/test_review_budget.py`)
- **HR-75 — El consumer `MUST` tener el `.github/dependabot.yml` que genera el canon desde su declaración `dependabot`, un ecosystem por manifiesto.** Dependabot actualiza el **manifiesto**, no el lock (`uv.lock`, `requirements*.lock`): el lock lo regenera el PR que cambia el manifiesto, y un lock atrás hace que el bump no se aplique (el CI instala el lock) y que la imagen del PR lleve una versión distinta de la que instala el CI (`DysTelefonica/access2web-blueprint#1058`: al subir SQLAlchemy a 2.1.6, que dejó de traer `greenlet`, la imagen murió al arrancar y `e2e-smoke` dio rojo). La dirección —el `directory` de cada ecosystem— es dato del canon y no una copia por consumer: el consumer la declara en su contrato de adopción (`dependabot.ecosystems`) y el canon genera el `.github/dependabot.yml` (`ci-pattern dependabot render <repo>`); la fase 5 compara el fichero con el generado y nombra el ecosystem y el directorio cuando no coinciden. Activación por declaración explícita: sin ella avisa por `stderr` y sale 0, para no romper la adopción previa; con ella, un directorio declarado sin manifiesto, un `directory` que no apunta al manifiesto o un ecosystem que nadie declaró es rojo (HR-3). (decisión del dueño, 2026-10-24; DysTelefonica/team-skills#1182; gate: `assets/dependabot/config.py` (`findings`), `assets/bin/ci-pattern` (`_check_dependabot_config`, `adoption check --phase 5`) y la plantilla `assets/templates/.github/dependabot.yml.tmpl`, con fixtures en `assets/dependabot/tests/test_dependabot_config.py`)
- **HR-76 — Todo PR que cambie un manifiesto de dependencias `MUST` cambiar su lock.** El manifiesto que declara `[project].dependencies`, `[project].optional-dependencies` o `dependency-groups` y el lock que fija esa resolución (`uv.lock`, `requirements*.lock`, `poetry.lock`) son la misma cadena: el CI instala el lock y la imagen del PR se construye desde el manifiesto, así que un lock atrás hace que el bump no se aplique y que la imagen lleve otra versión (`DysTelefonica/access2web-blueprint#1058`: al subir SQLAlchemy a 2.1.6, que dejó de traer `greenlet`, la imagen murió al arrancar y `e2e-smoke` dio rojo). El gate `assets/deps-chain/check_deps_chain.py` mide la cadena y nombra el manifiesto, el lock que falta y el comando que lo regenera; un lock cuyo contenido resuelto no cambia con el bump cuenta como sincronizado (#1848): con la copia base del repo (`--base-repo`) el gate compara las secciones de dependencias que cambian y solo exige en el diff los locks que resuelven alguna, así que un bump solo de dev no obliga al lock de runtime; sin copia base, cada lock del manifiesto debe moverse (fallo cerrado) ; un manifiesto sin lock a su lado no se mide (avisa y sale 0) y uno ilegible es rojo (fail-closed, HR-3). (decisión del dueño, 2026-10-24; DysTelefonica/team-skills#1181; gate: `assets/deps-chain/check_deps_chain.py`, con fixtures en `assets/deps-chain/tests/test_deps_chain.py`) Fases `warn`/`enforce` y paso de adopción: `assets/deps-chain/README.md`.
- **HR-77 — El modo de la página «dónde trabajo» `MUST` declararlo el contrato de adopción, no cablearlo en el consumer.** Con la declaración `docs_where_to_work` (`mode`: `exigido` o `aviso`) la fase 5 mide `docs/codebase/where-to-work.md`: que exista, que declare las filas canónicas `form`, `ci`, `schema` y `local`, que cada fila diga lee/toca/prueba y que cada ruta citada exista en el repo. La clave es **opcional**: sin ella el gate no se mide y ningún consumer cambia de comportamiento por propagar (#1201). (gate: `assets/where-to-work/check_where_to_work.py`)
- **HR-78 — Toda imagen que el CI descarga `MUST` ir fijada por digest, y el consumer `MUST` declararlo en su contrato.** El gate `assets/ci-images/check_ci_images_pinned.py` mide `container.image`, `services.<id>.image`, `driver-opts: image=…` de buildx, `docker run|pull|build` dentro de `run:` y `uses: docker://`: toda referencia literal lleva `@sha256:<64 hex>`; una etiqueta que el propio workflow construye es local, así que no se exime en `docker pull`. Activación por declaración explícita en el contrato del consumer: `P56_ci_images_gate` (`off` por defecto) y `P57_ci_image_exceptions` (mapa referencia→motivo, con motivo no vacío). Sin `P56=on` el gate es inerte y ningún consumer cambia de veredicto por propagar; con él, la excepción sin motivo y la excepción que no casa con ninguna referencia son rojas (HR-3), y una referencia no literal (plantilla o variable) se reporta como no verificada, nunca en silencio. (decisión del dueño, 2026-10-25; DysTelefonica/team-skills#1264; gate: `assets/ci-images/check_ci_images_pinned.py`, con tests en `assets/ci-images/tests/test_ci_images_pinned.py`)
- **HR-79 — Un output de `needs.<job>.outputs` solo existe si `<job>` es dependencia directa de ese job.** El contexto `needs` expone los outputs de las dependencias **directas**: leer el de una transitiva devuelve vacío, sin error, y el workflow queda en verde con el valor equivocado (en `DysTelefonica/access2web-blueprint`, `publish` leía el canal de `preflight` y una RC salía como release estable). El gate `assets/workflow-policy/check_workflow_policy.py` lo mide por job y nombra el workflow, el job que lee, el job leído y sus dependencias reales; la excepción es el marcador de #1192 (un `if:` que compara con `'true'`/`'false'` para filtrar, que lee un job de primer nivel a propósito). (decisión del dueño, 2026-10-25; DysTelefonica/team-skills#1277; gate: `assets/workflow-policy/check_workflow_policy.py`, con tests en `assets/workflow-policy/tests/test_workflow_policy.py`)
- **HR-80 — Todo `.md` bajo `docs/` `MUST` ser alcanzable desde el hub siguiendo enlaces markdown, con una lista explícita de excepciones.** El gate `docs-links` (HR-66) ya exigía que cada enlace local resolviera y que la navegación hub↔spokes fuera bidireccional, pero no que la documentación *completa* fuera alcanzable: un `.md` al que nadie enlaza no rompe ningún enlace, así que ningún gate lo cazaba — la auditoría de p3 en `DysTelefonica/cadete` encontró 45 documentos huérfanos (`docs/skills-catalog.md`, `PRD_ENTITY_MAP.md`) que un agente no encuentra «con un solo vistazo». Con la clave opcional `reachable` del bloque `docs_links` del contrato de adopción, el mismo gate exige que todo `.md` del alcance declarado (`scope`, por defecto `docs`) sea alcanzable desde los puntos de entrada (`from`, obligatoria) siguiendo enlaces markdown **transitivos**: el recorrido sale de los puntos de entrada y no de cualquier fichero, y no sale del repositorio. Lo que no se alcanza es un documento huérfano y sale en rojo con su ruta; las excepciones son declarativas (`exceptions`: rutas o globs, p. ej. `docs/releases/`), de modo que una excepción mal escrita no desactiva nada en silencio, porque los ficheros que pretendía cubrir salen en rojo. Es determinista y falla cerrado (HR-3): la declaración incompleta o mal formada —sin `from`, con un punto de entrada o un alcance que no existen— sale en rojo nombrando la clave. La activación es por declaración explícita, como `agents_md` en HR-55: sin `reachable` el gate mide exactamente lo que medía, así que ningún consumer cambia de comportamiento hasta declararla. No es un gate nuevo: la regla vive en `assets/docs-links/check_docs_links.py` y la exige el mismo job `docs-links`. (decisión del dueño, 2026-10-27; DysTelefonica/team-skills#1379; gate: `assets/docs-links/check_docs_links.py` (`_reachable_findings`), `assets/bin/ci-pattern` (`_check_docs_links`, `adoption check --phase 5`) con fixtures en `assets/docs-links/tests/test_docs_links.py`)
- **HR-81 — El formato del sello de gobierno lo negocia la BASE del consumer, y los gates miden los dos formatos vivos.** La base mide el PR con SU canon (el de su rama base, el del sello `catalog @`): un manifiesto en un formato que la base no mide es un rojo (rc=2) en el gate de la base, aunque el canon de la cabeza lo entienda (DysTelefonica/cadete#733, ronda 15). Que la base juzgue al PR es deliberado: el PR no puede elegir el canon que lo mide. Por eso el canon vigente `MUST` medir el formato vigente y el anterior, cada uno con su algoritmo (el hash se calcula con el formato que declara el manifiesto, no con el del canon que lo lee), y `manifest seal` `MUST` poder sellar en el formato que la base mide (`--schema-version N`, con N entre los formatos que el canon mide; un formato que no mide es error de uso). La ronda de propagacion sella en el mayor formato que miden la base y el catalogo: con una base en el formato 2 sella 2 y vendoriza el canon nuevo, que lee 2 y 3; en la ronda siguiente, con la base ya en el formato 3, sella 3. Un formato que el canon no conoce falla cerrado (HR-3). (DysTelefonica/team-skills#1361; gate: `assets/bin/ci-pattern` (`load_manifest`, `cmd_manifest_seal`, `adoption check --phase 3`) y `scripts/propagate-team-skills.ps1` (`Get-SealSchemaVersion`), con fixtures en `assets/tests/test-ci-pattern-cli.py` (`SealSchemaNegotiationTests`) y `testing/suites/propagate-contract/test-propagate-contract.sh`)
- **HR-82 — Toda tabla de checks que un consumer declare `MUST` casar con los jobs reales de sus workflows.** La fase 5 ya mide la tabla del documento operativo GENERADO (los `required_jobs` frente a las filas de la sección «5. Checks requeridos»); una tabla escrita a mano es tan vinculante como esa y por eso no puede mentir: en `DysTelefonica/cadete` la tabla de `docs/codebase/testing-and-ci.md` atribuía `php-lint` a `ci.yml` (el job vive en `php-lint-push.yml`), omitía `ci-images` (que sí es un job requerido) y una auditoría le añadió un job que no define ningún workflow, con la fase 5 en verde. Con la declaración `checks_tables` (`tables`: lista de `{path, workflow}` y `section` opcional) la fase 5 ejecuta `assets/checks-table/check_checks_table.py` en proceso: por cada fila declarada contrasta el id del job y el nombre del check publicado contra los jobs que el workflow declarado define (leídos con el lector estructural del canon, el mismo del gate de política de workflows), y un job requerido de `.github/required-jobs-policy.json` que no aparece en ninguna tabla declarada es rojo. Tres rojos distintos porque el remedio es distinto: job inventado, job que se movió de workflow (el rojo nombra el workflow que lo define) y job requerido ausente. La activación es por declaración explícita, como `agents_md` en HR-55: sin ella avisa por `stderr` y sale 0, para no poner en rojo a los consumers existentes. (decisión del dueño, 2026-10-27; DysTelefonica/team-skills#1382; gate: `assets/checks-table/check_checks_table.py`, con fixtures en `assets/adoption/tests/test_checks_tables.py`)
- **HR-83 — En un consumer que construye y despliega la imagen fuera del CI, producción `MUST` desplegarse solo desde una imagen cuyo contenido casa con el manifiesto de un tag de release en la rama por defecto.** El gate del tag (HR-19, HR-20) mide el tag y `deploy-evidence` (HR-10) los jobs de deploy del CI; ninguno mide que la imagen desplegada salió de ese tag. En `DysTelefonica/cadete` producción ejecutó tres meses `wcdy/cadete:2026.07.29B`, construida desde una copia local con un commit nunca subido mientras su tag apuntaba a otro commit de `main`, y un hotfix posterior construido desde `main` borró sus funciones de producción (cadete#748, cadete#755). Tres piezas del asset `image-provenance`: el workflow de release sube a la GitHub Release (asset, no artifact de Actions) el manifiesto sha256 del árbol desplegable leído de los objetos git del commit del tag; la imagen de release se construye desde un clon limpio del tag, que rechaza tag ausente, fuera de la rama por defecto o checkout distinto del contenido git, y etiqueta `org.opencontainers.image.revision` con el commit del tag; y antes de `oc set image` el gate compara el árbol de la imagen con ese manifiesto, exige que la revisión sea el commit del tag, que ese commit exista en el remoto y que el tag esté en la rama por defecto, e imprime el diff frente a la imagen en ejecución. La normalización es explícita y nula: bytes del blob git; un fichero que solo difiere en finales de línea es hallazgo, nombrado como tal. Falla cerrado (HR-3): `0` correcto, `1` hallazgos con los ficheros nombrados, `2` no medible. Riesgo residual: quien tenga `oc` puede saltárselo; el gate lo convierte en un acto explícito. (decisión del dueño, 2026-10-27; DysTelefonica/team-skills#1389; gate: `assets/image-provenance/image_provenance.py` y `assets/image-provenance/build_release_image.py`, job `provenance` de `assets/templates/.github/workflows/release.yml.tmpl`, con fixtures en `assets/image-provenance/tests/`)
- **HR-84 — El autor de cada commit de trabajo de una PR `MUST` estar vinculado a una cuenta de GitHub.** HR-14 mide el texto del commit, y un agente que firma con una identidad propia la pasaba entera: en `DysTelefonica/cadete` las PR #938 a #941 llevaban todos sus commits como `pi-agent <pi-agent@local>`, la API de commits devolvía `author: null` y los 17 checks estaban en verde, con lo que el cambio no quedaba atribuido a ninguna persona. `pr-contract` lee `GET /repos/{r}/pulls/{n}/commits` y juzga cada commit que no es de merge: sin cuenta vinculada (`author` nulo), y si su nombre o su correo no están en `commit_identity.allowed_bots` de la política, es hallazgo. El mensaje nombra el SHA y la identidad, y explica la corrección (`git config user.name`/`user.email` con un correo verificado o el noreply de la cuenta; revisar `GIT_AUTHOR_*`/`GIT_COMMITTER_*` del entorno del agente). `commit_identity.mode` vale `advise` por defecto (aviso que no bloquea) o `enforce` (bloquea): el consumer pasa a `enforce` cuando no le quedan PR abiertas con commits así y tiene sus bots declarados (cadete: `dys-agentes`, el bot del merge gobernado). La identidad solo la sabe GitHub: se mide en el modo vivo del gate (#938) y, sin él (runner local, propagador, parity), no se mide y se avisa por `stderr`; con él, un fallo de la API sale 2 en los dos modos (HR-3). No reescribe commits publicados (HR-54). (decisión del dueño, 2026-10-30: primero aviso; DysTelefonica/team-skills#1433; gate: `assets/pr-contract/check_pr_contract.py`, tests en `assets/pr-contract/tests/test_pr_contract.py::CommitIdentityTests`)
- **HR-85 — Una suite cara `MUST` declarar en positivo el código que puede romperla, y su salto solo lo acepta el agregador con la marca del clasificador del canon.** Siguiendo a `Gentleman-Programming/gentle-ai` (`on.pull_request.paths` en positivo, con una ejecución completa programada como red de seguridad), cada suite declara en el `.github/change-scope.json` de la BASE las rutas que pueden romperla, nunca una lista de documentación excluida: una ruta que no figura en ninguna lista no dispara suites, y una PR que solo toca documentación o configuración de flota entra sin esperar a las suites caras (#1440: «los documentos han de mergearse casi de inmediato»). El job `change-scope` ejecuta `assets/change-scope/classify_changes.py` de la BASE con `git diff --no-renames --name-only BASE...HEAD`, solo en `opened`, `synchronize` y `reopened` (HR-73), y publica `<suite>_needed`; el agregador `required` acepta el salto solo mediante un lane de `marker_lanes` con `equals: "false"`, que es una relajación y exige `relaxation`. El clasificador falla cerrado (HR-3): una declaración o una lista de ficheros ilegible sale con 2 sin salida parcial, y un diff vacío, una ruta entrecomillada, una ruta de `always`, `.agents/skills/ci-pattern/assets/**`, la propia declaración, `.governance-manifest.json` o un fichero sellado exigen todas las suites. El consumer que lo adopte `MUST` ejecutar todas sus suites en un workflow programado sin clasificador. (decisión del dueño, 2026-10-30: «sí, como Alan, solo lo generado fuera y mira como hace el clasificador Alan»; DysTelefonica/team-skills#1440; gate: `assets/change-scope/classify_changes.py`, con fixtures en `assets/change-scope/tests/test_classify_changes.py`, que también ejecuta la política de `assets/change-scope/README.md` con `check_required_jobs.py`)
- **HR-86 — La CI recibe los deberes hechos: confirma, nunca descubre.** Todo lo que la CI comprueba y puede ejecutarse en local `MUST` pasar en local ANTES de cada push: presupuesto de tamaño de la PR, contrato de PR y commits, nombre de rama, lint y ratchets, tipos, tests unitarios y escaneo de secretos. Cada consumer `MUST` tener un preflight local que refleje esos gates de la PR (paridad de HR-4; cadete: `scripts/local-ci.sh`; APAP_WEB lo construye en APAP_WEB#3341; blueprint lo necesita). Una ejecución roja de la PR en un gate comprobable en local es un **defecto de proceso**, no un fallo del código: quien encarga el trabajo lleva la cuenta y corrige la causa en el encargo. Las suites caras (E2E, integración) se quedan en la CI según el perfil de madurez del consumer. El presupuesto de 400 líneas se planifica en el encargo y quien hace el trabajo corta hacia las 350 (`governed-delivery`, regla 5): el chequeo de tamaño local es la última red. (principio del dueño, 2026-11-02; refuerza HR-4; reglas de agente del dueño HR-13 y HR-14)
- **HR-87 — La revisión previa al merge mide la conformidad con la issue, con evidencia por criterio; la excepción de tamaño se decide antes del push.** La revisión comprueba que la PR cumpla el alcance y los criterios de aceptación de la issue, no vigila la CI: que pase es responsabilidad de quien hace la PR (HR-86). Cada criterio `MUST` tener su evidencia en la PR, una línea por criterio (test y su salida en verde, comando y su salida real, captura para la UI, consulta o log para los datos); un criterio sin evidencia no está hecho y la PR vuelve. La tabla criterio→evidencia está en la plantilla canónica de PR (`repository-delivery-governance`). El único mecanismo de la flota es la etiqueta `size:exception` del gate `pr-size` (HR-8), con las cuatro respuestas en el cuerpo de la PR.
  La revisión y la excepción de tamaño son de el administrador que lleva la sesión: antes del push juzga si el corte no es posible (fichero generado, migración atómica, renombrado mecánico), lo registra en la PR y pone la etiqueta. (team-skills#1768; `governed-delivery` reglas 5 y 9)
- **HR-88 — Una PR que borra funciones de test `MUST` decir dónde queda esa cobertura si el código que probaban sigue en uso.** Ningún gate avisaba cuando una PR borraba tests: `ardelperal/APAP_WEB#3440` borró los tests de `list_adopciones` y `search_adopciones_by_adoptante`, incluido el del escape de `LIKE`, mientras `app/modules/adopciones/routes.py` seguía llamando a ambas, y `main` estuvo unos 20 minutos con el listado en producción sin test hasta `ardelperal/APAP_WEB#3441`. `pr-contract` lee el diff de Python de la PR (`--diff-file`, que el workflow genera con `git diff --no-renames -U0 BASE...HEAD -- '*.py'`: el gate no ejecuta `git`) y, por cada `def test_` que desaparece de un fichero de test sin reaparecer en otro, toma el módulo que el test probaba: el del símbolo importado que usaba o, si no usaba ninguno, los módulos versionados que importaba su fichero. Si ese módulo sigue en el árbol de la cabeza, conserva el símbolo que el test usaba y lo importa un fichero que no es de test, el gate emite `::warning::` con el test (`ruta::test_x`), el módulo y el fichero que lo importa, salvo que el cuerpo lleve la sección `## Cobertura movida` no vacía (los comentarios HTML no cuentan) con el lugar donde está ahora esa cobertura. Borrar el test junto con el código que probaba no avisa. Es aviso y nunca bloquea: la regla sale siempre 0, y sin `--diff-file` o `--tracked-files` no se mide y lo dice por `stderr`; por eso, como HR-84, no cuenta como única comprobación activa (HR-3). No mide cobertura por líneas. La clave `deleted_tests` de `checks` la apaga y `moved_coverage_heading` cambia el encabezado de la sección. (fricción F2 de apap-reviewer, 2026-11-06; DysTelefonica/team-skills#1509; gate: `assets/pr-contract/check_pr_contract.py` (`check_deleted_tests`), con fixtures en `assets/pr-contract/tests/test_pr_contract.py::DeletedTestsTests`)
- **HR-89 — Un run programado en rojo sobre la rama por defecto `MUST` abrir una issue de seguimiento `ci-red` con dueño, y el verde `MUST` cerrarla.** El nightly es la red de seguridad de la rama por defecto (tabla de §3), pero nada decía qué pasa cuando esa red se pone roja: en `ardelperal/APAP_WEB`, `main-audit.yml` y `r2-smoke.yml` fallaron en todos sus runs `schedule` del 2026-10-31 al 2026-11-05 sin que se abriera una sola issue (`gh issue list -l ci-red -s all` vacío). Cada workflow programado `MUST` terminar con dos pasos del asset copiado `assets/ci-red/report_ci_red.py`, que no invoca la CLI del patrón (lección #342). El paso `if: failure() && github.event_name == 'schedule'` (`--outcome failure`) busca la issue abierta con la etiqueta `ci-red` y el título `[ci-red] <workflow>`. Si existe, la comenta con el run, la rama y el commit. Si no existe, la abre asignada al `coordinator` del contrato del host. El paso `if: success() && github.event_name == 'schedule'` (`--outcome success`) comenta esa issue y la cierra. Así queda una issue por workflow y no una por noche. Un run con otro evento o en otra rama no hace nada y no llama a `gh`. `ci-red` es etiqueta de gobierno (HR-34) y el contrato del host la declara en `labels`; `coordinator` es la clave del contrato con el login del responsable del repositorio. Si falta cualquiera de las dos, el aviso sale con 2 sin tocar el host, porque un aviso sin dueño es justo el hueco que cierra esta regla. Si `gh` no puede dejar el aviso, sale con 1 y el paso queda en rojo, nunca con un 0 silencioso (HR-3). No avisa por canales externos al host. Los pasos y el caso de varios jobs están en `assets/ci-red/README.md`. (DysTelefonica/team-skills#1508; fricción F3 de apap-reviewer, 2026-11-06; gate: `assets/ci-red/report_ci_red.py`, con fixtures en `assets/ci-red/tests/test_report_ci_red.py`; clave `coordinator` validada por `assets/host-readback/check_host_drift.py`; la misma red cubre el pipeline nocturno de pre-release (#1627): `assets/prerelease/check_prerelease_profile.py` valida la declaración del perfil y `assets/prerelease-deploy/check_daily_deploy.py` abre una única issue `prerelease:night-red` cuando no hubo ningún deploy exitoso en el día UTC)
- **HR-92 — Las migraciones `MUST` probarse desde el esquema de la última release, no desde una base vacía; y todo check nuevo dice si bloquea, y si bloquea es requerido.** `ardelperal/APAP_WEB#3607` trajo una migración probada «idempotente, dos pasadas sobre Postgres real» que habría tumbado producción: sobre una base vacía el DDL de la app crea el índice nuevo primero; en producción ya existía uno viejo con el mismo nombre, `CREATE INDEX IF NOT EXISTS` no hizo nada y el `ON CONFLICT` de la semilla falló al arrancar. El job canónico `upgrade-path` (`references/porting-guide.md`, G4.7) arranca la última release sobre un Postgres vacío —o restaura un volcado schema-only de producción, sin datos— y después ejecuta dos veces el arranque completo del cambio (DDL, semilla y migraciones) sobre esa misma base, comprobando que la app arranca. En la revisión de una migración, su test parte del esquema actual, no de uno vacío. Regla general (APAP_WEB#3631 entró como workflow no requerido y su rojo no paraba el merge): todo check nuevo declara si bloquea; si bloquea, va en `required_jobs` de `.github/required-jobs-policy.json` y en el `needs` del agregador `required`, con un test que demuestra que el contrato lo exige. Con `P60_upgrade_path: on` la fase 4 exige que algún workflow defina el job `upgrade-path` y que figure en `required_jobs`; sin la declaración es inerte, como P56. (HR-90 y HR-91 se asignan en ramas hermanas, #1566 y #1565; DysTelefonica/team-skills#1561; port de APAP_WEB#3631, #3645 y #3646; gate: `assets/bin/ci-pattern` (`_upgrade_path_findings`), con fixtures en `assets/tests/test-ci-pattern-cli.py` (`UpgradePathPhaseTests`) y `assets/templates/tests/test_upgrade_path_job.py`)
- **HR-93 — El tipo de una PR `MUST` salir de su título convencional, y un título que no lo sea `MUST` bloquear con motivo nombrado.** Decisión del propietario (2026-11-16, literal «que salga»): en el canon el tipo de la PR es el prefijo de su título —`feat`, `fix`, `docs`, `chore`, `test`, `refactor`, `ci`, `build`, `perf`, `revert`, `style`, con `(<ámbito>)` opcional y `!` opcional—, y la etiqueta `type:*` deja de ser requisito del contrato de merge (#1545 y #1528 quedan cerradas por eso; la etiqueta dejó de ser gate en #1093, R1, y desde aquí es solo una convención opcional). Un título convencional válido basta para el merge **sin** etiqueta: el gate mide el título, no las etiquetas. Un título que no empieza por un tipo convencional bloquea, y el hallazgo nombra la regla y los tipos admitidos. Si hay etiqueta `type:*` y contradice el título, **manda el título** y el gate avisa sin bloquear: la etiqueta es opcional y contradecirla no es un defecto. El vocabulario de los hosts se traduce: `type:feature` es `feat` y `type:bug` es `fix`. Sin título en el payload (modo local) no se mide y se dice por `stderr`: no hay nada que medir y no se bloquea. Un PR de Dependabot queda exento: su título lo genera GitHub, como sus ramas en el gate de rama. La checklist del tipo de HR-64 se elige por el título (`type:<tipo>` declarado en la política) y, si el título no declara un tipo declarado, por la etiqueta. El check es nuevo y **bloquea** (HR-92), dentro del job `pr-gate`, que ya es requerido: al propagar, los PR de los consumers con títulos no convencionales saldrán en rojo. (decisión del propietario, 2026-11-16; DysTelefonica/team-skills#1726; gate: `assets/pr-contract/check_pr_contract.py` (`check_pr_title`, `pr_title_type`), con fixtures en `assets/pr-contract/tests/test_pr_title.py`)
- **HR-94 — Una afirmación de decisión del dueño («aceptado por el dueño», «decisión del dueño», «owner accepted») `MUST` llevar en su misma línea un enlace al registro (PR, issue, comentario, `#N` o id de coord), o decir «pendiente del dueño»; el gate `assets/pr-contract/check_pr_contract.py` la bloquea.** Detalle, exclusiones y tests: `references/owner-decision-claims.md` (#1924).
- **HR-95 — El merge gobernado `MUST` negar la fusión de una PR que toca un fichero de `.github/workflows/` que otra PR abierta de la misma base también toca, si el host-contract activa `workflow_file_overlap: true` (ausente o false: sin cambio).** Regla del dueño (APAP_WEB `AGENTS.md`, #4039), literal: «como máximo una PR abierta por fichero de workflow; la segunda se encadena sobre la primera». Un borrador no bloquea ni queda bloqueado mientras lo es; entre PRs no borrador gana la creada antes (empate, el número menor), y un renombrado cuenta como solape. Una lectura incompleta del listado de PR o de sus ficheros es fallo cerrado: una página incompleta nunca se toma por «sin solape». Un valor que no sea booleano sale con 2 antes de la API. La comprobación de `pr-gate` se mantiene: avisa pronto en la PR, y el merge gobernado la repite al fusionar (#1971; gate: `assets/runner-controls/check_governed_merge.py`, con fixtures en `assets/runner-controls/tests/test_governed_merge_workflow_overlap.py`).
- **HR-96 — El ensayo nocturno de migraciones `MUST` restaurar el último volcado en un contenedor efímero, aplicar las migraciones pendientes de main, comprobar el healthz y los recuentos, y borrar el contenedor; su resultado forma parte de la evidencia de deploy.** El asset `assets/migrations-rehearsal/rehearse_migrations.py` lo hace en ese orden: `docker run` de un PostgreSQL efímero, restauración del volcado (`--dump`, SQL plano), registro de aplicadas (`--registry-sql`), recuento de `--count-table`, migraciones pendientes de `--migrations-dir` en orden, `--healthz-cmd` y recuento final (una tabla con menos filas es hallazgo); el contenedor se borra siempre. Escribe la evidencia JSON en `--out`, que el deploy adjunta (`deploy-evidence`). Un placeholder `NNN_` en main es entrada inválida (HR-57). Exit codes: 0 limpio · 1 hallazgos · 2 entrada inválida o infraestructura. (orden del dueño, 2026-12-09; DysTelefonica/team-skills#2044, pieza 4; tests: `assets/migrations-rehearsal/tests/test_rehearse_migrations.py`)
- **HR-97 — Un guard de push del consumer `MUST NOT` exigir que la rama local se llame como la rama remota de la PR.** Cuando la rama local de ese nombre está en otra worktree o sesión, se sube con otro nombre local (`git push origin <local>:<rama-de-la-PR>`), y vale si es un fast-forward de la remota; uno que no lo es se rechaza igual (sin `--force`). El hook canónico `assets/agent-guards/hooks/pre-push` solo protege la rama protegida y ya lo permite; un guard propio del consumer (`check_push_target` en APAP_WEB, #5374) aplica la misma regla y no obliga a abrir una PR nueva por cada caso. (orden del dueño, 2026-12-09; DysTelefonica/team-skills#2044, pieza 3)

## §3 Decision Gates

| Condition | Action |
|---|---|
| Va a adoptar el patrón en un repo nuevo | GATE DE ADOPCIÓN del §1 (STOP): complete `references/porting-guide.md` fase por fase y verifique cada gate de salida antes de delegar trabajo, tocar el repo destino o abrir PR. Sin checklist: nada. |
| El diff supera el presupuesto de líneas | Parta por unidad de trabajo y encadene PRs; sin la etiqueta `size:exception`, que decide quien señala HR-87, no hay excepción. |
| Va a abrir un PR intermedio de una cadena (`chain:partial`) | Regla de la cadena: eslabón `Refs #<N>` en el cuerpo y en los commits; punta contra `main`, `Closes #<N>` y sin `chain:partial`. Palabras de cierre (las nueve de GitHub: close, closes, closed, fix, fixes, fixed, resolve, resolves, resolved) NUNCA en el título, el cuerpo ni los commits del intermedio: solo la punta cierra la issue. Verifique `closingIssuesReferences` tras crear (HR-7, #1758). |
| GitHub no registró `closingIssuesReferences` tras crear el PR | Etiqueta de cadena más excepción declarada en el cuerpo; cierre la issue a mano tras el merge con comentario que lo documente. |
| El rojo exige un push de corrección | Empuje y deje que la CI se dispare sola; `rerun --failed` solo para transitorios, y lo lanza quien tiene permiso de relanzar en el repositorio, con `assets/runner-controls/rerun_run.py` (cerrar y reabrir el PR no es la vía de relanzar, #1630); `workflow_dispatch` solo cuando el workflow cambió: si publica checks requeridos, resuelva el PR desde el SHA y evalúelo completo. |
| Va a disparar un evento manual o programado sobre la rama de un PR | Solo si el job evalúa el PR completo; si no, publique bajo otro nombre de contexto o falle — nunca un check requerido en verde sin evaluación (HR-30). |
| El cuerpo del PR, sus etiquetas o la issue enlazada cambian después del verde | Reejecute el gate si el host dispara algún evento para ese dato; si no lo dispara (cambio en la issue enlazada), reevalúe en el momento del merge antes de dar el verde por válido (HR-31). |
| El read-back de los ajustes del repo muestra `allow_auto_merge` descartado (plan gratuito) y el verde del PR depende de un gate requerido | Auto-merge no disponible: aplique la jerarquía sin él —required checks bloquean, workflow programado recuerda, script versionado con deadline como último recurso— y haga el merge cuando el CI esté verde; un verde por auto-merge sin verificación no existe (HR-39). |
| Un rojo de avisos de dependencias aparece en un PR que no toca los manifiestos (parámetro 22) | Clasifíquelo como rojo externo: abra una issue con la evidencia (IDs de ejecución) y no lo corrija en ese PR; el gate corre programado sobre la rama por defecto y en los PRs que tocan los manifiestos (HR-39). |
| Un gate rojo cuya causa posible es un prerrequisito del runbook (fila, usuario, flag, secreto) | Verifique el prerrequisito con el comando del runbook antes de diagnosticar código; una premisa sin comando detrás es un defecto del runbook (HR-42). |
| Va a declarar un control —gate, auditoría, workflow programado o compensatorio | Primero el fixture violador: sin test de comportamiento que observe su veredicto de fallo no se declara como control; se clasifica `documented-only` hasta tenerlo (HR-32). Declare también si bloquea: si bloquea, va en `required_jobs` y en el `needs` del agregador, con un test que lo exige (HR-92). |
| Llega un PR de reversión creado por la plataforma (el botón Revert genera su propia rama) | Admítalo por identidad verificable — actor y origen en el mismo repositorio, según el parámetro 16 — nunca por el patrón de su nombre; su trazabilidad es el PR que revierte, no una issue nueva: el PR de reversión referencia ese PR (HR-33). |
| Llega una rama de propagación o de bot (actualización de dependencias, propagación del catálogo) | Admítala por identidad verificable — actor exento Y rama del mismo repositorio, según el parámetro 16; su trazabilidad es el manifiesto o registro que la rama actualiza — y exija que esa identidad se pueda verificar en el consumer; el patrón del nombre por sí solo no admite ni rechaza (HR-33). |
| Falla un paso del job de lint | Ejecute el preflight completo antes de empujar, no solo el paso roto. |
| Va a añadir, renombrar o eliminar un job del workflow | Actualice los tres conjuntos en el mismo PR — jobs del workflow, `needs` del agregador y conjunto conocido por el evaluador; una clave de `needs` desconocida es violación, no se ignora (HR-29). |
| Aparece una fricción que ninguna regla cubre | Aplique el protocolo de HR-11: registrar con evidencia, arreglar por el pipeline, destilar en regla. |
| El PR sube una baseline o una entrada a un manifest declarado | El gate compara la entrada contra la copia de la rama base; la relajación solo pasa con su campo de datos de motivo y referencia, validado por el propio gate (HR-15). |
| Va a guardar un registro acumulativo entre sesiones | Sin clave de upsert: una observación nueva por entrada. |
| Debe reiniciar la aplicación de producción | Use el procedimiento del runbook de deploy; el reinicio directo redespliega el HEAD de la rama por defecto sin gate de evidencia. |
| Hereda un proceso vivo (vigía) de otra sesión | Verifique qué hace leyendo su script; cumplido su propósito, termínelo; inesperado, deténgase y reporte su contenido. |
| Se declara un incidente de producción | Hotfix: issue `type:bug` → fix en main → deploy inmediato → release PATCH → post-mortem blameless con action items como issues (HR-20, HR-21). |
| Llega un aviso de seguridad externo o el fin de soporte de un componente y no hay fallo observado en producción | Hotfix preventivo: issue `type:bug` que cita el aviso → fix en main → deploy inmediato → release PATCH → notas que enlazan el aviso; sin post-mortem ni action items (HR-20, HR-21). |
| Va a esperar un resultado de CI o de otro actor | Aplique el modelo gentle-ai: required checks en la PR, sin strict; push a main más un nightly diario como red de seguridad; nunca un vigía IA. |
| Un run programado (nightly) sale en rojo sobre la rama por defecto | La issue `ci-red` de ese workflow, asignada al `coordinator` que declara el contrato del host (el administrador responsable del repositorio), es el aviso: arregle la causa y deje que el siguiente run programado en verde la cierre (HR-89). |
| Va a delegar una tarea que correrá en paralelo con otra | Asígnele worktree y rama propios en el encargo ; nunca dos actores sobre el mismo working tree. |
| Va a emitir un encargo de delegación | Llene `references/delegation-template.md` bloque a bloque desde lectura en vivo, con comando, salida y `verified_at`; una prescripción sin comando es hipótesis, no hecho. |
| Recibe SHA, conteos, rutas o superficies prescritos por el orquestador | Verifíquelos en vivo antes de ejecutar y reutilice lo que exista. |
| Va a comparar una medición local contra un baseline o gate de CI | Mida con la toolchain pineada del juez o re-mida con ella; sin pin no hay comparación válida (HR-26). |
| Un PATCH de settings respondió 200 pero el read-back no muestra el valor | Lea de vuelta dos veces con delay y verifique el plan de la org: el campo puede ser paywalled y descartarse en silencio. |
| Tests rojos solo en local y verdes en CI | Sospeche del `.env` local filtrando variables a `Settings`; aísle el entorno de tests o registre el rojo como ambiental (HR-28). |
| Va a cortar un release | Tag semver anotado + GitHub Release `Latest` + notas concisas + playbook `RELEASE-<TAG>.md` con imagen de rollback capturada antes de desplegar (HR-19). |
| El diff toca rutas de alto riesgo (parámetro 18) y no hay segunda revisión | El cuerpo del PR lleva el campo de evidencia de revisión (parámetro 19) con lente, veredicto y referencia, validado por el gate; la prosa libre no cuenta como evidencia. |

## §4 Execution Steps

### Adopción del patrón en un repo

1. **Audite.** Inventaríe cada control del CI —gate, auditoría, workflow
   programado o compensatorio— con su veredicto (se queda, se refuerza, se
   duerme, se retira), la evidencia que lo sostiene y el test que lo ve
   fallar; un control sin fixture violador se registra como
   `documented-only`, no como control (HR-32). Contraste cada afirmación de
   la documentación contra los workflows reales; corrija los desvíos en la
   misma sesión. Modelo de salida: `references/gate-verdicts.md`. El
   procedimiento reproducible del patrón web —recorrido, matriz de
   enforcement, consultas de solo lectura, preguntas del patrón y salida—
   vive en `assets/audit-issue-to-merge.md`. Registre además cada artefacto
   de gobierno del destino en el contrato de adopción con su destino —
   `adopted` hacia el artefacto del patrón que lo sustituye, o `retired`—
   (HR-46): la fase 3 ejecuta esa sustitución sobre el árbol y las
   instantáneas del host y no acepta un fichero de evidencia.
2. **Lea de vuelta el host.** Capture con GETs de solo lectura las
   respuestas de la API —etiquetas, settings de merge, protección de la
   rama, rulesets— en instantáneas JSON y contrástelas con el contrato
   declarado mediante `assets/host-readback/check_host_drift.py`: cada
   regla queda clasificada `host-enforced` o `documented-only`, y la que
   no tiene enforcement en el host `MUST NOT` describirse como gate
   (HR-34). El check nunca muta el host ni prueba una escritura para
   descubrir permisos; instantánea ausente o ilegible es un rojo, no un
   skip (HR-3). Las etiquetas se comparan además en las dos direcciones
   contra la instantánea de la fase 0 y contra el contrato, con
   `--labels-names` (#955); una etiqueta del host que el contrato no declara
   es hallazgo, y declararla `documented-only` es la vía documentada para las
   que crea el propio host (las nueve de las plantillas de issue). Esa regla
   sale en modo `advisory` —aviso por stderr, veredicto intacto— mientras los
   consumers se alinean, y en `strict` pasa a ser fallo.
3. **Mida.** Presupuesto real por PR, duración de la CI, falsos verdes conocidos,
   pasos de CI que nadie ejecuta en local. Sin cifra no hay decisión de gates.
4. **Instale.** Extraiga los parámetros del repo (`assets/parameters.md`),
   adapte los scripts de referencia (ubicación declarada en `assets/parameters.md`),
   configure la protección de rama (checks requeridos, sin force-push) y el
   preflight canónico que lee los pasos del job de lint del propio workflow.
   Si el consumer ejecuta el gate de contrato de PR con la comprobación
   `budget` activa, su workflow de contrato de PR `MUST` generar el mapa de
   orígenes y pasarlo con `--origins-file` (plantilla canónica:
   `assets/templates/.github/workflows/pr-contract.yml.tmpl`): sin el mapa, el
   árbol vendorizado (`.agents/skills/`) cuenta hacia dentro del presupuesto
   (#931) y cada PR de propagación del catálogo falla con un A1 que no es
   trabajo de quien abre la PR (#1133).
5. **Valide en real.** Ejecute de verdad cada gate que toque producción  y
   complete una cadena de PRs encadenados de extremo a extremo con CI en cada
   tramo antes de declarar el patrón adoptado.

### Operación por unidad de trabajo

1. Issue del repositorio con el enlace que cita el PR (`Closes` o `Refs`). El gate de
   issue-spec lee la issue remota, no su copia local, y exige solo ese enlace. La
   etiqueta `status:approved` la puede poner cualquiera, agentes incluidos, y ningún
   gate la exige (DysTelefonica/team-skills#1093, R1). Las seis secciones canónicas son
   la plantilla recomendada, sin gate (R2). La PR no se bloquea por la aprobación:
   bloquean el enlace a la issue, el tamaño y los commits convencionales.
2. Worktree dedicado y rama propia generada según el ruleset del repo
   (parámetro 1). Cuando la tarea corre en paralelo con otro actor, el
   worktree es propio y exclusivo. El encargo a otro agente se llena
   con `references/delegation-template.md`.
3. Preflight completo en local antes de cada push (HR-4).
4. PR con las etiquetas que lo aplican (`chain:partial` si es un intermedio) en el comando de creación; la etiqueta `type:*` es opcional porque el tipo va en el título convencional (HR-93); `Closes #<issue>` solo en la punta de la cadena (HR-6, HR-7).
5. Verifique `closingIssuesReferences` tras crear el PR; si no aparece, declare
   la excepción en el cuerpo y cierre a mano tras el merge (HR-7).
6. CI en vuelta: clasifique rojos solo tras identificar el paso que falla vía
   API; empuje los fixes; rerun solo para transitorios (gates del §3).
7. Merge con auto-merge —si el read-back de los ajustes del repo confirma
   `allow_auto_merge`; si no, merge manual tras el verde por la fila de §3— y
   commit de fusión, sin borrar la rama remota; con `strict`, actualice la
   rama y espere el verde sobre el SHA nuevo.
8. Deploy: registre el veredicto de la batería sobre la URL de salud del
   parámetro 6 de la revisión desplegada (HR-10); apague cualquier flag de
   prueba al terminar, también si la batería falla.

**Despacho post-merge (`workflow_dispatch`, #817).** Tras el merge
gobernado (paso 7) y antes del deploy (paso 8), el `runner-merge`
gobernado de cada consumer re-dispara por `workflow_dispatch` los
workflows que el contrato `host-contract.json` declara bajo la clave
opcional `post_merge_dispatch`. El disparo usa el mismo `GITHUB_TOKEN`
del job — `workflow_dispatch` sí crea ejecuciones con ese token,
mientras que `on: push` queda suprimida por el contrato de GitHub
Actions: por eso los merges gobernados de APAP_WEB y de cadete antes
de este fix salían sin `deploy`, sin `runner-detective`, sin
`runner-guard`, sin `ci` y sin `force-push-guard` corriendo sobre el
SHA fusionado. La lista se valida pre-merge: cada nombre debe existir
como workflow en el repo y su YAML debe declarar `on:
workflow_dispatch:`; el gate falla cerrado antes del `PUT /merge` si
falta alguna de las dos, sin secretos nuevos, App ni PAT. El cuerpo del
disparo lleva `ref` con la rama base del PR: esa API solo admite una
rama o una etiqueta y responde 422 a un SHA. Los workflows que declaren
`before` y `after` bajo `on.workflow_dispatch.inputs` reciben además el
rango auditado —`before` es la punta de la base leída antes del merge,
`after` el commit fusionado— para que el detective post-push lo audite
vía compare; declarar solo uno de los dos bloquea el merge. Los que no
declaren ninguno reciben el payload de siempre (#933). Ausente o
vacía es no-op con un warning a `stderr`, para no romper a los
consumers que aún no hayan migrado. Un 4xx/5xx del `POST
/repos/<repo>/actions/workflows/<wf>/dispatches` tras el merge sale
con exit 4 nombrando los workflows afectados y deja el merge intacto
(idempotencia hacia atrás: el merge ya ocurrió). La adopción de la
lista en cada consumer requiere PRs separadas posteriores que añadan
`workflow_dispatch` a los workflows que hoy solo declaran `push` (en
APAP_WEB: `deploy.yml` ya lo tiene; confirmar `runner-detective.yml`
y `runner-guard.yml`; en cadete: añadir a `ci.yml`,
`push-compliance.yml` y `force-push-guard.yml`) y que rellenen
`post_merge_dispatch` con los basenames correspondientes en su
`host-contract.json`. La columna «Dónde vive» de `parameters.md`
lista la adopción por consumer. Los checks que el consumer declara como no bloqueantes van en la clave opcional `advisory_checks` del mismo contrato: una lista de patrones de nombre (globs) de los check runs que no bloquean el merge (un job espejo `-gh` puede salir en rojo, o con `startup_failure` cuando se agota el crédito, sin parar los merges de los agentes; APAP_WEB#4411, #4423). Los guards de merge (`safe-merge`, `wait-ci` y el merge gobernado) dejan de juzgarlos; un check requerido nunca queda tapado por un patrón, y una forma inválida falla cerrado (#1762).

**Verificación del árbol integrado (`post_merge_verify`, #1440).** Los
detectores (`push-compliance`, `force-push-guard`) van en `post_merge_dispatch`
y se despachan tras cada merge; los workflows que verifican el árbol integrado
van en `post_merge_verify` y se despachan **solo cuando la PR iba atrasada**.
Antes del merge, ningún job requerido de un workflow de verificación, ni del
workflow de `post_merge_dispatch` que ejecuta el agregador
`check_required_jobs.py`, puede saltarse en `workflow_dispatch` (#1568). Reglas completas, exits y migración de
cadete: `references/integrated-tree-evidence.md`, sección «Verificación solo
cuando hace falta».

**Ventana de settle del detective post-push (#1019).** El push llega segundos
después del merge y el check requerido suele ser el rollup final de un DAG: la
API aún no lo ha publicado cuando el detective lee, así que `missing` y
`pending` son el CI en marcha. El asset espera `--poll-seconds` hasta
`--wait-seconds` (900) mientras los hallazgos sean esperables; techo agotado =
indeterminado, exit 2 sin incidente (HR-3). El workflow debe exceder el techo.

**Camino de merge (`governed_path`, #909).** El detective post-push puede
exigir que lo que llega a una rama protegida por contrato haya entrado por
el camino gobernado. Con la clave opcional `governed_path` del
`host-contract.json` —`enabled` (booleano), `actors` (lista de logins) y
`merge_marker` (regex de la primera línea del mensaje del commit de merge,
por defecto `^Merge PR #\d+ \(governed merge\)$`, la firma que emite el
merge gobernado)— un PR mergeado en esa rama cumple si su `merged_by.login`
está en `actors` o si su commit de merge habla ese idioma; si no, es una
violación y abre incidente. `merged_by` se lee del detalle del PR
(`GET /repos/<repo>/pulls/<n>`): la lista de PRs de un commit trae
`user.login`, que es el AUTOR del PR, no quien lo fusionó. Las dos rutas no
valen lo mismo: la del actor es la fuerte —la plataforma firma `merged_by` y
nadie lo edita desde la interfaz— y la del mensaje es la débil, porque quien
mergea por la web puede editar el título del commit de merge y escribir la
firma gobernada. El control detecta, por tanto, un bypass accidental y no uno
deliberado: quien quiera engañarlo tiene la ruta débil a mano. Para que el
camino gobernado sea el único con valor, declara en `actors` los fusionadores
legítimos y lee `merge_marker` como corroboración, no como prueba. Sin la
clave, o con `enabled: false`, el veredicto del detective no cambia; un
contrato inservible (`enabled` no booleano, `actors` vacía, `merge_marker` que
no compila) sale 2 (HR-3). La clave es detective, no preventiva: no depende
de un plan de pago, así que vale tanto en repos privados Free como en repos
con protección de rama, y su adopción en cada consumer es una PR aparte.

**Carril docs-only.**

Los PRs que solo documentan pueden usar un carril barato del consumer, con
regla estricta y fail-closed: TODOS los ficheros cambiados `MUST` ser de
documentación (la lista de rutas que cuentan como docs es dato declarado del
consumer). El marcador del carril es fail-closed: un PR marcado docs-only
que toque un fichero fuera de las rutas declaradas es una violación que el
agregador rechaza, nunca un atajo silencioso. Los eventos de release son
inmunes: el corte de release y el hotfix no usan el carril (HR-19, HR-20).
Un carril sin esa verificación del agregador es `documented-only` (HR-34),
no gate. (evidencia: ardelperal/APAP_WEB#1196 y #1202)

**Ramas generadas por la plataforma.**

El botón Revert crea su propia rama de reversión, y cada ecosistema de
actualización de dependencias habilitado en el repositorio abre las suyas;
ninguna casa con el patrón canónico (parámetro 1), y un prefijo de texto no
puede conceder la exención (HR-33). Para cada fuente de ramas de plataforma,
con los actores y patrones concretos como datos del parámetro 16:

1. **Admisión por identidad.** El gate de nombre y el gate de trazabilidad
   admiten la rama solo cuando el actor figura en la lista de actores exentos
   y la rama pertenece al mismo repositorio que el gate juzga; un prefijo
   exento con actor no exento, o un actor exento con rama de otro repositorio,
   es una violación ordinaria. Las ramas de propagación del catálogo
   (`skill-fleet/<consumer>`) se rigen igual: su identidad debe poder
   verificarse en el consumer, no presumirse del nombre.
2. **Trazabilidad.** El PR de reversión no abre issue: su trazabilidad es el
   PR que revierte, al que referencia. Las ramas de un ecosistema de
   actualización trazan contra el manifiesto o registro que la rama actualiza,
   que es el cambio verificable de la unidad de trabajo; el gate de issue-spec
   evalúa eso en lugar del contrato issue-first, nunca lo omite en silencio.

### Release, hotfix y post-mortem

**Corte de release (semver, estilo gentle-ai).**

1. Confirme que main está verde contra la base actual; el verde contra una base obsoleta no autoriza el release.
2. **Lo lanza un administrador del repositorio, con su credencial**: corte el tag anotado sobre la
   cabeza de la rama por defecto y empújelo; el workflow publica (HR-19).
3. Escriba las notas en el commit etiquetado como `RELEASE-<TAG>.md` desde
   `assets/templates/RELEASE-NOTES.md.tmpl`, que fija las secciones; la causa
   raíz completa vive en su doc dedicado, nunca en las notas (HR-21).
4. Ejecute el playbook de deploy (`RELEASE-<TAG>.md`): build/push, apply,
   rollout, verificación y rollback; captura la imagen de rollback antes.

**Hotfix (incidente de producción).** Procedimiento y política de suites: `references/release-runbook.md`.

1. Abra la issue canónica (`type:bug`) con la evidencia del incidente.
2. Aterrice el fix en main por el pipeline normal (issue aprobada `type:bug`,
   rama `fix/`, PR suelto, CI, merge); sin rutas paralelas (HR-20, HR-54).
3. Despliegue inmediatamente tras el merge y registre el veredicto sobre el SHA (HR-10).
4. Corte el release PATCH con notas que enlacen al issue (HR-19).
5. **Solo si hubo incidente**, escriba el post-mortem blameless en la ruta de
   post-mortems del consumer (parámetro 9) con secciones Timeline (UTC) /
   Impact / Root cause / What worked / What failed; causas de sistema, nunca
   personas (HR-21). En el preventivo sin fallo observado, este paso no aplica:
   las notas citan el aviso (HR-21).
6. **Solo si hubo incidente**, abra cada action item como issue de GitHub con
   owner y verifique que no queden solo en el doc (HR-21).

### Destilación de fricciones (protocolo de mejora continua)

1. Detecte con evidencia: sin incidente citado no es fricción, es opinión.
2. Regístrela inmediatamente y distinga el destino: fricción local del
   consumer → su tracker; defecto atribuible a la skill →
   `DysTelefonica/team-skills` vía `report-friction` (clasificación,
   saneado y deduplicación por huella; ver `references/cli-spec.md` §8).
   Clasifique como bloqueante o de seguimiento; DysTelefonica/team-skills#279 define el
   ciclo evidencia → triage → corrección (documentación operativa generada en destino)
   y remite a este comando para el tránsito hacia la skill.
3. Arregle por el pipeline normal (issue, worktree, PR, CI, merge), nunca
   mezclada con otro cambio.
4. Destile en regla con su ternario completo: regla, rojo que la creó,
   procedimiento correcto.
5. Vigile la recurrencia: la segunda ocurrencia se automatiza (gate, workflow
   programado o cambio de diseño), no se arregla a mano otra vez.
6. Abra la contraparte en la skill: todo fix de CI genera DOS issues — una
   en el repo afectado (arregla el CI) y otra en la skill canónica (arregla
   el patrón) — (directiva permanente del operador, 2026-10-02, registro
   Engram #8138). Una fricción rastreada solo en el repo deja el patrón sin
   corregir y el siguiente repo o IA la vuelve a pagar.
7. Audite periódicamente: una pasada que compare cada afirmación de la doc
   contra la realidad de los workflows y declare qué claims quedaron verificados.

## §5 Output Contract

El contrato se declara por modo de ejecución: la salida declara `mode` y solo
lleva las keys aplicables a ese modo; las keys de otros modos van ausentes,
no vacías.

| Key | Type | Description |
|---|---|---|
| `mode` | `"adoption" \| "operation" \| "audit"` | Modo declarado; determina qué keys aplican. |
| `adoption_gate` | `"checklist_complete" \| "blocked"` | Solo `adoption`: estado del GATE DE ADOPCIÓN del §1 — checklist fase por fase verificado, o adopción bloqueada con la fase pendiente. |
| `pattern_params` | object | `adoption`, `audit`: los parámetros del repo resueltos según `assets/parameters.md`. |
| `gate_verdicts` | array | Solo `audit`: `{gate, verdict, evidence}` por cada gate auditado. |
| `frictions_registered` | string[] | `operation`, `audit`: fricciones registradas con su evidencia (issue, PR, run). |
| `frictions_distilled` | string[] | Solo `operation`: reglas destiladas con su ternario completo. |
| `evidence_shas` | array | Solo `operation`: `{sha, context, state}` — estados de commit registrados por revisión. |
| `preflight_command` | string | Solo `operation`: comando canónico ejecutado antes del último push. |
| `hr_traceability` | array | Solo `audit`: pares `{rule, evidence}` que trazan cada HR-N aplicada a su fricción de origen. |
| `risks` | string[] | Todos: riesgos abiertos (gates sin medir, contradicciones doc-workflow pendientes). |
| `next_recommended` | `"fix_violations" \| "retry_checklist" \| "register_friction" \| "none"` | Todos: siguiente acción — enum propio de esta skill (hallazgos de auditoría → `fix_violations`; GATE DE ADOPCIÓN incompleto → `retry_checklist`; fricción sin registrar → `register_friction`; nada → `none`). |

## §6 Anti-patterns

| Symptom | Fix |
|---|---|
| Etiquetas aplicadas después de crear el PR y el gate queda rojo | Etiquete en `gh pr create --label`; si ya creó el PR, use la API REST y espere rerun o push. |
| `Closes` en el título o en un tramo intermedio cierra la issue antes de tiempo | Palabras de cierre solo en el cuerpo del PR punta; intermedios con `Refs` y etiqueta de cadena (ardelperal/APAP_WEB#1138). |
| Verde en local y rojo en CI por un paso de lint que el runner de tests local no ejecuta (parámetro 13) | Preflight canónico que reproduce el job completo; ejecútelo antes de cada push. |
| Gate que imprime «`OK (0 hallazgos)`» sin haber corrido el herramienta | Fail-loud: el gate falla si el herramienta no está instalado o no midió (HR-3). |
| Un rojo de raíz enmascarado como N fallos en el agregador | El agregador separa causa raíz de skips en cascada y agrupa las consecuencias. |
| Job cableado en `needs` y ausente del conjunto conocido falla sin que el agregador lo note | Paridad three-way verificada: `jobs(workflow) − {agregador}` = `needs` = conjunto conocido; una clave de `needs` desconocida cuenta como violación y no se ignora (HR-29). |
| Un check requerido sale en verde desde un evento manual o programado que nunca evaluó el PR | Nombres requeridos solo desde el evento que evalúa; en cualquier otro, otro nombre de contexto o fallo — nunca éxito sin evaluación (HR-30). |
| El verde sobrevive a la edición del cuerpo del PR o a un cambio de etiquetas de la issue enlazada | Disparador para el dato mutable donde exista y reevaluación en el merge donde no; un gate sin relectura del dato no certifica nada (HR-31). |
| El mismo rojo de avisos aparece a la vez en ramas sin relación —siete ejecuciones del gate de avisos en cuatro ramas dentro de 80 minutos (2026-09-29/10-01; ejecuciones 36737166885, 36739875318, 36741326730, 36747068968)— | El veredicto depende de la base de avisos del momento, no del diff: clasifíquelo como rojo externo, abra issue y re-agende el gate a programado más PRs que tocan manifiestos (HR-39). |
| Test que «prueba» el control afirmando subcadenas del fuente del script o del workflow | Ejecute la lógica del control contra un fixture que viola la regla y observe el veredicto de fallo; la prueba de subcadenas no cuenta como evidencia (HR-32). |
| Exención de gate concedida por un prefijo del nombre de rama: renombrar la rama basta para saltarse el gate | Exención solo por identidad verificable — actor exento Y origen en el mismo repositorio, como datos del parámetro 16; el prefijo del nombre no es identidad y la exención que concede solo es una brecha (HR-33). |
| PR de reversión de la plataforma bloqueado por el gate de nombre en el momento de más prisa | El botón Revert genera su propia rama: admítala por identidad verificable según el parámetro 16, con el PR revertido como trazabilidad; exigirle el patrón canónico bloquea el revert sin proteger nada (HR-33). |
| Control compensatorio documentado y nunca visto fallar | Mismo baremo que un gate: fixture violador y veredicto de fallo observado; sin eso es `documented-only`, no control (HR-32). |
| Etiqueta documentada que no existe en el host: la doc ordena aplicarla y ningún gate la encontrará jamás | Contraste con la API del host mediante el drift check de solo lectura (`assets/host-readback/`); la etiqueta que el host no tiene se crea o se borra de la doc en la misma sesión (HR-34). |
| Bucle `--watch`, watcher de sesión o vigía IA esperando CI | Mecanismo primero: auto-merge armado más `allow_update_branch` —con disponibilidad verificada por el read-back de los ajustes del repo—; donde no hay mecanismo, script versionado con deadline y fallback; sin procesos vivos de sondeo, ni siquiera como vigía que sobrevive a la sesión. |
| Variable global que aprueba o bloquea deploys para siempre | Estado de commit por SHA; la evidencia viaja con la revisión (HR-10). |
| Fix de fricción aplicado a mano sin registrar | El rojo vuelve con la próxima sesión; registre con evidencia y destile en regla. |
| Registro acumulativo guardado con upsert por clave | Una observación nueva por entrada; el upsert sustituye el contenido. |
| Rerun de un run cuyo SHA ya está corregido en local | Empuje; el rerun reproduce el SHA original y quema un ciclo de espera. |
| Batería ejecutada con los tests de la rama por defecto contra un deploy anterior | Worktree en la revisión desplegada; los fallos por desfase se clasifican, no se registran como fallo del deploy. |
| Baseline de un ratchet editada a mano en cada reducción | Comando de regeneración de baseline; el gate solo rechaza entradas nuevas (HR-15). |
| El mismo PR que el gate juzga sube la baseline o añade una entrada a la allowlist | El gate compara cada entrada editable contra la copia de la rama base; la relajación exige su campo de datos con motivo y referencia (HR-15). |
| Causa raíz enterrada en las notas de release o en el cuerpo del PR | Notas concisas con enlace; el post-mortem vive en su doc dedicado (HR-19, HR-21). |
| Fix de incidente viviendo solo en una rama paralela esperando el release regular | Hotfix aterriza en main, deploy inmediato y release PATCH (HR-20). |
| Post-mortem que nombra personas como causa | Blameless: causas de sistema; falló el proceso, no la persona (HR-21). |
| Deploy sin imagen de rollback capturada | Capture la imagen de rollback en el playbook antes de aplicar. |
| Bucle `--watch`, watcher de sesión o vigía IA esperando CI | Mecanismo primero: auto-merge armado más `allow_update_branch` —con disponibilidad verificada por el read-back de los ajustes del repo—; donde no hay mecanismo, script versionado con deadline y fallback. |
| Dos agentes sobre el mismo working tree | Un worktree por actor concurrente; el síntoma es el commit sobre la rama ajena a mitad de vuelo. |
| Prescripción del orquestador ejecutada sin verificarla | El snapshot puede ser stale: verifique SHA, conteos y rutas en vivo y reutilice lo existente. |
| Encargo que nombra repo, superficies o SHAs sin comando de verificación | Use `references/delegation-template.md`: cada dato con comando y salida en vivo; el agente que lo recibe reporta el desajuste en vez de adaptarse. |
| Medición local comparada contra el juez de CI sin toolchain pineada | Pin de versiones en la stack de medición o re-medición por la toolchain del juez (HR-26). |
| PATCH de settings dado por bueno por su 200 OK | Read-back doble con delay y verificación del plan: paywalled se descarta sin error. |
| Suite que solo pasa con el `.env` del desarrollador delante | Aísle el entorno de tests del `.env` local y documente los rojos ambientales conocidos (HR-28). |
| Rojo de CI diagnosticado grepeando logs del runner en vez de pedir la evidencia por paso | `gh api repos/<org>/<repo>/actions/jobs/<id>` separa el paso que falla; el log del runner equivocado (hosted frente a self-hosted) fabricó el diagnóstico «Docker daemon» ×3 (C2 del porting-guide). |
| Premisa de propagación o de gobernanza del destino tomada de su documentación | Audite el mecanismo real en vivo (hooks, reconciliador, markers, manifest) antes de depender de él; la premisa falsa dejó espejos stale medio tramo (C4 del porting-guide). |
| Adopción del patrón lanzada sin el checklist de pre-vuelo | GATE DE ADOPCIÓN del §1: sin `references/porting-guide.md` completado no se delega trabajo, ni se toca el repo destino, ni hay PR (anclaje: Cadete, 2026-09-30/10-01). |
| Re-implementar autoridad de review en el patrón (linajes, recibos, rondas de jueces, consentimientos como reglas de CI) | Es capacidad del harness (`gentle-ai`); el patrón la asume instalada, no la duplica ni la documenta como propia. |
| Lente de revisión exigida solo en prosa (ningún gate la lee) | Para diffs de alto riesgo, campo estructurado de evidencia (lente, veredicto, referencia) en el cuerpo del PR, validado por un gate; la prosa libre no es evidencia. |

## §7 Companion skills

| Skill | Qué posee | Cargar junto cuando |
|---|---|---|
| `repository-delivery-governance` | Auditoría genérica del repositorio y matriz de enforcement (policy documentado, validado en local, CI, host, manual) | Vaya a auditar o cambiar la protección de rama, checks requeridos o política de merge. |
| `deterministic-quality-harness` | Ratchets, identidad estable de hallazgos y assets de gates (p. ej. `check_pr_size.py`, policy files) | Vaya a instalar o ajustar el motor de un gate. El qué y cuándo de la operación es esta skill. |
| `ci-pattern` (esta skill) | Operación por unidad de trabajo, evidencia por SHA, cadena de PRs y release | — |
| `branch-pr` | Ciclo de apertura y fusión del PR | Vaya a abrir o fusionar el PR de una unidad de trabajo bajo este patrón. |
| `chained-pr` | Encadenado de PRs cuando el diff supera el presupuesto | El diff supera el presupuesto y va a encadenar PRs. |
| `work-unit-commits` | Partición de commits por unidad de trabajo | Vaya a planificar los commits del PR por unidad de trabajo. |
| `documentation-alan-style` | Documentación que refleja el código real | Vaya a actualizar la documentación del CI para que refleje el código. |
| `oracle-vps-github-runners` | Provisión y operación de runners self-hosted en VPS Oracle: restricciones de arquitectura y sistema del pool (una réplica de imagen amd64-only no arranca en arm64; los jobs Windows nunca son movibles — su HR-15) y receta de siete pasos de migración de repo | Vaya a mover jobs del patrón a runners self-hosted o a auditar por qué un job no es movible entre runners del pool (ardelperal/APAP_WEB#1204, #1214). |

Frontera con `deterministic-quality-harness`: su asset `check_pr_size.py` y el de
este patrón (`assets/pr-size/`) aplican la misma regla: la única excepción al
presupuesto es la etiqueta `size:exception` que decide quien señala HR-87 (decisión
del dueño, #806 y 2026-11-02; `slices/partials/web.md` del catálogo `DysTelefonica/team-skills`),
y el campo `size-exception-reason:` del cuerpo no existe ni se lee. Los lockfiles
generados (`uv.lock`, `package-lock.json`, `pnpm-lock.yaml`, `poetry.lock` y `requirements*.lock`) no cuentan para el presupuesto (#1177), ni `odd/tasks/*.md` (#1611), ni los que el `.gitattributes` de la base marca `linguist-generated`; la documentación escrita a mano sí cuenta (#1440, HR-54.11).

## §8 References

- `assets/branch-name/` — gate del nombre de rama del PR (parámetro P01): la regex es dato (`--pattern`, por defecto `<type>/<slug>` sin número de issue), exige el nombre completo y exime la rama por defecto, `archive/*`, `skill-fleet/*` y las ramas de Dependabot solo si `--actor` es el bot; lo anterior a la convención se lista con `--allow`. Salida 2 ante regex ilegible o rama vacía. Es el control compensatorio de un host sin rulesets (#806). Desde R10 de #1093 solo avisa: el nombre no conforme imprime `AVISO` y sale 0; el exit 2 se mantiene ante entrada inválida.
- `assets/release-gate/` — gates de release sobre el tag que dispara el release
  (HR-19 y HR-20): `check_release_tag.py` exige tag semver estricto
  (`vMAJOR.MINOR.PATCH`, sin ceros a la izquierda ni sufijo), anotado, con versión
  mayor que la última release y commit alcanzable desde la rama por defecto; corre
  en local con `git` y sin red. `check_release_ci.py` mide lo que el anterior no
  puede —que el CI esté en verde **sobre el commit que se etiqueta**—: resuelve el
  commit del tag con `git`, busca los runs del workflow de CI (`--workflow`, por
  defecto `ci.yml`) para ese `head_sha` y exige que el más nuevo haya terminado en
  `success`; sin runs para ese SHA sale 2. team-skills no publica releases: el
  dogfooding se sustituye por el test sobre repositorio git temporal, exención
  documentada en la matriz.
- `assets/image-provenance/` — procedencia de la imagen en consumers que la
  construyen fuera del CI (HR-83): `image_provenance.py manifest` (CI, manifiesto
  sha256 del árbol desplegable en el commit del tag, asset de la release),
  `build_release_image.py` (clon limpio del tag, etiqueta de revisión) e
  `image_provenance.py gate` (antes de `oc set image`: imagen contra manifiesto y
  procedencia, con diff frente a la imagen en ejecución). Parámetros por consumer en
  un JSON (`image-provenance.example.json`); detalle en su `README.md`.
- `assets/ci-red/` — aviso del run programado en rojo (HR-89):
  `report_ci_red.py` abre o comenta la issue `ci-red` de su workflow, asignada al
  `coordinator` del contrato del host, y el run programado en verde la cierra. Los
  dos pasos del workflow están en su `README.md`.
- `assets/templates/.github/workflows/release.yml.tmpl` y
  `assets/templates/scripts/verify-release-output.sh.tmpl` — el camino de
  release de un consumer (HR-19 y HR-20): disparo por tag estable (`v*` y nunca
  `v*-*`), job `preflight` con los dos gates de arriba, publicación en el
  entorno protegido `release` con la GitHub Release marcada *Latest* y sin
  `--admin`, y job `verify` que comprueba que la release publicada es la del tag,
  no es un borrador y está marcada Latest, antes de comparar la revisión que
  sirve el endpoint de salud del consumer con el SHA del tag. Los valores a
  cambiar viven en el bloque `env` del workflow (ruta de las notas y
  verificación aplazable incluidas), salvo el runner, literal en las cuatro
  líneas `# RELEASE_RUNS_ON` (HR-61), y el entorno, en la variable del
  repositorio `RELEASE_ENVIRONMENT` (`none` = sin entorno, #1456); el job `provenance`
  (HR-83) solo publica si existe el fichero de `IMAGE_PROVENANCE_CONFIG`. Pasa el gate
  `assets/workflow-policy/` del propio canon
  (`assets/templates/tests/test_release_workflow_template.py`).
- `assets/templates/.github/workflows/pr-contract.yml.tmpl` y
  `assets/bin/origins_file.py` — el camino de contrato de PR de un consumer
  (#1133): el gate `assets/pr-contract/check_pr_contract.py` no ejecuta `git`,
  así que el workflow genera el mapa de orígenes —qué fichero vendorizado llega
  desde dónde— con `origins_file.py` y se lo pasa con `--origins-file`. Con el
  mapa, el árbol vendorizado (`.agents/skills/`) no cuenta para el presupuesto
  A1 y un renombrado desde una ruta de autoría sigue contando (#931); sin él,
  el gate cuenta todo y una PR de propagación del catálogo falla con un A1 que
  no es trabajo de quien abre la PR. La plantilla fija el paso que genera los
  datos del rango y el mapa. Es un solo job: el patrón es la copia vendorizada
  en el checkout de la base, sin token ni artefacto (#1396). El check requerido
  es el espejo que el job publica sobre la cabeza del PR: el check run nativo de
  `pull_request_target` queda en la base y el merge gobernado lee la cabeza; el
  motivo del duplicado está escrito en la plantilla. El consumer cambia la
  política de contrato de PR.
- `assets/ratchet/` — gate de ratchet shrink-only sobre hallazgos normalizados (HR-15 y HR-16):
identidades estables (`rule`, `path`, `fingerprint` independiente del número de línea) contra una
baseline versionada con `target`/`target_date`; rechaza lo nuevo, exige encoger la baseline para
fijar lo eliminado, compara contra la copia de la rama base (toda entrada añadida exige campo
`relaxation` con `reason`/`reference`) y trata la fecha vencida como hallazgo; sin prueba de vida de
la medición sale por 2 (liveness, HR-3).
- `assets/gate-hr-contract/` — contrato gate → HR → ruta (#1755, paso a): cada `assets/*/check_*.py` cita una HR que existe en SKILL.md y su ruta aparece en el bloque de esa HR; los incumplimientos de hoy están en `baseline.json` y el ratchet solo reduce (uno nuevo falla, uno corregido también hasta quitarlo del baseline). Sin gate de ejecución: lo corre la suite unitaria.
- `assets/gates/` — fricción de gates (#1179): `measure_gates.py` mide la línea base sobre un export; `run_gates.py` emite un veredicto único de los gates (en sombra: no es exigido).
- `assets/deps-chain/` — gate de la cadena de dependencias (HR-76, #1181): un PR que cambia el manifiesto de dependencias (`pyproject.toml` con `[project].dependencies`, `[project].optional-dependencies` o `dependency-groups`) y no cambia su lock (`uv.lock`, `requirements*.lock`, `poetry.lock` del
mismo directorio) es rojo; el gate nombra el manifiesto, el lock que falta y el comando que lo regenera (`uv lock --project <dir>`). Un manifiesto sin lock no se mide (avisa) y uno ilegible falla cerrado (HR-3). Solo stdlib, sin red y sin ejecutar `git`: recibe la lista de ficheros cambiados del PR.
- `assets/exemptions/` — gate de identidad de exenciones (HR-33): escanea
  documentos JSON (baselines, políticas, matrices) y exige que toda exención
  declarada como dato — `relaxation`, `exemption` — lleve una identidad
  verificable: `actor` no vacío o `issue` positivo; una exención sin
  responsable auditable no es gobierno.
- `assets/templates/.github/dependabot.yml.tmpl` y `assets/dependabot/config.py` — la dirección de Dependabot de un consumer (HR-75, #1182): un ecosystem por manifiesto, con el `directory` de cada uno en el directorio donde vive ese manifiesto. El consumer lo declara en su contrato de adopción (`dependabot.ecosystems`) y el canon genera el fichero (`ci-pattern dependabot render <repo>`; `check` dice si el del consumer coincide). Dependabot actualiza el manifiesto, no el lock: el lock lo regenera el PR que cambia el manifiesto (#1181).
- `assets/required-jobs/` — primer asset ejecutable de la skill: agregador
  fail-closed de jobs requeridos con política externa (sin nombres de jobs,
  eventos ni skips en el código), política de ejemplo y suite con test de
  paridad workflow↔política; el `README.md` del asset documenta el destino
  en el consumer y el cableado de `toJSON(needs)`.
- `assets/workflow-policy/` — gate de política de workflows (HR-3 y HR-26 y HR-30): lector YAML estructural fail-closed, solo stdlib y sin red, que
  verifica `uses:` por SHA/digest, toolchain exacta, fail-loud en los jobs
  requeridos y publicación de checks requeridos solo desde eventos de PR;
  rechaza las claves duplicadas (salida 2) y exige en todo job
  `timeout-minutes`, un grupo `concurrency` (de job o de workflow), ningún
  puerto de host fijo en los servicios y un `timeout … docker info` antes del
  primer `docker run` (#806); en un workflow con `pull_request`, un
  `cancel-in-progress: true` literal es hallazgo (se evalúa, #1600: `false`, falsa salvo en
  `synchronize` en todo evento de PR, o sobre `github.ref` y falsa en la rama base, como `${{ github.ref != 'refs/heads/main' }}`;
  `|| true`, funciones u otros contextos son hallazgo): una ejecución cancelada con sus jobs
  ya creados deja un `required` cancelado en el SHA (#978), que el merge gobernado y el
  merge gobernado ignoran si hay un gemelo no cancelado del mismo nombre y que
  bloquea si no lo hay (#1591, #1598); y compara los
  workflows analizados entre sí para exigir que un gate con dos instancias
  (disparador propio y llamada `workflow_call`) separe su cola por instancia:
  sin discriminante, la instancia pendiente se cancela y el PR queda rojo sin defecto (#1145, HR-73);
  la lista de jobs requeridos viene de la política de `required-jobs` y un
  job requerido ausente de todo workflow analizado es hallazgo; fuera de los eventos de PR, el único `true` admitido es un grupo de `concurrency` cuyo nombre termina en el sufijo fijo `-postmerge`, y solo en un workflow que se dispara por `push` a la rama base y por nada más (#4356): la verificación de post-fusión de una fusión más nueva deja obsoleta la anterior.
- `assets/audit-issue-to-merge.md` — procedimiento reproducible de la auditoría issue→merge del patrón web (HR-10 y protocolo de mejora continua): recorrido ordenado, matriz de enforcement con el vocabulario de las cinco capas, consultas de solo lectura al host, preguntas del patrón con su HR y salida con evidencia `fichero:línea`; Markdown puro, sin script (el check de deriva ejecutable es el gate de host-readback).
- `assets/host-readback/` — asset de readback del host: contrato de
  ejemplo (`host-contract.example.json`), drift check de solo lectura
  (`check_host_drift.py`, stdlib, sin red) y suite de tests; clasifica
  cada regla `host-enforced` o `documented-only` (HR-34) contrastando el
  contrato declarado con instantáneas JSON de las respuestas de la API.
- `assets/parameters.md` — los parámetros que se extraen por repo, con los valores
  del consumer de origen como ejemplo y la ubicación de los scripts de referencia.
- `references/delegation-template.md` — plantilla canónica de encargo de
  delegación: repo verificado en vivo, base y tip, worktree y rama
  generada, superficies editables verificadas, hechos en vivo a confirmar por
  el agente que lo recibe, condiciones de parada y plazo con reporte por transición.
- `references/fricciones.md` — catálogo destilado: fricción, antídoto y evidencia.
- `references/porting-guide.md` — checklist de pre-vuelo de la adopción fase
  por fase; cada gate cita el incidente real de Cadete (2026-09-30/10-01) que
  lo justifica. Exigido por el GATE DE ADOPCIÓN del §1.
- `references/gate-verdicts.md` — veredicto de cada gate del inventario con su base. `references/propagation-fast-path.md` — vía rápida del PR de propagación (#1865): job `propagation-scope` (`assets/propagation-scope/classify_propagation.py`) y `marker_lane` para que `required` salga en verde sin el CI caro cuando el PR del bot solo trae payload, incluido `.agents/skills/**` y el canon de ci-pattern (S5).
- `references/benchmark-gentle-ai.md` — ideas transferibles y rechazadas de otro CI.
- `references/incidents.md` — ejemplo destilado de hotfix, post-mortem y release sobre un incidente real de pérdida de datos.
- `references/release-runbook.md` — el camino de release y de hotfix paso a
  paso: quién lanza y con qué comandos, la secuencia del hotfix (rama `fix/` —
  `hotfix/` lo rechaza el gate—, PR suelto con Chain Context 1/1, merge en
  verde, tag anotado, release, post-mortem) y la política de suites (las caras
  en cada PR y en `main`, las más caras reservadas a `main` y al nightly, y la
  release no repite ninguna: exige el CI en verde del commit del tag).
- `references/cli-spec.md` — contrato normativo de la CLI `assets/bin/ci-pattern`:
  comandos, códigos de salida, manifiesto, idempotencia y frontera honesta.
- `references/asset-inventory.md` — inventario de extracción de los activos y
  parámetros del patrón (62 activos, P01-P48, huecos G1-G12) tomado del origen
  verificado; fuente de las citas de `assets/parameters.schema.json` y `assets/templates/`.
- Implementación de referencia del resto del patrón: versionada hoy en
  `ardelperal/APAP_WEB` (`scripts/preflight.py`, `scripts/check_issue_specs.py`,
  `scripts/check_release_evidence.py`, `scripts/check_release_e2e_required.py`,
  `scripts/production_smoke.py` y `.github/release-e2e-paths.txt`), pendiente
  de publicarse como asset portátil de esta skill; el agregador de jobs
  requeridos ya vive aquí (`assets/required-jobs/`). Detalles en
