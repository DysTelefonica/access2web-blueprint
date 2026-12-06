# Parámetros del patrón de CI

Todo lo que varía de un repo a otro vive en esta tabla. Adopte el patrón
extrayendo estos valores primero; ninguna regla de la skill depende de los
valores concretos del consumer de origen (`ardelperal/APAP_WEB`), que figuran
solo como ejemplo verificado.

## Los veintinueve parámetros

| # | Parámetro | Valor en ardelperal/APAP_WEB (consumer de origen; ejemplo verificado) | Dónde vive | Quién lo lee |
|---|---|---|---|---|
| 8 | Política de merge | Commit de fusión, rama remota conservada, sin `strict`, sin cola de merge; CI una vez en la PR; `push` a `main` más nightly diario como red de seguridad | Settings del repo | Gate de evidencia del deploy |
| 3 | Etiquetas canónicas | `chain:partial`, `size:exception`, `type:*`, `status:approved` | Configuración de labels del repo | `type:*` y `status:approved` son convención (desde #1093 ningún gate las exige; el tipo del PR sale de su título convencional, HR-93); `chain:partial` y `size:exception` los leen los gates de cadena y de tamaño |
| 4 | Contextos de estado por SHA | `release/smoke-production`, `release/e2e-production` | Lista cerrada de contextos | `scripts/check_release_evidence.py` |
| 5 | Rutas sensibles | Globs de auth, sesión, CSRF, migraciones y runtime (49 líneas) | `.github/release-e2e-paths.txt` | `scripts/check_release_e2e_required.py` |
| 6 | URL de salud | `https://<host>/healthz` (expone `.revision` del deploy) | Constante del smoke | `scripts/production_smoke.py` |
| 7 | User-Agent del smoke | Agente propio con reintentos y host de la redirección | Constante del smoke | `scripts/production_smoke.py` (403 de Cloudflare sin él) |
| 1 | Regex de rama | `^(feat\|fix\|chore\|docs\|refactor\|perf\|test\|build\|ci\|revert)/[a-z0-9._-]+$` | Ruleset de protección de rama del repo | El ruleset del host enforza la regex; no hay gate local de nombre — la derivación de la issue por nombre de rama está retirada (A5) |
| 2 | Presupuesto de revisión | `400` líneas (adiciones + eliminaciones del PR; los lockfiles generados —`uv.lock`, `package-lock.json`, `pnpm-lock.yaml`, `poetry.lock`, `requirements*.lock`— no cuentan, y ningún otro fichero generado queda fuera) | Constante del gate de tamaño | `assets/pr-size/check_pr_size.py`; la única excepción es la etiqueta `size:exception`, aplicada solo por el mantenedor cuando partir la PR rompería `main` (A1, #1177). La medida local cuenta exactamente como A1 —las adiciones y eliminaciones que ve la API de GitHub— y avisa en voz alta cuando parte de las líneas contadas solo cambian el final de línea (#1753) |
| 9 | Ruta de post-mortems | `docs/postmortems/<date>-<slug>.md` | Convención de docs del repo | HR-21 (post-mortem blameless); HR-19 (notas de release); HR-48 (la documentación del proyecto vive en su repo, y el gate de las fases 3 y 5 lo comprueba) |
| 10 | Playbook de release | `RELEASE-<TAG>.md` en la raíz del repo | Raíz del repo | HR-22 |
| 11 | Runbook e2e de producción | `docs/runbooks/e2e-production.md` | `docs/runbooks/` | Exclusión de §1; registro del veredicto (HR-10); el runbook es parte del arnés de evidencia y queda sujeto a HR-42 (premisas con comando de siembra o verificación) |
| 23 | Ubicación del playbook de CI del consumer de origen | `ardelperal/APAP_WEB@HEAD` — `odd/skill-ci-portable/ci-playbook.md` (415 líneas, «Regla 1» a «Regla 19»; no viaja con la skill). Verificado en solo lectura contra la API del host (2026-10-05). Las citas «playbook regla N» de §2 se refieren a ese documento | Referencias del consumer de origen | HR-5, HR-6, HR-7, HR-9 (citas de playbook) |
| 12 | Skills locales de testing y seguridad | `apap-testing-strategy`, `apap-security` | Catálogo local del consumer | Exclusiones de §1 |
| 13 | Runner de tests | `pytest` | Configuración de la suite local | HR-4 (paridad de preflight); §6 |
| 14 | Eventos autorizados a publicar checks requeridos | `pull_request` (el único evento que evalúa el PR); `push`, `workflow_dispatch` y `schedule` publican bajo otro nombre de contexto o fallan | Disparadores del workflow de cada gate | HR-30 (publicación de nombres requeridos); HR-17 (fallback manual) |
| 15 | Dato mutable → disparador o reevaluación en merge | Cuerpo del PR → sin disparador (editar el cuerpo no dispara el gate); etiquetas del PR → `labeled`/`unlabeled`; estado y etiquetas de la issue enlazada → sin disparador en el host: reevaluar en el momento del merge | Disparadores de los workflows de los gates + procedimiento de merge | HR-31 (verde sobre datos mutables); HR-6 (higiene del autor) |
| 16 | Actores exentos y patrones de rama de plataforma | Actores exentos: el bot de dependencias del host y el actor de propagación del catálogo; patrones de rama de plataforma: `revert-<n>-<rama>` (botón Revert), el de cada ecosistema de actualización de dependencias habilitado y `skill-fleet/<consumer>` (propagación del catálogo); toda exención exige actor Y origen en el mismo repositorio, nunca solo el patrón | Lista de datos leída por el gate de nombre y el gate de trazabilidad | HR-33 (identidad verificable); gates de nombre e issue-spec |
| 17 | Contrato de host y drift check | `assets/host-readback/host-contract.example.json` (etiquetas, checks requeridos, métodos de merge, rulesets con su `enforcement`, flags de protección; cada regla `host-enforced` o `documented-only`) contrastado con instantáneas JSON de la API (repo, labels, branch-protection, rulesets) capturadas con GETs de solo lectura | `assets/host-readback/` | HR-34 (drift check; clasificación de reglas); paso 2 de la adopción §4 |
| 18 | Rutas de alto riesgo para revisión | Lista de globs mantenida como dato, con la misma forma que el parámetro 5 («rutas sensibles»); valores concretos aún sin fijar (el gate de evidencia es asset futuro, listado en S2) | Fichero de datos del consumer | HR-35 (evidencia de revisión); gate futuro |
| 19 | Campo de evidencia de revisión | `review-evidence:` en el cuerpo del PR, una sola línea, con `lens=`, `verdict=` y `reference=` | Cuerpo del PR | HR-35; gate futuro de evidencia |
| 20 | Ventana de la métrica de salud del presupuesto | 30 PRs fusionados (decisión del operador, 2026-10-02) | Métrica de salud (asset futuro) | HR-36 |
| 21 | Umbral de tasa de excepciones | 40% de los PRs de la ventana (decisión del operador, 2026-10-02) | Métrica de salud (asset futuro) | HR-36 |
| 22 | Manifiestos que disparan el gate de avisos en PR | Lista de rutas de manifiestos de dependencias (p. ej. `requirements*.txt`, `pyproject.toml`); valores concretos aún sin fijar en el consumer | Fichero de datos del consumer | HR-39 (gate programado + PRs que tocan manifiestos) |
| 24 | Ruta del registro operativo de incidentes | `docs/incidents/` — el mismo repositorio de la aplicación; un repositorio de operaciones aparte es opcional | `ci-pattern.yaml` (`P49_incident_log_dir`), con default del esquema | HR-21 (detalle técnico del incidente: IPs, hostnames, comandos, logs, cronología y estado de cada ticket); gate de fase 5 |
| 25 | Gestor de secretos declarado | «el gestor de secretos del consumer» (p. ej. Vault, OpenShift Secrets, 1Password) | `ci-pattern.yaml` (`P50_secrets_manager`), con default del esquema | HR-21 (credenciales y tokens: nunca en git, ni en un repositorio privado) |
| 26 | Superficies de UI (globs) | defaults del gate: `app/**`, `web/**`, `src/**`, `pages/**`, `components/**`, `views/**`, `templates/**`; el consumer los reemplaza con `--ui-glob` | argumentos del gate `assets/e2e-evidence/check_e2e_evidence.py` | HR-58 (evidencia e2e por PR); invariante `web.md` |
| 27 | Lista blanca no-UI | 25 prefijos por defecto (`.github/`, `docs/`, `scripts/`, `tests/`, manifiestos…); se reemplaza con `--non-ui-prefix` | ídem (`--non-ui-prefix`) | HR-58 |
| 28 | Directorio y patrón de flujos e2e | `tests/e2e_ci` y `*.spec.{ts,js,py}` | ídem (`--e2e-dir`, `--e2e-pattern`) | HR-58 |
| 29 | Sección de exención en el cuerpo de la PR | `## Exención e2e` (tilde-tolerant: `Exencion e2e` también casa; una sección vacía no exonera) | ídem (`--exemption-section`, `--pr-body-file`) | HR-58; HR-8 (la excepción como dato) |
EAD
| 30 | Perfil de runners del consumer | `self-hosted` en APAP_WEB (repo privado, cuenta Free: los minutos hosted agotados bloquean el CI entero — piloto ardelperal/APAP_WEB#1386) | `ci-pattern.yaml` (`P51_runners_profile`, default `hosted`) | gate `assets/runner-profile/check_runner_profile.py` (HR-61) |
| 31 | Etiquetas del pool self-hosted | conjunto exacto declarado por el consumer (precedente APAP_WEB: `self-hosted, Linux, ARM64, apap, oracle, coolify, noble, deploy` → P29 en `references/asset-inventory.md`) | `ci-pattern.yaml` (`P52_runners_pool_labels`) | gate `assets/runner-profile/check_runner_profile.py` (HR-61); vacio con perfil self-hosted = entrada invalida |
| 32 | Excepciones hosted justificadas | mapa job→motivo (causa de indivisibilidad, estilo HR-15) | `ci-pattern.yaml` (`P53_hosted_exceptions`) | gate `assets/runner-profile/check_runner_profile.py` (HR-61) |
| 33 | Despacho post-merge via `workflow_dispatch` | lista opcional de basenames de workflows re-disparados por `gh workflow run` tras el merge gobernado (#817): ausente o vacia = no-op con warning; entrada inexistente o que no declara `workflow_dispatch` en su YAML = exit 1 antes del merge (el `POST .../dispatches` devolveria 404); 4xx/5xx tras el merge = exit 4 con el nombre del workflow y merge intacto (sin rollback). Sin secretos nuevos ni App ni PAT: `workflow_dispatch` se dispara con el `GITHUB_TOKEN` del job aunque este fusione con esa misma identidad | `.github/host-contract.json` (`post_merge_dispatch`) | gate `assets/runner-controls/check_governed_merge.py:250` (Refs #817); la adopcion por consumer (workflow_dispatch en `ci.yml`/`push-compliance.yml`/`force-push-guard.yml` en cadete, etc.) es PRs separadas posteriores |
| 33b | Verificación del árbol integrado tras el merge | lista opcional de basenames de workflows que verifican el árbol fusionado (#1440): se despachan por `workflow_dispatch` solo si la PR iba atrasada respecto a su base (al día = no se lanza, el árbol es el verificado); misma validación previa que el parámetro 33 y, además, ningún job de `required_jobs` (`.github/required-jobs-policy.json` de la base; ilegible = exit 2) puede saltarse en `workflow_dispatch` (un `if:` que filtra por `github.event_name` sin admitir `workflow_dispatch` = exit 1 antes del merge; `!= '<otro evento>'` en una disyunción de nivel superior lo admite, y un salto declarado en `events.workflow_dispatch.accepted_skips` no cuenta, #1454); un nombre no puede estar también en el parámetro 33, que conserva los detectores tras cada merge; no vacía, deja fusionar una PR atrasada con el parámetro 38 en `off`; ausente = comportamiento de hoy | `.github/host-contract.json` (`post_merge_verify`) | gate `assets/runner-controls/check_governed_merge.py` (Refs #1440); en cadete, mover `ci` del parámetro 33 aquí y quitar el `if:` que salta sus jobs requeridos |
| 33c | Solape de workflows entre PR abiertas | opcional, `workflow_file_overlap` (booleano; ausente = false): el merge gobernado niega la fusión si otra PR abierta de la base toca el mismo fichero de `.github/workflows/`, nombrando PR y fichero (#1971). Lectura incompleta o valor no booleano: fallo cerrado | `.github/host-contract.json` (`workflow_file_overlap`) | gate `assets/runner-controls/check_governed_merge.py` (#1971) |
| 34 | Versionado del registro operativo de incidentes | `versioned`: el registro vive en el repo, en la ruta de P49 (por defecto `docs/incidents/`), y el gate de fase 5 lo escanea. `local-unversioned`: el registro es local, fuera de git; el gate no lo escanea ni lo exige y el documento operativo lo describe con esa frase, sin ruta. Con `local-unversioned` P49 no se usa. Si la ruta de P49 coincide con la del post-mortem (`docs/postmortems`), el gate de fase 5 falla con exit 1 nombrando `P49_incident_log_dir` (#927: endurecido a fallo tras la migración de cadete en #562; el resto de consumers ya no chocaba con el post-mortem). | `ci-pattern.yaml` (`P55_incident_log_versioning`), con default del esquema | HR-21 (el post-mortem se versiona siempre; el registro local no sale del equipo); gate de fase 5 |
| 35 | Job de PR que mide la fase 3 (gobierno) | El job que el consumer declara en `governance_seals.job` dentro del contrato de adopción; convención del canon: `governance-seals` | `.github/ci-pattern-adoption.json` (clave `governance_seals`), bloque `jobs:` de `ci.yml` y `required_jobs` de `.github/required-jobs-policy.json` | HR-72: la fase 3 —los sellos de `.governance-manifest.json` y el cableado de `P23_required_jobs` (HR-46)— se mide dentro del pull request; en un repo privado con plan Free es el agregador `required` del propio CI la única vía de enforcement, porque `branch_protection`, `rulesets` y `required_checks` están `unavailable` |
| 36 | Gate de imágenes de CI fijadas por digest | `off` (default: inerte) u `on` (mide el gate sobre los workflows del consumer) | `ci-pattern.yaml` (`P56_ci_images_gate`) | gate `assets/ci-images/check_ci_images_pinned.py` (HR-78) |
| 37 | Excepciones al gate de imágenes por digest | mapa referencia→motivo (motivo no vacío; la excepción que no casa con ninguna referencia es hallazgo) | `ci-pattern.yaml` (`P57_ci_image_exceptions`) | gate `assets/ci-images/check_ci_images_pinned.py` (HR-78) |
| 38 | Frescura exigida en el merge gobernado | `off` (por defecto: el CI corre una vez, en la PR; un PR atrasado en verde se fusiona y el árbol integrado lo verifica el CI post-merge del parámetro 33 o del 33b más el nightly; sin ninguno de los dos el atraso sigue bloqueando) o `required` (un PR atrasado se bloquea y un árbol integrado distinto del head sale con 5; para el consumer cuyo deploy compara el árbol fusionado con el revisado, #426; APAP_WEB lo usó y está en `off` desde APAP_WEB#3098). El solape de workflows (#783) se rechaza con cualquier valor; otro valor falla cerrado (2) | `.github/host-contract.json` (`merge_freshness`) | gate `assets/runner-controls/check_governed_merge.py` (Refs #1397) |
| 39 | Globs de UI del gate de evidencia e2e | lista de globs (por defecto `app/**`, `web/**`, `src/**`, `pages/**`, `components/**`, `views/**`, `templates/**`); sustituye a los defaults y `--ui-glob` manda sobre ella; una lista vacía o que no es de cadenas sale con 2 | `ci-pattern.yaml` (`P59_e2e_ui_globs`) | gate `assets/e2e-evidence/check_e2e_evidence.py` (fase 0, 0.6; la UI de cadete es `www/**`) |
| 40 | Job upgrade-path bloqueante | `off` (default: inerte) u `on` (la fase 4 exige que un workflow defina el job `upgrade-path` y que figure en `required_jobs`) | `ci-pattern.yaml` (`P60_upgrade_path`) | `assets/bin/ci-pattern` (`adoption check --phase 4`); forma del job en `references/porting-guide.md`, G4.7 (HR-92) |
| 41 | Señales de la parada de línea activas en el merge gobernado | objeto opcional con un miembro booleano por señal: `night_red_enabled` (señal `prerelease:night-red`, #1627) y `main_red_enabled` (señal `prerelease:main-red`, #1708). Sin la clave, o sin un miembro, la señal sigue activa (comportamiento de hoy). Una señal apagada no se consulta (el gate no lee su etiqueta) ni bloquea el merge, y el merge lo dice en una línea por `stderr`. Una forma que no sea un objeto con esos miembros (miembro desconocido, valor no booleano, clave presente con `null`) falla cerrado (2); la forma la valida el merge gobernado, no el readback del host | `.github/host-contract.json` (`stop_the_line`) | gate `assets/runner-controls/check_governed_merge.py` (Refs #1784) |
origin/main

El nombre de rama (parámetro 1) lo aplica el **ruleset del repo** sobre el
nombre de la rama al push (#518); ya no hay generador local.

Parámetros secundarios documentados en las fuentes: host de producción, versión
de Python y lista de checks requeridos (en este repo: `required`,
`pr-size / pr-size`; con ruleset en el host, este aplica la regex y el gate
`branch-name` no hace falta; en un host sin rulesets —repo privado de plan Free—
lo mide `assets/branch-name/check_branch_name.py`, que avisa sin bloquear: R10 de #1093).

## Policy file de gates dormibles (HR-18)

Un gate que pierde su justificación se duerme tras un policy file versionado;
nunca se elimina el candado construido. Esquema canónico del fichero —el que
implementa y valida `scripts/preflight.py` de `ardelperal/APAP_WEB`
(`ALLOWED_GATE_KEYS` / `VALID_ENFORCEMENT`, issue #1168) con su suite
(`tests/test_ci_gate_policy.py`)—, una entrada por gate dormible:

```json
{
  "gates": {
    "<nombre-del-gate>": {
      "enforcement": "dormant",
      "reason": "motivo de la dormición con su evidencia",
      "dormant_since": "AAAA-MM-DD"
    }
  }
}
```

Contrato del policy file (validado fail-loud: cualquier desvío levanta
`GatePolicyError` y el paso falla con código de salida propio; nada se
adivina ni se aplica en silencio):

- Nivel superior: un objeto con un objeto `gates`; una entrada por gate.
- `enforcement` es obligatorio y admite exactamente `dormant` y `enforcing`;
  otro valor o su ausencia invalida el fichero completo.
- `reason` es obligatorio y no vacío cuando `enforcement` es `dormant`: es el
  campo de datos que sostiene la dormición.
- `dormant_since` es opcional; si está, cadena no vacía (fecha de la
  transición a `dormant`).
- Ninguna otra clave está permitida: una clave desconocida rechaza el
  fichero completo.
- Fichero ausente equivale a política vacía: todos los gates quedan
  `enforcing` (default-deny: sin política no hay exención).
- Comportamiento: el gate dormido se ejecuta siempre y sus hallazgos se
  imprimen (nunca un falso verde silencioso); `dormant` devuelve 0 y
  etiqueta la salida como informativa; `enforcing`, un gate no listado o una
  política ausente devuelven el código de salida del propio gate.
- La re-activación es un cambio de datos de este fichero
  (`dormant` → `enforcing`) que pasa por review como cualquier PR.

Extensiones declaradas en versiones anteriores de esta tabla pero no
implementadas hoy por el validador de referencia —por HR-34 son
`documented-only`, no contrato de gate, hasta que el validador las
acepte—: `findings_exit_code` (limitar la supresión de `dormant` a un único
código de salida del gate), `activation_snapshot`, `grandfathered_entries`
y el campo `relaxation` (motivo + referencia obligatorios para toda
relajación respecto de la rama base). No escriba esas claves en el fichero:
hoy lo invalidarían como claves desconocidas.

Nota de reconciliación (2026-10-02, hueco G9 del inventario de activos
portable): este doc describía un esquema dormido (`policy_version`,
`activation_snapshot`, `grandfathered_entries`) que ningún fichero ni
validador implementa; el esquema canónico es el de arriba, que sí tiene
validador y tests.

Fuente del patrón: `grandfather-size-exceptions.json` de
Gentleman-Programming/gentle-ai (idea T1 del benchmark); regla R15 destilada
en la auditoría de origen (veredicto por gate en
`references/gate-verdicts.md`). Implementación y validador de referencia:
`scripts/preflight.py` de `ardelperal/APAP_WEB`.

## Policy file del agregador de jobs requeridos (HR-15, HR-29)

El agregador (`assets/required-jobs/`) lee su propia política: jobs conocidos
y skips aceptados por evento. Forma mínima del fichero (JSON):

```json
{
  "required_jobs": ["<job>"],
  "events": {
    "<evento>": { "accepted_skips": [] }
  }
}
```

Contrato de la política del agregador:

- `required_jobs` y `events` son obligatorias; `accepted_skips` lo es en cada
  evento declarado. Una clave desconocida invalida el fichero completo.
- Relajación respecto a la copia de la rama base: un job retirado de
  `required_jobs`, una entrada añadida a `accepted_skips` o un evento añadido.
  Endurecer no exige nada.
- Toda relajación `MUST` llevar el campo `relaxation` con `reason` y
  `reference`, cadenas no vacías y distintas de las que ya lleve la copia
  base: un campo heredado no ampara una relajación nueva (HR-15). El campo
  se valida siempre que esté presente: uno malformado no puede quedar
  esperando a "cubrir" una relajación futura.
- El gate recibe la copia base por `--base-policy`. Sin ese argumento, la
  salida declara que la comparación no se hizo (HR-3).
- Diferencia con el policy file de gates dormibles: la ejecución se evalúa con
  la política del PR, no con la de la rama base. HR-29 obliga a añadir job,
  `needs` y política en el mismo PR, y la copia base no conocería el job
  nuevo. La copia base solo decide si hay relajación.

## Scripts de implementación de referencia

El agregador de jobs requeridos ya está distribuido como asset portátil de
esta skill: `assets/required-jobs/` (gate fail-closed + comprobación de
paridad contra el workflow del consumer + política de ejemplo + suite; véase
su `README.md`). El presupuesto de revisión también: `assets/pr-size/`
(gate de presupuesto con la regla BP portada como dato
`VENDORED_ROOTS = (".agents/skills/",)` — el árbol vendorizado que recibe
el consumer queda fuera del presupuesto de 400, pero un renombrado
desde una ruta de autoría hacia una vendorizada sigue contando porque el
trabajo fue authored — más suite RED/GREEN de 15 tests; `#623`). `skills/`
**no** está excluido (`#1088`): en el canon es el catálogo de autoría y en
un consumer es su catálogo propio, así que sus líneas cuentan para el
presupuesto. El resto
sigue
versionado en el repositorio de origen del patrón, `ardelperal/APAP_WEB`
(bajo `scripts/` y `.github/`), pendiente de publicarse como asset portátil;
adáptelos a los parámetros de arriba, no al revés:

| Script | Función |
|---|---|
| `scripts/preflight.py` | Lee el job de lint del workflow y lo reproduce en local, paso a paso |
| `scripts/check_issue_specs.py` | Trazabilidad determinista: rama, etiquetas, cierre de issue |
| `scripts/check_release_evidence.py` | Evaluador fail-closed de un contexto de estado por SHA |
| `scripts/check_release_e2e_required.py` | Decide si el rango toca rutas sensibles |
| `scripts/production_smoke.py` | Smoke sin autenticación, con User-Agent propio y reintentos |
| `.github/release-e2e-paths.txt` | Lista de rutas sensibles, un glob por línea |

## Formato de `ci-pattern.yaml`

El validador (`ci-pattern params validate`) rechaza cualquier entrada ambigua o
mal tipada. Reglas que el adoptante debe respetar:

- **Las regex van SIEMPRE entrecomilladas** (`P01_branch_name_pattern: "^(feat\|fix\|…)$"`):
  sin comillas, una expresión que empiece por `[` se interpreta como lista y el
  parámetro se rechaza por tipo incorrecto.
- **Los paths son rutas relativas POSIX del repo**: sin `/` inicial, sin `..`, sin
  letra de unidad de Windows (`C:\…`) y sin separador ni ruta UNC de Windows
  (`\\servidor\…`). La ruta de salud de P19 es la excepción tipada:
  `P19_health_path` es una **ruta URL** que empieza por `/` (p. ej. `/healthz`).
- **Las listas tipan sus elementos** (`item_type` en el esquema) y se validan
  elemento a elemento; los objetos declaran sus `fields` y rechazan campos
  desconocidos.
- **Ni claves ni subclaves duplicadas**: la subclave repetida es entrada inválida
  (exit 2), no una sobrescritura silenciosa.

## Convención fija: el sufijo `-postmerge` (no es un parámetro)

Un grupo de `concurrency` cuyo nombre termine en el sufijo fijo `-postmerge` es el único que
admite `cancel-in-progress: true`, y solo en un workflow que se dispara por `push` a la rama base
y por nada más: la verificación de post-fusión de una fusión más nueva deja obsoleta la anterior
(#4356, APAP_WEB#4356). El sufijo no se configura, no es un parámetro del contrato de adopción y
no tiene lista de excepciones: el gate `assets/workflow-policy/check_workflow_policy.py` lo exige
junto al disparo por `push` a la rama base. Cualquier otro grupo con `true` en la rama base —y
cualquier `-postmerge` en un workflow con evento de PR o con `schedule`— es hallazgo.

## Checks advisory del host-contract (`advisory_checks`, no es un parámetro)

El consumer declara en `.github/host-contract.json` la clave opcional `advisory_checks`: una
lista de patrones de nombre (globs) de los check runs que **no** bloquean el merge. La leen
`safe_merge.py` y `wait_ci.py` (y el merge gobernado) desde el contrato del consumer; sin la
clave no hay advisory y el comportamiento es el de siempre. Un check **requerido** nunca queda
tapado por un patrón: si su nombre está en los requeridos, sigue bloqueando. Forma admitida:
una lista de globs no vacíos; cualquier otra forma falla cerrado (exit 2). Referencia:
`SKILL.md` (checks advisory) y `assets/runner-controls/advisory_checks.py`.
