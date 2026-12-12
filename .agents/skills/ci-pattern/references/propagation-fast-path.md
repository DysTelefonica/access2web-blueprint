# Vía rápida del PR de propagación (#1865)

El PR que abre `scripts/propagate-team-skills.ps1` solo cambia lo que el
catálogo integra: las skills vendorizadas en `.agents/skills/`, el slice de
`AGENTS.md`, `.team-skills.yaml`, `CLAUDE.md` y `.governance-manifest.json`.
Medido el 2026-11-28 en consumers con CI, ese PR tardó 25 min
(`ardelperal/APAP_WEB#4816`), 7 min (`DysTelefonica/cadete#1316`) y 3 min
(`DysTelefonica/access2web-blueprint#1778`) para tocar dos ficheros de texto.
Este documento deja que el CI del consumer lo reconozca y corra **un** job
trivial; el agregador `required` sale en verde porque la política declara el
salto del resto.

La ronda del propagador es quien fusiona el PR (fusión inmediata si la base no
exige checks; `--auto` si los exige). Para ese segundo caso el consumer necesita
que su check requerido reporte rápido: esto es lo que lo consigue.

## Qué se considera «solo payload» en el consumer

La misma lista que usa el propagador para fusionar el PR
(`Test-PropagationPayloadPath` y `Test-PropagationPrAutoMergeable` de
`scripts/propagate-team-skills.ps1`). Todo el payload, **incluido el canon**:
un PR del bot que solo trae rutas del payload pasa con CI mínimo también cuando
cambia `ci-pattern` (S5, decisión del dueño, 2026-12-02). La propagación no
toca código de producción: solo vendoriza skills en `.agents/` y reescribe las
líneas propagadas del `AGENTS.md`.

| Ruta | Estado admitido |
|---|---|
| `.agents/skills/**` (incluido `.agents/skills/ci-pattern/**`) | cualquiera |
| `.team-skills.yaml`, `.governance-manifest.json`, `CLAUDE.md` | alta, cambio, baja |
| el `agents_md_path` del consumer (`AGENTS.md` por defecto) | alta, cambio, baja |
| el documento operativo que regenera la ronda, si lo indica | alta, cambio, baja |
| `skills/**` | solo baja (retirada de la copia legacy v1) |

Un renombrado o una copia solo es payload si sus dos rutas lo son. Un
`AGENTS.md` de la raíz no es payload si el `agents_md_path` del consumer es
otro. `.github/**` nunca lo es, ni aunque `agents_md_path` apunte allí; tampoco
una ruta con barra invertida, absoluta o con un segmento `.`, `..`, `.git` o
vacío.

`payload_only=true` exige además que el evento sea `pull_request`, que la cabeza
sea la `bot_branch` del registro (o su `-vendored`) en el mismo repositorio, que
la base sea la `active_branch` y que la lista no esté vacía ni llegue a 3000
ficheros (la API trunca). Cualquier otra cosa da `false` con el motivo impreso.

## El clasificador: `assets/propagation-scope/classify_propagation.py`

Lo decide un script del canon con pruebas
(`assets/propagation-scope/tests/test_classify_propagation.py`), no una receta
en el workflow. El consumer lo ejecuta desde su copia vendorizada,
`.agents/skills/ci-pattern/assets/propagation-scope/classify_propagation.py`,
leída de la **BASE** del PR: un PR no puede cambiar el clasificador que lo juzga.

| Situación | Resultado |
|---|---|
| PR del bot con solo payload | `payload_only=true`, exit 0 |
| Cualquier otro PR | `payload_only=false`, exit 0, con el primer motivo |
| `push`, `merge_group`, `workflow_dispatch`, `schedule` u otro evento | `payload_only=false`, exit 0 |
| Falta una entrada, o la lista no se puede leer o no es la salida de `gh api .../files` | exit 2, sin salida |

El job corre en **todos** los eventos y siempre publica la marca: un job con
`if: github.event_name == 'pull_request'` se saltaría en `push` y arrastraría
el salto a los jobs caros por su `needs`. Con exit 2, o si `gh api` falla, el
job queda rojo y el agregador también (HR-3).

## El job: `propagation-scope`

Añádalo al workflow que contiene el agregador `required`. Sustituya
`BOT_BRANCH`, `ACTIVE_BRANCH` y, si su consumer lo cambia, `AGENTS_MD_PATH`
por los valores de su entrada en `fleet/registry.json`.

```yaml
  propagation-scope:
    name: propagation-scope
    runs-on: ubuntu-latest
    timeout-minutes: 2
    permissions:
      contents: read
      pull-requests: read
    outputs:
      payload_only: ${{ steps.scope.outputs.payload_only }}
    steps:
      - uses: actions/checkout@11d5960a326750d5838078e36cf38b85af677262 # v4.2.2
        with:
          ref: ${{ github.event.pull_request.base.sha || github.sha }}
          sparse-checkout: .agents/skills/ci-pattern/assets/propagation-scope
          persist-credentials: false
      - id: scope
        env:
          HEAD_REPO: ${{ github.event.pull_request.head.repo.full_name }}
          PR: ${{ github.event.pull_request.number }}
          GH_TOKEN: ${{ github.token }}
          BOT_BRANCH: skill-fleet/<consumer>
          ACTIVE_BRANCH: main
          AGENTS_MD_PATH: AGENTS.md
        run: |
          set -euo pipefail
          if [ "$GITHUB_EVENT_NAME" = pull_request ]; then
            gh api "repos/$GITHUB_REPOSITORY/pulls/$PR/files" --paginate > "$RUNNER_TEMP/files.json"
            set -- --files "$RUNNER_TEMP/files.json"
          fi
          python3 .agents/skills/ci-pattern/assets/propagation-scope/classify_propagation.py "$@"
```

El script lee de Actions `GITHUB_EVENT_NAME`, `GITHUB_HEAD_REF`,
`GITHUB_BASE_REF`, `GITHUB_REPOSITORY` y `GITHUB_OUTPUT`, y del paso
`HEAD_REPO`, `BOT_BRANCH`, `ACTIVE_BRANCH`, `AGENTS_MD_PATH` y, si la ronda
regenera un documento operativo, `OPERATING_DOC_PATH`; cada uno tiene su opción
(`--help`). El job no usa `continue-on-error` ni `|| true`.

## Los jobs caros: saltar solo con la marca

Cada job que la vía rápida salta declara `needs: propagation-scope` y esta
condición, que ejecuta el job cuando la marca falta o no vale `true`:

```yaml
    needs: [propagation-scope]
    if: needs.propagation-scope.outputs.payload_only != 'true'
```

`propagation-scope` corre en todos los eventos (push, `merge_group`,
`workflow_dispatch`): no le ponga un `if:` por evento. Si se saltara, todos los
jobs con `needs: [propagation-scope]` se saltarían con él, porque la condición
de arriba no lleva `always()`.

Si el job ya tenía un `if:`, combínelo con `&&`. Un job con `needs` a otro que
se salta hereda el salto: declare las dependencias en la política (abajo) en vez
de repetir condiciones.

## La política del agregador: un `marker_lane`

El salto **no** va en `accepted_skips` (eso lo aceptaría siempre). Va en un carril
condicional que solo vale si `propagation-scope` publicó `payload_only=true` en
esa ejecución (`assets/required-jobs/README.md`, «Lanes condicionales»):

```json
"marker_lanes": [
  {
    "event": "pull_request",
    "gate_job": "propagation-scope",
    "output": "payload_only",
    "skips": ["lint", "test", "e2e"]
  }
]
```

`skips` lista **los jobs requeridos que el job `propagation-scope` salta**,
ninguno más. Y el nombre del propio `propagation-scope` entra en
`required_jobs` y en el `needs` del agregador: es el único job que corre en esta
vía, y el agregador lo exige verde.

Reglas que esto cumple, y que no debe romper:

- **#1833 / #1834.** Un skip aceptado de un job que la base no exigía no es una
  relajación; un carril nuevo sí lo es, porque amplía lo que el agregador acepta.
  El PR que adopta la vía rápida debe llevar el campo `relaxation` de la política
  con `reason` y `reference` propios (la issue de adopción del consumer); un campo
  heredado de la base no lo cubre. Un job nuevo sin skips no relaja nada.
- **El agregador sigue siendo el único check requerido** (más los que el consumer
  ya exigiera). No hay checks `Expected` colgados: el job saltado por `if` reporta
  `skipped` y el agregador lo juzga con la política, no la plataforma.
- **La marca falta o vale otra cosa → el carril no aplica.** Un PR normal no sale
  de la vía rápida por accidente.

## Si el consumer ya tiene un job de alcance

Si el workflow ya publica marcadores desde un job ligero (`pr-gate`, `ci-scope`,
con `docs_only_lane` o `marker_lanes` en su política), no hace falta un job
nuevo: añada la salida `payload_only` a ese job con el mismo paso `scope` y use
su nombre como `gate_job` del carril. El cambio de política es el mismo: un
carril con `skips` y el campo `relaxation`.

Antes de adoptar, compruebe tres datos del consumer: que `BOT_BRANCH` es el
`bot_branch` de su entrada en `fleet/registry.json` (`skill-fleet/<nombre>`); qué
checks exige la rama base (`gh api repos/<o>/<r>/rules/branches/<base>` y
`.../branches/<base>/protection`); y si el repositorio admite auto-merge
(`gh api repos/<o>/<r> --jq .allow_auto_merge`). Sin auto-merge, la ronda deja el
PR abierto cuando la base exige checks, aunque el CI tarde un minuto.

## Verificación

Con el PR de adopción abierto, abra un PR de propagación de prueba
(`-Apply -ConsumerId <id> -NoAutoMerge`) y compruebe: solo corren
`propagation-scope`, el agregador y los jobs que usted dejó fuera del carril;
`required` sale en verde; un PR que además toque otro fichero corre el CI
entero; y el `push` a la base tras el merge corre el CI entero con
`payload_only=false`.
