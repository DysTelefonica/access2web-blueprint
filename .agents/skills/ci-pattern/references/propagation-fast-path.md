# Vía rápida del PR de propagación (#1865)

El PR que abre `scripts/propagate-team-skills.ps1` cambia a veces solo lo que el
catálogo integra (el slice de `AGENTS.md`, `.team-skills.yaml`, `CLAUDE.md`).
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

Una lista **más corta** que la del propagador, a propósito. El propagador puede
escribir también `.governance-manifest.json`, el documento operativo y
`.agents/skills/**`, pero esos cambios mueven el canon que mide el propio CI
(sellos, CLI vendorizada, `docs-gates`); un PR así corre el CI completo. La vía
rápida solo cubre el PR de dos o tres ficheros de texto:

| Ruta | Estado admitido |
|---|---|
| `AGENTS.md` (o el `agents_md_path` del consumer) | `modified`, `added` |
| `.team-skills.yaml` | `modified`, `added` |
| `CLAUDE.md` | `modified`, `added` |

Cualquier otra ruta, un borrado, un renombrado, un diff vacío, un PR desde un
fork, una cabeza distinta de la `bot_branch` del registro o una base distinta de
la `active_branch` dan `payload_only=false` y el CI corre entero. Un error de la
API también: el clasificador falla cerrado.

## El job: `propagation-scope`

Añádalo al workflow que contiene el agregador `required`. Sustituya
`BOT_BRANCH` y `ACTIVE_BRANCH` por los valores de su entrada en
`fleet/registry.json`.

```yaml
  propagation-scope:
    name: propagation-scope
    if: github.event_name == 'pull_request'
    runs-on: ubuntu-latest
    timeout-minutes: 2
    permissions:
      contents: read
      pull-requests: read
    outputs:
      payload_only: ${{ steps.scope.outputs.payload_only }}
    steps:
      - id: scope
        env:
          HEAD_REF: ${{ github.head_ref }}
          HEAD_REPO: ${{ github.event.pull_request.head.repo.full_name }}
          BASE_REF: ${{ github.base_ref }}
          REPO: ${{ github.repository }}
          PR: ${{ github.event.pull_request.number }}
          GH_TOKEN: ${{ github.token }}
          BOT_BRANCH: skill-fleet/<consumer>
          ACTIVE_BRANCH: main
        run: |
          set -u
          out=false
          if [ "$HEAD_REF" = "$BOT_BRANCH" ] && [ "$HEAD_REPO" = "$REPO" ] && [ "$BASE_REF" = "$ACTIVE_BRANCH" ]; then
            if files=$(gh api "repos/$REPO/pulls/$PR/files" --paginate --jq '.[] | [.status, .filename, (.previous_filename // "")] | @tsv'); then
              out=$(printf '%s\n' "$files" | awk -F'\t' '
                $0 == "" { next }
                { n++ }
                ($1 != "modified" && $1 != "added") || ($2 != "AGENTS.md" && $2 != ".team-skills.yaml" && $2 != "CLAUDE.md") || $3 != "" { bad = 1 }
                END { print (n > 0 && !bad) ? "true" : "false" }')
            fi
          fi
          echo "payload_only=$out" >> "$GITHUB_OUTPUT"
          echo "propagation-scope: payload_only=$out"
```

El job no usa `continue-on-error` ni `|| true`: un fallo del propio job deja
`required` en rojo (HR-3).

## Los jobs caros: saltar solo con la marca

Cada job que la vía rápida salta declara `needs: propagation-scope` y esta
condición, que ejecuta el job cuando la marca falta o no vale `true`:

```yaml
    needs: [propagation-scope]
    if: needs.propagation-scope.outputs.payload_only != 'true'
```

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

Con el PR de adopción abierto, abra un PR de propagación de prueba que solo toque
`AGENTS.md` (`-Apply -ConsumerId <id> -NoAutoMerge`) y compruebe: solo corren
`propagation-scope`, el agregador y los jobs que usted dejó fuera del carril;
`required` sale en verde; y un PR que además toque otro fichero corre el CI
entero.
