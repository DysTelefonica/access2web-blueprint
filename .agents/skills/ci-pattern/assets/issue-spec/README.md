# issue-spec — gate de trazabilidad del cuerpo del PR

Asset canónico de `ci-pattern` (DysTelefonica/team-skills#633). Va a sustituir
las copias locales de cada consumer (`check_issue_spec.py` en BP,
`check_issue_specs.py` en APAP_WEB) por una sola fuente.

## Uso local (preflight)

```bash
python3 personal/ardelperal/ci-pattern/assets/issue-spec/check_issue_spec.py \
  local --body-file <ruta|-> [--repository owner/repo]
```

Sin payload, sin token y sin red. Exit codes: `0` sin hallazgos · `1` hallazgos ·
`2` entrada inválida. `--repository` activa la regla de repositorio; sin él,
los enlaces `owner/repo#N` no se juzgan.

**Lo que el modo local NO comprueba** (y avisa de ello): que un `Refs #N` sea
una issue y no una pull request. Esa regla necesita la API, así que el modo
local avisa en `stderr` de que las referencias **no** se han comprobado contra
la API, en vez de declarar «correctas» algo que no sabe (#1771).

```bash
# Con comprobacion contra la API (misma regla que el modo remoto): un `Refs #N`
# que resuelve a una pull request es hallazgo.
GITHUB_TOKEN=… python3 .../check_issue_spec.py \
  local --body-file <ruta|-> --repository owner/repo --check-references
```

Sin `--check-references` el veredicto no cambia (solo se añade el aviso). Con
la flag y sin red o sin credenciales, el aviso dice que no se pudo comprobar y
el exit **no** cambia: el modo local no bloquea porque no hay red (el modo
`pr-event` sigue fallando cerrado, regla 6).

## Exención de PR pequeña (#2101)

En `pr-event`, una PR que no enlaza ninguna issue pasa si cumple las cinco
condiciones (decisión del dueño, 2026-12-12):

1. el evento es `pull_request` (`GITHUB_EVENT_NAME`);
2. el diff no toca `app/`, `migration/`, `scripts/`, `ops/` ni `.github/workflows/`,
   tampoco con el nombre anterior de un renombre;
3. el diff suma 50 líneas o menos (adiciones + eliminaciones);
4. la PR no lleva la etiqueta `type:bug`;
5. el cuerpo tiene texto fuera de comentarios HTML.

Los datos salen de la API (`GET /pulls/{n}` y `GET /pulls/{n}/files`). Si no se
pueden leer, no hay exención y el gate sale con `2`. Una referencia que resuelve a
una pull request, o a otro repositorio, sigue siendo hallazgo.

## Modo CI (`pr-event`)

```bash
GITHUB_TOKEN="${{ secrets.GITHUB_TOKEN }}" \
python3 personal/ardelperal/ci-pattern/assets/issue-spec/check_issue_spec.py \
  pr-event "$GITHUB_EVENT_PATH"
```

El cuerpo del PR se lee por API con `GET /repos/{owner}/{repo}/pulls/{n}` vía el
`GitHubClient` del asset; el snapshot del payload queda obsoleto desde la
primera edición del cuerpo y desde cualquier «Re-run jobs» del UI (#830,
ardelperal/APAP_WEB#2163, #2164). Sin `GITHUB_TOKEN`, el modo sale con exit 2
y un motivo explícito; con la API caída, idem. Modo `local` no se ve afectado.

Cada lectura (el PR y las issues que enlaza) reintenta un fallo transitorio
—5xx, 429, error de red o JSON malformado— con la regla del cliente compartido
`runner-controls/github_rest.py`: 4 intentos con esperas de 2, 4 y 8 s
(`GH_API_RETRY_INTENTOS`, `GH_API_RETRY_ESPERA_S`). Un 4xx no se reintenta.
Antes era un único intento y un 503 transitorio dejaba el job `pr-gate` en rojo
(#1592, ardelperal/APAP_WEB job 131271799279). El gate carga el cliente por
ruta (`../runner-controls/github_rest.py`); si falta, sale con 2.

## Reglas de forma

1. El cuerpo enlaza una issue con `Closes|Fixes|Resolves|Refs #N` fuera de
   código. Sin ella, el mensaje manda a `depends-on` de Chain Context: una PR de
   la que se depende no se cita aquí.
2. Una referencia `owner/repo#N` apunta al repositorio del PR.

Las palabras de cierre valen en prosa, como en GitHub. Dentro de un span de
código o de un bloque cercado no cuentan. Un bloque con sangría de 4 espacios
no se quita: se cuenta, así que el fallo es ruidoso y no silencioso.

## Tests

```bash
python3 personal/ardelperal/ci-pattern/assets/issue-spec/tests/test_check_issue_spec.py
```

La suite la ejecuta `testing/run-unit-suites.sh`.
