# Especificación de la CLI `ci-pattern`

Adoptador/actualizador/verificador determinista del patrón de CI. Diseñada para
que una IA la invoque con una frase («actualizá el sistema de gobernanza»,
«adoptá el patrón en este repo», «verificá el cumplimiento») y ejecute sin
imaginar nada: cada comando lee datos estructurados y emite una salida terse,
agrupada y accionable.

- **Implementación:** `assets/bin/ci-pattern` (relativo a la raíz de la skill;
  canónica en `DysTelefonica/team-skills`, `~/personal-skills`, y resuelta igual
  en cualquier mirror). Python 3 stdlib exclusivamente — sin venv, sin dependencias
  de terceros, ejecutable con `python3` y desde CI.
- **Estado de esta wave:** entregados `params validate`, `verify`, `status`, el
  formato de manifiesto y su lectura/escritura, y `adoption check` (#276). `adopt`
  y `update` están retirados: la adopción la gobierna una IA con el contrato de
  adopción y su gate por fase — este documento lo declara, no lo simula.

---

## §1 Comandos

| Comando | Estado | Qué hace |
|---|---|---|
| `ci-pattern params validate <file>` | **Entregado** | Valida un fichero de parámetros contra `assets/parameters.schema.json` (§5). |
| `ci-pattern verify <repo>` | **Entregado** | Comprobación de cumplimiento dirigida por el manifiesto (§4). |
| `ci-pattern status <repo>` | **Entregado** | Resumen de una línea por clase: manifiesto presente, ficheros OK/modificados/ausentes, gates cableados, bloques de slice. Exit: 0 sólo si está limpio, 1 con hallazgos, 3 sin manifiesto (§2). |
| `ci-pattern manifest show <repo>` | **Entregado** | Imprime el manifiesto leído (lectura; la escritura vive en la librería y la ejercitan los tests). |
| `ci-pattern manifest seal <repo> [--out <ruta>] [--reeseal <ruta>...] [--schema-version N]` | **Entregado** (#1172) | Re-sella el manifiesto de gobierno: recalcula el sha256 de cada fichero declarado en `files` y de cada bloque de slice declarado en `slice_blocks`. Sin `--out` escribe el manifiesto en el repo; con `--out` escribe la copia re-sellada en esa ruta y NO toca el árbol (es lo que usa el job `governance-seals` para publicar el manifiesto como artefacto, sin push). NO es un auto-firmado: solo cambia el hash de lo que YA está declarado; un fichero declarado que no existe en el árbol no se re-sella y sale 1 nombrándolo. `--reeseal <ruta>` declara que esta operación cambia ese fichero: al migrar de formato de sello (#1199) su hash viejo no se verifica, porque de eso responde quien lo declara. `--schema-version N` sella en el formato N (2 o 3), con el algoritmo de N: lo usa la ronda de propagación para sellar en el formato que mide la BASE del consumer (#1371). Exit: 0 sellado · 1 algo declarado no existe en el árbol, o una migración con deriva sin declarar · 2 uso inválido · 3 manifiesto ausente. |
| `ci-pattern adoption check (--phase N \| --only-phase N \| --all \| --nightly-report) <repo> [--seal-baseline <dir>]` | **Entregado** | Gate por fase de la adopción (#276): valida el contrato `.github/ci-pattern-adoption.json` del consumer y verifica cada fase del porting-guide contra el árbol real. Modo nocturno de INFORME (`--nightly-report`, #2021): ejecuta los gates que declara el contrato en `nightly_report.gates` (lista vacía por defecto; la marca el dueño) y escribe el informe en `nightly_report.report`, con el resultado (pass/fail) de cada gate; NO cambia qué bloquea una PR (la salida del MODO distingue: 0 si todos los gates de la lista pasan, 1 si alguno falla —la medición se completa igual—; sin lista no se ejecuta nada nuevo). Fase 0 inventario exhaustivo (adopted/retired/equivalent/local; `local` (#2011) declara un artefacto propio del proyecto que NO viene del patrón, con `reason` obligatorio y sin `target`, y casa SOLO con la ruta exacta (un artefacto de carpeta no cubre lo que hay debajo); una entrada de inventario que falta AVISA por stderr, nombrando el artefacto o la etiqueta, y NO bloquea la cadena de adopción (#2011) —la fase 3, donde se instala el árbol, la sigue exigiendo—; `equivalent` (#1747) declara un gate del consumer (`target`, que debe existir) que sustituye a un asset canónico (`canonical`) con `reason`, `reference` (issue o `fichero:línea` existente) e identidad HR-33 (`actor` o `issue`); cada campo inválido es hallazgo, y un asset cubierto por una entrada `equivalent` válida no se informa como sin cablear en la fase 4; los targets `adopted` pertenecen al catálogo canónico declarado en `assets/adoption/pattern-catalog.json`, sin exigir existencia —#306/#311—; cobertura ejecutada sobre las rutas gobernadas del catálogo, los scripts descubiertos por REFERENCIA o declarados en `declared_governed_paths` —#311— y las etiquetas del host vía `host_labels` —#312—; `removal_confirmed`); fase 1 evidencia de propagación; fase 2 aislamiento (EJECUTA el gate HR-28); fase 3 sustitución de gobierno e identidad del manifiesto (#277) —con la declaración `governance_seals`, además exige el job de PR que la mide y su entrada en `required_jobs` (HR-72)— —las instantáneas del host aceptan el **403 de plan** («Upgrade to GitHub Pro…») como evidencia de capacidad no disponible solo si el contrato declara esa área `unavailable` en `host_capabilities`; con `available` es drift (exit 1) y sin declaración —o con un valor fuera del vocabulario `available`/`unavailable`— es duda (exit 2), #330— y HR-48 sobre `AGENTS.md` (ninguna instrucción manda la documentación fuera del repo); fase 4 los cinco gates del patrón en verde (el aviso de gates distribuidos sin cablear, #1742, omite los que una entrada `equivalent` válida cubre, #1747) y el mapa de orígenes de A1 cableado cuando el consumer mide el presupuesto con el gate de contrato de PR: con la comprobación `budget` activa en la política que el gate recibe con `--policy-file`, el workflow que lo invoca `MUST` pasar `--origins-file` y generar ese mapa (#1159, HR-74); fase 5 documento operativo con gate de deriva (#279) que incluye la sección «Dónde vive la documentación» y HR-48 sobre `AGENTS.md`, el documento y los ficheros que estos enlazan o citan (#319); EJECUTA además el gate de HR-21 sobre los post-mortems (parámetro 9) y el registro operativo (`P49_incident_log_dir`, por defecto `docs/incidents/`): bloquea secretos, datos personales y evidencia sin `sha256` ni ubicación, y permite IPs, hostnames y comandos internos: el sujeto son los ficheros de TEXTO del registro (`.md`, `.log`, `.txt`, `.json`, `.yaml`, saltando binarios) y superar el límite de escaneo no da verde parcial —sale exit 2 nombrando el recuento y el límite (#322); fase 6 cadena de aceptación (número, SHA de 40 hex, `conclusion: success`). Ninguna fase pasa si la anterior no pasa: `--phase N` mide las fases 0..N en orden y se detiene en la primera que falla. `--only-phase N` mide la fase N y ninguna otra (#1396): es la forma de un job de CI cuando cada fase previa tiene su propio job (`docs-gates` con `--only-phase 5` junto a `governance-seals` con `--phase 3` y `env-isolation`), de modo que una causa da un solo rojo; la estructura de `AGENTS.md` (HR-55) la mide solo la fase 3. La medición completa (nightly, cierre de adopción) sigue con `--phase N` o `--all`. Con `--seal-baseline <dir>` el gate mide además contra la BASE del PR (un checkout de `<dir>` con su contrato de adopción), con un operador por fase: en la fase 3, el conjunto que hay que sellar es la UNIÓN de los `pattern_paths` de la base y los de la cabeza, de modo que lo que la base sellaba no puede reducir un PR mientras el fichero siga en el árbol y lo nuevo de la cabeza también se sella (retirar un workflow sí se permite: si el fichero ya no existe, no hay nada que sellar); en las fases 0 y 2, IDENTIDAD: la instantánea de etiquetas del host (`host_labels`, fase 0) y el allowlist y el árbol que escanea el gate de aislamiento (`env_isolation.allowlist` y `env_isolation.root`, fase 2) tienen que ser los que mide la base. Con la misma ruta, el contenido tampoco puede medir menos que el de la base: el allowlist no puede autorizar de más (una variable de entorno, una extensión excluida o un fichero de datos nuevo) ni la instantánea de etiquetas dejar de cubrir las que cubría; medir más se admite. Una ampliación del allowlist se admite si el allowlist la declara como exención con identidad (HR-33): la superficie, el elemento y quién la autoriza (`actor` o `issue`). La evidencia es una declaración POR FASE: la fase 1 y la fase 3 miden documentos distintos y cada una se compara con la de su fase en la base (#1348). Si la ruta de la base ya no existe en la cabeza, solo se admite un MOVIMIENTO PURO: la ruta nueva tiene el mismo contenido que la base, byte a byte (en un directorio, cada fichero de la base con el mismo contenido; la cabeza puede añadir ficheros). Un movimiento con edición en el mismo PR da hallazgo. La opción es opt-in: sin ella el gate se mide como siempre, y una base sin contrato legible es exit 2 (fallo cerrado, HR-3). Con `--config-from <dir>` el contrato que GOBIERNA el gate sale de `<dir>` (la base del PR, sin credenciales) y el estado que se mide sigue siendo el del repo: con la base como suelo el PR puede AÑADIR y no QUITAR — el inventario de la fase 0 y las rutas gobernadas declaradas se miden con la UNIÓN de la base y la cabeza (la base manda en el conflicto) y los `pattern_paths` de la fase 3 son los que declara el PR, con el suelo de sellado de la base: lo que la base sellaba no puede reducir un PR mientras el fichero siga en el árbol (E8b) —#1339—. Es una alternativa a `--seal-baseline`, no un añadido. El `host-contract` y el `ci-pattern.yaml` NO salen de la base: son el estado del consumer (#1351), pero el INVENTARIO manda sobre la lista de exenciones del `host-contract`: un ruleset que el inventario declara retirado no se exime por declararlo en el contrato del host. Exit: 0 cumple · 1 hallazgos nombrando cada artefacto o condición que falta · 2 contrato ilegible, esquema inválido o sujeto vacío. |
| `ci-pattern adoption generate-doc <repo> --out <ruta>` | **Entregado** | Documento operativo del consumer (#279): flujo issues → ramas → commits → PR → checks → merge → release → fricciones, GENERADO desde sus datos (ci-pattern.yaml, host-contract, required-jobs, formularios de issue). Determinista byte a byte; nunca a stdout; entrada ilegible o ausente → exit 2. La deriva la detecta el gate de la fase de documentación operativa (#279). |
| `ci-pattern pr contract --body <file> [--base main] [--label L]... [--number N] [--print-payload]` | **Entregado** | Contrato de PR completo en local (#912): construye el evento desde el cuerpo y git (rama actual, `base...HEAD`), escribe los datos del rango en temporales y corre en proceso `assets/pr-contract/check_pr_contract.py`. Mismos veredictos, textos y códigos que el CI. Sin red ni token; el `owner/repo` sale del remoto `origin` (o `--full-name`). Exit: 0 limpio · 1 hallazgos · 2 entrada inválida (cuerpo, política, base o remoto ilegibles). |
| `ci-pattern pr preflight --draft --pr-body <file> --base <branch> [--label L]...` | **Entregado** | Preflight API-free de un PR en borrador (#1113): exige `--base`, acepta `--label` repetible y reusa en proceso `check_issue_spec.validate_body` y el gate local `pr-size` (`measure`, `has_override`, `envelope_for`), que avisa de las líneas que solo cambian el final de línea (#1753). No crea un cliente de la API, no llama a `gh` y no usa la red aunque exista `GITHUB_TOKEN`. Exit: 0 solo si cuerpo y tamaño pasan · 1 si hay un hallazgo o falla la medición · 2 si la entrada o el uso son inválidos. |
| `ci-pattern checkout-sync [--repo R] [--base B] [--max-age-hours N]` | **Entregado** | Control local del checkout atrasado (#914), sin red: compara `HEAD` con `origin/<base>` tal como quedó en la última sincronización. Exit: 0 sincronizado · 1 atrasado o rama equivocada (rama de flota `skill-fleet/*`, HEAD desacoplado) · 2 no puede medir (sin `origin`, sin sincronizar o último `fetch` más viejo que el límite). No es un gate de CI ni de push: el CI siempre hace checkout fresco; se ejecuta en el arranque, justo después de `git pull --ff-only` (invariante del partial `web`). |
| `ci-pattern adopt <repo>` | **Retirado** | Redirige a `adoption check` (exit 2 con mensaje accionable). Esta CLI nunca copia plantillas ni escribe el manifiesto: la adopción la gobierna una IA con el contrato de datos. |
| `ci-pattern update <repo>` | **Retirado** | Redirige a `adoption check` (exit 2 con mensaje accionable). La re-sincronización se gobierna por el manifiesto y el veredicto de `adoption check`. |

Flags globales: `--json` (salida máquina en `verify`, `status` y
`manifest show`), `--slice-canonical <dir>` en `verify` para contrastar los
bloques de slice contra el catálogo canónico.

`verify <repo>` extiende su veredicto con la clase `adoption` (#276): si el
consumer declara `.github/ci-pattern-adoption.json`, `verify` exige que
`adoption check --all` esté en verde — hallazgo `phase-incomplete` (y nota de
fases no evaluadas) hace exit 1; un contrato ilegible hace exit 2; sin
contrato, `verify` no cambia.

## §2 Códigos de salida

| Código | Significado |
|---|---|
| `0` | Limpio: sin hallazgos o validación correcta. |
| `1` | Hallazgos: la verificación encontró desviaciones o la validación rechazó el fichero. |
| `2` | Error de uso o entrada inválida: comando o argumentos desconocidos; manifiesto sin nada verificable; `P23_required_jobs` mal tipado (no lista de cadenas no vacías); claves de `files` que no son rutas relativas seguras (absolutas, con `..` o con letra de unidad Windows). Sin traceback. |
| `3` | Recurso ausente o ilegible: manifiesto o fichero de parámetros inexistente/corrupto. |

## §3 Formato del manifiesto (`.governance-manifest.json`)

Vive en la raíz del repo adoptante. La escritura vive en la librería y los
tests ejercitan el round-trip; el flujo de adopción vigente es el contrato
de adopción + `adoption check` (#276).

```json
{
  "schema_version": 3,
  "adopted_at": "2026-10-02T12:00:00Z",
  "canonical_version": "0.4",
  "canonical_source": {
    "repo": "DysTelefonica/team-skills",
    "path": "personal/ardelperal/ci-pattern"
  },
  "parameters": {
    "P06_review_budget_lines": 400,
    "P10_label_approval": "status:approved"
  },
  "files": {
    "scripts/check_pr_size.py": "sha256:…",
    ".github/workflows/pr-size.yml": "sha256:…"
  },
  "slice_blocks": {
    "APAP_WEB": "sha256:…"
  }
}
```

- `schema_version`: `3`. El canon vigente mide también el `2` (cada formato con su
  algoritmo); un manifiesto con otra versión se rechaza con exit 3.
- `canonical_source`: repo + ruta del catálogo canónico del que se adoptó.
- `parameters`: mapa `P<NN>_<snake_name>` → valor validado contra el esquema.
- `files`: ruta repo-relativa → `sha256:<hex>` del contenido adoptado.
- `slice_blocks`: nombre del bloque de slice (`<!-- personal-skills:slice:NAME @ … -->`
  en `AGENTS.md`) → `sha256:<hex>` del contenido entre marcadores (sin las líneas
  de marcador, saltos incluidos tal cual).

**Imágenes fijadas por digest (`schema_version: 3`, #1361).** El formato 3 normaliza la clave
`image:` con digest, también la anidada en `container:` o `services:` en forma larga:
`image: <nombre>[:<tag>]@sha256:<64 hex>` se sella como `image: <nombre>@<PIN>`. Un bump de esa
clave (tag y digest juntos) no mueve el sello; el nombre de la imagen sí, y quitar el digest
también.

No se normalizan, y por tanto **fallan cerrado**: el sello mide la línea tal cual y su bump exige
re-sellar.

- `docker run <imagen>@sha256:…` dentro de `run:`, en línea o en un bloque `run: |`. Es shell,
  no una clave YAML. `cadete#665` usa esta forma y queda fuera a propósito: el requisito cubre
  lo que Dependabot edita, nunca una línea de shell.
- `image:` entre comillas (`image: "<imagen>@sha256:…"`).
- `container: <imagen>@sha256:…` en forma corta.

El gate HR-78 rechaza además una imagen sin digest, aparte del sello. El formato 2 lo mide
también el canon vigente, con el algoritmo del 2 (la imagen va en crudo): es el formato que
mide la base de un consumer mientras su canon siga siendo el viejo, y por eso la ronda de
propagación puede sellar en él (#1371). `ci-pattern manifest seal` migra un manifiesto de un
formato a otro comprobando antes sus hashes con el algoritmo del formato viejo, así que una
deriva no se esconde; la ronda de propagación re-sella todas las entradas cuando la migración
cambia el algoritmo.

**Sello normalizado de los workflows (`schema_version: 2`, #1199).** Para un
fichero bajo `.github/workflows/`, el hash es el del contenido **normalizado**:
cada `uses: owner/repo@<sha de 40 hex>` y su comentario `# vX` se sustituyen
por un marcador fijo (`@<PIN>`). El nombre de la action se conserva, y un
`uses:` local (`./.github/actions/…`) o con etiqueta en vez de sha no se toca.
Motivo: un bump de Dependabot cambia el sha y el comentario de una action, y
eso no es un cambio de lógica; con el contenido normalizado el sello no se
mueve y el PR de Dependabot no da un rojo de gobernanza. Todo lo demás del
workflow (los pasos, el `run:`, los `permissions:`, el `if:`, los `needs:`) sí
cambia el hash y sí rompe el sello: en los consumers el sello protege a los
guardianes del merge y la cobertura de los pines la da `workflow-policy`
(HR-26), que solo mira el formato del pin.

El cambio de formato es explícito: un manifiesto `schema_version: 1` no lo mide
ningún gate (exit 3, con el comando de re-sellar en el mensaje) y
`manifest seal` lo migra al formato vigente.

**El formato lo negocia la base del consumer (#1371).** La base mide el PR con SU
canon (el de su rama base, el del sello `catalog @`): un manifiesto en un formato que la base
no mide es un rojo (rc=2) en el gate de la base, aunque el canon de la cabeza lo entienda
(DysTelefonica/cadete#733, ronda 15). Por eso el canon vigente mide los dos formatos vivos y
`manifest seal --schema-version N` sella en el que la base mide. La ronda de propagación lee el
`SCHEMA_VERSION` del canon vendorizado en la rama base del consumer y sella en el mayor formato
que miden la base y el catálogo: con una base en el formato 2 la ronda sella 2 y vendoriza el
canon nuevo (que lee 2 y 3); en la ronda siguiente, con la base ya en el formato 3, sella 3. Un
formato que el canon no conoce falla cerrado (exit 3).

**La migración comprueba antes los hashes del formato viejo** (#1199): si un
fichero declarado ya no cuadra con el árbol, el manifiesto describe un
contenido que no es el del repo, y firmarlo en el formato nuevo escondería esa
deriva. `manifest seal` sale 1 nombrando los ficheros. La excepción es
`--reeseal <ruta>`: quien re-sella declara que cambia ese fichero (es el caso
del propagador, que acaba de escribirlo) y de esa declaración responde.

**Re-sellar (`manifest seal`, #1172).** Cuando un fichero gobernado cambia, su
hash del manifiesto deja de coincidir: el gate lo reporta y, desde #1172, el
mensaje nombra el hash **esperado**, el hash **encontrado** y el comando exacto
`ci-pattern manifest seal <repo>`. El sello es un dato de gobierno, no una
firma: lo que manda es el contenido del repo, y el manifiesto se pone al día.
`manifest seal` solo re-sella lo que ya está declarado (no añade entradas ni
inventa contenido) y `manifest seal --out <ruta>` deja el árbol intacto.

## §4 Contrato de `verify`

`verify <repo>` es de solo lectura y NUNCA escribe ni corrige. Comprobaciones,
agrupadas por clase en la salida:

1. **`manifest`** — existe, es JSON válido, `schema_version: 1`. Ausente: exit 3
   con la instrucción de generarlo (la adopción la gobierna una IA con el
   contrato de adopción + `adoption check`, #276).
2. **`files`** — cada ruta del manifiesto existe y su sha256 coincide. Los hashes
   se calculan sobre el contenido con saltos normalizados a LF (regla única para
   ficheros y slices): una copia CRLF de un fichero LF (`core.autocrlf` en
   Windows) NO es hallazgo. Divergencia:
   hallazgo `locally-modified` (el contenido del repo manda; el manifiesto se
   actualiza vía `update`, no a mano). Ausencia: hallazgo `missing`. La CLI jamás
   sobrescribe ni restaura ficheros.
3. **`gates`** — cada job de `P23_required_jobs` debe aparecer como clave directa del
   bloque top-level `jobs:` en algún fichero de `.github/workflows/*.yml`
   (detección estructural por indentación: una clave anidada bajo `with:` u otro
   bloque no cuenta como job cableado). Un job sin cablear es hallazgo
   `gate-not-wired` con el nombre y la clase de hallazgo.

   Antes de las comprobaciones, `verify` valida la forma del manifiesto y falla
   cerrado con exit 2 (§2) si no hay nada verificable (`files` y `slice_blocks`
   vacíos y `P23_required_jobs` vacío), si `P23_required_jobs` no es una lista de
   cadenas no vacías, si alguna entrada no es un job id válido de GitHub
   (criterio más abajo), o si alguna clave de `files` no es una ruta relativa
   segura (criterio más abajo). La validación de claves es total y previa: se
   comprueban TODAS las claves de `files` antes de leer cualquier fichero y el
   error lista todas las inválidas, no solo la primera (#232).

   **Job ids válidos (#232).** Cada entrada de `P23_required_jobs` debe casar
   `^[A-Za-z_][A-Za-z0-9_-]*$` (la gramática de job ids de GitHub Actions):
   empieza por letra o `_`, y sigue con letras, dígitos, `_` o `-`. Una entrada
   inválida (por ejemplo con un espacio o un Unicode invisible como
   `unit\u200bsuite`) sale con exit 2 nombrándola; jamás produce un falso
   `gate-not-wired`. Válidos: `lint`, `lint_job-1`, `Unit Suite` NO (espacio).

   **Predicado de ruta relativa segura (#182, precisado en #232).** Una clave de
   `files` es una ruta relativa segura si y solo si:

   - no es vacía;
   - `PurePosixPath(key)` no es absoluta, y la clave no empieza por `/` ni `\`;
   - ningún componente es `..` y la clave no contiene `..` como subcadena;
   - no empieza por letra de unidad Windows (`^[A-Za-z]:`).

   Las formas que POSIX normaliza — `foo//bar`, `foo/./bar` — son ACEPTADAS:
   `PurePosixPath` las colapsa (`foo/bar`) y no pueden escapar del repositorio.
   Ejemplos aceptados: `scripts/check_pr_size.py`, `foo//bar`, `foo/./bar`.
   Ejemplos rechazados (exit 2, nombrando la clave): `/etc/hostname` (absoluta),
   `../x` y `a/../b` (escapada), `C:\x` y `C:/x` (letra de unidad).
4. **`slice_blocks`** — para cada nombre: el bloque existe en `AGENTS.md` y su
   hash coincide con el manifiesto (`locally-modified`, `missing` en su defecto).
   Con `--slice-canonical <slices>`, resuelve el cuerpo canónico de forma
   determinista, replicando la composición de `propagate-team-skills.ps1` sin
   tocarlo: localiza el consumer en `<slices>/../fleet/registry.json` por su
   `name` (el del bloque `personal-skills:slice:<name>`) y compone
   `slices/partials/<primary_type>.md` + el fragmento que resuelve
   `Resolve-SliceFragment` (primero `slices/<canonical_name>/` y luego
   `slices/<name>/`); cada fuente se recorta por la derecha (TrimEnd), las
   piezas vacías no cuentan (truthiness del propagador) y las presentes se unen
   con una línea en blanco. El bloque del consumer lleva el marcador
   `@ v<sha7>` con `sha7 = sha256(cuerpo compuesto)[:7]`, y el bloque se monta
   como `sliceOpen + "\\n" + cuerpo + "\\n" + sliceClose` (convención fijada por
   test). Hallazgos: `marker-mismatch` si el marcador del bloque no es la
   versión de la composición canónica; `stale-vs-canonical` si el cuerpo
   difiere de ella (el consumer quedó desfasado tras un avance del catálogo);
   `canonical-unavailable` si falta `fleet/registry.json`, el consumer no está
   en él, o no hay partial ni fragment. Sin ese flag, la salida lo declara
   como advertencia: la comparación canónica no se ejecutó.

Salida no-JSON: cabecera por clase y un hallazgo por línea
`<clase>: <detalle accionable>`. `--json`: `{"repo", "clean", "findings":
[{"class", "code", "detail"}], "canonical_comparison": "performed"|"skipped",
"head_sha", "cli_version", "schema_version", "manifest_sha256"}`. Los cuatro
últimos campos atan la evidencia a una revisión concreta (HR-16):
`head_sha` es el HEAD del repo verificado (`null` si no hay git ni commits),
`cli_version` la versión de la skill (frontmatter de `SKILL.md`),
`schema_version` la del manifiesto y `manifest_sha256` el sha256 del fichero
`.governance-manifest.json` tal cual está en disco. El JSON es determinista:
dos ejecuciones sobre el mismo commit y manifiesto son idénticas byte a byte
(sin timestamps). Exit `0` limpio, `1` con hallazgos.

## §5 Parámetros y su validación

El contrato de datos es `assets/parameters.schema.json` (P01–P48); el fichero del
adoptante es `ci-pattern.yaml`. El parser acepta un subconjunto estricto de YAML:
mapas anidados a cualquier profundidad, listas en bloque (`- item`) o inline
(`[a, b]`) a cualquier nivel, escalares (entero, flotante, booleano, cadena con o
sin comillas) y comentarios `#`. Un mapa se declara en líneas indentadas; `{}`
declara el mapa vacío y cualquier otro mapa inline es error con número de línea.
Tabulación, clave duplicada, subclave duplicada,
indentación ambigua o mezcla mapa/lista en una misma clave son error con número
de línea. Las regex se escriben SIEMPRE entrecomilladas: sin comillas, una
expresión que empiece por `[` se interpreta como lista.

Cada entrada del esquema declara: `id`, `name`, `type`, `default`, `required`,
`consumed_by` (evidencia `fichero:línea` del origen) y restricciones del tipo
(`min`, `choices`, `pattern`, `value_type`, `item_type`, `fields`). Tipos:
`regex`, `string`, `label`, `path`, `url_path`, `integer`, `float`, `boolean`,
`list`, `map`, `enum`, `object`.

`params validate <file>` rechaza con exit 1 y un mensaje por error, siempre
nombrando el parámetro (id + name) y la forma esperada:

- **Clave desconocida** — «no está en el esquema; revise el nombre o elimínelo».
- **Faltante obligatorio** — «obligatorio, sin default seguro; establézcalo».
- **Tipo incorrecto** — «debe ser <type>, se recibió <valor de tipo X>».
- **Regex inválida** — el error de `re.compile` del parámetro.
- **Etiqueta mal formada** — debe ser `prefijo:valor` (p. ej. `status:approved`).
- **Ruta ilegal** — absoluta, con `..`, con letra de unidad de Windows (`C:\…`),
  con separador o ruta UNC de Windows (`\\servidor\…`): el manifiesto y los
  paths operan con rutas relativas POSIX.
- **Elemento de lista mal tipado** — las listas declaran `item_type` y cada
  elemento se valida contra él (error con la posición 1-based).
- **Campo de objeto inválido** — los objetos con `fields` validan cada campo
  declarado, rechazan campos desconocidos y objetos vacíos.
- **Subclave duplicada** — exit 2 (entrada inválida): antes se sobrescribía en
  silencio.

Valida también los defaults declarados en el esquema: el propio esquema no puede
contener un valor que su validador rechazaría (barrido cubierto por test;
`P19_health_path` usa `url_path`, no `path`).

## §6 Contrato de idempotencia (vigente para cualquier re-sincronización)

`update` está retirado (#276); el contrato rige para cualquier mecanismo de
re-sincronización con la canónica que un consumer aplique sobre ficheros
adoptados.

Re-ejecutar la herramienta sobre un repo ya adoptado no altera bytes generados
ni duplica bloques. Cada fichero generado se registra por sha256 en el manifiesto;
`update` solo reescribe cuando el hash canónico cambió, y jamás toca un fichero
modificado localmente sin reportarlo como hallazgo `locally-modified`.

## §7 Lo que la CLI NUNCA hace

- Nunca ejecuta `git merge`, `git push`, ni publica nada.
- Nunca toca producción (ninguna llamada de red salvo la que el operador pase
  por argumento; `verify` es 100 % filesystem).
- Nunca borra ficheros que ella misma no escribió; jamás ejecuta `rm` ni
  equivalentes.
- Nunca sobrescribe un fichero modificado localmente sin reportarlo como
  hallazgo. La única escritura sobre el repo es el propio manifiesto de
  gobierno, y solo por `manifest seal` (que re-sella lo ya declarado, con
  `--out` para no tocar el árbol); ningún fichero de contenido se reescribe.
- Nunca decide el contenido de los parámetros: los lee, los valida y falla
  fuerte; los valores los elige el operador.

## §8 Frontera honesta (juicio humano/IA)

Estos puntos quedan fuera del determinismo, con procedimiento acotado:

- **Los valores de los parámetros** (qué presupuesto, qué etiquetas): el esquema
  valida la forma, no la intención. Decisión del operador.
- **Los conflictos de contenido** tras un `update` (fichero modificado en el
  destino y canónica avanzada): la CLI los reporta; la disposición es humana.
- **La disposición de los veredictos** de `verify`: limpio/no limpio es
  determinista, qué corregir y en qué orden es juicio del agente con la lista
  accionable en la mano.
- **La completitud de una spec, la causa raíz de un rojo, si una edición es
  material**: según `references/porting-guide.md` y el playbook del origen.

## §9 Receta de uso para una IA (adopción + preflight)

Diseñada para que la salida de cada paso alimenta el siguiente, sin prosa
intermedia:

```bash
# 0. Forma portable (equivale a invocar `ci-pattern …` directo; el script
#    lleva shebang y está en modo 100755):
python3 <skill>/assets/bin/ci-pattern status <repo>

# 1. Estado actual del repo destino (¿hay manifiesto? ¿está limpio?)
ci-pattern status <repo>

# 2. Validar los parámetros del adoptante ANTES de escribir nada
ci-pattern params validate ci-pattern.yaml

# 3. Gate por fase de la adopción: el consumer declara su contrato y el
#    gate verifica cada fase del porting-guide sobre el árbol real (#276)
ci-pattern adoption check --all <repo>

# 4. Verificación de cumplimiento tras cualquier cambio
ci-pattern verify <repo> --json

# 5. Preflight del autor antes de `git push` o `gh pr create` (#865): corre
#    los mismos veredictos que la CI sobre el PR abierto (rama, cuerpo,
#    enlace a la issue, HR-64 si hay política y la fase 5 de docs), reusando
#    los gates en proceso. Sin red cuando se omite `--issue` y
#    `--with-adoption`. Salida: texto del gate prefijado por ``[<gate>]``;
#    ``--json`` para máquinas. Exit 1 con el mismo texto que el gate emite si
#    hay hallazgos.
ci-pattern pr preflight --pr-body body.md --branch $(git rev-parse --abbrev-ref HEAD)
ci-pattern pr preflight --pr-body body.md --issue 865 --repository DysTelefonica/team-skills --token "$GITHUB_TOKEN"

# 5b. Modo borrador API-free (#1113): exige --base y admite --label repetible.
# Reusa los gates locales de cuerpo y tamaño; no llama a la API, a gh ni a la red,
# aunque GITHUB_TOKEN esté presente. Exit 0 exige que ambos gates pasen.
ci-pattern pr preflight --draft --pr-body body.md --base main --label type:feature

# 5c. Solape de workflows (#1735): avisa antes del push si la rama y la base tocan
# el mismo fichero de .github/workflows/ desde el merge-base (el merge no puede
# crear workflow nuevo con GITHUB_TOKEN, #783). Es un aviso: exit 0. Sin --base-ref
# no se mide. El modo borrador lo mide con --base.
ci-pattern pr preflight --pr-body body.md --base-ref main
ci-pattern pr contract --body body.md --label type:feature --number 912   # contrato de PR completo (#912)

# 5c. El tipo de la PR sale de su título convencional (HR-93, #1726).
ci-pattern pr preflight --pr-body body.md --pr-title "feat(pr-contract): el tipo va aquí"
```

El documento operativo del consumer se genera con `ci-pattern adoption
generate-doc <repo> --out docs/ci-pattern-flow.md`, y el gate por fases se
puede pedir con `--phase N` (fases 0..N) o `--only-phase N` (solo la N) en
lugar de `--all`. Cuando el canon llega por
propagación (#1152), el documento operativo lo regenera el propio propagador
con el canon de la base del consumer y viaja en el tramo 1, porque es el canon
que mide el PR (#1408). El documento del canon nuevo llega en la ronda
siguiente, cuando ese canon ya es la base. El comando de `generate-doc` es
el que se usa cuando el canon cambia SIN propagación (un consumer que adopta
el patrón a mano).

Frases de disparo del usuario: «actualizá el sistema de gobernanza»,
«adoptá el patrón en este repo», «verificá el cumplimiento del patrón de CI».
El flujo hoy entrega 1, 2 y 5; 3 y 4 requieren la wave del scaffolder.

---

## §10 Entrega de la copia runtime (`install-ci-pattern-cli.sh`)

Esta skill vive en la canónica `personal/ardelperal/ci-pattern/` del catálogo y
está DELIBERADAMENTE sin graduar a `skills/`: la graduación activaría la
propagación de flota vía el reconciliador, que el operador prohibió. Consecuencia:
la copia runtime (`~/.agents/skills/ci-pattern/`) NO la gestiona
`testing/suites/refresh-personal-symlinks/refresh-personal-symlinks.sh` (no tiene
fila en `managed-skills.tsv`) y se desfasa silenciosamente con cada cambio
canónico. Esa copia se instala y actualiza con el instalador dedicado del repo
canónico, idempotente, con la raíz resuelta desde su propia ubicación:

```bash
bash bin/install-ci-pattern-cli.sh            # instala/actualiza la copia runtime
bash bin/install-ci-pattern-cli.sh --dry-run  # previsualiza sin mutar (rsync -n)
bash bin/install-ci-pattern-cli.sh --check    # drift check: exit 0 limpio, exit 1 + lista de diferencias
bash bin/install-ci-pattern-cli.sh --force    # autoriza borrados no vacíos detectados
```

**Borrados.** El instalador previsualiza los borrados previstos con
`rsync -n` antes de cualquier escritura y exige `--force` para
autorizarlos. La previsualización es de sólo lectura y aparece en la
salida **antes** de la línea de resumen post-escritura, de modo que un
install con `--force` exitoso no obliga a aceptar borrados a ciegas:
el operador ve la lista primero y el resumen después. Sin `--force`,
el instalador rehúsa con exit 1 y deja el runtime intacto. En
`--check` y `--dry-run` no se muta nada: exit 1 + lista si hay drift,
exit 0 si está limpio. **Revise la lista de borrados antes de aceptar
`--force`; no lo invoque a ciegas.**

**Preflight del escritor (obligatorio):** tras cualquier cambio canónico de la
skill, ejecute `bash bin/install-ci-pattern-cli.sh` (instala la copia runtime) y
`bash bin/install-ci-pattern-cli.sh --check` (debe salir 0) antes de dar el cambio
por hecho. Es preflight del escritor, no gate de CI: la superficie de drift es la
copia runtime local (`~/.agents/skills/ci-pattern/`), estado de máquina que CI no
observa — cablear `--check` como gate de CI ahí sería un verde ficticio (síntoma
«gate de CI sobre estado local»; fix: el preflight del escritor, §6 de la skill).
El bytecode generado (`__pycache__/`) queda excluido en ambos lados. La suite de
comportamiento del instalador vive en `testing/suites/install-ci-pattern-cli/`,
cableada en el job `unit` de `.github/workflows/tests.yml`.

## §8 `report-friction` (#198, slice 1: clasificación y saneado)

`report-friction` prepara el reporte de una fricción de la skill detectada en un consumer. Clasificación EXPLÍCITA por `--kind` (`skill-bug` | `rule-unfulfillable` | `doc-drift` | `consumer-local`): `skill-bug`, `rule-unfulfillable` y `doc-drift` tienen destino `team-skills`; `consumer-local` se queda en el tracker del consumer. Nunca se deduce del texto.

Campos: `--gate` (o `--hr`), `--skill-version`, `--skill-sha`, `--command`, `--observed`, `--expected`, `--repro`; opcional `--redact <término>` (repetible). Por defecto escribe el cuerpo saneado con `--dry-run <file>` sin tocar la red; `--publish` llega con el slice 2 (deduplicación + gh autenticado).

Saneado determinista: tokens (`ghp_*`, `gho_*`, `github_pat_*`, `AKIA*`, `sk-*`), emails con host, hosts de URLs, rutas absolutas POSIX/Windows, **FQDN sueltos** (≥2 puntos con última etiqueta alfabética; los nombres de fichero con extensión conocida sobreviven), términos `--redact` (repetible, case-insensitive; un flag sin valor es error de uso, exit 2) y bloques de código del consumer (`<consumer-code omitted>`). TODO campo libre que entra al cuerpo se sanea (`--gate`, `--hr`, `--skill-version`, `--skill-sha`, `--command`, `--observed`, `--expected`, `--repro`). Huella de deduplicación estable: `sha256(kind|gate|firma normalizada)` — rutas y dígitos fuera, minúsculas; dos entornos con el mismo defecto comparten huella. Marcador en el cuerpo: `<!-- ci-pattern-friction: <huella> -->`. El cuerpo sigue el formulario `engineering.yml`. El texto depende del destino: `consumer-local` se redacta para el tracker del consumer; el resto para esta skill.

(Publicación y deduplicación por huella: contrato en el slice 2 de #198 — PR #261/#264.)
