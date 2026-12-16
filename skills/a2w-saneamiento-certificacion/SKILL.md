---
name: a2w-saneamiento-certificacion
description: 'Trigger: saneamiento, certificación D1, certificar, veredicto, recertificación, criterios v5, criterios v6, hallazgos, matriz de saneamiento, recarga del ensayo, a2w_<app>, log por pid, rojos ocultos, cola_final, ensayo_app, refrescar referencia, copia de referencia, cierre del círculo, script de producción, autonumérico, D1 definitiva, umbrella de certificación. Procedimiento de blueprint como propietario del saneamiento a PostgreSQL y de la certificación de la flota Access: recargas del ensayo, lectura del log del servidor por pid, veredictos, matriz y cierre del círculo. Skill propia de este repositorio; no se propaga a team-skills.'
license: Apache-2.0
metadata:
  author: ardelperal
  version: "1.1"
  last_verified: 2026-12-16
  language: es
---

# Saneamiento y certificación de la flota Access (blueprint)

## §1 Activation

Cargue esta skill cuando el trabajo sea del lado de blueprint en el saneamiento a PostgreSQL de la épica de coexistencia (#1545): recargar `a2w_<app>`, leer el log del servidor de una ejecución de D1, emitir un veredicto, anotarlo en la matriz, consolidar hallazgos, o cerrar el círculo de un cambio de estructura que el propietario ha llevado a producción. Es propia de este repositorio: el propietario (2026-12-10) decidió que no pasa por team-skills ni se propaga.

No sustituye a las skills del catálogo que usa cada aplicación (`access-saneamiento-postgresql`, `access-alta-con-id`, `access-ids-autonumericos`, `access-sql-fechas-portables`); las complementa con lo que solo hace blueprint. Para el informe semanal cargue `skills/a2w-seguimiento-semanal/SKILL.md`; para la migración en general, `skills/coexistence-migration/SKILL.md`.

Reparto de papeles:

| Quién | Qué hace |
| --- | --- |
| Cada aplicación | Ejecuta su D1 (las dos mitades, Access y PostgreSQL, sobre un único SHA) y publica su informe en la issue «Certificación contra el PostgreSQL del ensayo (D1)» de su repositorio. |
| Blueprint | Recarga `a2w_<app>`, lee el log del servidor por pid, emite el veredicto, lo registra en la matriz, mantiene el registro de hallazgos y cierra el círculo. |
| Propietario | Ejecuta los scripts de estructura en producción y trae a `C:\00repos\datos` la copia del backend ya modificado. |

## §2 Hard Rules

- **HR-1** Never print, copy or commit a secret: passwords come from `DYSFLOW_BACKEND_PASSWORD`, `ACCDB_PASSWORD`, `PGENSAYO_DSN` or `%USERPROFILE%\.a2w\pgensayo.env`, and a log excerpt is masked before it goes into an issue.
- **HR-2** Never edit the main checkout: every change goes through a worktree from `origin/main` and a PR, following `skills/a2w-issue-flow/SKILL.md`.
- **HR-3** Never apply DDL to production: structure reaches production only as a versioned, idempotent Windows PowerShell 5.1 script that the owner runs at the destination (prompts for the backend password, never touches a front binary).
- **HR-4** Never reload `a2w_<app>` while a session uses it: `ensayo_app.py --recargar` refuses with another client connected, and the front of the app must be closed first.
- **HR-5** Never write into `C:\00repos\datos` (owner's production copy and reference source) nor make structural changes (DDL, renames, links) in shared test copies: a branch that needs one makes its own copy.
- **HR-6** Never declare «certificada» without evidence: the verdict cites the report, the SHA of both halves, the criteria version, the pid-based log reading and the matrix row.
- **HR-7** Never read only `ERROR:` in the server log: a green harness can hide server failures (H8), so look for the hidden reds listed in §4.
- **HR-8** Never leave `zzCUARENTENA_*` tables in the rehearsal: they stay out of every load of `a2w_<app>` (#2032).
- **HR-9** Never edit `docs/07-migracion/hallazgos-saneamiento.md` from a task that is not consolidating findings, and never delete an entry: a resolved or mistaken one changes its status and says why.
- **HR-10** Run every `gh` call with the profile of the admin who runs the session (`GH_TOKEN= GITHUB_TOKEN=`), and merge through `governed-merge.yml`, never with `--admin`.
- **HR-11** Never issue «certificada» without first reading `docs/07-migracion/certificacion/<app>.md` (pending scripts and reservations) and querying `pg_catalog` (`pg_constraint` + `pg_attribute.attidentity`) on `a2w_<app>` for every sole-writer table (`docs/07-migracion/fase-0/mapa-propiedad.md`).
- **HR-12** Never accept a «tolerant front» (`Max + 1` fallback) as D1 closure for tables where the app is the sole writer: every transactional sole-writer table must move to `Autonumeración` / `is_identity = YES` via a versioned, tested Windows PowerShell 5.1 release script (`Convertir-CampoAutonumerico.ps1`) and pass B4 on the converted schema before issuing «certificada».

## §3 Decision Gates

| Condition | Action |
| --- | --- |
| The app report has Access and PostgreSQL halves on different SHAs | Verdict «no certificada»; ask for one run on one SHA. |
| A finding raises the criteria version and says «sí, D1 completa» | Mark the certified apps «por revisar (Hn)» in the matrix and repeat their D1 whole. |
| A finding says «sí, solo el check X» | Mark «por revisar (Hn)» and repeat only that check. |
| A finding says «no» | Record it in the register; no version change, no recertification. |
| The log shows no `ERROR:` but a hidden red (§4) | Verdict «no certificada»; the hidden red is the finding. |
| D1 definitive on a release tag | Review the delta from the certified SHA; repeat the PostgreSQL half only if the delta reaches the server. |
| `ensayo_app.py --recargar` refuses because of a connected session | Ask for the app front to be closed; do not terminate sessions. |
| A structural change of a production table was decided in the cycle | It ships as a PowerShell 5.1 script in the release (§5); the cycle closes only with the circle closed (§6). |
| Sole-writer transactional tables in `a2w_<app>` still have `attidentity = ''` (`Long`) or lack a tested PS 5.1 conversion script | Verdict «no certificada» (pendiente de script PS 5.1); block UAT/release until the script is delivered, `a2w_<app>` is reloaded with `is_identity = YES`, and B4 passes without `Max + 1`. |
| `docs/07-migracion/certificacion/<app>.md` lists pending scripts or unresolved reservations | Do not issue «certificada»; resolve them or record the explicit blocker in the app issue and matrix. |
| A table has other writers than the app | Coordinated conversion in its own issue, as #1741; only check B4 is repeated later. |
| `refrescar_referencia.py` fails in `RefreshLink` for a backend | That backend is blocked (known bug #2028); report it, do not work around it by hand. |
| The owner has not brought the modified backend to `C:\00repos\datos` | The cycle stays open; do not simulate the circle with the old copy. |

## §4 Execution Steps

### Recarga de `a2w_<app>`

1. Confirm that no session uses the base (`pg_stat_activity`) and that the app front is closed.
2. With the current ERD folder: `python scripts/pg-ensayo/ensayo_app.py <APP> --backends <...> --erd-dir <carpeta ERD> --recargar` (`--dry-run` first). `zzCUARENTENA_*` stay out.
3. Afterwards, always `python scripts/pg-ensayo/cola_final.py a2w_<app> --carpeta C:\00repos\datos\<APP>-pg` (`--aplicar` after the dry run) before the mail tests of D1. `make_shims.py` runs inside `ensayo_app.py`; do not rerun it by hand.
4. Check the summary: `rows:` equal on both sides, no `problem:`, no `secret:`, H20 length within limit. Detail of options: `scripts/pg-ensayo/README.md`.

### Lectura del log del servidor por pid

1. Gather from the app report the run id, the runner pid and the UTC window.
2. `docker logs --since <inicio UTC> --until <fin UTC> a2w-pgensayo-postgres`; the line prefix is `%m [%p] ` (timestamp and pid).
3. Attribute the pids by the `*_legacy` schema they touch; separate the pids of other apps that share the container (H19, H25).
4. Look for hidden reds, not only `ERROR:`: empty date literals; NULL or `''` in Yes/No or flag columns (H21, H22, H32); `=True` / `=False`; 3155, 23505 and 23503 (H33); ACE row-by-row fallback after a rejected set `UPDATE` (H9, H10); `SELECT MAX(<pk>)` on sole-writer tables (signals the table is still `Long` falling back to `Max + 1` instead of `is_identity` / `nextval`).
5. Compare each identity sequence with the `max` of its column (fixtures with explicit IDs leave them behind).
6. Write the reading with the Output Contract of §5 and attach it to the app issue, masked.

### Veredicto

1. Read `docs/07-migracion/certificacion/<app>.md` and `docs/07-migracion/fase-0/mapa-propiedad.md` to confirm pending scripts, reservations and whether external apps link the backend.
2. Query `pg_catalog` (`pg_constraint` + `pg_attribute.attidentity`) on `a2w_<app>`: verify every transactional sole-writer table has `is_identity = YES` (excluding fixed-ID catalogs and shared tables such as `TbCorreosEnviados`, coordinated in `#1741`) and confirm the versioned PS 5.1 release script exists and was tested on a copy.
3. Read the app report and the criteria version it used; the current version is in `docs/07-migracion/hallazgos-saneamiento.md` (versions v1 to v6, H1 to H33 and the test-data rules).
4. Read the log by pid and check all Decision Gates (including HR-11 and HR-12).
5. Issue «certificada» or «no certificada» in the app issue, with the cause of each failed check and the exact structure script status.
6. Record it in `docs/07-migracion/seguimiento/saneamiento-por-aplicacion.json` (and update `docs/07-migracion/certificacion/<app>.md` + `README.md`), regenerate with `scripts/seguimiento_indice.py` and deliver it in a PR with governed merge. Weekly figures: `skills/a2w-seguimiento-semanal/SKILL.md`.
7. Consolidate new findings in the register with their evidence and whether they oblige to recertify.

### Reglas de los datos de prueba

- IDs explícitos en fixtures: `setval` o suelo de sandbox; las mediciones no escriben filas reales (transacción con `rollback` y suma de comprobación).
- Pruebas contra PostgreSQL en la copia de ensayo (`<APP>-pg` y `a2w_<app>`); pruebas contra Access en el backend local de siempre (propietario, 2026-12-10).
- `C:\00repos\datos` es la copia de producción del propietario y la fuente de la copia de referencia (`C:\00repos\access2web-datos`); solo se lee.

## §5 Regla de flota: estructura de producción

Cada cambio de estructura de una tabla de producción decidido en un ciclo (autonumérico, claves, cuarentena, índices) viaja en la release como un script de Windows PowerShell 5.1 versionado e idempotente que el propietario ejecuta en el destino (decisión del 2026-12-10 «Para todas: PowerShell 5.1», que sustituye a la de la mañana, un script dentro del VBE). Pide la contraseña del backend (nunca la imprime) y no modifica ningún binario del front:

1. Simulacro por defecto, copia de seguridad verificada, todo o nada con restauración, comprobación posterior y segunda ejecución que responde «nada que hacer».
2. Las notas de la release incluyen los comandos literales, la comprobación y la reversión; las pruebas son Pester bajo 5.1, contra copias.
3. Los IDs no autonuméricos con un único escritor se convierten **obligatoriamente en el mismo ciclo que el D1** (decisión del propietario, 2026-12-16) con `Convertir-CampoAutonumerico.ps1` de `access-ids-autonumericos` de team-skills (PowerShell 5.1 común): el front asume ya autonumérico/identidad (sin depender del respaldo `Max + 1`) y el script deja el `.accdb` en el esquema definitivo que servirá también para PostgreSQL. Con varios escritores, conversión coordinada como #1741.

Texto completo de la regla (a, b, c): sección «Regla de flota» de `docs/07-migracion/hallazgos-saneamiento.md`.

## §6 Cierre del círculo

Palabras del propietario: «una vez aplicado yo en producción este script … te traeré de producción a local la copia del backend ya modificado, tu misión es explorarlo con dysflow y luego revincular las tablas vinculadas para que funcionen en el nuevo entorno local». Cuando lo deje en `C:\00repos\datos`:

1. **Explorar.** Con dysflow y la extracción del ERD, comprobar que la estructura es exactamente la que deja el script: los IDs listados son autonuméricos; filas, IDs, máximo y relaciones no cambian; las tablas en cuarentena están renombradas. Informar de toda diferencia en la issue de certificación de la aplicación.
2. **Refrescar la referencia.** `python scripts/pg-ensayo/refrescar_referencia.py --backends <...>` y, tras el simulacro, `--aplicar --erd-dir <erd nuevo> --erd-anterior <erd anterior>` con `ACCDB_PASSWORD` en el entorno. Copia, revincula las tablas vinculadas a la referencia y escribe el manifiesto; nunca escribe en `C:\00repos\datos`. Un `RefreshLink` fallido bloquea ese backend (#2028). Detalle: `docs/07-migracion/fase-0/copia-referencia.md`.
3. **Recargar.** Carpeta de ERD nueva y recarga de `a2w_<app>` como en §4.
4. El ciclo de la aplicación se cierra: la evidencia es que el cambio llegó a producción tal como se certificó.

## §7 Output Contract

Veredicto:

| Key | Type | Description |
| --- | --- | --- |
| `app` | string | Aplicación certificada. |
| `verdict` | `"certificada" \| "no certificada"` | Resultado. |
| `criteria_version` | string | Versión de los criterios aplicada (`v1` a `v6`). |
| `sha` | string | SHA único de las dos mitades de D1, o el del tag de release en D1 definitiva. |
| `failed_checks` | string[] | Comprobaciones fallidas con su Hn, o vacío. |
| `hidden_reds` | string[] | Rojos ocultos hallados en el log, o vacío. |
| `sole_writer_identity` | `"ok" \| "pendiente"` | Verificación en `pg_catalog` de `a2w_<app>` de que las tablas transaccionales de escritor único tienen `is_identity = YES`. |
| `structure_script` | string | Ruta del script PS 5.1 verificado de la release, o `"no requerido"` con motivo. |
| `matrix_pr` | string | PR que registra el veredicto en la matriz, o `none`. |
| `findings` | string[] | Hallazgos nuevos consolidados, o vacío. |

Lectura de log:

| Key | Type | Description |
| --- | --- | --- |
| `run_id` | string | Identificador de la ejecución de D1. |
| `window_utc` | string | Ventana `inicio/fin` en UTC usada en `docker logs`. |
| `pids` | string[] | Pids atribuidos a la aplicación, con su esquema `*_legacy`. |
| `other_apps` | string[] | Pids separados de otras aplicaciones, o vacío. |
| `errors` | string[] | Líneas `ERROR:` relevantes, enmascaradas. |
| `hidden_reds` | string[] | Rojos ocultos del paso 4, o vacío. |
| `sequences` | string[] | Secuencias de identidad por debajo del máximo, o vacío. |
| `conclusion` | `"limpio" \| "con hallazgos"` | Resultado de la lectura. |

## §8 Anti-patterns

| Symptom | Fix |
| --- | --- |
| Certificar porque el arnés está en verde | Leer el log por pid y buscar rojos ocultos (H8). |
| Certificar un front «tolerante» con tablas de escritor único aún en `Long` (`Max + 1`) y sin script PS 5.1 | Exigir script PS 5.1 (`Convertir-CampoAutonumerico.ps1`), recargar `a2w_<app>` con `is_identity = YES` y verificar B4 antes del veredicto (HR-12). |
| Emitir veredicto mirando solo el informe y los logs sin leer `certificacion/<app>.md` ni `pg_catalog` | Cruzar siempre `certificacion/<app>.md`, `mapa-propiedad.md` y `pg_attribute.attidentity` en `a2w_<app>` antes de cerrar (HR-11). |
| Dar por válido un log sin separar pids | Atribuir por esquema `*_legacy`; otras aplicaciones comparten el contenedor. |
| Recargar `a2w_<app>` con el front abierto | Cerrar el front; Access conserva la conexión ODBC un rato. |
| Olvidar `cola_final` tras una recarga | Ejecutarla siempre antes de las pruebas de correo de D1. |
| Aplicar DDL en producción desde una sesión | Entregarlo como script PowerShell 5.1 de la release y que lo ejecute el propietario. |
| Dar el círculo por cerrado con la copia vieja de referencia | Esperar el backend modificado en `C:\00repos\datos` y repetir §6. |
| Editar a mano el registro de hallazgos desde otra tarea | Aportar el hallazgo con su evidencia y consolidarlo como tarea propia. |
| Pegar en una issue una cadena de conexión con contraseña | Enmascarar `PWD=` y no copiar ficheros `.env`. |

## §9 References

- `docs/07-migracion/hallazgos-saneamiento.md` — versiones de criterios, H1 a H33, reglas de datos de prueba y regla de flota de estructura de producción.
- `docs/07-migracion/epica-coexistencia-postgresql.md` — decisiones 19, 20 y 32.
- `docs/decisions/2026-12-10-d96-servidor-de-aplicaciones-citrix.md` — D96, ensayo con backends `.accdb` en el servidor Citrix.
- `scripts/pg-ensayo/README.md` — `ensayo_app.py`, `cola_final.py`, `make_shims.py`, `refrescar_referencia.py`.
- `docs/07-migracion/fase-0/copia-referencia.md` — copia de referencia.
- `docs/07-migracion/seguimiento/saneamiento-por-aplicacion.json`, `scripts/seguimiento_indice.py` — matriz por aplicación.
- `skills/a2w-seguimiento-semanal/SKILL.md`, `skills/a2w-issue-flow/SKILL.md`, `skills/coexistence-migration/SKILL.md`.
