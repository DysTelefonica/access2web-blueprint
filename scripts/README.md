# scripts/

Scripts de setup y mantenimiento del repo `access2web-blueprint`.

## Scripts

| Script | Propósito | Cuándo correrlo |
|---|---|---|
| `setup-rclone.md` | Guía para configurar rclone con Cloudflare R2 | Una vez por máquina nueva |
| `setup-staging.ps1` | Descarga binarios de R2 → `data/staging/<app>/{frontend,backend,resources,.codegraph-vba}` | Una vez por máquina nueva, o después de `git pull` si los paths cambiaron |
| `sync-to-r2.ps1` | Sube binarios de `data/staging/` → R2 | Cuando regenerás un `.codegraph-vba/`, actualizás desde el staging del repo original, o cambias binarios |
| `migration_progress.py` | Genera `docs/07-migracion/seguimiento/avance.md` y `avance.html` a partir de `fases.json` y de las issues `saneamiento:coexistencia` de GitHub (`gh search issues`); falla con código 2, sin escribir nada, si una issue es de un repositorio sin grupo; una issue cerrada como «no planificada» (`NOT_PLANNED`) no cuenta como hecha ni pendiente, no exige grupo y se lista aparte como «Descartadas (no planificadas)» | Cuando cambia el estado de una issue o de una fase: `python scripts/migration_progress.py` |
| `weekly_report.py` | Genera el informe semanal por hito para la gerencia: `docs/07-migracion/seguimiento/semanal/AAAA-MM-DD.json` (foto del corte) y `AAAA-MM-DD.html` (un solo archivo), además de `avance.md` y `avance.html`, a partir de los `hitos` de `fases.json`, de las issues de la fase 1 y de las issues abiertas `bloqueado`, `riesgo` y `decision:gerencia`; compara con la foto anterior; las issues «no planificadas» quedan fuera de las cifras y constan en la clave `descartadas` de la foto; la vista de gerencia es un embudo (el hito en curso con sus cifras reales, los hitos futuros sin cifras, cada hito cerrado solo en su `semana_estimada`); cada hito muestra su `esfuerzo` opcional (`{"jornadas": <entero ≥ 0>, "observaciones": "<justificación comprensible para la gerencia>"}`) o «sin estimar» si no lo tiene; falla con código 2, sin escribir nada, si un grupo de la fase 1 no está en exactamente un hito o si un `esfuerzo` no es válido (también `migration_progress.py`); si junto a `fases.json` está `saneamiento-por-aplicacion.json`, añade la tarjeta «Saneamiento por aplicación» (fase 0, PostgreSQL, Citrix, certificación y cola de correo de cada aplicación, con su evidencia y la fecha estimada de su hito) y la clave `saneamiento` en la foto, y falla con código 2 si un estado no es conocido, si `hecho` supera `total`, si falta la evidencia de algo contado o si cita un hito que no está en `fases.json` | El día antes de la reunión semanal: `python scripts/weekly_report.py --date AAAA-MM-DD` (ritual en `skills/a2w-seguimiento-semanal/SKILL.md`) |
| `seguimiento_indice.py` | Genera, sin consultar GitHub, `docs/07-migracion/seguimiento/index.html` (vista general con los enlaces al último informe semanal, al avance y al resumen, una fila por fase y, plegado, el detalle de las fases que tienen generador en `PHASE_DETAIL`: hoy el saneamiento por aplicación, con su evidencia o «sin medir») y el HTML del último `resumen-saneamiento-*.md` y de `glosario.md`; falla con código 2, sin escribir nada, si falta un fichero o `saneamiento-por-aplicacion.json` no es válido | Después del informe semanal o al cambiar el resumen: `python scripts/seguimiento_indice.py` |
| `pg-ensayo/ensayo.sh` | Arranca desde WSL el PostgreSQL local del ensayo con tablas de forma legacy (`a2w-pgensayo-postgres`, `127.0.0.1:25432`, volumen `a2w-pgensayo-data`, contraseña en `%USERPROFILE%\.a2w\pgensayo.env`); `up`, `status`, `psql`, `down`, `reset` (detalle en `pg-ensayo/README.md`) | Antes de probar un front Access contra PostgreSQL: `bash scripts/pg-ensayo/ensayo.sh up` |
| `pg-ensayo/erd_to_ddl.py` | Genera el DDL del esquema `<app>_legacy` de un backend a partir de su `erd.json`, con el mapeo de tipos de `pg-ensayo/type-mapping.json`; sale con código 2 si un tipo no tiene mapeo (detalle en `pg-ensayo/README.md`) | Antes de cargar un backend en el ensayo: `python scripts/pg-ensayo/erd_to_ddl.py <erd.json> --backend <Backend> > out.sql` |
| `pg-ensayo/load_legacy.py` | Carga las filas de las tablas locales de un backend Access, desde una copia temporal abierta en solo lectura, en su esquema `<app>_legacy` ya creado, en una transacción con `COPY`, y compara el recuento de cada tabla; sale con código 1 si un recuento no coincide y con 2 por errores de uso o de E/S (detalle en `pg-ensayo/README.md`) | Después de aplicar el DDL: `python scripts/pg-ensayo/load_legacy.py <backend.accdb> --erd <erd.json> --backend <Backend>` |
| `pg-ensayo/make_shims.py` | Convierte una carpeta de copias de backends en backends-cascarón: cada tabla pasa a ser un vínculo ODBC sin DSN, con el mismo nombre, a la tabla de `<propietario>_legacy`; después compara los recuentos por DAO con los de PostgreSQL y compacta cada cascarón para que no queden datos en sus páginas libres; rechaza UNC, la copia de referencia, la carpeta compartida y las carpetas con `.laccdb`; sin `--apply` solo muestra el plan y los backends que faltan en la carpeta; sale con código 1 si falta un backend o un destino o un recuento no coincide y con 2 por errores de uso (detalle en `pg-ensayo/README.md`) | Después de cargar los backends: `python scripts/pg-ensayo/make_shims.py <carpeta de copias> --apply` |
| `pg-ensayo/ensayo_app.py` | Monta el ensayo aislado de una aplicación: copia sus backends desde la copia de referencia a `<carpeta-base>\<APP>-pg`, cierra los vínculos, crea y carga sus esquemas `<prefijo><propietario>_legacy` y convierte la carpeta en cascarones con `make_shims.py`; `--recargar` la rehace y `--dry-run` solo muestra el plan; sale con código 1 si falla un paso o un recuento y con 2 por errores de uso (detalle en `pg-ensayo/README.md`) | Antes de certificar una aplicación: `python scripts/pg-ensayo/ensayo_app.py <APP> --backends <B1> <B2> --erd-dir <carpeta>` |

## Workflow típico

```powershell
# Setup en una máquina nueva
git clone <repo-url> access2web-blueprint
cd access2web-blueprint
pwsh -File scripts/setup-rclone.md   # seguir los pasos una vez
pwsh -File scripts/setup-staging.ps1  # descargar ~870 MB

# Trabajo normal
# (Dysflow lee de data/staging/<app>/{frontend,backend}/)

# Cuando hay cambios (ej. regeneraste codegraph-vba)
pwsh -File scripts/sync-to-r2.ps1 -App condor    # solo Condor
```

## Pre-requisitos

- **rclone** instalado, con el remote `cloudflare-r2` configurado (ver `setup-rclone.md`).
- **Bucket `access2web-staging-binaries`** creado en R2 (lo crea el `setup-staging.ps1` la primera vez si no existe).
- **PowerShell 7+** (`pwsh`).

## Variables de entorno

Ninguna requerida. Las credenciales viven en `rclone config`, no en env vars.

## Logs

Los scripts escriben logs en `../logs/rclone-*.log`. El directorio `logs/` está en `.gitignore`.
