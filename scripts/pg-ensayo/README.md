# Ensayo local de PostgreSQL con tablas de forma legacy

PostgreSQL en Docker, en este equipo, para que cada front Access se pruebe contra el backend definitivo: tablas con forma legacy en `<backend>_legacy` (D92, D93), vinculadas por ODBC. Pasar el arnés y los e2e del front contra este backend es la certificación de su saneamiento (#1854).

## Arranque

Desde WSL, en la raíz del repositorio:

```bash
bash scripts/pg-ensayo/ensayo.sh up       # crea la contraseña la primera vez y arranca
bash scripts/pg-ensayo/ensayo.sh status
bash scripts/pg-ensayo/ensayo.sh psql
bash scripts/pg-ensayo/ensayo.sh down     # para el contenedor y conserva los datos
bash scripts/pg-ensayo/ensayo.sh reset    # borra el volumen; se reconstruye desde la copia de referencia
```

## Qué levanta

| Recurso | Valor |
| --- | --- |
| Contenedor | `a2w-pgensayo-postgres` (`postgres:16.6-bookworm`) |
| Volumen | `a2w-pgensayo-data`, etiqueta `a2w.owner=pgensayo` |
| Base y usuario | `a2w_ensayo` |
| Escucha | `127.0.0.1:25432` (variable `PGENSAYO_PORT`) |
| Intercalación | base con ICU `es-ES` y la intercalación `ci`, que no distingue mayúsculas |
| Contraseña | `%USERPROFILE%\.a2w\pgensayo.env`, fuera del repositorio y nunca impresa |

El contenedor usa la red del anfitrión WSL. Con `networkingMode=mirrored`, Windows no llega a un puerto publicado por docker-proxy, pero sí a un socket de la red de WSL. PostgreSQL escucha solo en el bucle local, así que nada fuera de este equipo llega a él.

Este equipo ejecuta runners de CI en Docker. El ensayo solo toca recursos con el prefijo `a2w-pgensayo-`. No lleva `apap.protect=true` porque sus datos se reconstruyen desde la copia de referencia (decisión del propietario, 2026-11-30).

## Conexión desde Access

Access carga el driver ODBC en su propio proceso, así que psqlODBC x64 tiene que estar instalado en el puesto donde corre Access. Cadena sin DSN:

```
ODBC;Driver={PostgreSQL Unicode(x64)};Server=127.0.0.1;Port=25432;Database=a2w_ensayo;Uid=a2w_ensayo;Pwd=<contenido de pgensayo.env>;
```

## Generador de DDL

`erd_to_ddl.py` convierte el `erd.json` de un backend (lo produce `scripts/dysflow-erd/extract-erd.ps1`) en el DDL de su esquema con forma legacy:

```bash
python scripts/pg-ensayo/erd_to_ddl.py <erd.json> --backend NoConformidades_Datos > nc.sql
docker exec -i a2w-pgensayo-postgres psql -p 25432 -U a2w_ensayo -d a2w_ensayo -v ON_ERROR_STOP=1 < nc.sql  # desde WSL
```

| Opción | Valor por defecto | Efecto |
| --- | --- | --- |
| `--backend` | obligatoria | Nombre del backend Access. |
| `--schema` | nombre del backend en minúsculas, sin `_datos` y con `_legacy` (`noconformidades_legacy`), como fija la D93 para `<app>_legacy` | Esquema de destino. |
| `--collation` | `none` | `none` no añade intercalación; `ci` añade `COLLATE "public"."ci"` a las columnas de texto y memo. |

La intercalación `ci` no es la opción por defecto porque PostgreSQL 16 no admite `LIKE` sobre una intercalación no determinista. Medido en el contenedor del ensayo:

```
SELECT 'abc' COLLATE public.ci LIKE 'A%';
ERROR:  nondeterministic collations are not supported for LIKE
```

La tarea T7 debe evaluar las alternativas (`citext`, traducir `LIKE` a `ILIKE` o una versión más reciente de PostgreSQL); queda pendiente de medir cuál funciona con los fronts Access.

## Pendiente

El cargador de datos y el revinculado del front llegan en las siguientes tareas de `odd/tasks/1854-pg-ensayo-legacy.md`.
