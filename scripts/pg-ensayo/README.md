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

Reglas:

- Las tablas vinculadas no se crean: pertenecen a su propio backend y se listan en un comentario de cabecera.
- Las tablas, las columnas, los índices y las restricciones se crean en minúsculas (decisión del propietario en #1884), entre comillas dobles. ACE envía sin comillas las columnas del `SET` de un `UPDATE` (`UPDATE "esquema"."Tabla" SET Estado='x' WHERE ("IDAccionRealizada" = 1)`), y PostgreSQL pasa a minúsculas un identificador sin comillas. Con el nombre de Access tal cual, el servidor rechaza la sentencia (`ERROR: column "estado" of relation "TbNCAccionesRealizadas" does not exist`) y ACE la repite fila a fila sin avisar. Solo se pasan a minúsculas las letras ASCII, como hace PostgreSQL en UTF-8 (`AÑO` pasa a `aÑo`).
- Si dos tablas del backend, o dos columnas de una tabla, solo se distinguen por mayúsculas, el generador termina con código 1 y las nombra (`error: columns T.Estado, T.ESTADO -> estado`), sin escribir DDL.
- Los tipos salen de `type-mapping.json`, provisional hasta la D-<n> de la tarea T7. Un tipo sin mapeo termina con código 2 y nombra `tabla.campo`.
- Sí/No pasa a `smallint NOT NULL DEFAULT 0` con `CONSTRAINT <tabla>_<campo>_ck CHECK (<campo> IN (0, -1))` (el nombre se recorta con hash a 63 bytes, como los índices), no a `boolean` (H21, #1897): Access escribe literales enteros (`SET campo=0`), PostgreSQL los rechaza con `column "campo" is of type boolean but expression is of type integer`, y ACE reintenta por otro camino, así que las pruebas siguen en verde. Los valores por defecto `True`, `Yes` y `-1` pasan a `-1`; `False`, `No`, `0` y la ausencia de valor, a `0`. Una base cargada antes de este cambio tiene `boolean` y hay que recargarla.
- El autonumérico `Long` pasa a `integer GENERATED BY DEFAULT AS IDENTITY`, para que el cargador inserte los identificadores existentes.
- El índice principal es la `PRIMARY KEY`; los demás índices únicos, `UNIQUE INDEX`, y el resto, `CREATE INDEX`. Cada índice único con alguna columna de texto lleva además un `UNIQUE INDEX <tabla>_<índice>_ci` sobre `lower()` de sus columnas de texto, porque Jet compara el texto sin distinguir mayúsculas: un índice único de Access rechaza «A@x» si ya existe «a@x» (H31, #1991). El índice normal se mantiene, porque ODBC lo usa como clave en las tablas sin clave principal. Con `--collation ci` no se añade, porque la intercalación ya ignora las mayúsculas. Una base cargada antes de este cambio no tiene estos índices y hay que recargarla. Las tablas sin clave principal se crean y se listan en la cabecera: por ODBC no se pueden actualizar sin clave. Los nombres de índice llevan delante el de la tabla y, si pasan de 63 bytes, se recortan con un sufijo de hash.
- `required` pasa a `NOT NULL`. Se traducen los valores por defecto `Date()`, `Now()`, los literales numéricos, los booleanos (`True`, `False`, `Yes`, `No`, `-1`, `0`) y las cadenas entre comillas. Cualquier otro queda como comentario y se avisa por la salida de error, sin cambiar el código de salida.
- Solo se emiten claves ajenas para las relaciones que Access exige y cuyas dos tablas son locales, con sus cascadas. Las demás se listan como comentario.
- La salida es determinista y se puede aplicar dos veces: `CREATE ... IF NOT EXISTS`, sin `DROP` y sin tocar otros esquemas. El resumen del backend se escribe en la salida de error.

## Cargador de datos

`load_legacy.py` copia las filas de las tablas locales de un backend a su esquema con forma legacy y compara el recuento de filas de cada tabla. No crea tablas: antes hay que aplicar el DDL de `erd_to_ddl.py` al mismo esquema.

```bash
python scripts/pg-ensayo/load_legacy.py <copia>/NoConformidades_Datos.accdb --erd <erd.json> --backend NoConformidades_Datos
```

| Opción | Valor por defecto | Efecto |
| --- | --- | --- |
| `--erd` | obligatoria | `erd.json` del backend; fija las tablas locales y el tipo Access de cada campo. |
| `--backend` | obligatoria | Nombre del backend Access. |
| `--schema` | el mismo que `erd_to_ddl.py` (`noconformidades_legacy`) | Esquema de destino. |
| `--dsn-env` | `PGENSAYO_DSN` | Variable de entorno con la cadena de conexión de psycopg. En el ensayo local: `host=127.0.0.1 port=25432 dbname=a2w_ensayo user=a2w_ensayo password=<contenido de pgensayo.env>`. |
| `--password-env` | `DYSFLOW_BACKEND_PASSWORD` | Variable de entorno con la contraseña del `.accdb`. |
| `--dry-run` | — | Abre la copia, cuenta filas y comprueba que existen las tablas de destino; no escribe nada. |
| `--strict-nul` | — | Si algún texto o memo contiene el carácter U+0000, termina con código 1 y no carga nada. |

Reglas:

- El `.accdb` indicado nunca se abre: se copia a un directorio temporal nuevo y se abre la copia en solo lectura con el controlador ODBC de Access (`ReadOnly=1`). Al terminar se borra solo ese directorio. Se rechazan las rutas UNC, como fija `docs/07-migracion/fase-0/copia-referencia.md`.
- La contraseña del backend y la cadena de conexión se leen de las variables nombradas; no se imprimen ni pasan por la línea de órdenes de ningún proceso.
- Todo el backend se carga en una sola transacción, con `session_replication_role = replica` para que el orden de las claves ajenas no importe (el usuario del ensayo es superusuario del contenedor). Las tablas de destino se vacían primero con `TRUNCATE`, así que la carga se puede repetir. Las filas entran con `COPY`.
- Con `session_replication_role = replica` PostgreSQL no valida las claves ajenas durante la carga, y el cargador todavía no comprueba las filas huérfanas. Medido el 2026-11-30: 0 huérfanas en las 13 claves ajenas de NoConformidades_Datos.
- Conversión según el tipo Access del `erd.json`: Sí/No a `smallint` (`True` es `-1`, `False` es `0`; un valor nulo se escribe como `0`), fechas a `timestamp` sin zona, OLE y binarios a `bytea`, GUID a `uuid`; memo, texto y números pasan tal cual.
- Un texto o memo de Access puede contener el carácter U+0000, que PostgreSQL no admite en `text` ni en `varchar` (en Lanzadera_Datos, 3 valores de `TbAplicacionesAperturas.VersionAplicacion` y 2 de `TbAplicacionesEdicionesCambios.DescripcionCambio`). El cargador lo elimina del valor, cuenta los valores afectados y escribe `NUL eliminados: Tabla.Campo = N valores` por cada campo. Después compara en PostgreSQL hasta 20 filas afectadas por campo, por clave principal, con el valor de Access sin U+0000; una diferencia se escribe como `value mismatch: Tabla.Campo: key [...]`, se deshace la transacción y el código de salida es 1. El corte de datos real necesitará la misma regla. Con `--strict-nul` el carácter no se elimina: se escribe `error: --strict-nul: Tabla.Campo = N valores con NUL` por campo, se deshace la transacción y el código de salida es 1, para cuando el propietario quiera sanear antes el origen.
- Las columnas autonuméricas conservan sus identificadores; después, cada secuencia se ajusta al máximo cargado, o a 1 sin consumir si la tabla está vacía.
- Se escribe una línea por tabla (`Tabla: access N, pg M`) y el total. Si una tabla falla o algún recuento no coincide, se escriben `error: Tabla: …` o `mismatch: Tabla: access N vs pg M` en la salida de error, se deshace la transacción entera y el código de salida es 1. Los errores de uso, de lectura o de conexión, y las tablas de destino ausentes, salen con código 2.

## Backends-cascarón

`make_shims.py` convierte una carpeta de copias de los backends en backends-cascarón: cada `.accdb` sigue en la ruta que abre el `getdb()` del front, pero no guarda datos. Cada tabla, local o vinculada, pasa a ser un vínculo ODBC con el mismo nombre a la tabla del esquema de su backend propietario (`<propietario>_legacy`, con el nombre en minúsculas que da `erd_to_ddl.py`). El front no cambia: el vínculo conserva el nombre de Access (`TbNoConformidades`) y su `SourceTableName` es `noconformidades_legacy.tbnoconformidades`.

Los campos del vínculo toman el nombre de PostgreSQL, en minúsculas. El VBA (`rs!Estado`) y los controles enlazados no distinguen mayúsculas, pero las cabeceras de las hojas de datos y de las exportaciones a Excel salen en minúsculas si no llevan un alias explícito.

```bash
python scripts/pg-ensayo/make_shims.py C:\00repos\datos\NoConformidades-pg            # plan, sin escribir
python scripts/pg-ensayo/make_shims.py C:\00repos\datos\NoConformidades-pg --apply
```

| Opción | Valor por defecto | Efecto |
| --- | --- | --- |
| `--dry-run` | activa | Muestra el plan de cada backend y no escribe nada. |
| `--apply` | — | Sustituye las tablas por los vínculos y verifica los recuentos. |
| `--dsn-env` | `PGENSAYO_DSN` | Variable con la cadena de conexión de psycopg, la misma del cargador. |
| `--password-env` | `DYSFLOW_BACKEND_PASSWORD` | Variable con la contraseña de los `.accdb`. |
| `--driver` | `PostgreSQL Unicode(x64)` | Controlador ODBC de la cadena sin DSN. |
| `--schema-prefix` | vacío | Prefijo de los esquemas de destino; lo usan los tests para trabajar en esquemas desechables. |

Reglas:

- Solo trabaja sobre una carpeta de copias. Rechaza, con código 2, las rutas UNC, la copia de referencia (`C:\00repos\access2web-datos` y sus subcarpetas), la carpeta compartida `C:\00repos\datos` (sí admite sus subcarpetas) y cualquier carpeta con un `.laccdb`, porque indica un backend abierto.
- Propietario de cada tabla: una tabla local de `X` va al esquema de `X`; un vínculo a `Y.accdb` va a la tabla `SourceTableName` del esquema de `Y`, buscando `Y` por nombre de fichero en la misma carpeta, sea cual sea la ruta guardada. Las cadenas de vínculos se siguen hasta la tabla local, así que ningún vínculo apunta a otro cascarón. Los vínculos a ficheros que no son `.accdb` (Excel, texto) se dejan como están y se listan como `untouched`.
- El plan escribe `link: Tabla -> esquema.tabla` y, si la tabla de PostgreSQL no tiene clave principal, `[pseudo-index columnas]` cuando tiene un índice único (los que `erd_to_ddl.py` crea desde el `erd.json`) o `[solo lectura por ODBC]` cuando no lo tiene. Access toma por sí solo el índice único como clave al crear el vínculo; si no lo hiciera, el script crea el pseudoíndice con `CREATE UNIQUE INDEX ... WITH PRIMARY`. Las tablas que ya son ODBC se listan como `odbc:` y no se tocan.
- Si el propietario de una tabla no está en la carpeta, o su tabla no existe en PostgreSQL, el plan lo escribe como `problem:` y el código de salida es 1. Además, cada backend que los vínculos de la carpeta necesitan y no está en ella sale en una línea `falta en la carpeta: AGEDYS_DATOS.accdb (lo necesitan: Expedientes_datos, Gestion_Riesgos_Datos)`, también con código 1. El script no copia nada: la carpeta se completa a mano con la copia que falte.
- Con `--apply`, un backend con algún problema no se modifica (`skipped:`); el resto sí.
- `--apply` borra las relaciones entre las tablas que sustituye, borra cada tabla y crea el vínculo con la cadena sin DSN `ODBC;DRIVER={...};SERVER=...;PORT=...;DATABASE=...;UID=...;PWD=...;` y `dbAttachSavePWD`, para que la copia funcione sin preguntar la contraseña. Por eso el cascarón guarda la contraseña de PostgreSQL y solo sirve para el ensayo: no se copia a ningún sitio compartido.
- La conversión se hace sobre una copia de trabajo junto al backend (`<backend>.convert-tmp.accdb`), que lo sustituye solo si se han creado todos los vínculos. Si falla un vínculo, el backend queda como estaba y el error nombra la tabla (`error: Backend.accdb: Tabla -> esquema.tabla: ...`).
- DAO no admite un `SourceTableName` de más de 64 caracteres (error 3001, «Argumento no válido»), y `gestion_riesgos_legacy.TbValoresPosiblesPlazoCalidadCosteVulnerabilidad` tiene 71. Ese vínculo lleva solo el nombre de la tabla y su esquema entra en el `search_path` de la cadena de conexión (`ConnSettings={SET search_path TO "..."}`; psqlODBC lo guarda como `A6`). Access reutiliza una misma conexión ODBC para todos los vínculos al mismo servidor, así que todos los vínculos de la carpeta llevan la misma cadena con el mismo `search_path`, y psqlODBC busca un vínculo con solo el nombre de la tabla únicamente en el primer esquema del `search_path`: si hace falta más de un esquema, el plan lo da como `problem:` y `--apply` no modifica ningún backend. Access puede guardar el nombre cualificado recortado a 64 caracteres; el script lo resuelve con la única tabla del esquema que empieza por lo que queda.
- El `search_path` lleva solo el esquema que tiene tablas de nombre largo, y si la cadena resultante pasa de 200 caracteres el plan lo da como `problem:` y `--apply` no modifica ningún backend. El plan lo evalúa sobre toda la carpeta, con el nombre real de la base de datos (`--database` lo cambia solo para medir la cadena), y sale con 1: nombra los backends que aportan los vínculos de solo tabla y cuántos caracteres añade el nombre de la base, para partir un backend o pasar un `--base-datos` más corto. `ensayo_app.py --dry-run` lo detecta también y sale con 1: psqlODBC 18 le añade 53 caracteres y DAO rechaza el vínculo con «Error reservado (-7778)» a partir de 207 (H20 de `docs/07-migracion/hallazgos-saneamiento.md`).
- Después reabre cada cascarón en solo lectura y compara, tabla a tabla, `SELECT COUNT(*)` por DAO con `count(*)` en PostgreSQL (`verify: Backend: Tabla: shim N, pg M`). Una diferencia sale como `mismatch:` y con código 1.
- La contraseña no se imprime nunca: toda salida enmascara `PWD=` y los valores de las dos variables.
- Cada backend convertido y verificado sin diferencias se compacta con `DBEngine.CompactDatabase` en un fichero nuevo de la misma carpeta (`<backend>.compact-tmp.accdb`), que sustituye al original solo si la compactación termina bien (`compact: Backend.accdb: N -> M bytes`, tamaño antes de convertir y después de compactar). Sin compactar, las páginas de las tablas borradas seguirían guardando sus datos, también los personales. La compactación conserva la contraseña y el orden de intercalación del `.accdb`.

Las tablas en cuarentena (nombre que empieza por `zzCUARENTENA_`) quedan fuera del ensayo: `erd_to_ddl.py` no las crea, `load_legacy.py` no las carga y `make_shims.py` no las enlaza; los tres las informan como `cuarentena` (#2031).

## Ensayo por aplicación

Cada aplicación se certifica contra su propia base de datos del ensayo, `a2w_<app>`, con los esquemas `<propietario>_legacy` de siempre, así que dos aplicaciones que escriben en el mismo backend (HPS y Solicitudes HPS en los de `hpst` y `solicitudes_hps`; AGEDYS ECO y AGEDYS Técnico en el de `agedys`) no mezclan sus evidencias ni tienen que turnarse (decisión del propietario, 2026-12-01; H19 y H20 de `docs/07-migracion/hallazgos-saneamiento.md`). Con los nombres sin prefijo, la cadena de conexión cabe y el `search_path` necesita como mucho un esquema. `ensayo_app.py` encadena las herramientas anteriores; no las sustituye.

```powershell
python scripts/pg-ensayo/ensayo_app.py NoConformidades --backends NoConformidades_Datos Expedientes_datos --erd-dir <carpeta de los erd.json> --dry-run
python scripts/pg-ensayo/ensayo_app.py NoConformidades --backends NoConformidades_Datos Expedientes_datos --erd-dir <carpeta de los erd.json>
```

| Opción | Valor por defecto | Efecto |
| --- | --- | --- |
| `<APP>` | obligatoria | Nombre de la aplicación; la carpeta es `<carpeta-base>\<APP>-pg`. |
| `--backends` | obligatoria | Backends de partida, los que abre el front. |
| `--base-datos` | `a2w_` y `<APP>` en minúsculas | Base de datos de la aplicación; solo `[a-z0-9_]`, hasta 63. Se crea si no existe. |
| `--referencia` | `C:\00repos\access2web-datos` | Copia de referencia de la que se copian los backends. |
| `--erd-dir` | obligatoria salvo con `--dry-run` | Carpeta con un `<Backend>\erd.json` por backend, de `scripts/dysflow-erd/extract-erd.ps1`. |
| `--carpeta-base` | `C:\00repos\datos` | Carpeta donde se crea la de la aplicación. |
| `--recargar` | — | Vuelve a copiar los backends desde la copia de referencia en la carpeta existente, recarga los esquemas de su base de datos y rehace los cascarones. |
| `--dry-run` | — | Muestra la carpeta, los backends tras el cierre de vínculos y los esquemas; cierra los vínculos en un directorio temporal y no toca la carpeta ni PostgreSQL. Mide la cadena de conexión con el nombre de la base de la aplicación (`a2w_<app>` o `--base-datos`) aunque aún no exista, y sale con 1 si se pasa del límite H20. |
| `--solo-backends` | — | Convierte solo los backends de `--backends`: sus esquemas se crean y cargan en PostgreSQL y sus vínculos apuntan a PostgreSQL. Los demás backends que la carpeta necesita se copian de la referencia como Access, sin DDL ni carga, y los vínculos de los backends convertidos hacia ellos siguen siendo vínculos Access a la copia de la carpeta. La salida lista cada uno como `sin convertir: Access: <backend>.<tabla> -> <propietario>.accdb`, en `--dry-run` y en la ejecución real; esos no son `problem:`. Solo vale si el consumidor demuestra que no usa esos vínculos, y el informe de certificación tiene que citar la lista. El H20 se mide solo sobre los backends convertidos, así que un nombre de base largo puede seguir pasando de 200 caracteres: pase `--base-datos`. Sin la opción el comportamiento no cambia. |

Pasos:

1. Copia los backends de partida desde la copia de referencia a una carpeta nueva. Si la carpeta existe, se rechaza salvo con `--recargar`.
2. Ejecuta el plan de `make_shims.py` y copia cada backend que nombra como `falta en la carpeta:`, hasta que no falte ninguno o tras 10 vueltas.
3. Crea la base de datos si no existe. Por cada backend de la carpeta, genera el DDL con `erd_to_ddl.py --schema <esquema>`, borra y crea solo ese esquema en la base de la aplicación y carga los datos con `load_legacy.py`, con `PGENSAYO_DSN` apuntando a esa base.
4. Convierte la carpeta con `make_shims.py --apply`, con la misma cadena: los vínculos llevan `DATABASE=a2w_<app>`.
5. Escribe el resumen: `rows:` con el total de filas de Access y de PostgreSQL de cada backend, las líneas `verify:`, las diferencias y `solo lectura: <backend>: <tablas>`.

Reglas:

- Rechaza con código 2 las carpetas UNC, las que quedan dentro de la copia de referencia, una carpeta con un `.laccdb` y un backend con su `.laccdb` en la copia de referencia. Termina también con código 2 si la copia de referencia no tiene un backend que pide el cierre, si falta un `erd.json` o si los esquemas ya existen en la base de la aplicación sin `--recargar`; en esos casos no borra ningún esquema.
- Con `--recargar` se niega a borrar esquemas mientras haya otra sesión de cliente conectada a la base de la aplicación (`pg_stat_activity.datname`); las sesiones de otras aplicaciones, en sus bases, no cuentan. Access mantiene abierta su conexión ODBC un rato después de cerrar la base, así que hay que cerrar los fronts de la aplicación antes de recargar.
- La conexión de PostgreSQL sale de `PGENSAYO_DSN`. Si no está definida, se construye a partir del fichero de contraseña que crea `ensayo.sh up`, sin mostrarla: `host=127.0.0.1`, puerto `PGENSAYO_PORT` del fichero (o 25432), usuario `a2w_ensayo` y la contraseña `PGENSAYO_PASSWORD`. El fichero es `PGENSAYO_SECRET_FILE`, o `%USERPROFILE%\.a2w\pgensayo.env` por defecto. Si falta el fichero o la clave, el script sale con código 2 y un mensaje que nombra la variable, el fichero y la clave, nunca su valor (#1942). Así quien gestiona el ensayo lanza las recargas sin construir la cadena a mano.
- Las contraseñas solo se leen de `PGENSAYO_DSN`, de ese fichero y de `DYSFLOW_BACKEND_PASSWORD`. El resumen enmascara `PWD=` y, si la contraseña de PostgreSQL o la del `.accdb` aparece en la salida de algún paso, lo da como problema (`secret: <paso>`) sin escribirla.
- Termina con código 1 si falla un paso, hay alguna diferencia de recuento o aparece una contraseña en la salida.

## Refrescar la copia de referencia

`refrescar_referencia.py` repite, con garantías, la preparación de la copia de referencia (#1961): archiva lo que sustituye, copia los backends elegidos desde `C:\00repos\datos`, reapunta a la referencia los vínculos que apuntaban al origen, calcula el SHA-256 después del reapuntado, escribe el manifiesto y extrae el ERD con la diferencia de esquema. Sin `--aplicar` es un simulacro: no escribe nada y muestra, por backend, la fecha y el tamaño del origen frente a los de la referencia.

```powershell
$env:ACCDB_PASSWORD = '<contraseña>'   # sin escribirla en ningún fichero
python scripts/pg-ensayo/refrescar_referencia.py --backends Expedientes_datos HPST
python scripts/pg-ensayo/refrescar_referencia.py --backends Expedientes_datos HPST --aplicar --erd-dir <erd nuevo> --erd-anterior <erd anterior>
```

| Opción | Valor por defecto | Efecto |
| --- | --- | --- |
| `--origen` | `C:\00repos\datos` | Carpeta de la que se copia. |
| `--referencia` | `C:\00repos\access2web-datos` | Copia de referencia; lo sustituido pasa a `<referencia>-archivo\<AAAAMMDD-HHMMSS>\`. |
| `--backends` | obligatoria | Nombres sin `.accdb`. |
| `--erd-dir` | obligatoria con `--aplicar` | Carpeta nueva con un `<Backend>\erd.json` por backend. |
| `--erd-anterior` | — | Carpeta con los `erd.json` anteriores; publica tablas y campos añadidos o quitados y cambios de `type`, `required` o `attributes`. |
| `--password-env` | `ACCDB_PASSWORD` | Variable de entorno con la contraseña de los backends. |
| `--manifiesto` | `<referencia>\manifiesto-referencia.json` | Se fusiona con el existente: los backends no refrescados conservan su entrada. |
| `--aplicar` | — | Ejecuta el refresco. |

Rechaza con código 2, sin tocar nada, un origen o una referencia UNC, un origen igual a la referencia o dentro de ella, un `.laccdb` en alguna de las dos carpetas para un backend elegido, un backend que falta en el origen, un backend que el manifiesto tiene en `retirados` (#1987) y, con `--aplicar`, una contraseña vacía. Termina con código 1 si un vínculo falla en `RefreshLink` o la extracción del ERD falla. Un vínculo a otra carpeta (una copia de producción enlaza con `\\datoste`) se reapunta a la copia de su backend en la referencia; si la referencia no la tiene o `RefreshLink` falla, ese backend no se sustituye: la referencia conserva su copia anterior y el error nombra la tabla y el destino (#1987). Los vínculos que ya apuntan a la referencia y los ODBC no se tocan. La contraseña no se imprime nunca.

## Cola común con su esquema final (#1972)

`cola_final.py` da a `correos_legacy.tbcorreosenviados`, en la base de una aplicación, el esquema final de #1741, para que la aplicación certifique también sus altas de correo contra la cola tal como quedará. Sin `--aplicar` es un simulacro: muestra los grupos de `idcorreo` repetidos y la renumeración prevista, si ya existen la clave primaria y la identidad, y los vínculos de la carpeta que apuntan a la tabla.

```powershell
python scripts/pg-ensayo/cola_final.py a2w_<app> --carpeta C:\00repos\datos\<APP>-pg
python scripts/pg-ensayo/cola_final.py a2w_<app> --carpeta C:\00repos\datos\<APP>-pg --aplicar
```

Cuándo ejecutarlo: después de cada `ensayo_app.py --recargar`, que vuelve a cargar la cola con su esquema de producción, y antes de las pruebas de correo de D1.

Qué cambia, en una sola transacción de esa base:

1. Renumera los `idcorreo` repetidos: conserva la fila con menor `fechagrabacion` (o, sin esa columna, la primera por `ctid`) y da a las demás números por encima del máximo. Imprime `renumbered: <antiguo> -> <nuevo>`.
2. Añade la clave primaria en `idcorreo` si no existe.
3. Convierte `idcorreo` en `GENERATED BY DEFAULT AS IDENTITY`, con la secuencia en máximo + 1.
4. Con DAO, ejecuta `RefreshLink` sobre cada vínculo ODBC de los `.accdb` de la carpeta que apunta a esa tabla, para que ACE vea la clave.
5. Comprueba que la clave existe, que no hay duplicados, que `idcorreo` es identidad y que cada vínculo es actualizable. Imprime `ok`, o los problemas con código 1.

Es idempotente: una segunda ejecución con `--aplicar` no cambia nada e imprime `already final`.

Solo es del ensayo. Rechaza con código 2, sin cambiar nada, `a2w_ensayo` y cualquier base que no case con `a2w_[a-z0-9_]+`, las carpetas UNC o dentro de `C:\00repos\access2web-datos`, una carpeta con un `.laccdb`, una base sin la tabla y una base con otras sesiones de cliente conectadas (cierre antes los fronts). La contraseña de PostgreSQL sale de `PGENSAYO_DSN` o de `pgensayo.env`, como en `ensayo_app.py`, y la de los backends de `DYSFLOW_BACKEND_PASSWORD` (`--password-env`); no se imprimen nunca.

La mitad Access de D1 sigue contra la copia de producción, que conserva el esquema de producción de la cola; #1741 se aplicará allí cuando todos los fronts sean tolerantes.

## Pendiente

El arnés y los e2e de No Conformidades contra los backends-cascarón llegan en la tarea T6 de `odd/tasks/1854-pg-ensayo-legacy.md`.
