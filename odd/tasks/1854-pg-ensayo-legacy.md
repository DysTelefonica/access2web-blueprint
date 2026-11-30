# Ensayo local de PostgreSQL con tablas de forma legacy (#1854)

PostgreSQL en Docker en este equipo, con las tablas de cada backend en `<backend>_legacy` (D92, D93), para pasar el arnés y los e2e de cada front Access contra el backend definitivo. Es la certificación del saneamiento de cada aplicación. Piloto: No Conformidades.

## Specs

- **S1** «hazlo, no podemos tener sorpresas cuando usemos un postgress comno backend. Tambien sería intersante que montaras en este equipo en docker un possgress con las tablas emulando que ya está trabajando con el backend real para hacer las pruebas e2e reales de las consultas para que luego no haya tantos riesgos. Esto para todas las aplicaciones tal como las vayamos saneando»
- **S2** «la certificación de que cada saneamiento de cada aplicativo haya ido bien es pasar esta prueba con el backend "real"»
- **S3** «pero instalalo en el docker de mi equipo» · «VM de windows no , un contenedor de docker» · «ve a wsl y genera el contenedor»
- **S4** Decisiones del propietario (2026-11-30): piloto No Conformidades; los datos salen de la copia de referencia (`C:\00repos\access2web-datos`, copiada a temporal y abierta en solo lectura); el contenedor y su volumen no llevan `apap.protect=true` porque se reconstruyen desde las copias.
- **S6** «hazte una matriz por aplicación de las cosas que cumple para cumplir la fase 0 y que se pueda montar los actuales legacy con un backend de postgress.» · «y todo con evidencias»
- **S5** «si quieres instalar el controlador pidemelo otra vez que lo he rechazado antes»: el driver psqlODBC del puesto se pide al propietario antes de instalarlo o desinstalarlo.

## Tasks

| ID | Tarea | Specs | Ruta | Commit |
|---|---|---|---|---|
| T1 | Contenedor PostgreSQL desde WSL: prefijo `a2w-pgensayo-`, volumen con nombre, `127.0.0.1`, contraseña fuera del repo, intercalación sin mayúsculas | S1, S3, S4 | inline | — |
| T2 | `erd.json` de los backends que alcanza No Conformidades, desde la copia de referencia | S1, S4 | inline | — |
| T3 | Generador de DDL `erd.json` → `<backend>_legacy` con el mapeo de tipos versionado y tests | S1 | worker | — |
| T4 | Cargador de datos con recuento de filas contra la copia | S1, S4 | worker | — |
| T5 | Revinculado ODBC sin DSN de la copia aislada de No Conformidades al PostgreSQL | S1, S3, S5 | inline | — |
| T6 | Arnés y e2e de No Conformidades contra el PostgreSQL: certificación | S2 | inline | — |
| T7 | D-<n> del mapeo de tipos y de la intercalación con lo medido | S1 | inline | — |
| T8 | Matriz por aplicación, con evidencias, de lo que cumple de la fase 0 y de lo que falta para montar su legacy sobre PostgreSQL | S6 | explorer + inline | — |

## Log

- **L1** (2026-11-30, propietario) «hazlo, no podemos tener sorpresas cuando usemos un postgress comno backend. Tambien sería intersante que montaras en este equipo en docker un possgress con las tablas emulando que ya está trabajando con el backend real para hacer las pruebas e2e reales de las consultas para que luego no haya tantos riesgos. Esto para todas las aplicaciones tal como las vayamos saneando»
- **L2** (2026-11-30, propietario) «la certificación de que cada saneamiento de cada aplicativo haya ido bien es pasar esta prueba con el backend "real"»
- **L3** (2026-11-30) psqlODBC 18.00.0006 x64 se instaló con winget en el puesto Windows. El propietario pidió «no en mi windows»; la desinstalación pidió elevación y el propietario la rechazó: el driver sigue instalado. Access carga el driver ODBC en su propio proceso, así que el driver tiene que estar donde corre Access.
- **L4** (2026-11-30, propietario) «VM de windows no , un contenedor de docker» · «ve a wsl y genera el contenedor».
- **L5** (2026-11-30) T1, evidencia: `ensayo.sh up` desde WSL deja `a2w-pgensayo-postgres` en `healthy`. Desde Windows, por psqlODBC x64 sin DSN: `a2w_ensayo @ PostgreSQL 16.6 (Debian 16.6-1.pgdg120+1) … | ci: true` (`'Hola' = 'HOLA' COLLATE ci`). Con el puerto publicado por docker-proxy en `127.0.0.1:25432`, Windows no conectaba por `networkingMode=mirrored`, aunque sí llegaba a sockets normales de WSL (prueba con `http.server`). Por eso se usa `network_mode: host` con `listen_addresses=127.0.0.1`.
- **L6** (2026-11-30, propietario) «hazte una matriz por aplicación de las cosas que cumple para cumplir la fase 0 y que se pueda montar los actuales legacy con un backend de postgress.» · «y todo con evidencias»
