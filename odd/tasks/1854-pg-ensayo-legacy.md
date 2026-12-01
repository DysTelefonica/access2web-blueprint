# Ensayo local de PostgreSQL con tablas de forma legacy (#1854)

PostgreSQL en Docker en este equipo, con las tablas de cada backend en `<backend>_legacy` (D92, D93), para pasar el arnés y los e2e de cada front Access contra el backend definitivo. Es la certificación del saneamiento de cada aplicación. Piloto: No Conformidades.

## Specs

- **S1** «hazlo, no podemos tener sorpresas cuando usemos un postgress comno backend. Tambien sería intersante que montaras en este equipo en docker un possgress con las tablas emulando que ya está trabajando con el backend real para hacer las pruebas e2e reales de las consultas para que luego no haya tantos riesgos. Esto para todas las aplicaciones tal como las vayamos saneando»
- **S2** «la certificación de que cada saneamiento de cada aplicativo haya ido bien es pasar esta prueba con el backend "real"»
- **S3** «pero instalalo en el docker de mi equipo» · «VM de windows no , un contenedor de docker» · «ve a wsl y genera el contenedor»
- **S4** Decisiones del propietario (2026-11-30): piloto No Conformidades; los datos salen de la copia de referencia (`C:\00repos\access2web-datos`, copiada a temporal y abierta en solo lectura); el contenedor y su volumen no llevan `apap.protect=true` porque se reconstruyen desde las copias.
- **S6** «hazte una matriz por aplicación de las cosas que cumple para cumplir la fase 0 y que se pueda montar los actuales legacy con un backend de postgress.» · «y todo con evidencias»
- **S7** «cosas que vayan saliendo en las pruebas reales contra el backend al pasar la batería con el backend real , se van incorporando a la matriz de cumplimiento y si tenemos que dar otra vuelta a las aplicaciones por que se ha aprendido algo se hace»
- **S8** Entorno de destino, confirmado por el propietario («ese es el mapa»): los legacy y la Lanzadera en un Windows Server publicado en Citrix, ejecutándose en local; PostgreSQL dockerizado en una máquina Linux. La fase 0 termina cuando todos los legacy están preparados para ese entorno. Después se prueba el legacy completo contra un PostgreSQL de pruebas, se cargan los datos reales y se cierra el acceso actual. Las aplicaciones web se construyen una a una en la máquina Linux, sobre el mismo PostgreSQL (con otro idéntico de pruebas durante el desarrollo), y cada una sustituye a su legacy tras la UAT. Lo que se construye aquí tiene que servir igual en esa máquina Linux.
- **S5** «si quieres instalar el controlador pidemelo otra vez que lo he rechazado antes»: el driver psqlODBC del puesto se pide al propietario antes de instalarlo o desinstalarlo.

## Tasks

| ID | Tarea | Specs | Ruta | Commit |
|---|---|---|---|---|
| T1 | Contenedor PostgreSQL desde WSL: prefijo `a2w-pgensayo-`, volumen con nombre, `127.0.0.1`, contraseña fuera del repo, intercalación sin mayúsculas | S1, S3, S4 | inline | `8038904` (#1855) |
| T2 | `erd.json` de los backends que alcanza No Conformidades, desde la copia de referencia | S1, S4 | inline | sin commit (artefacto temporal, L11) |
| T3 | Generador de DDL `erd.json` → `<backend>_legacy` con el mapeo de tipos versionado y tests | S1 | worker | `6b0cf63` (#1859, núcleo); índices y claves externas en esta PR |
| T4 | Cargador de datos con recuento de filas contra la copia | S1, S4 | worker | — |
| T5 | Revinculado ODBC sin DSN de la copia aislada de No Conformidades al PostgreSQL | S1, S3, S5 | inline | — |
| T6 | Arnés y e2e de No Conformidades contra el PostgreSQL: certificación | S2 | inline | — |
| T7 | D-<n> del mapeo de tipos y de la intercalación con lo medido | S1 | inline | — |
| T9 | Scripts de medición del entorno Citrix (C1 rutas de red, C3 Access Runtime de 64 bits, C4 varios usuarios a la vez, C5 ficheros externos) | S6, S8 | worker | — |
| T10 | Generador de issues por aplicación desde las mediciones, con las formas tolerantes a los dos backends (`SqlFechaIso` de AGEDYS_ECO#47, `ALIKE`) | S1, S7 | worker | — |
| T8 | Matriz por aplicación, con evidencias, de lo que cumple de la fase 0 y de lo que falta para montar su legacy sobre PostgreSQL | S6 | explorer + inline | — |
| T11 | Vista de dirección del saneamiento por aplicación en el informe semanal: las 15 aplicaciones de la flota y Automatización, cuatro bloques (fase 0, PostgreSQL, Citrix, certificación) y «lista para la cola de correo», con la evidencia enlazada; datos en un JSON versionado hasta que T8 los genere (diseño `design/saneamiento-por-aplicacion/01-tabla-direccion.html`) | S6 | worker | — |

## Log

- **L1** (2026-11-30, propietario) «hazlo, no podemos tener sorpresas cuando usemos un postgress comno backend. Tambien sería intersante que montaras en este equipo en docker un possgress con las tablas emulando que ya está trabajando con el backend real para hacer las pruebas e2e reales de las consultas para que luego no haya tantos riesgos. Esto para todas las aplicaciones tal como las vayamos saneando»
- **L2** (2026-11-30, propietario) «la certificación de que cada saneamiento de cada aplicativo haya ido bien es pasar esta prueba con el backend "real"»
- **L3** (2026-11-30) psqlODBC 18.00.0006 x64 se instaló con winget en el puesto Windows. El propietario pidió «no en mi windows»; la desinstalación pidió elevación y el propietario la rechazó: el driver sigue instalado. Access carga el driver ODBC en su propio proceso, así que el driver tiene que estar donde corre Access.
- **L4** (2026-11-30, propietario) «VM de windows no , un contenedor de docker» · «ve a wsl y genera el contenedor».
- **L5** (2026-11-30) T1, evidencia: `ensayo.sh up` desde WSL deja `a2w-pgensayo-postgres` en `healthy`. Desde Windows, por psqlODBC x64 sin DSN: `a2w_ensayo @ PostgreSQL 16.6 (Debian 16.6-1.pgdg120+1) … | ci: true` (`'Hola' = 'HOLA' COLLATE ci`). Con el puerto publicado por docker-proxy en `127.0.0.1:25432`, Windows no conectaba por `networkingMode=mirrored`, aunque sí llegaba a sockets normales de WSL (prueba con `http.server`). Por eso se usa `network_mode: host` con `listen_addresses=127.0.0.1`.
- **L7** (2026-11-30, propietario) «ese es el mapa»: entorno de destino y orden del corte, recogidos en S8.
- **L8** (2026-11-30) Lista de 22 comprobaciones por aplicación (A1-A3, B1-B12, C1-C6, D1), propuesta al propietario; la sostiene la matriz #1856. Regla de los arreglos: tienen que funcionar con los dos backends durante la transición (`ALIKE '%x%'`, no `LIKE '%x%'`; fechas con `SqlFechaIso`).
- **L8b** Las 22 comprobaciones, con su nombre:
  - **A1** ficha de fase 0 de front y backend; **A2** cada accionable del catálogo tiene su issue; **A3** issues de saneamiento cerradas.
  - **B1** testeable, con arnés y carpeta aislada; **B2** un solo abridor de base, conmutable de `.accdb` a ODBC por configuración; **B3** sin credenciales literales; **B4** sin `Max + 1` (`AltaConID`); **B5** sin fechas con `#` ni `Date()`/`Now()` en el SQL (D94); **B6** sin `LIKE` con `*`/`?` (`ALIKE`); **B7** funciones de Access en el SQL revisadas y valores parametrizados; **B8** `dbSeeChanges` donde se edita, si psqlODBC lo exige; **B9** toda tabla que se edita tiene clave primaria; **B10** comparación sin mayúsculas decidida y probada; **B11** sin tablas huérfanas; **B12** `IDCorreo` sin calcular.
  - **C1** ninguna ruta de red en el código; **C2** ningún vínculo a ficheros de red; **C3** funciona con Access Runtime de 64 bits; **C4** seguro con varios usuarios a la vez en Citrix; **C5** ficheros externos en rutas configurables; **C6** la Lanzadera la abre en el servidor de aplicaciones con el usuario de la sesión, sin ruta escrita de `Lanzadera_Datos`.
  - **D1** certificación: arnés y e2e en verde contra el PostgreSQL del ensayo.
- **L11** (2026-11-30) T2: `extract-erd.ps1` sobre la copia de referencia (`C:\00repos\access2web-datos`) de NoConformidades_Datos (36 tablas locales, 11 vinculadas), Expedientes_datos (47/23), Gestion_Riesgos_Datos (64/14), Lanzadera_Datos (35/1) y Correos_datos (1/0). Los `erd.json` quedan en un temporal y no se versionan, porque contienen el esquema completo de producción. Se regeneran con `extract-erd.ps1`.
- **L12** (2026-11-30) T3, hallazgo medido en el contenedor: con la intercalación no determinista `ci`, PostgreSQL 16 rechaza el `LIKE` (`ERROR: nondeterministic collations are not supported for LIKE`). El generador pasa a no aplicar intercalación por defecto, y la decisión queda para T7. El DDL de los cinco backends se aplica dos veces sin error en esquemas desechables (36, 47, 64, 35 y 1 tablas).
- **L9** (2026-11-30, propietario) «las fechas preparadas como está haciendo AGEDYS_ECO protegiendo las fechas». Se adopta `SqlFechaIso` (`#yyyy-mm-dd#`) de AGEDYS_ECO#47; queda en el comentario de No_conformidades#218.
- **L10** (2026-11-30, propietario) «cosas que vayan saliendo en las pruebas reales contra el backend al pasar la batería con el backend real , se van incorporando a la matriz de cumplimiento y si tenemos que dar otra vuelta a las aplicaciones por que se ha aprendido algo se hace» (S7).
- **L6** (2026-11-30, propietario) «hazte una matriz por aplicación de las cosas que cumple para cumplir la fase 0 y que se pueda montar los actuales legacy con un backend de postgress.» · «y todo con evidencias»
- **L13** (2026-12-01, propietario) «Las 15 de la flota, ya que aunque no se vayan a migrar las 15 tienen que tener todas el backend común en citrix» · «vamos con la versión minima para este miercoles». Elegidos cuatro bloques más «lista para la cola de correo» y Automatización en una fila aparte. Handoff del diseño `design/saneamiento-por-aplicacion/01-tabla-direccion.html` (artboard elegido) a T11: se implementa como sección del informe semanal (`scripts/weekly_report.py`), con los estilos de `docs/uat/assets/style-base.css` y los datos en `docs/07-migracion/seguimiento/saneamiento-por-aplicacion.json`, rellenados a mano con evidencia; solo cuenta lo que tiene evidencia y lo no medido sale «sin medir». AGEDO queda fuera de la flota por decisión posterior del mismo día («AGEDO no va a formar parte del elenco»): la vista cubre catorce aplicaciones más Automatización; SICA figura sin certificar porque no tiene entorno de pruebas ni backend controlado.
