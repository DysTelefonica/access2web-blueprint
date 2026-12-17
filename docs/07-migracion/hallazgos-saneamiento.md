# Hallazgos del saneamiento para PostgreSQL

> **Épica:** [#1545](https://github.com/DysTelefonica/access2web-blueprint/issues/1545) · **Ensayo:** [#1854](https://github.com/DysTelefonica/access2web-blueprint/issues/1854) · **Matriz:** [#1856](https://github.com/DysTelefonica/access2web-blueprint/issues/1856) · **Estado:** documento vivo, desde 2026-12-01

Registro de los hallazgos del saneamiento de la [épica de coexistencia](epica-coexistencia-postgresql.md) que afectan a toda la flota legacy, o a más de una aplicación. Salen sobre todo de las pruebas contra el PostgreSQL del ensayo local (#1854), en el que cada front Access pasa su arnés y sus e2e contra tablas de forma legacy (`<backend>_legacy`, D92 y D93) vinculadas por ODBC.

## Cómo se mantiene este registro

- **Quién lo actualiza.** La IA de cada aplicación aporta sus hallazgos en su informe de certificación, una issue «Certificación contra el PostgreSQL del ensayo (D1)» en el repositorio de la aplicación, con el formato de [No_conformidades#223](https://github.com/DysTelefonica/No_conformidades/issues/223). La sesión de access2web-blueprint los consolida aquí.
- **Sin evidencia no entra.** Cada entrada enlaza la issue, la PR o el comentario donde consta la medición. Una hipótesis se escribe como hipótesis y con su estado.
- **De hallazgo a regla.** Un hallazgo que cambia lo que se exige a las aplicaciones se lleva a la matriz por aplicación ([#1856](https://github.com/DysTelefonica/access2web-blueprint/issues/1856)) como criterio de una de sus 22 comprobaciones, y a la skill maestra `access-saneamiento-postgresql` de team-skills. Un criterio nuevo deja esa comprobación `por-revisar` en las aplicaciones ya certificadas. Si el hallazgo es un patrón de VBA medible, se añade a `scripts/dysflow-erd/risk-patterns.py` y a los [patrones de riesgo del VBA](fase-0/patrones-riesgo.md).
- **Una entrada no se borra.** Si se resuelve, cambia su estado; si resulta equivocada, se marca y se dice por qué.

Campos de cada entrada: Id, fecha, origen, qué pasa, a quién afecta, regla o remedio, check de la matriz, estado (resuelto en herramienta, decidido, en curso o abierto) y evidencia. Los checks son los de la lista de 22 comprobaciones (A1-A3, B1-B12, C1-C6, D1) de la tarea `odd/tasks/1854-pg-ensayo-legacy.md`.

## Versiones de los criterios y recertificación

Decisión del propietario (2026-12-01): «todo lo que vamos aprendiendo nos sirve para recertificar lo que esté certificado si esa prueba no ha pasado, igual que si se descubre algo nuevo».

- **Los criterios de certificación están versionados.** La versión 1 recoge los hallazgos H1 a H18, a 2026-12-01. La versión 2 (2026-12-01) añade H19 y la actualización de H10. La versión 3 (2026-12-01) añade H20. La versión 4 (2026-12-02) añade H21. La versión 5 (2026-12-04) añade H22 y H24 a H32, y amplía H20 con la longitud que añade el nombre de la base ([#1936](https://github.com/DysTelefonica/access2web-blueprint/issues/1936)). La versión 6 (2026-12-10) añade H33. Las concreciones del 2026-12-10 de H4, H8, H9, H25, H27 y H28 y las del 2026-12-11 de H22 y H29 no abren versión. Cada hallazgo nuevo que añade o cambia una comprobación abre la versión siguiente, con su fecha.
- **Cada hallazgo declara si obliga a recertificar**, en uno de estos tres valores:
  - «sí, D1 completa», cuando cambian el esquema, los cascarones o el DDL;
  - «sí, solo el check X», cuando es una verificación que las pasadas anteriores no podían ver;
  - «no».
- **Cada informe de certificación indica la versión de los criterios** con la que se hizo.
- **Una aplicación certificada con una versión anterior** a un hallazgo que obliga a recertificar pasa a «por revisar (Hn)» en la matriz ([#1856](https://github.com/DysTelefonica/access2web-blueprint/issues/1856#issuecomment-7312414119)) y en la tabla de dirección del informe semanal. Se repite solo la comprobación afectada, salvo que el hallazgo diga «D1 completa».
- **Eje aparte: compatibilidad con el servidor de aplicaciones Citrix.** La compatibilidad con Citrix (ADR D96: build del Access Runtime, necesidades de Office, ubicaciones de confianza del Trust Center, contraseña del front y lanzamiento exactamente como la Lanzadera) es un eje de certificación distinto, que se define tras la UAT del ensayo ([#2048](https://github.com/DysTelefonica/access2web-blueprint/issues/2048)). No forma parte de D1 ni de la versión de los criterios.
- **Primer caso:** No Conformidades se certificó con los criterios de la versión 0 ([No_conformidades#223](https://github.com/DysTelefonica/No_conformidades/issues/223)). Queda por revisar por H7 y H8 y repetirá D1 completa cuando se regeneren el esquema y los cascarones (H7).

## Resumen

| Id | Hallazgo | Check | Estado | Recertificar |
|---|---|---|---|---|
| H1 | U+0000 en textos de Access | D1 | resuelto en herramienta | no |
| H2 | `SourceTableName` de más de 64 caracteres | D1 | resuelto en herramienta | no |
| H3 | Cierre transitivo de los vínculos entre backends | D1 | resuelto en herramienta | no |
| H4 | Tablas sin clave primaria, de solo lectura por ODBC | B9 | abierto | no |
| H5 | Datos borrados en páginas libres del cascarón | ninguno | resuelto en herramienta | no |
| H6 | Intercalación no determinista y `LIKE` | B10 | abierto | sí, solo B10, cuando se decida T7 |
| H7 | Columnas del `SET` sin comillas | B10 | decidido | sí, D1 completa |
| H8 | Un arnés en verde puede esconder errores del servidor | D1 | decidido | sí, solo D1 |
| H9 | `Date()±N` en un `SET` dentro de `db.Execute` | B5 | abierto | sí, solo B5 |
| H10 | Texto de unos 600 caracteres en un `UPDATE` | B7 | decidido | sí, solo D1: revisar el log |
| H11 | Error 3059 en sesiones muy largas | D1, C4 | decidido | no |
| H12 | `Like '*'` no equivale a «sin filtro» | B6 | decidido | sí, solo B6 |
| H13 | ACE acepta un valor explícito en un autonumérico | B4, B12 | en curso | no |
| H14 | Literal de fecha en el SQL de VBA | B5 | decidido | no |
| H15 | Plantilla de certificación | D1 | decidido | sí, solo D1, si la certificación no siguió la plantilla |
| H16 | Rendimiento contra el cascarón | D1 | en curso | no |
| H17 | Contraseña de PostgreSQL guardada en cada vínculo | B3 | abierto | no |
| H18 | Herramientas de la flota | B1, B6 | en curso | no |
| H19 | El ensayo compartido mezcla las evidencias de las aplicaciones que escriben en los mismos esquemas | D1 | resuelto en herramienta | no |
| H20 | La cadena de conexión de los vínculos tiene un límite de longitud | D1 | resuelto en herramienta | no |
| H21 | Los campos Sí/No como boolean rechazan los literales enteros de Access | D1 | resuelto en herramienta | sí, D1 completa |
| H22 | Un Sí/No que nace `Empty` falla en el alta contra PostgreSQL | D1 (la issue lo nombra «check H22») | abierto | sí, solo el check H22 |
| H23 | Transacciones DAO anidadas sobre vínculos ODBC | D1 | decidido | sí, solo D1, si el arnés envuelve en una transacción externa las pruebas de código con transacción propia |
| H24 | El texto del usuario en `ALIKE` necesita escape | B6 | abierto | sí, solo el check B6 |
| H25 | El log del servidor no distinguía la base | D1 (H8) | resuelto en herramienta | sí, solo la lectura de H8 |
| H26 | SQL guardado en datos que la interfaz ejecuta | consultas guardadas | abierto | sí, solo el check de consultas guardadas |
| H27 | El identificador del alta y el autonumérico no se detectan por ODBC | B4 | en curso | sí, solo el check B4 |
| H28 | El alta sobre una tabla identity vinculada deja filas huérfanas y da el error 3167 | B4 | en curso | sí, solo el check B4 (ver H28) |
| H29 | El valor por defecto del servidor no se ve por ODBC (error 3314) | B9/altas | decidido | sí, solo el check B9/altas |
| H30 | Funciones que ACE evalúa en local | B7 | decidido | sí, solo el check B7 |
| H31 | PostgreSQL distingue mayúsculas en `ALIKE`, en la unicidad y en la igualdad de texto | B6, B10 | decidido, con regla provisional hasta T7 | sí, solo B6 y solo B10 |
| H32 | Un Sí/No llega a Null en un `LEFT JOIN` sin pareja | B10/tipos | decidido | sí, solo el check B10/tipos |
| H33 | El error 3155 es el fallo genérico de INSERT por ODBC | B4/errores | decidido | sí, solo esa comprobación |
| H34 | Pasar a un solo `getdb()` exige que el backend de producción vincule todas las tablas que el código lee | despliegue | decidido | no |

## Hallazgos

### H1. U+0000 en textos de Access

- **Fecha:** 2026-12-01.
- **Origen:** carga de Lanzadera_Datos en el ensayo, [#1878](https://github.com/DysTelefonica/access2web-blueprint/pull/1878).
- **Qué pasa:** un texto o memo de Access puede contener U+0000 y PostgreSQL no lo admite en `text`: la carga del backend entero fallaba y se deshacía. Hay 5 valores en Lanzadera_Datos (3 en `TbAplicacionesAperturas.VersionAplicacion` y 2 en `TbAplicacionesEdicionesCambios.DescripcionCambio`) y 3 en `AGEDYS_DATOS.TbLog.Accion`.
- **A quién afecta:** toda la flota; cualquier backend puede tenerlos.
- **Regla o remedio:** `scripts/pg-ensayo/load_legacy.py` quita U+0000, lo declara campo a campo (`NUL eliminados: <tabla>.<campo> = <n> valores`) y compara después hasta 20 filas por campo. Con `--strict-nul` no carga y nombra cada campo. La carga del corte real necesita la misma regla.
- **Check de la matriz:** D1.
- **Estado:** resuelto en herramienta.
- **Obliga a recertificar:** no.
- **Evidencia:** [#1878](https://github.com/DysTelefonica/access2web-blueprint/pull/1878); [comentario en #1854](https://github.com/DysTelefonica/access2web-blueprint/issues/1854#issuecomment-7306628864); `scripts/pg-ensayo/README.md`.

### H2. `SourceTableName` de más de 64 caracteres

- **Fecha:** 2026-12-01.
- **Origen:** conversión de los backends de No Conformidades, [#1882](https://github.com/DysTelefonica/access2web-blueprint/pull/1882).
- **Qué pasa:** DAO rechaza un `SourceTableName` de más de 64 caracteres (error 3001). `gestion_riesgos_legacy.TbValoresPosiblesPlazoCalidadCosteVulnerabilidad` tiene 71, y la conversión dejaba el backend a medias.
- **A quién afecta:** toda aplicación que vincule Gestion_Riesgos_Datos, y cualquier tabla con un nombre cualificado largo.
- **Regla o remedio:** el vínculo usa solo el nombre de la tabla y el esquema va en el `search_path` de la cadena de conexión, la misma en toda la carpeta. La conversión de cada backend es atómica: si algo falla, el fichero queda idéntico.
- **Check de la matriz:** D1.
- **Estado:** resuelto en herramienta.
- **Obliga a recertificar:** no.
- **Evidencia:** [#1882](https://github.com/DysTelefonica/access2web-blueprint/pull/1882).

### H3. Cierre transitivo de los vínculos entre backends

- **Fecha:** 2026-12-01.
- **Origen:** carpeta de cascarones de No Conformidades, [#1879](https://github.com/DysTelefonica/access2web-blueprint/pull/1879).
- **Qué pasa:** No Conformidades abre 5 backends, pero su carpeta de cascarones necesita 11, porque Expedientes, Gestión de Riesgos, AGEDYS_DATOS y HPST vinculan otros. AGEDYS ECO abre 4 y también necesita 11.
- **A quién afecta:** toda la flota.
- **Regla o remedio:** la carpeta de una aplicación contiene el cierre de sus vínculos. `scripts/pg-ensayo/make_shims.py` en modo plan nombra cada backend que falta y quién lo necesita, y sale con 1.
- **Check de la matriz:** D1.
- **Estado:** resuelto en herramienta.
- **Obliga a recertificar:** no.
- **Evidencia:** [#1879](https://github.com/DysTelefonica/access2web-blueprint/pull/1879); [comentario en #1854](https://github.com/DysTelefonica/access2web-blueprint/issues/1854#issuecomment-7306628864); [comentario en AGEDYS_ECO#22](https://github.com/DysTelefonica/AGEDYS_ECO/issues/22#issuecomment-7311064044).

### H4. Tablas sin clave primaria, de solo lectura por ODBC

- **Fecha:** 2026-12-01.
- **Origen:** cascarones de No Conformidades y de AGEDYS ECO.
- **Qué pasa:** una tabla sin clave primaria vinculada por ODBC es de solo lectura: cualquier alta, modificación o borrado falla. En el backend de No Conformidades son `TbCorreosEnviados` y `TbNoConformidadesIngresoPorLotesDetalle`; en `AGEDYS_DATOS`, 10 tablas, y en `AGEDO20_Datos`, 6.
- **A quién afecta:** toda la flota. `TbCorreosEnviados` afecta a toda aplicación que envía correo.
- **Regla o remedio:** toda tabla que se edita necesita clave primaria antes de su certificación. [#1741](https://github.com/DysTelefonica/access2web-blueprint/issues/1741) (clave primaria e `IDCorreo` autonumérico en `TbCorreosEnviados`) es requisito previo de la certificación D1 de cualquier aplicación que envíe correo.
- **Check de la matriz:** B9.
- **Estado:** abierto.
- **Obliga a recertificar:** no; las certificaciones ya listan las tablas sin clave.
- **Evidencia:** [comentario en #1854](https://github.com/DysTelefonica/access2web-blueprint/issues/1854#issuecomment-7306628864); [comentario en AGEDYS_ECO#22](https://github.com/DysTelefonica/AGEDYS_ECO/issues/22#issuecomment-7311064044); [comentario en #1741](https://github.com/DysTelefonica/access2web-blueprint/issues/1741#issuecomment-7309168032).
- **Concreción (2026-12-10, no es un criterio nuevo ni obliga a recertificar):** una tabla sin clave primaria es de solo lectura por ODBC y falla con el error 3027, también cuando solo se usa como tabla de trabajo; es el caso de `tbauxproyectosriesgos` en Gestión de Riesgos (check B9). Una tabla de trabajo se crea en el front, local a cada usuario, no en el backend. Evidencia: Gestión de Riesgos, 2026-12-10.

### H5. Datos borrados en páginas libres del cascarón

- **Fecha:** 2026-12-01.
- **Origen:** conversión de Correos_datos, [#1880](https://github.com/DysTelefonica/access2web-blueprint/pull/1880).
- **Qué pasa:** al sustituir las tablas por vínculos, el `.accdb` conserva en páginas libres los datos borrados hasta que se compacta. `Correos_datos` seguía ocupando 417 MB, con datos personales; compactado, ocupa 0,47 MB.
- **A quién afecta:** toda la flota, y cualquier `.accdb` del que se borren datos personales.
- **Regla o remedio:** `make_shims.py --apply` compacta cada backend convertido y verificado. Un cascarón sin compactar se trata como una copia de los datos.
- **Check de la matriz:** ninguno; es un requisito de la herramienta.
- **Estado:** resuelto en herramienta.
- **Obliga a recertificar:** no.
- **Evidencia:** [#1880](https://github.com/DysTelefonica/access2web-blueprint/pull/1880); [comentario en #1854](https://github.com/DysTelefonica/access2web-blueprint/issues/1854#issuecomment-7306628864) (417 603 584 → 466 944 bytes).

### H6. Intercalación no determinista y `LIKE`

- **Fecha:** 2026-11-30.
- **Origen:** DDL del ensayo (#1854, T3).
- **Qué pasa:** con una intercalación no determinista, PostgreSQL 16 rechaza el `LIKE` (`ERROR: nondeterministic collations are not supported for LIKE`).
- **A quién afecta:** toda la flota.
- **Regla o remedio:** el generador de DDL no aplica intercalación por defecto (`--collation none`). Cómo se compara sin distinguir mayúsculas queda por decidir en la D-n del mapeo de tipos y de la intercalación (T7 de #1854).
- **Check de la matriz:** B10.
- **Estado:** abierto.
- **Obliga a recertificar:** sí, solo B10, cuando se decida T7.
- **Evidencia:** `odd/tasks/1854-pg-ensayo-legacy.md`, entrada L12 del log.

### H7. Columnas del `SET` sin comillas

- **Fecha:** 2026-12-01.
- **Origen:** certificación D1 de No Conformidades, [No_conformidades#223](https://github.com/DysTelefonica/No_conformidades/issues/223); [#1884](https://github.com/DysTelefonica/access2web-blueprint/issues/1884).
- **Qué pasa:** ACE envía las columnas del `SET` de los `UPDATE` sin comillas, también con las mayúsculas exactas. PostgreSQL las pasa a minúsculas y no encuentra columnas como `"Estado"`: unos 120 errores en el log del arnés. El VBA no lo puede evitar.
- **A quién afecta:** toda la flota, y el PostgreSQL del corte real.
- **Regla o remedio:** decisión del propietario (opción A): el DDL `<dueño>_legacy` crea tablas y columnas en minúsculas en toda la flota, también en el corte real. Las herramientas fallan si dos nombres de un backend solo se distinguen por mayúsculas. Riesgo a medir: las cabeceras de las hojas de datos y de las exportaciones a Excel pueden salir en minúsculas; si cambian, se corrigen con alias.
- **Check de la matriz:** B10.
- **Estado:** decidido; la implementación está en curso.
- **Obliga a recertificar:** sí, D1 completa (cambia el esquema y los cascarones).
- **Evidencia:** [#1884](https://github.com/DysTelefonica/access2web-blueprint/issues/1884) y su [comentario con la decisión](https://github.com/DysTelefonica/access2web-blueprint/issues/1884#issuecomment-7312159200); [respuesta en No_conformidades#223](https://github.com/DysTelefonica/No_conformidades/issues/223#issuecomment-7312182268).

### H8. Un arnés en verde puede esconder errores del servidor

- **Fecha:** 2026-12-01.
- **Origen:** certificación D1 de No Conformidades, [No_conformidades#223](https://github.com/DysTelefonica/No_conformidades/issues/223).
- **Qué pasa:** cuando el servidor rechaza una sentencia, ACE la repite en local y el resultado es correcto, así que los tests pasan aunque el servidor haya dado error.
- **A quién afecta:** toda la flota.
- **Regla o remedio:** la certificación revisa el log de PostgreSQL de la franja del arnés (contenedor `a2w-pgensayo-postgres`) y cuenta los `ERROR:` por plantilla de sentencia, sin contar `SELECT Config, nValue FROM MSysConf`.
- **Check de la matriz:** D1.
- **Estado:** decidido.
- **Obliga a recertificar:** sí, solo D1: revisar el log del servidor de la franja del arnés.
- **Evidencia:** [comentario en No_conformidades#223](https://github.com/DysTelefonica/No_conformidades/issues/223#issuecomment-7311682199); [respuesta](https://github.com/DysTelefonica/No_conformidades/issues/223#issuecomment-7312182268).
- **Concreción (2026-12-10, no es un criterio nuevo ni obliga a recertificar; vale también para H25):** los rojos escondidos. El log del servidor puede mostrar errores que el cliente no ve, porque el test sale en verde: literal de fecha vacío (`SET Fecha= ,`), `NULL` o `''` en columnas Sí/No o en indicadores de texto, y `=True` o `=False`. Además, ACE rehace fila a fila un `UPDATE` que PostgreSQL ha rechazado (Expedientes, lote 04, 2026-12-09 15:06:28Z), lo que es lento y no es atómico. La lectura del log busca estos patrones y no solo las líneas `ERROR`. Blueprint lee el log por `pid`, a partir del identificador de la ejecución, el `pid` del ejecutor y la ventana UTC que envía la aplicación. Evidencia: Expedientes, lote 04 del 2026-12-09, leído por blueprint con esa lectura.

### H9. `Date()±N` en un `SET` dentro de `db.Execute`

- **Fecha:** 2026-12-01.
- **Origen:** certificación D1 de No Conformidades, [No_conformidades#223](https://github.com/DysTelefonica/No_conformidades/issues/223).
- **Qué pasa:** con `SET Col=Date()±N` dentro de `db.Execute`, ACE envía el valor vacío (`Col= ,`) y lo resuelve después en local. En No Conformidades solo aparece en los tests.
- **A quién afecta:** toda aplicación que lo use, en el código de producción o en los tests.
- **Regla o remedio:** se busca en el código de producción de cada aplicación, además de en los tests, y se pasa a la forma de fecha de la D94 (H14).
- **Check de la matriz:** B5.
- **Estado:** abierto.
- **Obliga a recertificar:** sí, solo B5: buscar el patrón en el código de producción.
- **Evidencia:** [comentario en No_conformidades#223](https://github.com/DysTelefonica/No_conformidades/issues/223#issuecomment-7311682199); [respuesta](https://github.com/DysTelefonica/No_conformidades/issues/223#issuecomment-7312182268).
- **Concreción (2026-12-10, no es un criterio nuevo ni obliga a recertificar; check B7):** en el SQL, las fechas van siempre como literal o como `NULL`, nunca como `Date()` o `Now()` ni como literal vacío. Rige también para los fixtures de los tests. Evidencia: la misma lectura de log que en H8.

### H10. Texto de unos 600 caracteres en un `UPDATE`

- **Fecha:** 2026-12-01.
- **Origen:** certificación D1 de No Conformidades, [No_conformidades#223](https://github.com/DysTelefonica/No_conformidades/issues/223).
- **Qué pasa:** un `UPDATE` con un texto de unos 600 caracteres da `unterminated quoted string` en el servidor y ACE lo resuelve en local. En No Conformidades solo aparece en los tests. Mecanismo confirmado en [#1886](https://github.com/DysTelefonica/access2web-blueprint/issues/1886): ACE corta el literal de texto a 255 caracteres y pierde la comilla de cierre. Ninguna opción de psqlODBC lo cambia; se probaron `TextAsLongVarchar`, `MaxVarcharSize`, `MaxLongVarcharSize` y `UseServerSidePrepare`. La resolución local de ACE guarda el texto completo.
- **A quién afecta:** toda aplicación que escriba textos largos por SQL.
- **Regla o remedio:** en el front, el texto largo se escribe con consultas parametrizadas o editando el recordset, no como literal en el SQL.
- **Check de la matriz:** B7.
- **Estado:** decidido.
- **Obliga a recertificar:** sí, solo D1: revisar el log.
- **Evidencia:** [comentario en #1884](https://github.com/DysTelefonica/access2web-blueprint/issues/1884#issuecomment-7312159200); [#1886](https://github.com/DysTelefonica/access2web-blueprint/issues/1886).

### H11. Error 3059 en sesiones muy largas

- **Fecha:** 2026-12-01.
- **Origen:** reserva F1 de la certificación D1 de No Conformidades, [No_conformidades#228](https://github.com/DysTelefonica/No_conformidades/issues/228).
- **Qué pasa:** en sesiones de Access de más de 30 000 consultas contra el cascarón aparece de forma intermitente el error 3059 «Operación cancelada por el usuario». Hubo una sola conexión de Access en todo momento y nada en el log del servidor: el fallo es del lado cliente (ACE o psqlODBC), no del código del front.
- **A quién afecta:** sin verificar fuera de No Conformidades.
- **Regla o remedio:** se acepta como reserva acotada. Una sesión de usuario está muy lejos de 30 000 consultas, y en producción `getdb()` reutiliza la conexión. Se vuelve a mirar en el ensayo en Citrix, con sesiones largas y varios usuarios.
- **Check de la matriz:** D1, C4.
- **Estado:** decidido.
- **Obliga a recertificar:** no.
- **Evidencia:** [No_conformidades#228](https://github.com/DysTelefonica/No_conformidades/issues/228); [resumen en No_conformidades#223](https://github.com/DysTelefonica/No_conformidades/issues/223#issuecomment-7311682199); [respuesta](https://github.com/DysTelefonica/No_conformidades/issues/223#issuecomment-7312182268).

### H12. `Like '*'` no equivale a «sin filtro»

- **Fecha:** 2026-12-01.
- **Origen:** AGEDYS ECO, ciclo 2026-003; [#1875](https://github.com/DysTelefonica/access2web-blueprint/issues/1875).
- **Qué pasa:** en Jet, `Null Like '*'` no es verdadero, así que ese filtro excluye las filas con la columna a nulo. Quitarlo sin más cambia el resultado.
- **A quién afecta:** toda aplicación con `LIKE` y comodines de Access.
- **Regla o remedio:** si va emparejado con `Or col Is Null`, o la columna no admite nulos, se quita la condición; si va solo, sobre una columna que admite nulos, pasa a `Not col Is Null`; nunca `ILIKE '%'`.
- **Check de la matriz:** B6.
- **Estado:** decidido.
- **Obliga a recertificar:** sí, solo B6.
- **Evidencia:** [#1876](https://github.com/DysTelefonica/access2web-blueprint/pull/1876); [comentario en No_conformidades#219](https://github.com/DysTelefonica/No_conformidades/issues/219#issuecomment-7305115333); [patrones de riesgo del VBA](fase-0/patrones-riesgo.md).

### H13. ACE acepta un valor explícito en un autonumérico

- **Fecha:** 2026-12-01.
- **Origen:** AGEDYS ECO, release `2026-004`; [#1741](https://github.com/DysTelefonica/access2web-blueprint/issues/1741), [#1740](https://github.com/DysTelefonica/access2web-blueprint/issues/1740).
- **Qué pasa:** ACE acepta un valor explícito en un campo autonumérico. Un front no tolerante no da error: sigue escribiendo `Max + 1` sin avisar.
- **A quién afecta:** todos los escritores de una tabla compartida; en `TbCorreosEnviados`, los once fronts.
- **Regla o remedio:** una tabla compartida solo se convierte a autonumérico cuando todos sus escritores son tolerantes. La implementación de referencia es `AltaConID` de AGEDYS ECO: si el ID es autonumérico no lo asigna y lo lee después del `Update`; si es `Long`, usa `Max + 1`. La conversión se hace con `access-ids-autonumericos/assets/Convertir-CampoAutonumerico.ps1` de team-skills.
- **Check de la matriz:** B4, B12.
- **Estado:** en curso (un front tolerante en producción de once).
- **Obliga a recertificar:** no; afecta a la conversión del backend, no a la certificación.
- **Evidencia:** [AGEDYS_ECO#66](https://github.com/DysTelefonica/AGEDYS_ECO/pull/66); [release 2026-004](https://github.com/DysTelefonica/AGEDYS_ECO/releases/tag/2026-004); [comentario en #1741](https://github.com/DysTelefonica/access2web-blueprint/issues/1741#issuecomment-7309168032); [comentario en #1740](https://github.com/DysTelefonica/access2web-blueprint/issues/1740#issuecomment-7310826491); [team-skills#1877](https://github.com/DysTelefonica/team-skills/pull/1877).

### H14. Literal de fecha en el SQL de VBA

- **Fecha:** 2026-11-30.
- **Origen:** [#1858](https://github.com/DysTelefonica/access2web-blueprint/pull/1858).
- **Qué pasa:** una fecha escrita en el SQL de VBA tiene que funcionar con los dos backends durante la transición.
- **A quién afecta:** toda la flota.
- **Regla o remedio:** `#yyyy-mm-dd#` con `SqlFechaIso`, según la D94.
- **Check de la matriz:** B5.
- **Estado:** decidido.
- **Obliga a recertificar:** no.
- **Evidencia:** [D94](../decisions/2026-11-30-d94-literal-de-fecha-en-el-sql-de-vba.md); [#1858](https://github.com/DysTelefonica/access2web-blueprint/pull/1858).

### H15. Plantilla de certificación

- **Fecha:** 2026-12-01.
- **Origen:** certificación D1 de No Conformidades, [No_conformidades#223](https://github.com/DysTelefonica/No_conformidades/issues/223).
- **Qué pasa:** la primera certificación destapó pasos sin los que la medición no vale.
- **A quién afecta:** toda la flota.
- **Regla o remedio:**
  - se apuntan todos los backends a la carpeta de cascarones, no solo el de pruebas (`TbBackendsAuxiliares` y sus equivalentes), y se mide con `BackendTest`;
  - los vínculos se comprueban con DAO sobre `TableDefs.Connect`, porque `MSysObjects` no se puede leer;
  - `test_vba` siempre con `detach:true`: en modo síncrono, el corte del cliente aborta la ejecución en el servidor ([dysflow#2027](https://github.com/DysTelefonica/dysflow/issues/2027));
  - en cada worktree de certificación se copia `.dysflow/project.json` de `main`, con un `id` propio;
  - la línea base se mide contra una copia temporal de la copia de referencia, la misma de los cascarones;
  - al terminar cada aplicación se recarga el ensayo.
- **Check de la matriz:** D1.
- **Estado:** decidido.
- **Obliga a recertificar:** sí, solo D1, si la certificación no siguió la plantilla.
- **Evidencia:** [respuesta en No_conformidades#223](https://github.com/DysTelefonica/No_conformidades/issues/223#issuecomment-7310881005); [respuesta posterior](https://github.com/DysTelefonica/No_conformidades/issues/223#issuecomment-7312182268); [comentario en AGEDYS_ECO#22](https://github.com/DysTelefonica/AGEDYS_ECO/issues/22#issuecomment-7311064044).

### H16. Rendimiento contra el cascarón

- **Fecha:** 2026-12-01.
- **Origen:** certificación D1 de No Conformidades, [No_conformidades#223](https://github.com/DysTelefonica/No_conformidades/issues/223).
- **Qué pasa:** contra el cascarón en `localhost`, sin latencia de red, los indicadores de No Conformidades tardan unas 20 veces más y el listado unas 8 veces más que contra `.accdb`. Todo sigue por debajo de 2 s.
- **A quién afecta:** toda la flota; en el destino, PostgreSQL está en otra máquina.
- **Regla o remedio:** el estudio [#1883](https://github.com/DysTelefonica/access2web-blueprint/issues/1883) compara el cascarón, el vínculo ODBC directo en el front y las consultas de paso a través, con 1 ms y 2 ms de latencia simulada.
- **Check de la matriz:** D1.
- **Estado:** en curso.
- **Obliga a recertificar:** no.
- **Evidencia:** [No_conformidades#223](https://github.com/DysTelefonica/No_conformidades/issues/223); [comentario en #1883](https://github.com/DysTelefonica/access2web-blueprint/issues/1883#issuecomment-7309157371).

### H17. Contraseña de PostgreSQL guardada en cada vínculo

- **Fecha:** 2026-12-01.
- **Origen:** [#1880](https://github.com/DysTelefonica/access2web-blueprint/pull/1880).
- **Qué pasa:** cada vínculo del cascarón guarda la contraseña de PostgreSQL (`dbAttachSavePWD`) para que la copia funcione sin intervención.
- **A quién afecta:** toda la flota.
- **Regla o remedio:** la carpeta de cascarones se trata como una credencial. Las opciones de producción están en estudio en #1883: un rol de PostgreSQL por aplicación con permisos mínimos y la carpeta protegida por NTFS; la contraseña fuera del fichero (DSN de sistema en el servidor de Citrix o inyectada al revincular); o una sola cuenta, solo como referencia. Se decide en la D95 de los backends-cascarón.
- **Check de la matriz:** B3.
- **Estado:** abierto.
- **Obliga a recertificar:** no; se decide en la D95.
- **Evidencia:** [#1880](https://github.com/DysTelefonica/access2web-blueprint/pull/1880); [comentario en #1883](https://github.com/DysTelefonica/access2web-blueprint/issues/1883#issuecomment-7309157371).

### H18. Herramientas de la flota

- **Fecha:** 2026-12-01.
- **Origen:** certificaciones de No Conformidades y de AGEDYS ECO.
- **Qué pasa:** `Invoke-AccessRelinkFolder.ps1` marca los vínculos ODBC como `OUTSIDE ROOT`. La carpeta de pruebas aislada de AGEDYS ECO desapareció mientras otras sesiones trabajaban en la misma carpeta de datos, y nada impedía que una sesión borrara o regenerara la de otra.
- **A quién afecta:** toda la flota.
- **Regla o remedio:** el asset tiene que ignorar los vínculos que no son de Access y contarlos aparte; cada sesión solo toca su propia carpeta, con marca de propiedad y negativas probadas (team-skills#1887). El `LIKE` portable entre Access y PostgreSQL pasa a una subskill propia (team-skills#1886).
- **Check de la matriz:** B1, B6.
- **Estado:** en curso.
- **Obliga a recertificar:** no.
- **Evidencia:** [team-skills#1887](https://github.com/DysTelefonica/team-skills/issues/1887); [team-skills#1886](https://github.com/DysTelefonica/team-skills/issues/1886); [respuesta en No_conformidades#223](https://github.com/DysTelefonica/No_conformidades/issues/223#issuecomment-7310881005).

### H19. El ensayo compartido mezcla las evidencias de las aplicaciones que escriben en los mismos esquemas

- **Fecha:** 2026-12-01.
- **Origen:** coordinación de [HPS#78](https://github.com/DysTelefonica/HPS/issues/78#issuecomment-7313003647) y [HPS_SOLICITUDES#62](https://github.com/DysTelefonica/HPS_SOLICITUDES/issues/62#issuecomment-7313004650), y las cinco certificaciones en paralelo.
- **Qué pasa:** con un solo juego de esquemas `<propietario>_legacy`, las aplicaciones que escriben en el mismo backend (HPS y Solicitudes HPS en `hpst` y `solicitudes_hps`; AGEDYS ECO y AGEDYS Técnico en `agedys`) mezclan sus datos y sus evidencias, y tienen que turnarse porque cada certificación termina recargando el ensayo (H15).
- **A quién afecta:** toda la flota.
- **Regla o remedio:** una base de datos por aplicación: cada aplicación se certifica contra su propia base, `a2w_<app>`, con los esquemas `<propietario>_legacy` de siempre y su carpeta de cascarones, que monta `scripts/pg-ensayo/ensayo_app.py` (decisión del propietario, 2026-12-01). Así no hacen falta turnos, y `--recargar` solo cuenta las sesiones conectadas a esa base. La primera versión usaba un prefijo en los esquemas, `<prefijo><propietario>_legacy`, y se sustituyó por H20.
- **Check de la matriz:** D1.
- **Estado:** resuelto en herramienta.
- **Obliga a recertificar:** no.
- **Evidencia:** [comentario en HPS#78](https://github.com/DysTelefonica/HPS/issues/78#issuecomment-7313003647); [comentario en HPS_SOLICITUDES#62](https://github.com/DysTelefonica/HPS_SOLICITUDES/issues/62#issuecomment-7313004650); `scripts/pg-ensayo/README.md`, sección «Ensayo por aplicación».

### H20. La cadena de conexión de los vínculos tiene un límite de longitud

- **Fecha:** 2026-12-01.
- **Origen:** ensayo por aplicación de Expedientes (11 backends, prefijo `expedientes_`) y de Condor (12 backends, prefijo `condor_`), 2026-12-01.
- **Qué pasa:** DAO rechaza el primer vínculo de cada backend con «Error reservado (-7778)». Con el prefijo, más tablas pasan de los 64 caracteres de H2 y el `search_path` necesita cinco esquemas en Expedientes y tres en Condor: la cadena tiene 344 y 253 caracteres. psqlODBC 18 le añade 53 caracteres al guardarla, y DAO acepta 206 y rechaza 207, medido con un vínculo por proceso, porque Access reutiliza la primera conexión del proceso. Además, psqlODBC busca un vínculo con solo el nombre de la tabla únicamente en el primer esquema del `search_path` (medido: con dos esquemas, la tabla del segundo falla con el error 3146), así que un `search_path` con varios esquemas tampoco sirve aunque quepa. Un prefijo más corto no basta: con `ex_`, Expedientes sigue necesitando cuatro esquemas.
- **A quién afecta:** toda aplicación cuyos backends tengan tablas de nombre largo en más de un esquema.
- **Regla o remedio:** una base de datos por aplicación (H19), con los nombres de esquema sin prefijo: así el `search_path` necesita como mucho un esquema, `gestion_riesgos_legacy`, como en el ensayo compartido. `make_shims.py` da como `problem:` del plan un `search_path` de más de un esquema y una cadena de más de 200 caracteres, y entonces `--apply` no modifica ningún backend. Con una base por aplicación, Expedientes (11 backends), Condor (12), Lanzadera (2) y Seguridad (3) se convierten y verifican sin diferencias.
- **Ampliación (versión 5, 2026-12-04):** el nombre de base por defecto `a2w_automatizacionbrass` dejaba la cadena de conexión en 208 caracteres. Se usó `--base-datos a2w_autobrass`. El simulacro tiene que medir también la longitud que añade el nombre de la base ([#1955](https://github.com/DysTelefonica/access2web-blueprint/issues/1955)).
- **Ampliación (2026-12-09):** las tablas en cuarentena (`zzCUARENTENA_<nombre>`, huérfanas, sin lector y sin migración) quedan fuera del ensayo: no se crean ni se cargan en PostgreSQL ni se enlazan en los cascarones ([#2031](https://github.com/DysTelefonica/access2web-blueprint/issues/2031)).
- **Rodeo (#1966):** `ensayo_app.py --solo-backends` convierte solo los backends de `--backends` y deja los demás como Access (`sin convertir: Access:` en la salida); solo vale si el consumidor demuestra que no usa los vínculos sin convertir.
- **Check de la matriz:** D1.
- **Estado:** resuelto en herramienta.
- **Obliga a recertificar:** no.
- **Evidencia:** `scripts/pg-ensayo/README.md`; `tests/test_pg_ensayo_shims.py`; `tests/test_pg_ensayo_app.py`; DysTelefonica/Automatizacion, rama `feat/vbs-a-ps1` @ `87e9197`, `odd/tasks/vbs-a-ps1-t5c-mediciones.md`, sección 6; [#1955](https://github.com/DysTelefonica/access2web-blueprint/issues/1955).

### H21. Los campos Sí/No como boolean rechazan los literales enteros de Access

- **Fecha:** 2026-12-02.
- **Origen:** pasada exploratoria de Condor contra `a2w_condor`, informe en [condor#54](https://github.com/DysTelefonica/condor/issues/54) (comentario 7339234759); [#1897](https://github.com/DysTelefonica/access2web-blueprint/issues/1897).
- **Qué pasa:** el generador creaba los campos Sí/No como `boolean`, y Access los escribe con literales enteros (`SET campo=0`, `-1`), que PostgreSQL rechaza. En el log del contenedor, base `a2w_condor`:
  - 2026-12-01 19:46:49 UTC `column "motivocorregirdeficiencias" is of type boolean but expression is of type integer` en `UPDATE "condor_legacy"."tbdatospcsub" SET motivoCorregirDeficiencias=0, ...`;
  - 2026-12-02 08:02:28 UTC, igual con `requiereModificacionContrato=0` en `tbdatoscdca`;
  - 2026-12-02 08:04:14 UTC, igual con `esSuministradorAD=0` en `tbdatoscdca`.
  ACE reintenta la sentencia por otro camino cuando el servidor la rechaza (como en H7 y H8), así que los átomos siguen en verde aunque el servidor haya dado error.
- **A quién afecta:** toda aplicación con campos Sí/No en sus backends.
- **Regla o remedio:** Sí/No es `smallint NOT NULL DEFAULT 0` con `CHECK (campo IN (0, -1))`, y el cargador escribe `-1` para `True` y `0` para `False` (decisión del propietario, 2026-12-02: «smallint con -1/0»). La aplicación web puede tratarlo como booleano en su capa. Riesgo a comprobar en la D1: un filtro `= True` en el SQL de una aplicación; Jet lo traduce a `-1`.
- **Check de la matriz:** D1.
- **Estado:** resuelto en herramienta.
- **Obliga a recertificar:** sí, D1 completa: cada `a2w_<app>` cargada antes de este cambio tiene `boolean` y hay que recargarla (`ensayo_app.py --recargar`) y repetir la D1, revisando el log del servidor (H8).
- **Evidencia:** `scripts/pg-ensayo/README.md`; `tests/test_pg_ensayo_ddl.py`; `tests/test_pg_ensayo_load.py`.

### H22. Un Sí/No que nace `Empty` falla en el alta contra PostgreSQL

- **Fecha:** 2026-12-03.
- **Origen:** [condor#78](https://github.com/DysTelefonica/condor/issues/78) y su PR [condor#79](https://github.com/DysTelefonica/condor/pull/79); [#1936](https://github.com/DysTelefonica/access2web-blueprint/issues/1936).
- **Qué pasa:** un `Variant` sin asignar llega como `Empty` a un campo Sí/No obligatorio y el alta falla con el error 3162 contra PostgreSQL.
- **A quién afecta:** toda aplicación con altas que no asignan un Sí/No obligatorio. La adenda 3 de la issue confirma que el Sí/No omitido en un alta es este hallazgo.
- **Regla o remedio (2026-12-07):** el ayudante de altas (`AltaConID`, receta de H27) convierte `Empty` en `Null` en todos los campos. Si un campo obligatorio (`Field.Required` o `NOT NULL`), que no es la identity, queda sin valor, el alta devuelve `False` **antes del `AddNew`**, sin escribir nada y con el mensaje «AltaConID: <tabla>: <campo> es obligatorio y no tiene valor». No se inventa ningún valor: tampoco un 0 que imite el `False` que Jet da a un `Null` en un Sí/No, porque en PostgreSQL ocultaría un entero obligatorio sin asignar. Es la misma regla que la receta de H27 y H29 aplica a los campos `Required` para no llegar al 3314. Tratar `Empty` como `Null` solo arregla los Sí/No que admiten `Null` (condor#79). Un Sí/No obligatorio lo tiene que asignar la aplicación (B9): por ODBC llega como `smallint NOT NULL` y un `Null` falla con 3162 igual que `Empty`. Medido en `a2w_hps_solicitudes` el 2026-12-07 (`TbJustificaciones.activa`). Se implementa en el asset `access-alta-con-id` ([team-skills#2007](https://github.com/DysTelefonica/team-skills/pull/2007)).
- **Concreción (2026-12-11, no abre versión):** AGEDYS confirmó que H22 sí se reproduce: asignar `Empty` a un Sí/No se escribe en `.accdb` y da el 3162 en PostgreSQL (ejecuciones `dysflow-b0147263` y `dysflow-18237d9d`; véase la concreción de H29).
- **Check de la matriz:** la issue no lo asigna; lo nombra «check H22». La prueba es un alta con el Sí/No sin asignar. Si el campo admite `Null`, el alta pasa en `.accdb` y en PostgreSQL. Si es obligatorio, se espera el error explícito antes del `AddNew`, con 0 filas escritas en los dos motores.
- **Estado:** abierto.
- **Obliga a recertificar:** sí, solo el check H22.
- **Evidencia:** [condor#78](https://github.com/DysTelefonica/condor/issues/78); [condor#79](https://github.com/DysTelefonica/condor/pull/79); [#1936](https://github.com/DysTelefonica/access2web-blueprint/issues/1936); medición en [HPS_SOLICITUDES#92](https://github.com/DysTelefonica/HPS_SOLICITUDES/issues/92).

### H23. Transacciones DAO anidadas sobre vínculos ODBC

- **Fecha:** 2026-12-02.
- **Origen:** D1 v4 de HPS contra `a2w_hps`, [HPS#78](https://github.com/DysTelefonica/HPS/issues/78); [#1920](https://github.com/DysTelefonica/access2web-blueprint/issues/1920).
- **Qué pasa:** con vínculos ODBC, ACE solo envía a PostgreSQL la transacción más externa del espacio de trabajo DAO. Un `BeginTrans`/`Rollback` anidado dentro de otro se queda en ACE y su `Rollback` no deshace nada en el servidor; contra Access local el anidamiento sí funciona. Además, psqlODBC envía el `BEGIN` como prefijo de la primera sentencia (`BEGIN;...`), así que una transacción que falla antes de su primera escritura no llega a abrir ninguna transacción en el servidor. En el log del servidor con `log_statement=all`, base `a2w_hps`:
  - 2026-12-02 19:14-19:21 UTC: 8 pruebas de rollback fallan bajo la transacción externa del sandbox del arnés; cada ejecución muestra una conexión, un solo `BEGIN`, todas las escrituras y un único `ROLLBACK` final, y el `Rollback` interno del coordinador no aparece;
  - 2026-12-02 19:37-19:40 UTC, ejecución `dysflow-3c89224d`, sin la transacción externa: 15/15 en verde, 10 transacciones del coordinador en el servidor (9 `ROLLBACK` y 1 `COMMIT`) y 0 restos con `id` >= 900000.
  La auditoría de HPS no encontró transacciones anidadas en su código de producción.
- **A quién afecta:** toda aplicación con código que abra transacciones DAO, y toda aplicación cuyo arnés envuelva las pruebas en una transacción externa.
- **Regla o remedio:**
  - el código de producción no anida transacciones: un `BeginTrans` del llamador que envuelve código con su propio `BeginTrans`/`Rollback` es un defecto contra PostgreSQL;
  - un sandbox del arnés con transacción externa no puede probar un rollback contra PostgreSQL; las pruebas de código con transacción propia se ejecutan sin él, con identificadores reservados y limpieza explícita al final.
- **Check de la matriz:** D1.
- **Estado:** decidido.
- **Obliga a recertificar:** sí, solo D1, y solo en las aplicaciones cuyo arnés envuelve en una transacción externa de sandbox las pruebas de código con transacciones propias.
- **Evidencia:** [HPS#78](https://github.com/DysTelefonica/HPS/issues/78); logs del servidor de `a2w_hps` de 2026-12-02 citados arriba. Skills: [team-skills#1916](https://github.com/DysTelefonica/team-skills/issues/1916) propone la regla para `access-cambio-compatible-postgresql`.

### H24. El texto del usuario en `ALIKE` necesita escape

- **Fecha:** 2026-12-03.
- **Origen:** HPS_SOLICITUDES, contrato del 2026-12-03; [#1936](https://github.com/DysTelefonica/access2web-blueprint/issues/1936).
- **Qué pasa:** con el `LIKE` de Jet, `%`, `_` y `[` eran literales. Con `ALIKE` pasan a ser comodines y la búsqueda devuelve filas de más.
- **A quién afecta:** toda aplicación que meta texto del usuario en un `ALIKE`.
- **Regla o remedio:** escapar el texto del usuario antes de componer el patrón. La receta está en [team-skills#1886](https://github.com/DysTelefonica/team-skills/issues/1886), que H31 cambia.
- **Check de la matriz:** B6.
- **Estado:** abierto.
- **Obliga a recertificar:** sí, solo el check B6.
- **Evidencia:** [#1936](https://github.com/DysTelefonica/access2web-blueprint/issues/1936); [team-skills#1886](https://github.com/DysTelefonica/team-skills/issues/1886); [HPS_SOLICITUDES#92](https://github.com/DysTelefonica/HPS_SOLICITUDES/issues/92); lint: [dysflow#2034](https://github.com/DysTelefonica/dysflow/issues/2034), [#2035](https://github.com/DysTelefonica/dysflow/issues/2035) y [#2036](https://github.com/DysTelefonica/dysflow/issues/2036).

### H25. El log del servidor no distinguía la base

- **Fecha:** 2026-12-03.
- **Origen:** contrato del 2026-12-03; [#1936](https://github.com/DysTelefonica/access2web-blueprint/issues/1936).
- **Qué pasa:** solo `a2w_hps_solicitudes` tenía `log_statement=all` y `log_line_prefix` no lleva la base. Las lecturas de H8 anteriores solo podían ver los `ERROR`.
- **A quién afecta:** toda aplicación certificada con una lectura de H8 anterior.
- **Regla o remedio:** corregido el 2026-12-03 en las 14 bases `a2w_*`. Que `ensayo_app.py` active `log_statement` al crear cada base queda fuera de la issue y va en la suya.
- **Check de la matriz:** D1 (lectura de H8).
- **Estado:** resuelto en herramienta.
- **Obliga a recertificar:** sí, solo la lectura de H8.
- **Evidencia:** [#1936](https://github.com/DysTelefonica/access2web-blueprint/issues/1936).

### H26. SQL guardado en datos que la interfaz ejecuta

- **Fecha:** 2026-12-03.
- **Origen:** AGEDYS Técnico y AGEDYS ECO; [#1936](https://github.com/DysTelefonica/access2web-blueprint/issues/1936).
- **Qué pasa:** ambas aplicaciones ejecutan las 29 consultas de `TbConsultasDetalle` y `TbConsultasOpciones` (`AGEDYS_DATOS`), que no pasan por el arnés ni por el lint.
- **A quién afecta:** las aplicaciones que lean esas tablas. La fase 0 añade la pregunta «¿la aplicación guarda SQL en alguna tabla?».
- **Regla o remedio:** la issue no enuncia otro remedio que revisar esas consultas, que se siguen en AGEDYS#85 y AGEDYS_ECO#80.
- **Check de la matriz:** el check de consultas guardadas, nombrado así por la issue.
- **Estado:** abierto.
- **Obliga a recertificar:** sí, solo el check de consultas guardadas, en las aplicaciones que lean esas tablas.
- **Evidencia:** [AGEDYS#85](https://github.com/DysTelefonica/AGEDYS/issues/85); [AGEDYS_ECO#80](https://github.com/DysTelefonica/AGEDYS_ECO/issues/80); [#1936](https://github.com/DysTelefonica/access2web-blueprint/issues/1936).

### H27. El identificador del alta y el autonumérico no se detectan por ODBC

- **Fecha:** 2026-12-04.
- **Origen:** Automatización T5c y HPS_SOLICITUDES; adenda 1 de [#1936](https://github.com/DysTelefonica/access2web-blueprint/issues/1936) y [#1959](https://github.com/DysTelefonica/access2web-blueprint/issues/1959).
- **Qué pasa:** sobre un vínculo a PostgreSQL, `ISAUTOINCREMENT` devuelve False incluso en columnas `identity` y `SELECT @@IDENTITY` devuelve 0. El recordset ADODB no da el identificador después de `Update`; solo DAO lo devuelve, con `dbSeeChanges` y `LastModified`. El código que elige entre `Max+1` y el autonumérico mirando el esquema (por ejemplo `ColumnaEsAutonumerica` de Automatización) toma `Max+1` contra PostgreSQL. En HPS, `Test_HPS43_AltaConIDAutonumerico` falla en PostgreSQL.
- **A quién afecta:** cualquier helper tipo `AltaConID`. Queda por revisar si el `AltaConID` de los fronts detecta el autonumérico por `Attributes And dbAutoIncrField` y qué devuelve sobre un vínculo ODBC.
- **Regla o remedio:** receta publicada en [team-skills#1943](https://github.com/DysTelefonica/team-skills/pull/1943) (fusionada, `7153e91`), skill `access-alta-con-id`:
  - detección: sobre un vínculo `ODBC;`, la identity se consulta en `information_schema.columns.is_identity` con una consulta de paso a través y se guarda en caché durante la sesión; nunca se imprime el `Connect`;
  - alta: DAO `dbOpenDynaset` con `dbSeeChanges` y el ID leído por `LastModified`; nunca `Max+1` contra una identity;
  - columnas sin identity: `Max+1` dentro de una transacción.

  D1 lo comprueba con un alta real. El VBA no se ha compilado todavía en Access: la primera aplicación que lo adopte lo valida con `references/test-identity-odbc.md`, contra su copia Access y su cascarón PG, y lo anota en #1959.
- **Check de la matriz:** B4.
- **Estado:** en curso (receta publicada, pendiente de validar en Access).
- **Obliga a recertificar:** sí, solo el check B4, en las aplicaciones que lean el identificador por otra vía.
- **Evidencia:** DysTelefonica/Automatizacion, `feat/vbs-a-ps1` @ `87e9197`; DysTelefonica/HPS_SOLICITUDES, `release/2026-003.rc1` @ `7e618f2`; [#1959](https://github.com/DysTelefonica/access2web-blueprint/issues/1959); [team-skills#1943](https://github.com/DysTelefonica/team-skills/pull/1943); [#1936](https://github.com/DysTelefonica/access2web-blueprint/issues/1936).
- **Concreción (2026-12-10, no es un criterio nuevo ni obliga a recertificar; vale también para H28):** nunca se envía un ID explícito a una columna identity. `Max+1` o el ID de un fixture no mueven la secuencia, y un alta posterior choca con la clave primaria (Gestión de Riesgos, b49, 2026-12-10, correo «Publicación de edición»). Además, cuando el servidor asigna la clave, ACE vuelve a leer la fila nueva por los valores de todas las columnas comparables, y un `NULL` nunca coincide: da el error 3167 (Expedientes, T11). Se resolvió con `nextval` más ID explícito, con `AltaConID` o con `INSERT … RETURNING`.
- **Concreción (2026-12-11, no es un criterio nuevo ni obliga a recertificar; vale también para H28):** una consulta de paso (`QueryDef` con `Connect`) se ejecuta en su propia conexión ODBC, **fuera** de la transacción DAO/Jet de quien la llama. Por eso `INSERT … RETURNING` por consulta de paso (la variante T12a de AGEDYS) solo es válido para altas autónomas, no incluidas en una transacción del llamador. Dentro de una transacción, un `Rollback` no retira la fila (quedan huérfanas o duplicadas), y una consulta de paso bloqueada por los bloqueos de la propia transacción abierta del llamador puede quedarse esperando a sí misma. Lo encontró la verificación independiente de Gestión de Riesgos el 2026-12-11 (plan y acción en una transacción, registro de ediciones, borrado y reinserción de materializaciones).
- **Receta de flota para las altas dentro de una transacción (y camino único recomendado para todas las altas sobre tablas identity):** primero se obtiene el ID con una consulta de paso `SELECT nextval(pg_get_serial_sequence('<esquema.tabla de SourceTableName, en minúsculas>', '<columna>'))` (las secuencias no son transaccionales: un `Rollback` solo deja un hueco). Después se hace `AddNew` sobre el dynaset con `dbSeeChanges` **dentro** de la transacción del llamador, escribiendo ese ID de forma explícita (todas las columnas identity de a2w son `GENERATED BY DEFAULT`). Así ACE vuelve a leer la fila por clave y el `Rollback` la retira. Esto no contradice la concreción anterior: lo que no se envía es un ID inventado (`Max+1`, el de un fixture), no el que acaba de dar la secuencia. La rama Access no cambia (`AddNew` y `LastModified`). Implementación de referencia: Expedientes T11 (commit `8bd12a7` de DysTelefonica/Expedientes). Pruebas B4 exigidas: una transacción con un alta y `Rollback` no deja ninguna fila; cada alta recibe el ID de su propia fila; dos altas seguidas no chocan.
- **Tipos e identificadores en a2w (recordatorio):** las columnas Sí/No son `smallint` (en Access, Verdadero = -1 y Falso = 0; nunca `boolean`) y todos los identificadores van en minúsculas ([#1884](https://github.com/DysTelefonica/access2web-blueprint/issues/1884)).

### H28. El alta sobre una tabla identity vinculada deja filas huérfanas y da el error 3167

- **Fecha:** 2026-12-04.
- **Origen:** medición de HPS_SOLICITUDES en `a2w_hps_solicitudes` (2026-12-04, de 17:42 a 17:43 UTC, ejecución `dysflow-81428c55`), comentario de [#1959](https://github.com/DysTelefonica/access2web-blueprint/issues/1959).
- **Qué pasa:** `dbSeeChanges` y `LastModified` no bastan por sí solos. En un alta sin clave sobre una columna identity, ACE envía `INSERT INTO "expedientes_legacy"."tbexpedientes" (<campo>) VALUES ($1)`, vuelve a leer la fila con `WHERE "idexpediente" IS NULL`, porque no conoce la clave generada, y como alternativa busca con `WHERE "<campo>" = $1`, pero solo con los campos varchar que ha rellenado. Si el alta solo asigna campos Memo (`text`) o enteros, ACE no encuentra la fila: da el error 3167 «registro eliminado» y la fila queda insertada y huérfana en el servidor.
- **A quién afecta:** el código de producción y los tests que den altas sobre tablas identity vinculadas por ODBC.
- **Regla o remedio:** regla anti-huérfanos: el alta tiene que asignar al menos un valor varchar único (no Memo) que identifique la fila; si no, se da el alta por SQL y se lee después la clave con un valor único. La receta de H27 da error antes del `AddNew` si no se rellena ningún varchar no Memo o si falta un campo `Required` (para no llegar al 3314, H29). En los fixtures, el 3167 al dar altas sin ID se resuelve con `dbOpenDynaset` más `dbSeeChanges` y `LastModified`.
- **Check de la matriz:** B4.
- **Estado:** en curso (como H27).
- **Obliga a recertificar:** el comentario de #1959 dice que entra en v5 «como parte del mismo hallazgo» que H27 y no indica un valor propio; se registra el de H27: sí, solo el check B4.
- **Evidencia:** [#1959](https://github.com/DysTelefonica/access2web-blueprint/issues/1959); HPS_SOLICITUDES `cd42198` y `release/2026-003.rc1` @ `7e618f2`; [team-skills#1943](https://github.com/DysTelefonica/team-skills/pull/1943).

### H29. El valor por defecto del servidor no se ve por ODBC (error 3314)

- **Fecha:** 2026-12-04.
- **Origen:** D1 v4 de Solicitudes HPS; adenda 2 de [#1936](https://github.com/DysTelefonica/access2web-blueprint/issues/1936).
- **Qué pasa:** una columna `NOT NULL DEFAULT x` en PostgreSQL (por ejemplo `correos_legacy.tbcorreosenviados.cuerpohtml smallint NOT NULL DEFAULT 0`) llega al vínculo como obligatoria y sin valor por defecto. Un `AddNew` que no la asigna falla en ACE con el error 3314 antes de llegar al servidor; en Access pasaba porque el valor por defecto estaba en la tabla local. Para reproducirlo en un test, la tabla clonada tiene que declarar la columna como `Integer`, que es como ACE ve `smallint` a través de ODBC; un clon con un campo Sí/No no lo reproduce, porque Access nunca deja un Sí/No a Null.
- **A quién afecta:** las aplicaciones que dan altas sin asignar columnas obligatorias con valor por defecto.
- **Regla o remedio:** asignar el campo de forma explícita en el alta (funciona en los dos motores).
- **Concreción (2026-12-11, no abre versión ni obliga a recertificar):** AGEDYS midió que el 3314 no se reproduce en las columnas Sí/No `smallint NOT NULL DEFAULT 0` (`tbproyectos.eliminado`, `tbnpedido.requierecarta*`). Un alta que no las asigna no da 3314 en PostgreSQL: ACE omite la columna del `INSERT` y se aplica el valor por defecto del servidor; en Access un Sí/No no puede ser `Null` y guarda 0. Por tanto, H29 no se reproduce en un Sí/No `smallint` con `DEFAULT`; sigue cubriendo las demás columnas `NOT NULL` con valor por defecto cuyo campo vinculado Access da como obligatorio (`Required`), como `cuerpohtml` en el caso original. La regla no cambia: se asignan de forma explícita los Sí/No y las columnas `NOT NULL` en el alta, según el contrato de `access-alta-con-id`, y así el alta no depende del valor por defecto del servidor. Medido en AGEDYS (T15, [AGEDYS#137](https://github.com/DysTelefonica/AGEDYS/issues/137), fusionada en AGEDYS #140, commit `2c69170`) con las ejecuciones `dysflow-18237d9d` (PostgreSQL) y `dysflow-b0147263` (`.accdb`) del 2026-12-11.
- **Check de la matriz:** B9/altas.
- **Estado:** decidido.
- **Obliga a recertificar:** sí, solo el check B9/altas.
- **Evidencia:** DysTelefonica/HPS_SOLICITUDES, `release/2026-003.rc1` @ `e54b4df`, pruebas `HPS02_ColaAutonumerica` y `HPS02_ColaEntera`; PR #100 @ `a5ac84d`, test de caracterización `Test_HPS62_ColaDefaults` (en rojo con el 3314 en el código antiguo y en verde en ACCESS y en PG tras asignar `CuerpoHTML`); [#1936](https://github.com/DysTelefonica/access2web-blueprint/issues/1936).

### H30. Funciones que ACE evalúa en local

- **Fecha:** 2026-12-04.
- **Origen:** Automatización T5c, medido en `a2w_automatizacion` y `a2w_autobrass` con cascarones; adenda 1 de [#1936](https://github.com/DysTelefonica/access2web-blueprint/issues/1936).
- **Qué pasa:** `DateDiff`, `Last()`, `TOP n` e `IIf` traen la tabla entera y se evalúan en el cliente, lo que tiene coste en tablas grandes. `Last()` sobre una subconsulta ordenada devuelve una fila equivocada (error de resultado, no de rendimiento). `DateAdd` y `Year`, `Month` y `Day` sí se envían a PostgreSQL. `Nz` en el SQL da error en ACE.
- **A quién afecta:** toda aplicación que use esas funciones en su SQL.
- **Regla o remedio:** `Last()` queda prohibido sin una clave de orden explícita; el resto es un coste que se mide en las tablas grandes.
- **Check de la matriz:** B7.
- **Estado:** decidido.
- **Obliga a recertificar:** sí, solo el check B7.
- **Evidencia:** DysTelefonica/Automatizacion, `feat/vbs-a-ps1` @ `87e9197`, `odd/tasks/vbs-a-ps1-t5c-mediciones.md`, sección 6; [#1936](https://github.com/DysTelefonica/access2web-blueprint/issues/1936).

### H31. PostgreSQL distingue mayúsculas en `ALIKE`, en la unicidad y en la igualdad de texto

- **Fecha:** 2026-12-04.
- **Origen:** AGEDYS ECO (informe D1 en [AGEDYS_ECO#78](https://github.com/DysTelefonica/AGEDYS_ECO/issues/78), comentario 7415157152, commit `fac339c`) y HPS (commit `f7f4574`); adendas 3 y 4 de [#1936](https://github.com/DysTelefonica/access2web-blueprint/issues/1936). Es la misma causa, la intercalación (H6).
- **Qué pasa:**
  - Jet traduce `ALIKE` a `LIKE`, y en PostgreSQL `LIKE` distingue mayúsculas, cosa que en Access no pasa. `getSuministradores('a')` devolvía 117 filas en lugar de 46 308.
  - Un índice único de Access sobre texto no distingue mayúsculas: rechaza 'A.pdf' si ya existe 'a.pdf'. El mismo índice en PostgreSQL acepta las dos filas, y una comprobación `WHERE Campo='...'` a través del vínculo ODBC también las deja pasar. En HPS eso deja dos filas apuntando al mismo fichero de Windows, y la segunda subida sobrescribe el fichero de la primera.
- **A quién afecta:** toda la flota. Cambia la receta de [team-skills#1886](https://github.com/DysTelefonica/team-skills/issues/1886). Cada aplicación revisa sus índices únicos y sus búsquedas sobre texto.
- **Regla o remedio:**
  - `ALIKE`: o se compara `UCase(campo) ALIKE` con el patrón en mayúsculas, o se crea un índice de expresión `upper(...)` en el servidor, porque sin él la búsqueda pasó de 2-4,5 s a 20-34 s;
  - regla de flota provisional, hasta la decisión de intercalación (T7 de #1854), cuando la unicidad o la comparación tienen que ignorar las mayúsculas: en PostgreSQL, índice único de expresión sobre `lower(columna)`; en Access, el índice de siempre; en el código, comparar `LCase(campo) = LCase(valor)`, con el valor como parámetro;
  - se descartan `citext` (extensión y tipo nuevo que psqlODBC mapea mal) y normalizar el dato guardado (cambia lo que ve el usuario).
- **Herramienta (2026-12-07, #1991):** el cargador del ensayo (`erd_to_ddl.py`) añade a cada índice único de Access con columnas de texto un índice único sobre `lower()` de esas columnas. Así la unicidad del servidor es la de Jet sin que cada aplicación cree DDL (HR-13). Se aplica en la siguiente recarga de cada base `a2w_*`. Si hay datos que solo difieren en mayúsculas, la creación del índice falla y lista los duplicados.
- **Check de la matriz:** B6 (`ALIKE`) y B10 (unicidad e igualdad).
- **Estado:** decidido, con regla provisional hasta la decisión T7 (ver «Pendiente de decidir»).
- **Obliga a recertificar:** sí, solo el check B6 por el `ALIKE`, y sí, solo el check B10 por la unicidad y la igualdad.
- **Evidencia:** [AGEDYS_ECO#78](https://github.com/DysTelefonica/AGEDYS_ECO/issues/78) (comentario 7415157152, `fac339c`); HPS `f7f4574`; [team-skills#1886](https://github.com/DysTelefonica/team-skills/issues/1886); [#1936](https://github.com/DysTelefonica/access2web-blueprint/issues/1936).

### H32. Un Sí/No llega a Null en un `LEFT JOIN` sin pareja

- **Fecha:** 2026-12-04.
- **Origen:** AGEDYS ECO (informe D1 en [AGEDYS_ECO#78](https://github.com/DysTelefonica/AGEDYS_ECO/issues/78), comentario 7415157152, commit `fac339c`); adenda 3 de [#1936](https://github.com/DysTelefonica/access2web-blueprint/issues/1936).
- **Qué pasa:** en `.accdb` el Sí/No de un `LEFT JOIN` sin pareja llega como 0 y por ODBC llega como Null, así que `Nz(…,"")` asignado a un `Boolean` da el error 13.
- **A quién afecta:** toda aplicación que lea un Sí/No de la parte opcional de un `LEFT JOIN`.
- **Regla o remedio:** convertir con una función que trate el vacío y Null como No.
- **Check de la matriz:** B10/tipos.
- **Estado:** decidido.
- **Obliga a recertificar:** sí, solo el check B10/tipos.
- **Evidencia:** [AGEDYS_ECO#78](https://github.com/DysTelefonica/AGEDYS_ECO/issues/78) (comentario 7415157152, `fac339c`); [#1936](https://github.com/DysTelefonica/access2web-blueprint/issues/1936).

### H33. El error 3155 es el fallo genérico de INSERT por ODBC

- **Fecha:** 2026-12-10.
- **Origen:** [#1998](https://github.com/DysTelefonica/access2web-blueprint/issues/1998) y [Expedientes#354](https://github.com/DysTelefonica/Expedientes/issues/354).
- **Qué pasa:** el error 3155 es el fallo genérico de un `INSERT` por ODBC, tanto para una clave duplicada como para una clave ajena. El número de error de Access no distingue los dos casos.
- **A quién afecta:** toda aplicación que interprete el 3155 como «duplicado» (o como «clave ajena») para decidir el mensaje o el reintento.
- **Regla o remedio:** se clasifica por el `SQLSTATE` de `DBEngine.Errors`: `23505` es duplicado y `23503` es clave ajena.
- **Check de la matriz:** B4/errores.
- **Estado:** decidido.
- **Obliga a recertificar:** sí, solo esa comprobación.
- **Evidencia:** [#1998](https://github.com/DysTelefonica/access2web-blueprint/issues/1998); [Expedientes#354](https://github.com/DysTelefonica/Expedientes/issues/354).

### H34. Pasar a un solo `getdb()` exige que el backend de producción vincule todas las tablas que el código lee

- **Fecha:** 2026-12-17.
- **Origen:** incidente en producción de HPS 2026-006 ([HPS#107](https://github.com/DysTelefonica/HPS/issues/107), PR #109).
- **Qué pasa:** el commit `bc815f1` de HPS («un solo `getdb()`») movió `Constructor.getcadenaContratistas` de `getdbExpedientes()` a `getdb()`. El `HPST.accdb` de producción no tenía vinculada `TbExpedientesSuministradores`, aunque la documentación del backend ya lo pedía. Al grabar cualquier usuario salía «El expediente ha de tener al menos un contratista», porque la validación tapaba el error de DAO con el mensaje de negocio. La D1 no lo detecta: certifica contra el ensayo, cuyo cascarón sí tiene todos los vínculos.
- **A quién afecta:** toda aplicación que unifique sus abridores en `getdb()` (criterio de un solo abridor) o que empiece a leer una tabla de otro backend.
- **Regla o remedio:**
  1. Antes de la release, comparar las tablas que nombra el código con el ERD del backend de producción (no con el del ensayo). Toda tabla de otro backend que el código lea tiene que estar vinculada en el backend propio.
  2. Los vínculos que falten se crean con el script PS 5.1 de la release (regla (c)), nunca a mano en el despliegue.
  3. Un error de acceso a datos no se sustituye por un mensaje de negocio: se propaga el error real (HPS#107).
  4. Recomendado: una comprobación al arrancar que abra cada vínculo requerido y muestre qué falta, como el catálogo de requisitos del splash de HPS ([HPS#106](https://github.com/DysTelefonica/HPS/issues/106), PR #113 y PR #117).
- **Check de la matriz:** despliegue.
- **Estado:** decidido.
- **Obliga a recertificar:** no.
- **Evidencia:** resumen de la sesión de HPS del 2026-12-17; [HPS#107](https://github.com/DysTelefonica/HPS/issues/107).

## Reglas de los datos de prueba

No son un hallazgo ni cambian la versión de los criterios (2026-12-10).

- **IDs explícitos en los fixtures.** Un fixture con ID explícito no deja la secuencia por debajo de su ID: se corrige con `setval` o se usa un suelo de entrada de sandbox, como el de Expedientes (1e9).
- **Mediciones.** Una prueba de medición no escribe filas reales: usa transacción con `rollback` o restaura el estado, y compara una suma de comprobación antes y después.
- **Copias de prueba compartidas.** No se hacen cambios estructurales (DDL, renombrados, vínculos) en ellas. La rama que necesite uno hace su propia copia.
- **Dónde se prueba (decisión del propietario, 2026-12-10).** Las pruebas contra PostgreSQL se ejecutan en la copia de ensayo (`<APP>-pg` y `a2w_<app>`); las pruebas contra el backend Access, en el backend local de siempre.
- **Recargas de `a2w_<app>`.** Las hace blueprint, con el ERD del 2026-12-09 y la `cola_final`. Las tablas `zzCUARENTENA_*` quedan fuera del ensayo ([#2032](https://github.com/DysTelefonica/access2web-blueprint/issues/2032)).

## Regla de flota: cambios de estructura en producción e IDs a autonumérico

Es una regla, no un hallazgo: no cambia la versión de los criterios y no obliga a recertificar (decisión del propietario, 2026-12-10).

Versión del 2026-12-10 por la tarde («Para todas: PowerShell 5.1»): sustituye a la de la mañana del mismo día, que preveía un script dentro del VBE (`.bas`). Todo script de producción es de Windows PowerShell 5.1: el propietario lo ejecuta en el destino, el script **pide la contraseña del backend** (nunca la imprime) y **no modifica ningún binario del front** («así no modificamos el binario»).

- **Regla (a): IDs a autonumérico.** Cada aplicación convierte toda tabla de **su** backend cuyo ID no es autonumérico y cuyo **único escritor** es esa aplicación. Los escritores se establecen con evidencia en todos los repositorios de la flota y en Automatización. La conversión la hace una única herramienta común, `Convertir-CampoAutonumerico.ps1` (Windows PowerShell 5.1, idempotente; su parámetro `-CopiaHecha` permite que un único punto de entrada de la release se encargue de la copia de seguridad), publicada en la skill [`access-ids-autonumericos`](https://github.com/DysTelefonica/team-skills/tree/main/skills/access-ids-autonumericos) de team-skills.
- **Regla (b): en el mismo ciclo que el D1, si es posible.**
  1. La aplicación convierte su copia de prueba local de Access con el script: simulacro, ejecución real y segunda ejecución, que debe responder «nada que hacer».
  2. Blueprint aplica la misma identidad en `a2w_<app>`.
  3. El D1 certifica B4 sobre el esquema convertido, con el front tolerante a `Long` y a autonumérico (`access-alta-con-id`).
  4. La release lleva el script y el propietario lo ejecuta al desplegar.
- **Cuando no es posible** (hay otros escritores, y entonces la conversión es coordinada, como [#1741](https://github.com/DysTelefonica/access2web-blueprint/issues/1741), en su propia issue; o lo decide el propietario) la conversión pasa a una release posterior y solo se repite B4.
- **Regla (c): toda estructura de producción va en la release.** Todo cambio de estructura de las tablas de producción decidido en un ciclo (conversión a autonumérico, claves, cuarentena, índices) viaja en la release como un script de Windows PowerShell 5.1 versionado que ejecuta el propietario al desplegar. El script pide la contraseña del backend (nunca la imprime), no modifica ningún binario del front y ofrece las mismas garantías: simulacro por defecto, copia de seguridad verificada, todo o nada con restauración, comprobación posterior y una segunda ejecución que responde «nada que hacer». Las notas de la release incluyen los comandos literales, la comprobación y la reversión. Sus pruebas son Pester bajo 5.1, contra copias.
- **Concreción (2026-12-11, no es un criterio nuevo ni obliga a recertificar): la evidencia de que una tabla no se usa incluye las tablas vinculadas de los demás backends.** Antes de mover una tabla a cuarentena (`zzCUARENTENA_`) o de baja (`zzBAJA_`), la evidencia de que nadie la usa cubre, además del código de los repositorios de la flota y de Automatización (`.ps1` y `.vbs`), las **tablas vinculadas almacenadas en todos los backends de la copia de referencia** (`C:\00repos\access2web-datos`), incluidos los de aplicaciones fuera de la flota. Se enumeran leyendo los `TableDefs` de cada backend (`Connect` y `SourceTableName`, con dysflow o DAO), no con `grep`. Caso (2026-12-11): el `Deploy-2026-013-Backend.ps1` de Lanzadera ([#34](https://github.com/DysTelefonica/Lanzadera/issues/34)) renombró `Lanzadera_Datos.tbUsuarios` a `zzBAJA_tbUsuarios`; `AGEDO20_Datos`, aplicación fuera de la flota y sin repositorio, seguía vinculándola y su vínculo se rompió en producción. El propietario confirmó que AGEDO20 no está en uso, así que no hay corrección. Por ese motivo la recarga de ensayo de Automatización dejó `AGEDO20_Datos` sin convertir.
- **Orden por aplicación.** Inventario de los IDs no autonuméricos y de sus escritores, con evidencia → lista → conversión de la copia de prueba de Access con el script, en el ciclo → blueprint aplica la identidad en `a2w_<app>` → B4 del D1 sobre el esquema convertido → release con el script, que ejecuta el propietario.
- **Cierre del círculo.** Tras ejecutar el script en producción, el propietario lleva el backend de producción modificado a la carpeta local de origen (`C:\00repos\datos`). Blueprint entonces:
  1. lo explora con dysflow y la extracción del ERD, y comprueba que la estructura es exactamente la que el script debe dejar (los IDs listados son autonuméricos, filas, IDs y máximo no cambian y las relaciones siguen), e informa de toda diferencia;
  2. refresca la copia de referencia con `refrescar_referencia.py`, que revincula sus tablas vinculadas al entorno local (ver [copia de referencia](fase-0/copia-referencia.md));
  3. extrae el ERD nuevo y recarga las `a2w_<app>` afectadas.

  Esa es la evidencia de que el cambio llegó a producción tal como se certificó.
- **Aplicaciones ya certificadas** (No Conformidades, HPS, Solicitudes HPS y Expedientes): lo hacen en su recertificación o en su siguiente ciclo, y solo se repite B4. Expedientes ya lo sigue en [#289](https://github.com/DysTelefonica/Expedientes/issues/289) (`modMigracion289`, para 2026-011).

Véase H13 y H27 para el comportamiento de ACE y la receta de altas.

## Pendiente de decidir

- **Mapeo de tipos e intercalación** (T7 de #1854): cómo se compara sin distinguir mayúsculas (H6, H31), junto con la decisión de identificadores en minúsculas (H7). Hasta que se decida rige la regla provisional de H31 para `ALIKE`, la unicidad y la igualdad de texto.
- **D95, backends-cascarón:** si se mantienen los cascarones o se vincula por ODBC desde el front (H16), y cómo se guarda la credencial (H17).
- **Ventana de saneamiento de Gestión Contratos:** ya no necesita ventana: el propietario la sacó de la flota el 2026-12-09, como a AGEDO. El 2026-12-01 el propietario había decidido que **AGEDO no forma parte de la flota**: su front no se sanea ni se certifica. Su backend `AGEDO20_Datos` sigue en el backend común, porque Gestión de Riesgos, Expedientes y Condor vinculan sus tablas. **SICA ya no necesita ventana:** el propietario la derogó el 2026-12-08 y sale de la flota.
