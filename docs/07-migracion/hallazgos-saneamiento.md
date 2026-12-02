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

- **Los criterios de certificación están versionados.** La versión 1 recoge los hallazgos H1 a H18, a 2026-12-01. La versión 2 (2026-12-01) añade H19 y la actualización de H10. La versión 3 (2026-12-01) añade H20. La versión 4 (2026-12-02) añade H21. Cada hallazgo nuevo que añade o cambia una comprobación abre la versión siguiente, con su fecha.
- **Cada hallazgo declara si obliga a recertificar**, en uno de estos tres valores:
  - «sí, D1 completa», cuando cambian el esquema, los cascarones o el DDL;
  - «sí, solo el check X», cuando es una verificación que las pasadas anteriores no podían ver;
  - «no».
- **Cada informe de certificación indica la versión de los criterios** con la que se hizo.
- **Una aplicación certificada con una versión anterior** a un hallazgo que obliga a recertificar pasa a «por revisar (Hn)» en la matriz ([#1856](https://github.com/DysTelefonica/access2web-blueprint/issues/1856#issuecomment-7312414119)) y en la tabla de dirección del informe semanal. Se repite solo la comprobación afectada, salvo que el hallazgo diga «D1 completa».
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
| H23 | Transacciones DAO anidadas sobre vínculos ODBC | D1 | decidido | sí, solo D1, si el arnés envuelve en una transacción externa las pruebas de código con transacción propia |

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
- **Check de la matriz:** D1.
- **Estado:** resuelto en herramienta.
- **Obliga a recertificar:** no.
- **Evidencia:** `scripts/pg-ensayo/README.md`; `tests/test_pg_ensayo_shims.py`; `tests/test_pg_ensayo_app.py`.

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

## Pendiente de decidir

- **Mapeo de tipos e intercalación** (T7 de #1854): cómo se compara sin distinguir mayúsculas (H6), junto con la decisión de identificadores en minúsculas (H7).
- **D95, backends-cascarón:** si se mantienen los cascarones o se vincula por ODBC desde el front (H16), y cómo se guarda la credencial (H17).
- **Ventana de saneamiento de Gestión Contratos y SICA:** están «fuera del alcance» en el [catálogo de aplicaciones](fase-0/catalogo-aplicaciones.md), pero tienen que funcionar en Citrix contra el backend común (L13 de `odd/tasks/1854-pg-ensayo-legacy.md`). Falta fijar su ventana. El propietario decidió el 2026-12-01 que **AGEDO no forma parte de la flota**: su front no se sanea ni se certifica. Su backend `AGEDO20_Datos` sigue en el backend común, porque Gestión de Riesgos, Expedientes y Condor vinculan sus tablas. **SICA no tiene repositorio, entorno de pruebas ni backend controlado:** no puede certificarse (D1) hasta tenerlos; su ensayo aislado, `a2w_sica`, ya está generado.
