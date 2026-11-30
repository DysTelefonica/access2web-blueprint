# D94 — Literal de fecha en el SQL de VBA durante la coexistencia

- estado: adoptada
- fecha: 2026-11-30
- decide: usuario (dueño del producto), a propuesta de AGEDYS ECO
- motivo: El SQL de VBA tiene que funcionar contra el backend `.accdb` y contra PostgreSQL mientras dure la coexistencia, y el formato con día y mes ambiguos ya guardaba fechas equivocadas.
- origen: Issue #1857; DysTelefonica/AGEDYS_ECO#47

## Contexto

Las aplicaciones Access escriben fechas en el SQL de VBA como `#dd/mm/yyyy#` o `#mm/dd/yyyy#`. AGEDYS ECO lo midió con su arnés (DysTelefonica/AGEDYS_ECO#47, `Test_SqlPortable.bas`):

- Jet lee `#dd/mm/yyyy#` como mes/día cuando los dos valores son ≤ 12. En `FacturaOperaciones.cls:59`, el 5 de marzo se guardaba como 3 de mayo.
- El texto ISO entre comillas, `'2025-03-05'`, vale en Jet al asignar una columna de fecha, pero falla al comparar («No coinciden los tipos de datos en la expresión de criterios»).
- Ningún literal de fecha vale a la vez en Jet y en PostgreSQL.

En la coexistencia (D92), el front Access sigue consultando con DAO las tablas vinculadas por ODBC. Access interpreta el SQL de VBA y es él quien lo traduce para el servidor. No hay una capa de traducción propia.

## Decisión

- Todo literal de fecha del SQL de VBA es `#yyyy-mm-dd#` y se genera en **una única función por aplicación**, `SqlFechaIso(fecha)`, como `FuncionesUtiles.SqlFechaIso` de AGEDYS ECO.
- Nunca se compara una fecha con texto ISO entre comillas en Jet.
- Antes de cambiar el SQL, un test de caracterización compara sobre filas sembradas en el backend aislado las filas y los valores que dan el literal antiguo y el nuevo, al asignar y al comparar (`BETWEEN` incluido, con sus límites por defecto).
- La portabilidad a PostgreSQL se comprueba en el ensayo local con tablas de forma legacy (#1854). Si Access traduce bien `#yyyy-mm-dd#` sobre las tablas vinculadas, no hace falta nada más. Si no, o si una consulta va directa al servidor, se pasa a parámetros cambiando solo `SqlFechaIso` y sus llamadas.

## Alternativas descartadas

- **Texto ISO entre comillas:** falla en las comparaciones de Jet.
- **`DATE '…'`, `CAST`, `CDate` o `DateSerial` en el SQL:** cada uno vale en un solo motor.
- **Parámetros desde el principio en toda la flota:** es el cambio más grande. Puede no hacer falta si Access traduce el literal, y el ensayo lo dirá antes de pagarlo.

## Consecuencias

- Cada aplicación saneada tiene `SqlFechaIso` y no le queda ningún literal de fecha fuera de esa función. Lo mide `scripts/dysflow-erd/risk-patterns.py` (`fecha_almohadilla`, `fecha_en_sql`).
- `Date()` y `Now()` no se escriben dentro del SQL: se calculan en VBA y se pasan por la función, para que sea la hora del puesto.
- Arreglar el formato corrige datos que antes se guardaban mal. Se anota en la issue de cada aplicación como corrección, no como regresión.
- Si el ensayo obliga a usar parámetros, esta decisión se sustituye y el cambio queda limitado a esa función de cada aplicación.
