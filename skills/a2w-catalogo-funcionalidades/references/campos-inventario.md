# Campos del inventario por función

Formato de `docs/07-migracion/catalogo/<app>.json`: `app`, `nombre`, `fuente` (etiqueta y commit), `version`, `fecha`, `areas[{id, nombre}]`, `funciones[]`.

| Campo | Para quién | Contenido |
| --- | --- | --- |
| `id` | ambos | `<PREFIJO>-NNN`, estable y nunca renumerado. |
| `area`, `nombre`, `descripcion`, `donde` | usuarios | Lenguaje llano; `donde` es el camino de navegación. |
| `quien` | usuarios | Quién puede usarla. |
| `uso`, `avisos_uso` | usuarios | Señales de poco o ningún uso, en lenguaje llano. |
| `formulario`, `controles[{nombre, tipo, ubicacion}]` | técnica | Formulario y controles, con `ruta:línea`. |
| `manejadores[{nombre, ubicacion}]` | técnica | Manejadores de evento con `ruta:línea`. |
| `datos` | técnica | Origen del registro y consultas. |
| `mensajes` | técnica | Validaciones y textos de MsgBox, literales. |
| `alcanzable` | técnica | Cómo se llega desde la navegación; «inalcanzable» si no hay camino. |
| `retirada` | técnica | Presente y verdadero si la función ya no existe en la etiqueta actual. |

Los campos técnicos no se muestran nunca a los usuarios. Si el generador no admite un campo (`alcanzable`, `retirada`), es una tarea pendiente.
