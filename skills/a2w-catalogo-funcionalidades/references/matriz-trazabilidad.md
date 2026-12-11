# Matriz de trazabilidad

Fichero: `docs/07-migracion/catalogo/<app>/matriz.md`, una fila por identificador, retiradas y depreciadas incluidas.

| Columna | Contenido |
| --- | --- |
| `id` | Identificador estable. |
| `decisión` | se queda, se depreca, desacuerdo o sin respuesta. |
| `quién y cuándo` | Nombres tal como los escribieron los usuarios y fecha de descarga; para decisiones del propietario, su fecha. |
| `comentarios` | Resumen con enlace al fichero de respuestas. |
| `ubicación Access` | Formulario y `ruta:línea` del manejador. |
| `capacidad` | Capacidad web asignada, o `—`. |
| `cambio OpenSpec / issue` | Enlace cuando exista; `—` mientras tanto. |
| `estado` | pendiente, especificada, en construcción, hecha o descartada. |
| `diseño elegido` | Quién, qué lámina y fecha, cuando los usuarios elijan en la fase de UI/UX; `—` hasta entonces. |

Las funciones depreciadas conservan su fila con quién y cuándo lo decidió, para que nadie las migre.
