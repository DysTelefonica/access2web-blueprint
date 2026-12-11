# Ficha de capacidad web

Fichero: `docs/07-migracion/catalogo/<app>/capacidades/<capacidad>.md`. Una capacidad equivale a un futuro cambio de OpenSpec `<app>-web-<capacidad>`; allí los requisitos pasarán a `specs/<capacidad>.md`. Idioma: castellano formal, mensajes literales entre comillas.

## Cabecera
Capacidad, prioridad (usuarios que mantienen sus funciones, frecuencia citada), funciones (`ids`), dependencias de otras capacidades, roles.

## Requisitos (uno por función que se queda)
`### Requirement: <ID> — <nombre>` con «El sistema MUST …» y, debajo, `#### Scenario:` en GIVEN/WHEN/THEN: camino feliz, cada validación con su mensaje exacto, permiso ausente y caso límite. Cada escenario sirve de prueba de aceptación.

## Datos
| Dato legacy (tabla.campo) | Esquema `<app>_legacy` (tabla.columna) | Lectura/escritura | Observación o hueco |
| --- | --- | --- | --- |

## Pantallas (estructura, no diseño)
Por pantalla: puntos de entrada, pasos del flujo; campos (etiqueta, tipo, obligatorio, validación); acciones; necesidades de listado, búsqueda y filtro; estados vacío, cargando, error y éxito con su texto exacto; permisos por rol.

## Referencias legacy
`ruta:línea` de formulario, manejadores y módulos a consultar.

## Preguntas abiertas
Del propietario, del dominio y de diseño (para la fase de UI/UX).
