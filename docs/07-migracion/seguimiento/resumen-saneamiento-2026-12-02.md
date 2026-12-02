# Resumen del saneamiento para dirección

> Foto fija con corte del 2 de diciembre de 2026 (#1903). La fuente viva es el informe semanal y `saneamiento-por-aplicacion.json`; este documento no se actualiza.

**Para qué es el saneamiento**

El objetivo es que todas las aplicaciones Access actuales puedan funcionar en el entorno de destino:
- las aplicaciones y la Lanzadera en un Windows Server publicado en Citrix;
- los datos en PostgreSQL, en una máquina Linux.

Esta fase termina cuando todas las aplicaciones están preparadas para ese entorno. Después se prueban completas contra un PostgreSQL de pruebas, se cargan los datos reales y se cierra el acceso actual. A partir de ahí, las aplicaciones web sustituyen una a una a su aplicación Access, cada una tras su UAT.

**Cómo se sabe que una aplicación está lista**

Tenemos montado un PostgreSQL de ensayo con la misma forma de tablas que las bases actuales. Cada aplicación tiene su propia base de ensayo, cargada con una copia de los datos de referencia y con los recuentos comprobados: cero diferencias.

Una aplicación queda certificada cuando su batería de pruebas y sus pruebas de extremo a extremo pasan en verde contra esa base. Cada aplicación se revisa con 22 comprobaciones en cuatro bloques:
- la preparación de la fase 0;
- la compatibilidad con PostgreSQL (12 comprobaciones);
- el funcionamiento en Citrix;
- la certificación.

**Estado por aplicación**

| Aplicación | Hito | Compatibilidad con PostgreSQL | Certificación |
|---|---|---|---|
| Lanzadera | enero 2027 | 0 de 12 | pendiente |
| Expedientes | enero 2027 | 0 de 12 | pendiente |
| Condor | enero 2027 | 0 de 12 | pendiente (en curso, es la prioridad) |
| Seguridad | enero 2027 | 0 de 12 | pendiente |
| Gestión de Riesgos | febrero 2027 | 0 de 12 | pendiente |
| No Conformidades | febrero 2027 | 1 de 12 | certificada salvo el correo |
| HPS | febrero 2027 | 0 de 12 | entorno de prueba listo |
| Solicitudes HPS | febrero 2027 | 1 de 12 | entorno de prueba listo |
| Registro | febrero 2027 | 0 de 12 | pendiente |
| AGEDYS ECO | marzo 2027 | 7 de 12 | entorno de prueba listo |
| AGEDYS Técnico | marzo 2027 | 1 de 12 | entorno de prueba listo |
| Brass | marzo 2027 | 0 de 12 | pendiente |
| Gestión Contratos | sin fecha | 0 de 12 | pendiente |
| SICA | sin fecha | 0 de 12 | no puede certificarse todavía |
| Automatización (servidor) | sin fecha | sin medir | no aplica |

Cómo leer la tabla:
- **Cuenta solo lo que tiene evidencia.** Una cifra baja casi siempre significa que esas comprobaciones están todavía sin medir, no que hayan fallado. Lo no medido sale como «sin medir», nunca como un cero inventado.
- **Orden de prioridad** fijado por la dirección: primero Condor; después Lanzadera, Expedientes, Gestión de Riesgos, No Conformidades, Solicitudes HPS y HPS.

**Lo más relevante de estas semanas**

- **Primera aplicación preparada en producción.** AGEDYS ECO salió a producción el 1 de diciembre (versión 2026-004) y ya da de alta los registros de una forma que vale igual con la base actual y con PostgreSQL. Es la primera de la flota.
- **Primera certificación.** No Conformidades pasó su batería contra PostgreSQL. La excepción es el correo, que depende de una pieza común aún en curso. Tiene además una reserva acotada que se comprobará en el ensayo de Citrix.
- **Ensayo de PostgreSQL construido.** Las nueve bases de ensayo de las aplicaciones pendientes están cargadas y con los recuentos comprobados. Cada aplicación prueba en su propia base, sin interferir con las demás.
- **Lo que se va aprendiendo queda registrado.** Llevamos 21 hallazgos de las pruebas reales (por ejemplo, cómo guarda Access los campos Sí/No, o el límite de longitud de la cadena de conexión). Cada hallazgo indica si obliga a revisar las aplicaciones ya certificadas.
- **Reglas para el trabajo nuevo.** Cuando una aplicación ya saneada recibe una mejora o una corrección, no puede volver a romper la compatibilidad con PostgreSQL. Esa regla ya está escrita para quienes trabajan en el proyecto y se está extendiendo a todas las aplicaciones de la flota.
- **Alcance.** AGEDO deja de formar parte de la flota, por decisión del 1 de diciembre. Su base de datos se mantiene porque otras aplicaciones usan sus tablas.

**Decisiones o riesgos que conviene que la dirección conozca**

- **Sin fecha todavía:** Gestión Contratos, SICA y Automatización necesitan una decisión.
- **SICA:** no puede certificarse mientras no tenga repositorio, entorno de pruebas ni una base controlada.
- **Correo:** la certificación completa de las aplicaciones que envían correo espera a que se termine la pieza común del correo.

**Dónde está todo**

El detalle, con la evidencia enlazada de cada aplicación, está en el informe semanal del 2 de diciembre:
[semanal/2026-12-02.html](semanal/2026-12-02.html)

Para el seguimiento técnico:
- el ensayo de PostgreSQL: https://github.com/DysTelefonica/access2web-blueprint/issues/1854
- la matriz por aplicación: https://github.com/DysTelefonica/access2web-blueprint/issues/1856
- el registro de hallazgos: [hallazgos-saneamiento.md](../hallazgos-saneamiento.md)
