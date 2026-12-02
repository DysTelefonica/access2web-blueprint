# Resumen del saneamiento para dirección

[Ampliar la vista: índice del seguimiento](index.html) · [Glosario: qué significa cada término](glosario.html)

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

**El saneamiento va por etapas, y la primera es la base**

Ninguna aplicación se puede cambiar con seguridad sin poder probarla antes. Por eso el saneamiento de cada aplicación sigue estas etapas, en este orden:

1. **Arnés de pruebas y control del backend activo.** La aplicación se puede probar de forma automática y elige con qué datos trabaja (producción, pruebas o una copia aislada) sin tocar el código. Es la base: sin ella no se puede cambiar nada sin riesgo de romper producción.
2. **Pruebas de lo que ya hace.** Antes de tocar nada, se escriben las pruebas que fijan el comportamiento actual, hasta las de extremo a extremo.
3. **Saneamiento.** Se corrige lo que no es compatible con PostgreSQL o con Citrix. Cada corrección lleva su prueba.
4. **Certificación.** La batería completa pasa contra la base de ensayo de PostgreSQL.

La mayoría de las aplicaciones **no tenía la etapa 1** al empezar: no tenían pruebas automáticas ni forma de elegir el backend. Construirla ha sido la mayor parte del trabajo de estas semanas. La tabla de compatibilidad con PostgreSQL de más abajo mide solo las etapas 3 y 4, y por eso sus cifras todavía son bajas aunque el trabajo hecho sea mucho.

**Punto de partida y trabajo hecho por aplicación**

| Aplicación | Al empezar | Ahora | PRs fusionadas | Issues cerradas |
|---|---|---|---|---|
| AGEDYS ECO | sin pruebas ni control de backend | pruebas de extremo a extremo y control del backend activo; en producción desde el 1 de diciembre con las altas preparadas para PostgreSQL | 26 | 21 |
| AGEDYS Técnico | sin pruebas ni control de backend | pruebas de extremo a extremo y control del backend activo (versión 2026-003 en curso) | 13 | 30 |
| HPS | sin pruebas ni control de backend | pruebas de extremo a extremo y control del backend activo (versión 2026-006 en curso) | 5 | 1 |
| Solicitudes HPS | sin pruebas ni control de backend | pruebas y control del backend activo, en la versión publicada desde el 25 de noviembre | 49 | 12 |
| Brass | sin pruebas ni control de backend | pruebas y control del backend activo en la versión 2026-004, pendiente de publicar | 0 (trabajo en la rama de la versión) | 1 |
| Condor | control de backend, sin pruebas | arnés y pruebas (85 ficheros de pruebas) en la versión 2026-007 en curso; en certificación | 11 | 1 |
| Gestión de Riesgos | control de backend, sin pruebas | arnés y pruebas (28 ficheros de pruebas) en la versión 2026-008.2 en curso | 22 | 6 |
| Expedientes | ya tenía pruebas y control de backend | saneamiento en curso; base de ensayo lista | 33 | 53 |
| No Conformidades | ya tenía pruebas y control de backend | certificada salvo el correo | 23 | 15 |
| Lanzadera | ya tenía pruebas y control de backend | saneamiento en curso; base de ensayo lista | 5 | 7 |
| Seguridad | sin pruebas ni control de backend | etapa 1 por empezar; base de ensayo lista | 0 | 0 |
| Registro | sin pruebas ni control de backend | etapa 1 por empezar; base de ensayo lista | 0 | 0 |
| Gestión Contratos | sin pruebas ni control de backend | etapa 1 por empezar; base de ensayo lista | 0 | 0 |
| SICA | sin repositorio | no puede empezar hasta tener repositorio y backend controlado | — | — |

En total, desde el 1 de noviembre: **187 PRs fusionadas y 147 issues cerradas** en las aplicaciones, más 187 PRs en el repositorio de coordinación (herramientas del ensayo, inventario de la fase 0, decisiones y seguimiento). Las PRs no cuentan las de propagación automática de las reglas del equipo.

**Estado de la compatibilidad con PostgreSQL y de la certificación**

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

Cómo leer esta tabla:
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
