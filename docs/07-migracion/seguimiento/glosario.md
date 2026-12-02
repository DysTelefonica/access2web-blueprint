# Glosario del seguimiento

Términos que aparecen en los informes del seguimiento, explicados sin tecnicismos.

| Término | Qué significa |
|---|---|
| Aplicación (o front) | Cada una de las herramientas Access que usan las personas: Expedientes, No Conformidades, HPS, etc. Es la parte con pantallas y botones. |
| Base de datos (o backend) | El fichero donde la aplicación guarda sus datos. Hoy son ficheros de Access repartidos por la red; en el destino será una única base PostgreSQL. |
| PostgreSQL | El sistema de base de datos de destino. Sustituye a los ficheros de Access y permite que varias personas trabajen a la vez con seguridad. |
| Citrix | El servidor donde se publicarán las aplicaciones. Cada persona las abre desde su equipo, pero se ejecutan en ese servidor, junto a los datos. |
| Saneamiento | Preparar cada aplicación para que funcione igual en Citrix y con PostgreSQL, sin cambiar lo que ve el usuario. |
| Arnés de pruebas | El mecanismo que permite probar una aplicación de forma automática, sin que una persona tenga que pulsar los botones uno a uno. |
| Control del backend activo | La aplicación puede elegir con qué datos trabaja (los reales, los de pruebas o una copia aislada) sin tocar el programa. Así se prueba sin riesgo de estropear los datos reales. |
| Pruebas de extremo a extremo | Pruebas que recorren una tarea completa, como lo haría un usuario: abrir, rellenar, guardar y comprobar el resultado. |
| Base de ensayo | Una copia de los datos cargada en un PostgreSQL de pruebas, con la misma forma que tendrá el definitivo. Cada aplicación tiene la suya. |
| Entorno de prueba listo («carpeta lista») | La aplicación ya tiene preparada su copia conectada a la base de ensayo; solo falta pasar sus pruebas contra ella. |
| Certificación | La aplicación pasa todas sus pruebas contra la base de ensayo de PostgreSQL. Es la señal de que está lista para el cambio. |
| Certificada salvo el correo | Ha pasado todas las pruebas menos las del envío de correos, que dependen de la cola de correo (ver abajo). |
| Cola de correo | Las aplicaciones no envían los correos directamente: los dejan en una bandeja común y un servidor los envía después. Hoy cada aplicación pone ella misma el número de cada mensaje; con PostgreSQL ese número tiene que darlo la propia base de datos, o dos aplicaciones podrían usar el mismo. Una aplicación está «lista para la cola de correo» cuando ya deja que la base ponga ese número. Cuando lo estén todas las que envían correo (once), se cambia la bandeja común. |
| Fase 0 | El inventario inicial: qué aplicaciones hay, qué datos usan y qué hay que corregir en cada una. |
| Comprobaciones | La lista de 22 puntos que se revisan en cada aplicación (fase 0, PostgreSQL, Citrix y certificación). |
| Sin medir | Todavía no se ha comprobado. No significa que esté mal: significa que aún no hay evidencia. |
| Hallazgo | Algo que se descubre al probar contra PostgreSQL y que afecta a varias aplicaciones. Queda registrado con su solución, y se indica si obliga a revisar las ya certificadas. |
| Hito | El mes previsto para que una aplicación termine su saneamiento. |
| Versión en curso | El conjunto de cambios de una aplicación que se está preparando y que aún no ha llegado a los usuarios. |
| Producción | La versión que usan las personas en su trabajo diario, con los datos reales. |
| Issue | Una tarea registrada, con su descripción y su seguimiento. |
| PR (petición de cambio) | Un cambio concreto, revisado y probado antes de incorporarse. Cada PR fusionada es un cambio terminado. |
