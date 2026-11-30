type: major

#1817: `assets/runner-controls/safe_cleanup.py` ya no crea el bundle con toda la historia de la rama ni con el tope de 15 s de cualquier llamada a git, que en repos grandes (APAP_WEB) agotaba el tiempo y dejaba un `.bundle.lock` a medias. Ahora el bundle lleva solo los commits que la rama activa no tiene, con `origin/<rama activa>` como prerrequisito (si la rama no tiene ancestro común con ella, el bundle lleva la historia completa y se restaura por sí solo). El bundle tiene tope propio de 300 s, configurable con `SAFE_CLEANUP_BUNDLE_TIMEOUT`. Un bundle fallido no deja ni `.bundle` ni `.bundle.lock`.

Migración: para restaurar un bundle incremental hay que tener a mano la rama activa (`origin/<rama activa>`), porque el bundle la declara como prerrequisito.
