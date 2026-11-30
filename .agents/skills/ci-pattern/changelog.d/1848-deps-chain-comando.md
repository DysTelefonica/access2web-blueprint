type: patch

El gate de la cadena de dependencias (HR-76) ya no muestra el comando de dev para cualquier lock (#1848, parte 1). Un `requirements*.lock` usa el comando de su cabecera, que `uv export` escribe al generarlo. Sin cabecera, un lock de desarrollo (`dev` en el nombre) exporta `--extra dev`, y el de runtime excluye el grupo `dev` con `--no-dev`. Tests: `TestRegenerationCommand` en `assets/deps-chain/tests/test_deps_chain.py`. El veredicto del gate no cambia: solo cambia el comando que nombra.
