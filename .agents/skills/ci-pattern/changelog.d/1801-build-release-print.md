type: patch

`build_release_image.py` (`assets/image-provenance`) vuelve a imprimir el comando de build con prefijo `$ ` y la salida del motor por stdout, para que el log guardado muestre cómo se construyó la imagen. El mensaje final sugiere `--tag <tag>` en lugar de `--current-from-cluster`. Es el arreglo de cadete#1309, que la propagación 6334711a había revertido en cadete (team-skills#1801).
