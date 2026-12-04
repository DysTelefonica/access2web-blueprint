type: patch

El detective post-push reconoce la PR que fusiona la ronda de propagacion, y deja de abrir un incidente en cada ronda (#1873). La ronda fusiona su PR (fusion inmediata si la base no exige checks; `--auto` si los exige) y lo firma la cuenta con la que corre: ese merge no cumple ni la ruta del actor (`governed_path.actors`) ni la de la firma (`Merge PR #N (governed merge)`), asi que el detective lo tratava como una violacion del camino gobernado. Ocurrio dos veces en cadete (#1398 y #1410).

**La clave que lee el detective.** `governed_path.propagation_branches` en `.github/host-contract.json`: una lista de nombres de rama, junto a las que ya viven en `governed_path`. Sin la clave, o con la lista vacia, el detective se comporta como antes (fail-closed, ninguna excepcion).

**Las dos condiciones de la via.** La CABEZA de la PR tiene que ser una de las ramas declaradas y la BASE tiene que ser una rama protegida por el contrato; ademas, la rama de la cabeza tiene que estar en el mismo repositorio que el push (un fork con una rama de ese nombre no es la propagacion) y la PR tiene que exponer un commit de merge resoluble. Lo que no se puede resolver no vale: la duda no es un verde (HR-3).

El ACTOR no es una condicion: la ronda corre con la cuenta del administrador de la sesion, que fusiona otras cosas; exigirlo no cerraria ninguna puerta y abriria otra. Lo que se exige es la rama que declara el contrato. La via relaja SOLO el camino gobernado: los checks exigidos se siguen midiendo igual, y un PR normal fusionado por una cuenta fuera de `actors` y sin la firma sigue abriendo incidente.

**Lo que tiene que escribir el propagador.** El detective corre en la CI del consumer y no puede leer `fleet/registry.json`, asi que la rama de la bot la declara el contrato del host. El propagador ya la conoce (`bot_branch` de la entrada del registro) y ya escribe y re-sella `.governance-manifest.json` en el consumer, asi que es quien puede anadir la clave y re-sellar. El punto exacto, en `scripts/propagate-team-skills.ps1`:

- el bucle por consumer es `foreach ($r in $loopRepos) {` (linea 2111) y la rama de la bot ya esta ahi como `$bot = $r.bot_branch` (lineas 2313 y 2389);
- la escritura va en el bloque `Step 5b: re-sello del manifiesto de gobierno` (linea 2855), al empezar, antes de que `$writtenPaths` (linea 2865) se complete: sobre `Join-Path $consumerPath '.github/host-contract.json'`, anadir `governed_path.propagation_branches` con la lista de la bot (`$bot`, y `$bot-vendored` si el consumer la usa) SOLO si la clave no esta ya, conservando el resto del JSON;
- si el consumer sella ese fichero, `.github/host-contract.json` tiene que entrar en `$writtenPaths` para que el `manifest seal` de la linea 2921 recalcule su hash, y en `Step 6: stage owned surfaces` (linea 2985) su `git add -- '.github/host-contract.json'`, junto al `git add` de la linea 2993;
- la escritura tiene que ser idempotente: la ronda siguiente no debe volver a tocar el contrato.

Aviso: `.github/**` nunca es payload (`Test-PropagationPayloadPath`), asi que el PR de propagacion que anade la clave por primera vez no pasa por la via rapida y corre el CI entero. Es un cambio de una vez por consumer; las rondas siguientes no tocan el contrato y si pasan por la via rapida.
