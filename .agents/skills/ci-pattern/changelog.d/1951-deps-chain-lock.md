type: minor

#1951: `assets/deps-chain/check_deps_chain.py` detecta ahora un `requirements*.lock` derivado desfasado cuando cambia `uv.lock` (exporta el `uv.lock` con el comando de #1848 y compara paquete a paquete), con `--mode warn|enforce` (`warn` por defecto: aviso y exit 0; `enforce`: exit 1). Sin `uv` sale 0 en `warn` y 2 en `enforce`, y un `uv export` fallido es una medición rota (exit 2 en ambos modos); el README nuevo documenta las fases y la adopción.
