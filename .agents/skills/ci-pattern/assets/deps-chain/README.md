# deps-chain

Gate `check_deps_chain.py` (HR-76): el manifiesto de dependencias y sus locks se mueven juntos. Solo stdlib y sin red (ejecuta `uv export --frozen` sobre el `uv.lock` local); recibe la lista de ficheros cambiados del PR (`--changed-files`) y opcionalmente la copia base (`--base-repo`).

## Qué comprueba

1. **Manifiesto → locks (#1181, #1693, #1848).** Si el PR cambia un `pyproject.toml` con dependencias, cada lock de su directorio que resuelve lo que el bump cambia debe cambiar también. Rojo (exit 1) si no.
2. **Lock → lock (#1951).** Si el PR cambia `uv.lock` o un `requirements*.lock`, el gate exporta el `uv.lock` de ese directorio con `uv export` (el mismo comando de #1848: se ejecuta el comando de la cabecera del lock derivado tal cual, p. ej. `--only-group dev`, `--group dev` o `--no-dev --extra web`; sin cabecera, `--extra dev` si el nombre contiene `dev` y `--no-dev` en el resto) y compara cada `paquete==versión` con el lock derivado. El hallazgo nombra el lock, el paquete, las dos versiones y el comando que lo regenera.

## Modos (`--mode warn|enforce`)

| Situación | `warn` (por defecto) | `enforce` |
|---|---|---|
| Locks sincronizados | 0 | 0 |
| Lock derivado desfasado | `aviso: ...` en stderr, exit 0 | exit 1 |
| `uv` ausente | «falta uv: no se comprueba la sincronía entre locks (HR-76)», exit 0 | mismo mensaje, exit 2 |
| `uv` presente pero `uv export` falla (p. ej. `uv.lock` corrupto) | exit 2 | exit 2 |

Un `uv export` que falla es una medición rota (fail-closed, HR-3), no «falta uv»: sale 2 en ambos modos con el mensaje de uv y el nombre del lock.

## Adopción

1. Instale la `uv` fijada en el job que ejecuta el gate.
2. Pase `--mode enforce` al gate cuando el consumer quiera que un desfase sea rojo. La línea del workflow del consumer es la única fuente del modo, junto a `--changed-files` y `--base-repo`:

```
python3 .agents/skills/ci-pattern/assets/deps-chain/check_deps_chain.py --changed-files changed.txt --base-repo base --mode enforce
```

El modo va solo por CLI, por el mismo canal que `--changed-files` y `--base-repo`: no hay parámetro P<NN> ni fichero de config (decisión del coordinador, #1951).

**Regla para locks sin cabecera (#1959).** El gate usa la cabecera del lock derivado como fuente de verdad. Un lock sin cabecera se exporta con `--extra dev` si su nombre contiene `dev`. Si el lock de desarrollo se generó con `--only-group dev` o `--group dev`, debe llevar su cabecera (la que escribe `uv export`): sin ella, el gate exporta `--extra dev`. Si el proyecto no define ese extra, según la versión de uv y el proyecto, uv falla (exit 2, HR-3) o exporta sin el grupo dev (desfase falso). El remedio es la cabecera del lock.
