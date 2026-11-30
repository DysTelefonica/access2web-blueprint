type: patch

Preflight local (#1735): `ci-pattern pr preflight` (general y `--draft`) avisa antes del push si la rama y la base tocan el mismo fichero de `.github/workflows/` desde el merge-base, y dice la acción (fusionar la base en la rama). Es un aviso: no bloquea. La detección sale del gate del merge (#783), ahora en `runner-controls/workflow_overlap.py`, y los dos usan la misma función. El preflight general la mide con `--base-ref`.
