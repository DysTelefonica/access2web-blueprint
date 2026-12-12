type: minor

Retira `runner-controls/safe_merge.py`, un segundo camino de fusión (`PUT pulls/N/merge`) que se saltaba el gate (#1978). Ningún consumer lo ejecuta. Los helpers `gh api` que comparte `rerun_run.py` pasan a `runner-controls/gh_exec.py` sin cambio de comportamiento. Un guard (`tests/test_single_merge_path.py`) falla si aparece otro `pulls/<n>/merge` fuera de `check_governed_merge.py`.
