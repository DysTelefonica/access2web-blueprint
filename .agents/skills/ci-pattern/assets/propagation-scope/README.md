# propagation-scope — ¿el PR solo trae payload de la propagación?

`classify_propagation.py` publica `payload_only=true|false` en `$GITHUB_OUTPUT`
para que el CI del consumer corra un job trivial cuando el PR de la ronda de
`scripts/propagate-team-skills.ps1` solo trae payload del catálogo (#1865). La
regla es la del propagador (`Test-PropagationPayloadPath` y
`Test-PropagationPrAutoMergeable`) e incluye el canon `.agents/skills/ci-pattern/**`
(S5, decisión del dueño, 2026-12-02).

El job, la política del agregador y la lista completa de rutas están en
`references/propagation-fast-path.md`. En resumen:

- `true` solo en `pull_request` desde la `bot_branch` (o `-vendored`) del mismo
  repositorio hacia la `active_branch`, con una lista no vacía de ficheros del
  payload: `.agents/skills/**`, `.team-skills.yaml`, `.governance-manifest.json`,
  `CLAUDE.md`, el `agents_md_path` (`--agents-md-path`, `AGENTS.md` por
  defecto), el documento operativo si se indica y `skills/**` solo como baja.
- `false` con exit 0 en cualquier otro PR o evento (`push`, `merge_group`...),
  con el motivo en la línea que imprime.
- exit 2 sin salida si falta una entrada o la lista (`gh api
  repos/O/R/pulls/N/files --paginate`) no se puede leer o no tiene esa forma.

Pruebas: `python3 tests/test_classify_propagation.py` (stdlib).
