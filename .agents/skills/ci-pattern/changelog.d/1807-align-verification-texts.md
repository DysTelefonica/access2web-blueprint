type: patch

`AGENTS.md` alinea la sección «Verificaciones obligatorias» con la orden del dueño del 22-11 (agent-operating-rules HR-8): en local se corren los tests del área tocada, `ruff` y el frontmatter-validator, y la suite del propagador no se ejecuta en local porque la cubre el check remoto `propagate suite (#508, R4)` de la CI del PR. El comentario de `.github/workflows/main-pr-only.yml` deja de decir que el merge físico es decisión humana: desde #1799 rige la orden permanente de merge del coordinador. Solo son comentarios y prosa: la lógica del workflow no se toca (team-skills#1807).
