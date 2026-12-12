type: minor

El contenedor hermano `<repo>-worktrees/<nombre>` sigue siendo el layout por defecto. Se documenta la excepción opt-in por repositorio `<checkout>/.wt/<nombre>` con `wt-new` (team-skills#1995, infra#503): solo si el repo lo pidió y pasó el A/B de sus gates; no migra worktrees existentes; no existe en admCasa; y la raíz de sesión nunca es el contenedor.
