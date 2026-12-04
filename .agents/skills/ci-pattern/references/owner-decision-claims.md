# HR-94: afirmaciones de decisión del dueño con enlace al registro (#1924)

Regla: una línea del cuerpo del PR, o de un fragmento `changelog.d/*.md` cambiado en el PR, que afirme una decisión del dueño debe llevar en esa misma línea un enlace al registro. Sin enlace, el gate `assets/pr-contract/check_pr_contract.py` bloquea (fallo cerrado, HR-3). Origen: DysTelefonica/team-skills#1919 (#1873) afirmó «aceptado por el dueño» sin constar en ningún registro.

## Afirmaciones que cuentan

- Español, con variantes de género, número y ñ/n: «aceptado/aprobado/decidido por el dueño (la dueña, los, las)», «decisión del dueño», «el dueño acepta/aprueba/decide». Acepta «dueno» sin ñ.
- Inglés: «owner accepted/approved/decided», «owner's decision».

## Enlaces al registro (en la misma línea)

- URL de GitHub de issue, PR, discussion o comentario.
- `#N` o `OWNER/REPO#N`.
- Id de coord: `AAAAMMDDTHHMMSSZ-N`.

## Excepciones

- «pendiente del dueño» y «pending owner» nunca se bloquean.
- No cuentan: comentarios HTML (`<!-- … -->`, que dejan las plantillas) ni bloques delimitados por ```.
- Sí cuentan: las citas con `>`.

## Tests (`assets/pr-contract/tests/test_owner_decision_claims.py`)

| Test | Caso | Resultado |
|---|---|---|
| T1 | afirmación sin enlace en el cuerpo | bloquea |
| T2 | la misma con URL de GitHub | pasa |
| T3 | la misma con `#N` | pasa |
| T4 | la misma con id de coord | pasa |
| T5 | «pendiente del dueño» / «pending owner» | pasa |
| T6 | afirmación sin enlace en un fragmento `changelog.d/*.md` cambiado | bloquea |
| T7 | fragmento no cambiado en el PR | no se mide |
| T8 | afirmación dentro de un comentario HTML | no cuenta |
| T9 | afirmación dentro de un bloque ``` | no cuenta |
| T10 | afirmación citada con `>` | bloquea |
| T11 | variantes sin ñ y en inglés | bloquean |
| T12 | «el dueño aprobó», «el dueño lo aceptó», «el dueño ya decidió», «el dueño ha aprobado», «lo aceptó el dueño», «aprobado (por el dueño)» | bloquean; con `#N` pasan |
| T13 | «el dueño no ha decidido» | bloquea; con «pendiente del dueño» pasa |

El mensaje nombra HR-94, el número de línea y el fichero o «el cuerpo del PR».

## Límites

- El gate lee el fragmento completo del working tree de la PR, no solo las líneas añadidas.
- Si el PR no trae `--changed-files`, no se miden los fragmentos; el cuerpo sí se mide.
- Aplica a Dependabot igual que a cualquier PR: su cuerpo no dice «dueño».
- La regla de conducta para agentes va aparte, en `agent-operating-rules` (infra#398, HR-20).
