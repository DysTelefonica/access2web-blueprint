type: patch

Desde el 2026-12-02 GitHub bloquea `pull_request_target` en los repositorios públicos, y en un consumer público el gate de contrato de PR no arranca. El patrón mantiene el disparador: la guía de adopción (`references/porting-guide.md`) documenta la política de eventos de Actions, acotada por `workflow_path` a los workflows de gate, que lo permite. La plantilla `pr-contract.yml.tmpl` lo cita. Los repos privados no necesitan nada.
