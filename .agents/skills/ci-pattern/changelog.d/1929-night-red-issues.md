type: minor

La noche en rojo abre una issue prioritaria por cada job en rojo, incluido `candidate`, desde el job `report` (`red_issues.py`, #1929). Si ya hay una abierta con el mismo título, comenta el run y el sha en vez de abrir otra. Una noche verde solo comenta las issues abiertas de ese flujo, y nunca cierra. El coordinador triagea y relanza; ya no crea la issue a mano (`park-issues.md`). Un fallo de `report` no cambia el deploy.
