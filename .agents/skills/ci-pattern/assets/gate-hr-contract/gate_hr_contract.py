"""#1755: contrato gate -> HR -> ruta -> mensajes, con ratchet de solo reducir.

Cada gate distribuido (`assets/<carpeta>/check_*.py`) de la skill se mide con
estas reglas, y cada incumplimiento es una clave `<ruta>|<tipo>`:

- `sin-hr`: el gate no declara exactamente una HR (`GATE_HR = "HR-n"`, un
  literal a nivel de módulo).
- `hr-inexistente:HR-n`: declara o cita una HR que SKILL.md no define como entrada.
- `ruta-no-citada`: la entrada de la HR declarada en SKILL.md no cita la ruta del gate.
- `ruta-declarada-distinta`: `GATE_RUTA` no es la ruta real del gate.
- `cita-distinta`: el gate no define `_cita`, o la define distinta del texto
  canónico (`CITA_SOURCE`): es la función que antepone la HR y la ruta.
- `salida-sin-cita:L<n>`: un `print(...)` del gate no pasa su mensaje por
  `_cita(...)` ni lleva la marca `# sin-cita: <motivo>` (salida que no es un
  error ni un hallazgo: éxito, aviso que no bloquea, sobre JSON).
- `hallazgos-sin-cita`: un gate de librería (sin `main`) no decora su `check`
  con `@_cita_hallazgos`, así que sus hallazgos saldrían sin la HR ni la ruta.

`baseline.json` lista los incumplimientos de hoy. Uno que no está en el baseline
es nuevo y falla. Uno que está en el baseline y ya no existe también falla hasta
quitarlo: el baseline solo se reduce (ratchet shrink-only, HR-15).
"""

import ast
import re
from pathlib import Path

GATE_GLOB = "assets/*/check_*.py"
HR_HEADING = re.compile(r"^\s*-\s+\*\*(HR-\d+(?:\.\d+)*)\b")
HR_TOKEN = re.compile(r"\bHR-\d+(?:\.\d+)*\b")
HR_DECLARED = re.compile(r"^HR-\d+(?:\.\d+)*$")
OTHER_ENTRY = re.compile(r"^\s*-\s+\*\*")
EXEMPT_MARK = re.compile(r"#\s*sin-cita:\s*\S")

# Texto canónico de `_cita`: cada gate lo lleva idéntico (los gates se copian
# sueltos a los consumers, así que no comparten módulo).
CITA_SOURCE = '''def _cita(mensaje):
    """#1755: antepone la HR y la ruta del gate a un mensaje de error o hallazgo."""
    prefijo = f"[{GATE_HR} {GATE_RUTA}]"
    texto = str(mensaje)
    return texto if texto.startswith(prefijo) else f"{prefijo} {texto}"
'''


def defined_hrs(skill_text):
    """Identificadores de las entradas HR de SKILL.md (`- **HR-n — ...**`)."""
    found = set()
    for line in skill_text.splitlines():
        match = HR_HEADING.match(line)
        if match:
            found.add(match.group(1))
    return found


def hr_block_pairs(skill_text):
    """Pares (HR, texto) de cada entrada HR: desde su línea hasta la siguiente entrada o título."""
    blocks = []
    current = None
    for line in skill_text.splitlines():
        match = HR_HEADING.match(line)
        if match:
            current = (match.group(1), [line])
            blocks.append(current)
        elif line.startswith("#") or OTHER_ENTRY.match(line):
            current = None
        elif current is not None:
            current[1].append(line)
    return [(hr, "\n".join(lines)) for hr, lines in blocks]


def _module_assignments(tree, name):
    """Valores asignados a `name` a nivel de módulo (`name = <valor>`)."""
    return [
        node.value
        for node in tree.body
        if isinstance(node, ast.Assign)
        and any(isinstance(target, ast.Name) and target.id == name for target in node.targets)
    ]


def _literal(node):
    return node.value if isinstance(node, ast.Constant) and isinstance(node.value, str) else None


def declared_hr(tree):
    """La HR que declara el gate, o None si no declara exactamente una."""
    values = _module_assignments(tree, "GATE_HR")
    declared = _literal(values[0]) if len(values) == 1 else None
    return declared if declared and HR_DECLARED.match(declared) else None


def _decorated_with(function, name):
    return any(isinstance(d, ast.Name) and d.id == name for d in function.decorator_list)


def _uncited_prints(tree, source):
    """Líneas de los `print(...)` que ni pasan por `_cita` ni llevan la marca `# sin-cita:`."""
    source_lines = source.splitlines()
    lines = []
    for node in ast.walk(tree):
        if not (isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id == "print"):
            continue
        # Una llamada a `_cita` dentro del `print` basta: también cubre la
        # anotación `::error::{_cita(...)}` y el `_cita(x) if falla else x`.
        if "_cita(" in (ast.get_source_segment(source, node) or ""):
            continue
        if any(EXEMPT_MARK.search(line) for line in source_lines[node.lineno - 1:node.end_lineno]):
            continue
        lines.append(node.lineno)
    return sorted(lines)


def gate_violations(rel, source, defined, blocks):
    """Incumplimientos de un gate (`rel` es su ruta relativa a la skill)."""
    found = set()
    tree = ast.parse(source)
    declared = declared_hr(tree)
    if declared is None:
        found.add(f"{rel}|sin-hr")
    cited = set(HR_TOKEN.findall(source))
    for hr in sorted(cited - defined):
        found.add(f"{rel}|hr-inexistente:{hr}")
    if declared is not None and not any(rel in text for hr, text in blocks if hr == declared):
        found.add(f"{rel}|ruta-no-citada")
    ruta = _module_assignments(tree, "GATE_RUTA")
    if len(ruta) != 1 or _literal(ruta[0]) != rel:
        found.add(f"{rel}|ruta-declarada-distinta")
    cita = [n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name == "_cita"]
    canonical = ast.dump(ast.parse(CITA_SOURCE).body[0])
    if len(cita) != 1 or ast.dump(cita[0]) != canonical:
        found.add(f"{rel}|cita-distinta")
    for line in _uncited_prints(tree, source):
        found.add(f"{rel}|salida-sin-cita:L{line}")
    top = {n.name: n for n in tree.body if isinstance(n, ast.FunctionDef)}
    if "main" not in top and not ("check" in top and _decorated_with(top["check"], "_cita_hallazgos")):
        found.add(f"{rel}|hallazgos-sin-cita")
    return found


def violations(root):
    """Conjunto de claves `<ruta>|<tipo>` de los incumplimientos de la skill en `root`."""
    root = Path(root)
    skill_text = (root / "SKILL.md").read_text(encoding="utf-8")
    defined = defined_hrs(skill_text)
    blocks = hr_block_pairs(skill_text)
    found = set()
    for gate in sorted(root.glob(GATE_GLOB)):
        rel = gate.relative_to(root).as_posix()
        source = gate.read_text(encoding="utf-8", errors="replace")
        found |= gate_violations(rel, source, defined, blocks)
    return found


def new_violations(current, baseline):
    """Incumplimientos que no están en el baseline: fallan."""
    return set(current) - set(baseline)


def stale_violations(current, baseline):
    """Entradas del baseline que ya no se cumplen: fallan hasta quitarlas."""
    return set(baseline) - set(current)
