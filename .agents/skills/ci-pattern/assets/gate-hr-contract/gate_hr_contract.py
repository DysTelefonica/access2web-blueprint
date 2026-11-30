"""#1755 (paso a): contrato gate -> HR -> ruta, con ratchet de solo reducir.

Cada gate distribuido (`assets/<carpeta>/check_*.py`) de la skill se mide con
tres reglas, y cada incumplimiento es una clave `<ruta>|<tipo>`:

- `sin-hr`: el código del gate no cita ninguna HR.
- `hr-inexistente:HR-n`: cita una HR que SKILL.md no define como entrada.
- `ruta-no-citada`: ningún bloque de HR de SKILL.md cita la ruta del gate.

`baseline.json` lista los incumplimientos de hoy. Uno que no está en el baseline
es nuevo y falla. Uno que está en el baseline y ya no existe también falla hasta
quitarlo: el baseline solo se reduce (ratchet shrink-only, HR-15).
"""

import re
from pathlib import Path

GATE_GLOB = "assets/*/check_*.py"
HR_HEADING = re.compile(r"^\s*-\s+\*\*(HR-\d+(?:\.\d+)*)\b")
HR_TOKEN = re.compile(r"\bHR-\d+(?:\.\d+)*\b")
OTHER_ENTRY = re.compile(r"^\s*-\s+\*\*")


def defined_hrs(skill_text):
    """Identificadores de las entradas HR de SKILL.md (`- **HR-n — ...**`)."""
    found = set()
    for line in skill_text.splitlines():
        match = HR_HEADING.match(line)
        if match:
            found.add(match.group(1))
    return found


def hr_blocks(skill_text):
    """Texto de cada entrada HR: desde su línea hasta la siguiente entrada o título."""
    blocks = []
    current = None
    for line in skill_text.splitlines():
        if HR_HEADING.match(line):
            current = [line]
            blocks.append(current)
        elif line.startswith("#") or OTHER_ENTRY.match(line):
            current = None
        elif current is not None:
            current.append(line)
    return ["\n".join(block) for block in blocks]


def violations(root):
    """Conjunto de claves `<ruta>|<tipo>` de los incumplimientos de la skill en `root`."""
    root = Path(root)
    skill_text = (root / "SKILL.md").read_text(encoding="utf-8")
    defined = defined_hrs(skill_text)
    blocks = hr_blocks(skill_text)
    found = set()
    for gate in sorted(root.glob(GATE_GLOB)):
        rel = gate.relative_to(root).as_posix()
        source = gate.read_text(encoding="utf-8", errors="replace")
        cited = set(HR_TOKEN.findall(source))
        if not cited:
            found.add(f"{rel}|sin-hr")
        for hr in sorted(cited - defined):
            found.add(f"{rel}|hr-inexistente:{hr}")
        if not any(rel in block for block in blocks):
            found.add(f"{rel}|ruta-no-citada")
    return found


def new_violations(current, baseline):
    """Incumplimientos que no están en el baseline: fallan."""
    return set(current) - set(baseline)


def stale_violations(current, baseline):
    """Entradas del baseline que ya no se cumplen: fallan hasta quitarlas."""
    return set(baseline) - set(current)
