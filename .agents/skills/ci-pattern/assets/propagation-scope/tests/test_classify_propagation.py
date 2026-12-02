#!/usr/bin/env python3
# ci-pattern asset tests — vía rápida del PR de propagación (#1865, S3-S5)
"""Cada regla de ``classify_propagation.py`` a través de su CLI: la marca en
``$GITHUB_OUTPUT``, la línea con el motivo y el código de salida. Stdlib only."""

from __future__ import annotations

import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

SCRIPT = Path(__file__).resolve().parent.parent / "classify_propagation.py"
#: Respaldos de entorno del script: se quitan para no escribir en el GITHUB_OUTPUT real.
ENV_KEYS = ("GITHUB_EVENT_NAME", "GITHUB_HEAD_REF", "GITHUB_BASE_REF", "GITHUB_REPOSITORY",
            "GITHUB_OUTPUT", "HEAD_REPO", "BOT_BRANCH", "ACTIVE_BRANCH", "AGENTS_MD_PATH",
            "OPERATING_DOC_PATH", "PR_FILES")
PR = {"event": "pull_request", "head_ref": "skill-fleet/cadete", "head_repo": "o/cadete",
      "base_ref": "main", "base_repo": "o/cadete", "bot_branch": "skill-fleet/cadete",
      "active_branch": "main"}
NO_PR = dict.fromkeys(("head_ref", "head_repo", "base_ref", "bot_branch", "active_branch"))


def f(filename: str, status: str = "modified", previous: str | None = None) -> dict:
    item = {"filename": filename, "status": status}
    if previous is not None:
        item["previous_filename"] = previous
    return item


def run(items: object = None, raw: str | None = None, **overrides: str | None
        ) -> tuple[subprocess.CompletedProcess, str | None]:
    """Ejecuta el script en un directorio temporal; devuelve el proceso y GITHUB_OUTPUT."""
    opts = {**PR, **overrides}
    with tempfile.TemporaryDirectory() as tmp:
        output = Path(tmp) / "github_output"
        args = [sys.executable, str(SCRIPT), "--github-output", str(output)]
        if raw is not None or items is not None:
            files_path = Path(tmp) / "files.json"
            files_path.write_text(raw if raw is not None else json.dumps(items), encoding="utf-8")
            args += ["--files", str(files_path)]
        args += [a for k, v in opts.items() if v is not None for a in ("--" + k.replace("_", "-"), v)]
        env = {k: v for k, v in os.environ.items() if k not in ENV_KEYS}
        proc = subprocess.run(args, capture_output=True, text=True, encoding="utf-8", env=env)
        written = output.read_text(encoding="utf-8") if output.exists() else None
    return proc, written


UNSAFE = (".agents/skills/x/../../src/a.py", ".agents\\skills\\x.md", "/AGENTS.md",
          ".agents/skills/./x.md", ".agents/skills/.git/config")

#: (caso, ficheros, opciones, payload_only, texto del motivo).
CASES = [
    ("new skill", [f(".agents/skills/x/SKILL.md", "added"), f(".agents/skills/x/r/a.md", "added"),
                   f("AGENTS.md"), f(".team-skills.yaml")], {}, True, "4 ficheros"),
    ("ci-pattern canon S5", [f(".agents/skills/ci-pattern/assets/change-scope/classify_changes.py"),
                             f(".agents/skills/ci-pattern/SKILL.md")], {}, True, "payload"),
    ("manifest and CLAUDE.md", [f(".governance-manifest.json"), f("CLAUDE.md", "added")], {},
     True, "payload"),
    ("removed and renamed in .agents/skills",
     [f(".agents/skills/old/SKILL.md", "removed"),
      f(".agents/skills/new/SKILL.md", "renamed", ".agents/skills/old/x.md")], {}, True, "payload"),
    ("legacy skills/ removal", [f("skills/x/SKILL.md", "removed")], {}, True, "payload"),
    ("custom agents_md_path", [f("docs/AGENTS.md")], {"agents_md_path": "docs/AGENTS.md"},
     True, "payload"),
    ("CLAUDE.md with custom agents_md_path", [f("CLAUDE.md"), f("docs/AGENTS.md")],
     {"agents_md_path": "docs/AGENTS.md"}, True, "payload"),
    ("vendored bot branch", [f("AGENTS.md")], {"head_ref": "skill-fleet/cadete-vendored"},
     True, "payload"),
    ("operating doc given", [f("docs/operativa.md")], {"operating_doc": "docs/operativa.md"},
     True, "payload"),
    ("source file", [f("AGENTS.md"), f("src/app.py")], {}, False, "modified src/app.py"),
    ("workflow", [f(".github/workflows/ci.yml")], {}, False, ".github/workflows/ci.yml"),
    ("agents_md_path under .github", [f(".github/AGENTS.md")],
     {"agents_md_path": ".github/AGENTS.md"}, False, ".github/AGENTS.md"),
    ("root AGENTS.md with other agents_md_path", [f("AGENTS.md")],
     {"agents_md_path": "docs/AGENTS.md"}, False, "modified AGENTS.md"),
    ("operating doc not given", [f("docs/operativa.md")], {}, False, "docs/operativa.md"),
    ("legacy skills/ addition", [f("skills/x/SKILL.md", "added")], {}, False, "skills/x/SKILL.md"),
    ("rename from src into .agents/skills", [f(".agents/skills/x/app.py", "renamed", "src/app.py")],
     {}, False, "renamed src/app.py -> .agents/skills/x/app.py"),
    *((f"unsafe {p}", [f(p)], {}, False, p) for p in UNSAFE),
    ("unknown status", [f("AGENTS.md", "unchanged")], {}, False, "unchanged AGENTS.md"),
    ("more than five outside", [f(f"src/{i}.py") for i in range(7)], {}, False, "(+2 más)"),
    ("fork head repo", [f("AGENTS.md")], {"head_repo": "someone/cadete"}, False, "fork"),
    ("missing head repo", [f("AGENTS.md")], {"head_repo": ""}, False, "fork"),
    ("head not bot branch", [f("AGENTS.md")], {"head_ref": "feat/x"}, False, "feat/x"),
    ("base not active branch", [f("AGENTS.md")], {"base_ref": "develop"}, False, "develop"),
    ("empty list", [], {}, False, "diff vacío"),
    ("3000 files or more", [f(f".agents/skills/x/{i}.md") for i in range(3000)], {}, False, "3000"),
    *((event, None, {"event": event, **NO_PR}, False, event)
      for event in ("push", "merge_group", "workflow_dispatch", "schedule", "pull_request_target")),
]

#: (caso, ficheros, contenido crudo, opciones, texto en stderr).
USAGE = [
    ("invalid JSON", None, "[{not json", {}, "not valid JSON"),
    ("object page", None, '{"filename": "AGENTS.md"}', {}, "invalid file list"),
    ("no filename", None, '[{"status": "added"}]', {}, "invalid file list"),
    ("string entry", None, '["AGENTS.md"]', {}, "invalid file list"),
    ("bad previous", None, '[{"filename": "A", "status": "added", "previous_filename": 3}]', {},
     "invalid file list"),
    ("missing --files", None, None, {}, "--files"),
    ("unreadable --files", None, None, {"files": str(Path(tempfile.gettempdir()) / "no-such.json")},
     "cannot read --files"),
    ("missing --bot-branch", [f("AGENTS.md")], None, {"bot_branch": None}, "--bot-branch"),
    ("missing --event", [f("AGENTS.md")], None, {"event": None}, "--event"),
]


class TestClassifyPropagation(unittest.TestCase):
    def test_verdicts(self) -> None:
        for name, items, opts, expected, reason in CASES:
            with self.subTest(name):
                proc, written = run(items, **opts)
                value = "true" if expected else "false"
                self.assertEqual(proc.returncode, 0, proc.stderr)
                self.assertEqual(written, f"payload_only={value}\n")
                self.assertIn(f"payload_only={value}", proc.stdout)
                self.assertIn(reason, proc.stdout)
                self.assertEqual(proc.stderr, "")

    def test_gh_paginate_pages_and_slurp(self) -> None:
        pages = [[f("AGENTS.md")], [f(".agents/skills/x/SKILL.md")]]
        for raw in ("".join(json.dumps(p) for p in pages), json.dumps(pages)):
            with self.subTest(raw=raw):
                proc, written = run(raw=raw)
                self.assertEqual((proc.returncode, written), (0, "payload_only=true\n"), proc.stderr)

    def test_fail_closed(self) -> None:
        for name, items, raw, opts, needle in USAGE:
            with self.subTest(name):
                proc, written = run(items, raw=raw, **opts)
                self.assertEqual(proc.returncode, 2)
                self.assertIsNone(written)
                self.assertEqual(proc.stdout, "")
                self.assertIn(needle, proc.stderr)


if __name__ == "__main__":
    unittest.main()
