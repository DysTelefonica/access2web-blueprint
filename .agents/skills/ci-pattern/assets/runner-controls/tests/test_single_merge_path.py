#!/usr/bin/env python3
"""Un unico camino que fusiona por la API: `check_governed_merge.py` (#1978).

`safe_merge.py` fusionaba con `PUT pulls/N/merge` sin el gancho de solape ni el resto de
`gate_findings`: un segundo camino que se saltaba el gate. El guard busca las formas REST,
`gh pr merge` (texto y listas literales) y GraphQL `mergePullRequest` fuera del camino canónico.
Los stubs se excluyen solo por la lista explícita STUBS. Stdlib.
"""
import re
import tempfile
import unittest
from pathlib import Path

ASSETS = Path(__file__).resolve().parents[2]  # assets/
GOVERNED = ASSETS / "runner-controls" / "check_governed_merge.py"
MERGE_CALL = re.compile(r"pulls/[^\"'\s]*/merge\b")
MERGE_PATTERNS = (
    MERGE_CALL,
    re.compile(r"(?<![\w.-])gh[ \t]+pr[ \t]+merge\b(?![.-])"),
    re.compile(
        r'''(?<!\w)(["'])gh\1\s*,\s*(["'])pr\2\s*,\s*(["'])merge\3''',
    ),
    re.compile(r"\bmergePullRequest\b"),
)
CODE_SUFFIXES = {".py", ".sh", ".ps1", ".yml", ".yaml"}
# Ficheros de test que nombran el endpoint para afirmar sobre el stub o el reintento de la
# llamada, no para fusionar. Lista explicita: ningun comodin. Cada entrada se justifica aqui.
STUBS = {
    # reintentos de la API REST: afirman el endpoint de la llamada que hacen, con fixtures
    "runner-controls/tests/test_github_rest_retry.py",
    # reintentos de la fusion gobernada: observan las llamadas PUT de check_governed_merge
    "runner-controls/tests/test_governed_merge_retry.py",
    # este propio guard (su regex y su docstring nombran el endpoint)
    "runner-controls/tests/test_single_merge_path.py",
}


def _offenders(root):
    offenders = []
    for path in sorted(root.rglob("*")):
        if not path.is_file() or path.suffix not in CODE_SUFFIXES or "__pycache__" in path.parts:
            continue
        relative = path.relative_to(root).as_posix()
        if relative in STUBS or relative == GOVERNED.relative_to(ASSETS).as_posix():
            continue
        text = path.read_text(encoding="utf-8", errors="replace")
        lines = {
            text.count("\n", 0, match.start()) + 1
            for pattern in MERGE_PATTERNS
            for match in pattern.finditer(text)
        }
        offenders.extend(f"{relative}:{number}" for number in sorted(lines))
    return offenders


class SingleMergePathTest(unittest.TestCase):
    def test_synthetic_merge_paths_report_file_and_line(self):
        fixtures = (
            ("rest.py", '\ncall("PUT", "repos/o/r/pulls/7/merge")\n', 2),
            ("cli.sh", '# fixture\n\n  gh pr merge 7 --merge\n', 3),
            ("argv.py", '\nrun(["gh", "pr", "merge", "7"])\n', 2),
            ("argv-multiline.py", "\nrun([\n    'gh',\n    'pr',\n    'merge',\n])\n", 3),
            (
                "graphql.yml",
                "script: |\n  gh api graphql -f query='mutation {\n"
                "    mergePullRequest(input: $input) { clientMutationId }\n  }'\n",
                3,
            ),
        )
        for name, source, line in fixtures:
            with self.subTest(path=name), tempfile.TemporaryDirectory() as directory:
                root = Path(directory)
                (root / name).write_text(source, encoding="utf-8")
                self.assertEqual(_offenders(root), [f"{name}:{line}"])

    def test_only_the_governed_merge_can_merge(self):
        offenders = _offenders(ASSETS)
        self.assertEqual(
            [], offenders,
            "Camino de fusión fuera de check_governed_merge.py (#1978): " + ", ".join(offenders),
        )

    def test_the_governed_merge_still_calls_it(self):
        # El guard no es vacuo: el camino canonico sigue haciendo la llamada.
        text = GOVERNED.read_text(encoding="utf-8")
        self.assertRegex(text, MERGE_CALL)

    def test_the_pattern_sees_the_retired_call(self):
        self.assertRegex('["gh", "api", "-X", "PUT", f"repos/{repo}/pulls/{number}/merge",', MERGE_CALL)


if __name__ == "__main__":
    unittest.main()
