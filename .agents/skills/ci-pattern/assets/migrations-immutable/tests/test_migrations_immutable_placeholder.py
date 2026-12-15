#!/usr/bin/env python3
# ci-pattern asset tests — migrations-immutable: el número se asigna al fusionar (#2044)
"""Tests del placeholder de numeración de migraciones (#2044).

El número de una migración nueva se asigna al fusionar: en la PR el fichero
se llama `NNN_<slug>.sql`; el gate lo acepta en la PR y lo rechaza en main.
"""
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from _helpers import (
    BaseMigrationTest,
    add_files,
    make_repo,
    run_gate,
)


class PlaceholderNumberingTest(BaseMigrationTest):
    """#2044: `NNN_<slug>.sql` en la PR es verde; en main es rojo."""

    def test_placeholder_in_a_pr_is_accepted(self) -> None:
        repo = make_repo(self.tmp, {
            "migrations/001_init.sql": "CREATE TABLE a;",
        })
        add_files(repo, {
            "migrations/NNN_more.sql": "CREATE TABLE b;",
        })
        proc = run_gate(repo, "--base", "HEAD~1")
        self.assertEqual(proc.returncode, 0, proc.stdout + proc.stderr)
        self.assertIn("OK", proc.stdout)

    def test_placeholder_in_main_is_red(self) -> None:
        # El numero lo asigna el paso de fusion: en main no puede quedar NNN_.
        repo = make_repo(self.tmp, {
            "migrations/NNN_more.sql": "CREATE TABLE b;",
        })
        add_files(repo, {
            "migrations/001_init.sql": "CREATE TABLE a;",
        })
        proc = run_gate(repo, "--base", "HEAD~1")
        self.assertEqual(proc.returncode, 1, proc.stdout + proc.stderr)
        self.assertIn("NNN_more.sql", proc.stdout)

    def test_placeholder_without_prefix_is_still_red(self) -> None:
        # Sin numeracion y sin placeholder: sigue siendo rojo.
        repo = make_repo(self.tmp, {
            "migrations/001_init.sql": "CREATE TABLE a;",
        })
        add_files(repo, {
            "migrations/unversioned.sql": "CREATE TABLE z;",
        })
        proc = run_gate(repo, "--base", "HEAD~1")
        self.assertEqual(proc.returncode, 1, proc.stdout + proc.stderr)
        self.assertIn("sin prefijo", proc.stdout.lower())


if __name__ == "__main__":
    unittest.main()
