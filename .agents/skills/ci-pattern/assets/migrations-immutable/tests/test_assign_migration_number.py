#!/usr/bin/env python3
# ci-pattern asset tests — asignar el numero de migracion al fusionar (#2044)
"""Tests del paso que renombra `NNN_<slug>.sql` al siguiente numero libre.

El paso de fusion del consumer llama a este asset antes del commit de fusion.
"""
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from _helpers import (
    ASSET,
    BaseMigrationTest,
    add_files,
    git,
    make_repo,
)

ASSIGN = ASSET.parent / "assign_migration_number.py"


def run_assign(repo: Path, *args: str) -> "object":
    import subprocess
    return subprocess.run(
        [sys.executable, str(ASSIGN), "--repo", str(repo), *args],
        capture_output=True, text=True, check=False,
    )


class AssignMigrationNumberTest(BaseMigrationTest):
    """#2044: el numero se asigna al fusionar."""

    def test_placeholder_gets_the_next_free_number(self) -> None:
        repo = make_repo(self.tmp, {
            "migrations/001_init.sql": "CREATE TABLE a;",
            "migrations/002_more.sql": "CREATE TABLE b;",
        })
        add_files(repo, {
            "migrations/NNN_next.sql": "CREATE TABLE c;",
        })
        proc = run_assign(repo, "--base", "HEAD~1")
        self.assertEqual(proc.returncode, 0, proc.stdout + proc.stderr)
        self.assertTrue((repo / "migrations" / "003_next.sql").is_file(),
                        "el placeholder no se renombro al siguiente numero libre")
        self.assertFalse((repo / "migrations" / "NNN_next.sql").exists())
        # el renombrado queda registrado en git (mv, no borrar y crear)
        tracked = git(repo, "ls-files", "migrations").stdout.split()
        self.assertIn("migrations/003_next.sql", tracked)
        self.assertNotIn("migrations/NNN_next.sql", tracked)

    def test_two_placeholders_get_consecutive_numbers(self) -> None:
        repo = make_repo(self.tmp, {
            "migrations/001_init.sql": "CREATE TABLE a;",
        })
        add_files(repo, {
            "migrations/NNN_b.sql": "CREATE TABLE b;",
            "migrations/NNN_a.sql": "CREATE TABLE a2;",
        })
        proc = run_assign(repo, "--base", "HEAD~1")
        self.assertEqual(proc.returncode, 0, proc.stdout + proc.stderr)
        self.assertTrue((repo / "migrations" / "002_a.sql").is_file())
        self.assertTrue((repo / "migrations" / "003_b.sql").is_file())

    def test_dry_run_does_not_rename(self) -> None:
        repo = make_repo(self.tmp, {
            "migrations/001_init.sql": "CREATE TABLE a;",
        })
        add_files(repo, {
            "migrations/NNN_next.sql": "CREATE TABLE c;",
        })
        proc = run_assign(repo, "--base", "HEAD~1", "--dry-run")
        self.assertEqual(proc.returncode, 0, proc.stdout + proc.stderr)
        self.assertIn("002_next.sql", proc.stdout)
        self.assertTrue((repo / "migrations" / "NNN_next.sql").is_file(),
                        "el modo ensayo no debe renombrar nada")

    def test_existing_target_is_an_error(self) -> None:
        # El numero destino ya esta ocupado en el arbol: el paso falla en vez
        # de pisar la migracion que ya esta ahi.
        repo = make_repo(self.tmp, {
            "migrations/001_init.sql": "CREATE TABLE a;",
            "migrations/002_more.sql": "CREATE TABLE b;",
        })
        add_files(repo, {
            "migrations/NNN_next.sql": "CREATE TABLE c;",
            "migrations/003_next.sql": "CREATE TABLE d;",
        })
        proc = run_assign(repo, "--base", "HEAD~1")
        self.assertEqual(proc.returncode, 1, proc.stdout + proc.stderr)
        self.assertIn("003_next.sql", proc.stdout + proc.stderr)


if __name__ == "__main__":
    unittest.main()
