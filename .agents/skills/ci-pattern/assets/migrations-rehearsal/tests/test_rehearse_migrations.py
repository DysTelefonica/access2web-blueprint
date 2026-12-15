#!/usr/bin/env python3
"""Suite del ensayo nocturno de migraciones (DysTelefonica/team-skills#2044, pieza 4).

Docker, psql y el healthz se simulan con un ejecutor falso: ningún test arranca un
contenedor. Se afirma el plan de pasos, el veredicto, la evidencia escrita y que el
contenedor se borra siempre.
"""
import importlib.util
import json
import sys
import tempfile
import unittest
from pathlib import Path

ASSET = Path(__file__).resolve().parents[1] / "rehearse_migrations.py"
_spec = importlib.util.spec_from_file_location("rehearse_migrations", ASSET)
rm = importlib.util.module_from_spec(_spec)
sys.modules["rehearse_migrations"] = rm
_spec.loader.exec_module(rm)


class FakeRunner:
    """Responde por prefijo de comando; registra cada llamada."""

    def __init__(self, applied=("001_a.sql",), counts=None, fail_on=None, healthz_rc=0):
        self.calls = []
        self.applied = list(applied)
        self.counts = counts or {"before": {"usuarios": 5}, "after": {"usuarios": 5}}
        self.fail_on = fail_on
        self.healthz_rc = healthz_rc
        self.migrated = False

    def __call__(self, cmd, stdin_path=None):
        line = " ".join(cmd)
        self.calls.append(line)
        if self.fail_on and self.fail_on in line:
            return 1, f"fallo simulado en {self.fail_on}"
        if cmd[:1] == ["sh"]:
            return self.healthz_rc, "healthz"
        if "SELECT count(*)" in line:
            table = line.rsplit(" ", 1)[-1].strip('"')
            phase = "after" if self.migrated else "before"
            return 0, f"{self.counts[phase][table]}\n"
        if "SELECT name FROM schema_migrations" in line:
            return 0, "\n".join(self.applied) + "\n"
        if "-f /tmp/migracion.sql" in line:
            self.migrated = True
        return 0, ""


def make_tree(tmp, names=("001_a.sql", "002_b.sql", "003_c.sql")):
    root = Path(tmp)
    (root / "migration").mkdir()
    for name in names:
        (root / "migration" / name).write_text("SELECT 1;\n", encoding="utf-8")
    dump = root / "ultimo.dump.sql"
    dump.write_text("-- dump\n", encoding="utf-8")
    return root, dump


def argv(root, dump, *extra):
    return ["--dump", str(dump), "--migrations-dir", str(root / "migration"),
            "--registry-sql", "SELECT name FROM schema_migrations",
            "--count-table", "usuarios", "--healthz-cmd", "true",
            "--out", str(root / "evidencia.json"), "--container", "ensayo-test", *extra]


class RehearsalTests(unittest.TestCase):
    def run_rehearsal(self, runner, *extra, names=("001_a.sql", "002_b.sql", "003_c.sql")):
        with tempfile.TemporaryDirectory() as tmp:
            root, dump = make_tree(tmp, names)
            rc = rm.main(argv(root, dump, *extra), runner=runner)
            out = root / "evidencia.json"
            evidence = json.loads(out.read_text(encoding="utf-8")) if out.exists() else None
        return rc, evidence

    def test_pending_migrations_are_applied_in_order_and_verdict_is_ok(self):
        runner = FakeRunner()
        rc, ev = self.run_rehearsal(runner)
        self.assertEqual(rc, 0)
        self.assertEqual(ev["verdict"], "ok")
        self.assertEqual(ev["applied"], ["002_b.sql", "003_c.sql"])
        self.assertEqual(ev["counts_before"], {"usuarios": 5})
        self.assertEqual(ev["counts_after"], {"usuarios": 5})

    def test_the_plan_restores_migrates_checks_and_removes_the_container(self):
        runner = FakeRunner()
        self.run_rehearsal(runner)
        steps = [c.split(" ")[1] if c.startswith("docker") else c.split(" ")[0] for c in runner.calls]
        self.assertEqual(steps[0], "run")
        self.assertEqual(runner.calls[-1], "docker rm -f ensayo-test")
        self.assertTrue(any("psql" in c and "ultimo.dump.sql" not in c and "-f /tmp/dump.sql" in c
                            for c in runner.calls), runner.calls)

    def test_a_lost_row_count_is_a_finding(self):
        runner = FakeRunner(counts={"before": {"usuarios": 5}, "after": {"usuarios": 4}})
        rc, ev = self.run_rehearsal(runner)
        self.assertEqual(rc, 1)
        self.assertEqual(ev["verdict"], "fail")
        self.assertIn("usuarios: 5 -> 4", ev["findings"][0])

    def test_a_failed_healthz_is_a_finding(self):
        rc, ev = self.run_rehearsal(FakeRunner(healthz_rc=1))
        self.assertEqual(rc, 1)
        self.assertIn("healthz", ev["findings"][0])

    def test_a_failed_migration_stops_and_still_removes_the_container(self):
        runner = FakeRunner(fail_on="-f /tmp/migracion.sql")
        rc, ev = self.run_rehearsal(runner)
        self.assertEqual(rc, 1)
        self.assertIn("002_b.sql", ev["findings"][0])
        self.assertEqual(runner.calls[-1], "docker rm -f ensayo-test")

    def test_a_failed_restore_is_infrastructure_exit_2_and_removes_the_container(self):
        runner = FakeRunner(fail_on="-f /tmp/dump.sql")
        rc, ev = self.run_rehearsal(runner)
        self.assertEqual(rc, 2)
        self.assertEqual(ev["verdict"], "error")
        self.assertEqual(runner.calls[-1], "docker rm -f ensayo-test")

    def test_a_placeholder_migration_is_rejected_before_starting(self):
        runner = FakeRunner()
        rc, ev = self.run_rehearsal(runner, names=("001_a.sql", "NNN_nueva.sql"))
        self.assertEqual(rc, 2)
        self.assertEqual(runner.calls, [])
        self.assertIsNone(ev)

    def test_missing_dump_fails_closed_without_docker(self):
        runner = FakeRunner()
        with tempfile.TemporaryDirectory() as tmp:
            root, dump = make_tree(tmp)
            dump.unlink()
            rc = rm.main(argv(root, dump), runner=runner)
        self.assertEqual(rc, 2)
        self.assertEqual(runner.calls, [])


if __name__ == "__main__":
    unittest.main()
