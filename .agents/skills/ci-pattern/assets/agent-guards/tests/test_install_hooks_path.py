"""#1846: el instalador de guards trata como absoluto un core.hooksPath de Windows.

Un valor global de Git Bash en Windows (`C:/...`, `c:\\...` o UNC `\\\\servidor\\...`)
es absoluto y no se antepone al toplevel del checkout. Una ruta relativa
(`.githooks`) sigue resolviéndose contra el toplevel. Se mide con `--check`, que
no escribe nada: el mensaje nombra el directorio que el script usó.
"""

import os
import subprocess
import tempfile
import unittest
from pathlib import Path

ASSETS = Path(__file__).resolve().parents[2]
INSTALLER = ASSETS / "agent-guards" / "install-agent-guards.sh"


def _repo(root, hooks_path):
    repo = Path(root) / "checkout"
    repo.mkdir()
    subprocess.run(["git", "init", "-q", str(repo)], check=True)
    subprocess.run(["git", "-C", str(repo), "config", "core.hooksPath", hooks_path], check=True)
    return repo


def _check(repo):
    result = subprocess.run(
        ["bash", str(INSTALLER), "--repo", str(repo), "--check"],
        capture_output=True, text=True, env={**os.environ, "LC_ALL": "C"})
    return result.returncode, result.stdout + result.stderr


def _toplevel(repo):
    out = subprocess.run(["git", "-C", str(repo), "rev-parse", "--show-toplevel"],
                         capture_output=True, text=True, check=True)
    return out.stdout.strip()


class HooksPathWindowsTests(unittest.TestCase):
    def _expect_dir(self, hooks_path, expected_dir):
        with tempfile.TemporaryDirectory() as tmp:
            repo = _repo(tmp, hooks_path)
            _code, text = _check(repo)
            self.assertIn(f"en {expected_dir} (HR-59", text)

    def test_windows_drive_slash_path_is_absolute(self):
        self._expect_dir("C:/x/hooks", "C:/x/hooks")

    def test_windows_drive_backslash_path_is_absolute(self):
        self._expect_dir("c:\\x\\hooks", "c:\\x\\hooks")

    def test_unc_path_is_absolute(self):
        self._expect_dir("\\\\servidor\\recurso\\hooks", "\\\\servidor\\recurso\\hooks")

    def test_relative_path_still_resolves_against_the_toplevel(self):
        # Pin: el comportamiento relativo no cambia.
        with tempfile.TemporaryDirectory() as tmp:
            repo = _repo(tmp, ".githooks")
            _code, text = _check(repo)
            self.assertIn(f"en {_toplevel(repo)}/.githooks (HR-59", text)


if __name__ == "__main__":
    unittest.main()
