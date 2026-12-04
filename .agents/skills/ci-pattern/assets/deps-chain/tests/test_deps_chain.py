"""El manifiesto y su lock cuentan lo mismo (HR-76, #1181).

Cubre la regla de la cadena: un PR que cambia el manifiesto de dependencias y
no cambia su lock es rojo, y se dice cual es el lock que falta y como se
regenera.

Solo stdlib, ``unittest`` y fixtures en ``tempfile``: el gate lee el arbol y la
lista de ficheros cambiados, no la historia de git.
"""

from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from check_deps_chain import (  # noqa: E402
    ManifestUnreadableError,
    check,
    declares_dependencies,
    locks_of,
    notes,
    regeneration_command,
)
from check_deps_chain import check as check_with_base  # noqa: E402

MANIFEST = "[project]\nname = 'x'\ndependencies = ['httpx>=0.27']\n"
TOOL_ONLY = "[tool.mypy]\nstrict = true\n"


def _repo(tmp: Path, files: dict[str, str]) -> Path:
    repo = tmp / "consumer"
    for rel, content in files.items():
        target = repo / rel
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(content, encoding="utf-8")
    repo.mkdir(parents=True, exist_ok=True)
    return repo


def _bp_files() -> dict[str, str]:
    """El layout de BP: manifiesto en app/, lock hasheado al lado y uv.lock."""
    return {"app/pyproject.toml": MANIFEST,
            "app/uv.lock": "version = 1\n",
            "app/requirements-dev.lock": "httpx==0.27.0 --hash=sha256:x\n",
            "pyproject.toml": TOOL_ONLY}


class TestManifest(unittest.TestCase):
    def test_a_manifest_that_declares_dependencies_is_one(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            repo = _repo(Path(tmp), _bp_files())
            self.assertTrue(declares_dependencies(repo / "app" / "pyproject.toml"))

    def test_a_tool_only_manifest_is_not_a_manifest_of_dependencies(self) -> None:
        """El `pyproject.toml` raiz de un consumer solo lleva configuracion."""
        with tempfile.TemporaryDirectory() as tmp:
            repo = _repo(Path(tmp), _bp_files())
            self.assertFalse(declares_dependencies(repo / "pyproject.toml"))

    def test_the_locks_are_the_ones_next_to_the_manifest(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            repo = _repo(Path(tmp), _bp_files())
            locks = [lock.name for lock in locks_of(repo / "app" / "pyproject.toml")]
            self.assertEqual(locks, ["uv.lock", "requirements-dev.lock"])


class TestCheck(unittest.TestCase):
    def test_a_manifest_without_its_lock_is_a_finding(self) -> None:
        """C1: el manifiesto cambio y el lock no -> rojo, nombrando el lock."""
        with tempfile.TemporaryDirectory() as tmp:
            repo = _repo(Path(tmp), _bp_files())
            found = check(repo, ["app/pyproject.toml"])
            self.assertEqual(len(found), 1, found)
            self.assertIn("app/pyproject.toml", found[0])
            self.assertIn("app/uv.lock", found[0])
            self.assertIn("uv lock --project app", found[0])

    def test_a_manifest_with_its_lock_has_no_finding(self) -> None:
        """C2: manifiesto y lock juntos -> verde."""
        with tempfile.TemporaryDirectory() as tmp:
            repo = _repo(Path(tmp), _bp_files())
            found = check(repo, ["app/pyproject.toml", "app/uv.lock",
                                 "app/requirements-dev.lock"])
            self.assertEqual(found, [])

    def test_a_lock_that_changes_alone_is_not_a_finding(self) -> None:
        """Cerrar la cadena sin tocar el manifiesto no es un cambio de dependencias."""
        with tempfile.TemporaryDirectory() as tmp:
            repo = _repo(Path(tmp), _bp_files())
            self.assertEqual(check(repo, ["app/uv.lock"]), [])

    def test_a_tool_only_manifest_is_not_measured(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            repo = _repo(Path(tmp), _bp_files())
            self.assertEqual(check(repo, ["pyproject.toml"]), [])

    def test_a_manifest_without_a_lock_is_a_note_and_not_a_finding(self) -> None:
        """C3: sin lock declarado no hay coherencia que exigir."""
        with tempfile.TemporaryDirectory() as tmp:
            repo = _repo(Path(tmp), {"app/pyproject.toml": MANIFEST})
            self.assertEqual(check(repo, ["app/pyproject.toml"]), [])
            self.assertTrue(notes(repo, ["app/pyproject.toml"]))

    def test_an_unreadable_manifest_fails_closed(self) -> None:
        """C4: un manifiesto ilegible es rojo, no verde."""
        with tempfile.TemporaryDirectory() as tmp:
            repo = _repo(Path(tmp), {"app/pyproject.toml": "[project\n"})
            with self.assertRaises(ManifestUnreadableError):
                declares_dependencies(repo / "app" / "pyproject.toml")


class TestEveryLockMustMove(unittest.TestCase):
    """#1693: cada lock del manifiesto tiene que cambiar; uno solo no cierra la cadena.

    El gate miraba si CUALQUIER lock cambiaba: un PR que regenera `uv.lock` dejaba pasar
    un `requirements-dev.lock` desfasado, que es el que instala la CI."""

    def test_a_manifest_with_only_one_of_its_locks_is_a_finding(self) -> None:
        """RED: manifiesto + uv.lock, sin requirements-dev.lock -> rojo que nombra el que falta."""
        with tempfile.TemporaryDirectory() as tmp:
            repo = _repo(Path(tmp), _bp_files())
            found = check(repo, ["app/pyproject.toml", "app/uv.lock"])
            self.assertEqual(len(found), 1, found)
            self.assertIn("app/requirements-dev.lock", found[0])
            self.assertNotIn("app/uv.lock,", found[0])

    def test_the_finding_names_the_missing_lock_and_its_regeneration_command(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            repo = _repo(Path(tmp), _bp_files())
            found = check(repo, ["app/pyproject.toml", "app/uv.lock"])
            self.assertIn("uv export --project app", found[0])
            self.assertIn("--output-file app/requirements-dev.lock", found[0])

    def test_the_other_direction_is_also_a_finding(self) -> None:
        """manifiesto + requirements-dev.lock, sin uv.lock -> rojo que nombra uv.lock."""
        with tempfile.TemporaryDirectory() as tmp:
            repo = _repo(Path(tmp), _bp_files())
            found = check(repo, ["app/pyproject.toml", "app/requirements-dev.lock"])
            self.assertEqual(len(found), 1, found)
            self.assertIn("uv lock --project app", found[0])

    def test_every_lock_changed_with_the_manifest_is_green(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            repo = _repo(Path(tmp), _bp_files())
            self.assertEqual(check(repo, ["app/pyproject.toml", "app/uv.lock",
                                          "app/requirements-dev.lock"]), [])

    def test_every_missing_lock_is_named_when_several_are_missing(self) -> None:
        files = _bp_files()
        files["app/poetry.lock"] = "[[package]]\n"
        with tempfile.TemporaryDirectory() as tmp:
            repo = _repo(Path(tmp), files)
            found = check(repo, ["app/pyproject.toml", "app/uv.lock"])
            self.assertEqual(len(found), 1, found)
            self.assertIn("app/requirements-dev.lock", found[0])
            self.assertIn("app/poetry.lock", found[0])
            self.assertNotIn("(app/uv.lock", found[0])


RUNTIME_HEADER = ("# This file was autogenerated by uv via the following command:\n"
                  "#    uv export --project app --frozen --no-emit-project --no-dev "
                  "--format requirements-txt --output-file=app/requirements.lock\n"
                  "httpx==0.27.0 --hash=sha256:x\n")
DEV_HEADER = ("# This file was autogenerated by uv via the following command:\n"
              "#    uv export --project app --frozen --no-emit-project --extra dev "
              "--format requirements-txt --output-file=app/requirements-dev.lock\n"
              "httpx==0.27.0 --hash=sha256:x\n")
BASE_MANIFEST = ("[project]\nname = 'x'\ndependencies = ['httpx>=0.27']\n\n"
                 "[dependency-groups]\ndev = ['pytest>=8']\n")
DEV_BUMP = BASE_MANIFEST.replace("pytest>=8", "pytest>=9")
RUNTIME_BUMP = BASE_MANIFEST.replace("httpx>=0.27", "httpx>=0.28")


def _pair(head: dict[str, str], base: dict[str, str]) -> tuple[Path, Path, tempfile.TemporaryDirectory]:
    """Un repo de cabeza y su copia base, para que el gate compare secciones."""
    tmp = tempfile.TemporaryDirectory()
    head_repo = _repo(Path(tmp.name), head)
    base_repo = Path(tmp.name) / "base"
    base_repo.mkdir()
    for rel, content in base.items():
        target = base_repo / rel
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(content, encoding="utf-8")
    return head_repo, base_repo, tmp


class TestSyncByResolvedContent(unittest.TestCase):
    """#1848 (2): un lock cuyo contenido resuelto no cambia con el bump cuenta como
    sincronizado. Se decide con las secciones que cambian (base vs cabeza) y las que
    resuelve cada lock (su cabecera); sin copia base, la regla de hoy."""

    def _files(self, manifest: str, runtime_lock: bool = True) -> dict[str, str]:
        files = {"app/pyproject.toml": manifest,
                 "app/requirements-dev.lock": DEV_HEADER}
        if runtime_lock:
            files["app/requirements.lock"] = RUNTIME_HEADER
        return files

    def test_a_dev_only_bump_with_the_runtime_lock_unchanged_is_green(self) -> None:
        """RED: solo cambia dev; el requirements.lock de runtime no cambia y sale verde."""
        head, base, tmp = _pair(self._files(DEV_BUMP), self._files(BASE_MANIFEST))
        with tmp:
            found = check_with_base(head, ["app/pyproject.toml", "app/requirements-dev.lock"],
                                    base_repo=base)
            self.assertEqual(found, [])

    def test_a_runtime_bump_with_the_runtime_lock_missing_is_red(self) -> None:
        """RED: cambia project.dependencies; el lock de runtime afectado falta -> rojo."""
        head, base, tmp = _pair(self._files(RUNTIME_BUMP), self._files(BASE_MANIFEST))
        with tmp:
            found = check_with_base(head, ["app/pyproject.toml", "app/requirements-dev.lock"],
                                    base_repo=base)
            self.assertEqual(len(found), 1, found)
            self.assertIn("app/requirements.lock", found[0])

    def test_a_dev_bump_with_the_dev_lock_missing_is_red(self) -> None:
        """RED: cambia el grupo dev; el lock de dev que lo resuelve falta -> rojo."""
        head, base, tmp = _pair(self._files(DEV_BUMP), self._files(BASE_MANIFEST))
        with tmp:
            found = check_with_base(head, ["app/pyproject.toml"], base_repo=base)
            self.assertEqual(len(found), 1, found)
            self.assertIn("app/requirements-dev.lock", found[0])
            self.assertNotIn("app/requirements.lock,", found[0])

    def test_a_dev_bump_with_the_dev_lock_changed_is_green(self) -> None:
        """Pin: el lock afectado que sí se mueve sigue cumpliendo."""
        head, base, tmp = _pair(self._files(DEV_BUMP), self._files(BASE_MANIFEST))
        with tmp:
            found = check_with_base(head, ["app/pyproject.toml", "app/requirements-dev.lock"],
                                    base_repo=base)
            self.assertEqual(found, [])

    def test_without_a_base_copy_the_rule_of_today_holds(self) -> None:
        """Pin: sin copia base, todo lock del manifiesto debe moverse (fallo cerrado)."""
        with tempfile.TemporaryDirectory() as tmp:
            repo = _repo(Path(tmp), self._files(DEV_BUMP))
            found = check(repo, ["app/pyproject.toml", "app/requirements-dev.lock"])
            self.assertEqual(len(found), 1, found)
            self.assertIn("app/requirements.lock", found[0])

    def test_a_manifest_change_without_a_dependency_change_is_green(self) -> None:
        """RED: un cambio de formato o de herramientas no altera ningún lock."""
        head, base, tmp = _pair(self._files(BASE_MANIFEST + "\n# comentario\n"),
                                self._files(BASE_MANIFEST))
        with tmp:
            found = check_with_base(head, ["app/pyproject.toml"], base_repo=base)
            self.assertEqual(found, [])


class TestRegenerationCommand(unittest.TestCase):
    """#1848 (1): el comando que se muestra regenera ESE lock.

    Un lock de runtime no se regenera con `--extra dev`. Un lock de `uv export`
    dice en su cabecera el comando que lo generó: ese manda."""

    HEADER = ("# This file was autogenerated by uv via the following command:\n"
              "#    uv export --project app --frozen --no-emit-project --no-dev "
              "--format requirements-txt --no-annotate --output-file=app/requirements.lock\n"
              "httpx==0.27.0 --hash=sha256:x\n")

    def test_a_runtime_lock_without_header_is_regenerated_without_dev(self) -> None:
        """RED: requirements.lock sin cabecera -> `--no-dev`, sin `--extra dev`."""
        with tempfile.TemporaryDirectory() as tmp:
            repo = _repo(Path(tmp), {"app/pyproject.toml": MANIFEST,
                                     "app/requirements.lock": "httpx==0.27.0\n"})
            command = regeneration_command(repo, repo / "app" / "requirements.lock", "app")
            self.assertIn("--no-dev", command)
            self.assertNotIn("--extra dev", command)

    def test_the_header_of_a_runtime_lock_gives_its_own_command(self) -> None:
        """RED: la cabecera del lock de runtime manda; no se emite `--extra dev`."""
        with tempfile.TemporaryDirectory() as tmp:
            repo = _repo(Path(tmp), {"app/pyproject.toml": MANIFEST,
                                     "app/requirements.lock": self.HEADER})
            command = regeneration_command(repo, repo / "app" / "requirements.lock", "app")
            self.assertIn("--no-dev", command)
            self.assertNotIn("--extra dev", command)
            self.assertIn("app/requirements.lock", command)

    def test_a_dev_lock_without_header_keeps_the_dev_command(self) -> None:
        """Pin: requirements-dev.lock sin cabecera sigue con `--extra dev`."""
        with tempfile.TemporaryDirectory() as tmp:
            repo = _repo(Path(tmp), {"app/pyproject.toml": MANIFEST,
                                     "app/requirements-dev.lock": "httpx==0.27.0\n"})
            command = regeneration_command(repo, repo / "app" / "requirements-dev.lock", "app")
            self.assertIn("--extra dev", command)


if __name__ == "__main__":
    unittest.main()
