#!/usr/bin/env python3
# ci-pattern asset — vía rápida del PR de propagación (#1865, S3-S5)
"""Decide si un PR es de propagación y solo trae payload del catálogo.

Publica ``payload_only=true|false`` en ``$GITHUB_OUTPUT``: ``true`` solo en un
``pull_request`` desde la ``bot_branch`` (o su ``-vendored``) del mismo
repositorio hacia la ``active_branch`` cuyos ficheros son todos payload. Es la
regla del propagador (``Test-PropagationPayloadPath`` y
``Test-PropagationPrAutoMergeable`` de ``scripts/propagate-team-skills.ps1``):
``.agents/skills/**`` con cualquier estado, incluido el canon de ci-pattern (S5,
decisión del dueño, 2026-12-02); ``.team-skills.yaml``,
``.governance-manifest.json``, ``CLAUDE.md``, el ``agents_md_path`` y el
documento operativo si se indica; ``skills/**`` solo como baja; un renombrado o
una copia si sus dos rutas lo son. ``.github/**``, ``\\``, ``/`` inicial y los
segmentos ``.``, ``..``, ``.git`` o vacíos nunca lo son.

Otro evento publica ``false`` con exit 0: el job corre siempre y los jobs caros
no heredan un salto. Falla cerrado (HR-3): exit 2 sin salida si falta una
entrada o la lista de ``gh api repos/O/R/pulls/N/files --paginate`` no se puede
leer o no tiene su forma.
"""

from __future__ import annotations

import argparse
import json
import os
import sys
from pathlib import Path

#: La API de ficheros de un PR trunca a 3000: con tantos, la lista no es verificable.
MAX_FILES = 3000
#: Ficheros fuera del payload que nombra el motivo.
SHOWN_OUTSIDE = 5
EXACT_ALWAYS = (".team-skills.yaml", ".governance-manifest.json", "CLAUDE.md")
PATH_STATUSES = frozenset({"added", "modified", "changed"})
PAIR_STATUSES = frozenset({"renamed", "copied"})

#: Opción -> (variable de entorno de respaldo, ayuda).
OPTIONS = {
    "event": ("GITHUB_EVENT_NAME", "github.event_name"),
    "head_ref": ("GITHUB_HEAD_REF", "head ref of the PR"),
    "head_repo": ("HEAD_REPO", "github.event.pull_request.head.repo.full_name"),
    "base_ref": ("GITHUB_BASE_REF", "base ref of the PR"),
    "base_repo": ("GITHUB_REPOSITORY", "github.repository"),
    "bot_branch": ("BOT_BRANCH", "bot_branch of the consumer (skill-fleet/<id>)"),
    "active_branch": ("ACTIVE_BRANCH", "active_branch of the consumer"),
    "agents_md_path": ("AGENTS_MD_PATH", "agents_md_path of the consumer (default AGENTS.md)"),
    "operating_doc": ("OPERATING_DOC_PATH", "operating document of the round, if any"),
    "files": ("PR_FILES", "output of gh api repos/O/R/pulls/N/files --paginate"),
    "github_output": ("GITHUB_OUTPUT", "file to append the output to"),
}
PR_REQUIRED = ("head_ref", "base_ref", "base_repo", "bot_branch", "active_branch", "files")


class UsageError(Exception):
    """Entrada ilegible u omitida: el script sale con 2 sin publicar nada."""

    MESSAGES = {
        "required": "--{0} (or ${1}) is required",
        "unreadable": "cannot read --files {0}: {1}",
        "json": "--files is not valid JSON ({0})",
        "page": "invalid file list: each page must be a JSON array",
        "entry": "invalid file list: each entry needs a string 'filename' and 'status'"
                 " (and 'previous_filename' string or null)",
    }

    def __init__(self, code: str, *values: object) -> None:
        super().__init__(self.MESSAGES[code].format(*values))


def is_payload_path(path: object, exact: tuple[str, ...], removal: bool = False) -> bool:
    """Espejo de ``Test-PropagationPayloadPath``."""
    if not isinstance(path, str) or "\\" in path or path.startswith(("/", ".github/")):
        return False
    if any(seg in ("", ".", "..", ".git") for seg in path.split("/")):
        return False
    return (path in exact or path.startswith(".agents/skills/")
            or (removal and path.startswith("skills/")))


def is_payload_file(item: dict, exact: tuple[str, ...]) -> bool:
    status, path = item["status"], item["filename"]
    if status in PAIR_STATUSES:
        return (is_payload_path(path, exact)
                and is_payload_path(item.get("previous_filename"), exact, removal=True))
    return ((status in PATH_STATUSES and is_payload_path(path, exact))
            or (status == "removed" and is_payload_path(path, exact, removal=True)))


def _describe(item: dict) -> str:
    previous = item.get("previous_filename")
    arrow = f"{previous} -> " if previous else ""
    return f"{item['status']} {arrow}{item['filename']}"


def _branch_reason(args: argparse.Namespace) -> str | None:
    bot = args.bot_branch
    if args.head_ref not in (bot, f"{bot}-vendored"):
        return f"cabeza '{args.head_ref}' distinta de la rama bot '{bot}'"
    if not args.head_repo or args.head_repo != args.base_repo:
        return "la cabeza no es del mismo repositorio (fork o repo borrado)"
    if args.base_ref != args.active_branch:
        return f"base '{args.base_ref}' distinta de '{args.active_branch}'"
    return None


def _files_reason(files: list[dict], exact: tuple[str, ...]) -> str | None:
    if not files:
        return "diff vacío"
    if len(files) >= MAX_FILES:
        return f"diff de {MAX_FILES} ficheros o más: la API trunca y no es verificable"
    outside = [_describe(item) for item in files if not is_payload_file(item, exact)]
    if not outside:
        return None
    extra = len(outside) - SHOWN_OUTSIDE
    more = f" (+{extra} más)" if extra > 0 else ""
    return "ficheros fuera del payload: " + ", ".join(outside[:SHOWN_OUTSIDE]) + more


def classify(args: argparse.Namespace, files: list[dict]) -> tuple[bool, str]:
    """``(payload_only, motivo)`` de un ``pull_request``."""
    exact = (*EXACT_ALWAYS, args.agents_md_path or "AGENTS.md",
             *((args.operating_doc,) if args.operating_doc else ()))
    reason = _branch_reason(args) or _files_reason(files, exact)
    return (False, reason) if reason else (True, f"{len(files)} ficheros del payload")


def _valid_entry(entry: object) -> bool:
    return (isinstance(entry, dict) and isinstance(entry.get("filename"), str)
            and bool(entry["filename"]) and isinstance(entry.get("status"), str)
            and isinstance(entry.get("previous_filename", ""), (str, type(None))))


def load_files(text: str) -> list[dict]:
    """Páginas JSON concatenadas de ``gh api --paginate`` (o una sola con ``--slurp``)."""
    decoder, files, pos = json.JSONDecoder(), [], 0
    while (pos := len(text) - len(text[pos:].lstrip())) < len(text):
        try:
            page, pos = decoder.raw_decode(text, pos)
        except json.JSONDecodeError as exc:
            raise UsageError("json", exc) from exc
        if not isinstance(page, list):
            raise UsageError("page")
        for item in page:
            for entry in item if isinstance(item, list) else [item]:
                if not _valid_entry(entry):
                    raise UsageError("entry")
                files.append(entry)
    return files


def _read_files(path: str) -> list[dict]:
    try:
        text = Path(path).read_text(encoding="utf-8-sig")
    except (OSError, UnicodeDecodeError) as exc:
        raise UsageError("unreadable", path, exc) from exc
    return load_files(text)


def _require(args: argparse.Namespace, *names: str) -> None:
    for name in names:
        if not getattr(args, name):
            raise UsageError("required", name.replace("_", "-"), OPTIONS[name][0])


def _pin_output_encoding() -> None:
    """Pin stdout/stderr to UTF-8: the output must not depend on the locale."""
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")


def main(argv: list[str] | None = None) -> int:
    _pin_output_encoding()
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    for name, (env, text) in OPTIONS.items():
        parser.add_argument("--" + name.replace("_", "-"), dest=name,
                            default=os.environ.get(env), help=f"{text}; default ${env}")
    args = parser.parse_args(argv)
    try:
        _require(args, "event")
        if args.event == "pull_request":
            _require(args, *PR_REQUIRED)
            payload_only, reason = classify(args, _read_files(args.files))
        else:
            payload_only, reason = False, f"evento '{args.event}', no pull_request"
    except UsageError as exc:
        print(f"classify_propagation: {exc}", file=sys.stderr)
        return 2
    value = "true" if payload_only else "false"
    if args.github_output:
        with Path(args.github_output).open("a", encoding="utf-8") as handle:
            handle.write(f"payload_only={value}\n")
    print(f"propagation-scope: payload_only={value} — {reason}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
