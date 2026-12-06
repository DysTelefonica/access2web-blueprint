"""Refresh the rehearsal reference copy from the shared folder (#1961).

Archives what it replaces, copies the chosen backends, repoints their Access links from the
origin to the reference, writes the SHA-256 manifest and extracts the ERD with its schema diff.
Dry run by default. Usage: scripts/pg-ensayo/README.md; reference: fase-0/copia-referencia.md.
Exit 1 if a problem was reported; 2 on usage errors or a refusal.
"""

import argparse
import hashlib
import json
import ntpath
import os
import re
import shutil
import subprocess
import sys
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
from make_shims import mask  # noqa: E402

ROOT = Path(__file__).resolve().parents[2]
ERD_SCRIPT = ROOT / "scripts" / "dysflow-erd" / "extract-erd.ps1"
DEFAULT_ORIGEN = r"C:\00repos\datos"
DEFAULT_REFERENCIA = r"C:\00repos\access2web-datos"
MANIFEST_NAME = "manifiesto-referencia.json"
DATABASE = re.compile(r"(?:^|;)(DATABASE=)([^;]*)", re.IGNORECASE)
FIELD_KEYS = ("type", "required", "attributes")


class UsageError(Exception):
    """Exit 2: a refusal or wrong arguments."""


def _norm(folder: str) -> str:
    return os.path.normcase(os.path.abspath(folder))


def _win(folder: str) -> str:
    return ntpath.normcase(ntpath.normpath(folder))


def _inside(path: str, folder: str) -> bool:
    return path == folder or path.startswith(folder.rstrip("\\/") + os.sep)


def refuse_folders(origen: str, referencia: str) -> None:
    for folder in (origen, referencia):
        if folder.startswith(("\\\\", "//")):
            raise UsageError(f"refused: UNC paths are refused: {folder}")
    o, r = _norm(origen), _norm(referencia)
    if _inside(o, r):
        raise UsageError(f"refused: the origin is the reference or is inside it: {origen}")


def refuse_backends(origen: Path, referencia: Path, backends: list[str]) -> None:
    for folder in (origen, referencia):
        locks = [b for b in backends if (folder / f"{b}.laccdb").exists()]
        if locks:
            raise UsageError(f"refused: a backend is open in {folder} ({', '.join(locks)})")
    missing = [b for b in backends if not (origen / f"{b}.accdb").is_file()]
    if missing:
        raise UsageError(f"refused: not in the origin {origen}: {', '.join(missing)}")


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for block in iter(lambda: handle.read(1 << 20), b""):
            digest.update(block)
    return digest.hexdigest()


def stamp(path: Path) -> str:
    return datetime.fromtimestamp(path.stat().st_mtime).isoformat(timespec="seconds")


def plan_line(backend: str, origen: Path, referencia: Path, manifest: dict) -> str:
    source, target = origen / f"{backend}.accdb", referencia / f"{backend}.accdb"
    text = f"{backend}: origen {stamp(source)} {source.stat().st_size} bytes"
    if not target.is_file():
        return f"{text} | no existe en la referencia | se sustituiría (alta)"
    known = manifest.get("backends", {}).get(backend, {}).get("origen_mtime")
    if known:
        changed = known != stamp(source)
    else:
        changed = stamp(source) != stamp(target) or source.stat().st_size != target.stat().st_size
    verdict = "se sustituiría" if changed else "sin cambios en el origen"
    return f"{text} | referencia {stamp(target)} {target.stat().st_size} bytes | {verdict}"


def relink(dao, path: Path, password: str, origen: str, referencia: str):
    """Repoint to the reference every Access link that points into the origin.

    A link to any other folder (a production copy links to \\\\datoste) is repointed to the
    reference's copy of its backend; if there is none or it cannot be refreshed, that link is a
    blocker and the caller keeps the previous reference copy (#1987).
    Returns (repointed, notes, problems, blockers) as lists of lines.
    """
    repointed, notes, problems, blockers = [], [], [], []
    db = dao.OpenDatabase(str(path), False, False, f";PWD={password}")
    try:
        for table in db.TableDefs:
            connect = table.Connect
            if not connect or connect.upper().startswith("ODBC;"):
                continue
            found = DATABASE.search(connect)
            if not found:
                notes.append(f"aviso: {path.stem}: {table.Name}: sin DATABASE= ({connect})")
                continue
            # Link paths are Windows paths: compare them with ntpath on any host OS.
            target = found.group(2)
            folder = _win(ntpath.dirname(target))
            if folder == _win(referencia):
                continue
            new = str(Path(referencia) / ntpath.basename(target))
            external = folder != _win(origen)
            outside = f"problem: {path.stem}: {table.Name}: points outside the reference: {target}"
            if external and not Path(new).is_file():
                blockers.append(outside)
                continue
            table.Connect = connect[: found.start(2)] + new + connect[found.end(2) :]
            try:
                table.RefreshLink()
                repointed.append(f"link: {path.stem}: {table.Name} -> {new}")
            except Exception as error:  # noqa: BLE001 - COM errors do not name the table
                failed = f"problem: {path.stem}: {table.Name}: RefreshLink failed: {error}"
                if external:
                    blockers += [outside, failed]
                else:
                    problems.append(failed)
    finally:
        db.Close()
    return repointed, notes, problems, blockers


def extract_erd(path: Path, out_dir: Path, password: str) -> tuple[int, str]:
    result = subprocess.run(
        [
            "powershell",
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(ERD_SCRIPT),
            "-Path",
            str(path),
            "-OutDir",
            str(out_dir),
        ],
        capture_output=True,
        text=True,
        env={**os.environ, "ACCDB_PASSWORD": password},
    )
    return result.returncode, result.stdout + result.stderr


def _tables(erd: dict) -> dict:
    tables = erd.get("tables") or []
    return {t["name"]: t for t in ([tables] if isinstance(tables, dict) else tables)}


def _fields(table: dict) -> dict:
    fields = table.get("fields") or []
    return {f["name"]: f for f in ([fields] if isinstance(fields, dict) else fields)}


def erd_diff(old: dict, new: dict) -> list[str]:
    """Schema differences between two erd.json dicts, one line each."""
    before, after = _tables(old), _tables(new)
    lines = [f"tabla añadida: {n}" for n in after if n not in before]
    lines += [f"tabla quitada: {n}" for n in before if n not in after]
    for name in before.keys() & after.keys():
        old_fields, new_fields = _fields(before[name]), _fields(after[name])
        lines += [f"{name}: campo añadido: {f}" for f in new_fields if f not in old_fields]
        lines += [f"{name}: campo quitado: {f}" for f in old_fields if f not in new_fields]
        for field in old_fields.keys() & new_fields.keys():
            for key in FIELD_KEYS:
                a, b = old_fields[field].get(key), new_fields[field].get(key)
                if a != b:
                    lines.append(f"{name}.{field} {key} {a} -> {b}")
    return lines


def load_erd(folder: Path, backend: str) -> dict | None:
    path = folder / backend / "erd.json"
    if not path.is_file():
        return None
    return json.loads(path.read_text(encoding="utf-8-sig"))


def refresh_backend(backend, origen, referencia, archive, password, dao, out, err) -> dict | None:
    source, target = origen / f"{backend}.accdb", referencia / f"{backend}.accdb"
    temporary = referencia / f"{backend}.accdb.refresco-tmp"
    archived = archive / target.name
    try:
        if target.is_file():
            archive.mkdir(parents=True, exist_ok=True)
            shutil.move(str(target), str(archived))
        shutil.copyfile(source, temporary)
        os.replace(temporary, target)
        repointed, notes, problems, blockers = relink(
            dao, target, password, str(origen), str(referencia)
        )
        if blockers:
            # A link would still reach outside the reference: put the previous copy back.
            err += problems + blockers
            if archived.is_file():
                os.replace(archived, target)
            else:
                target.unlink()
            err.append(f"problem: {backend}: not refreshed; the reference keeps its previous copy")
            return None
        if archived.is_file():
            out.append(f"archive: {backend}: {archived}")
        out += repointed + notes
        err += problems
        return {
            "bytes": target.stat().st_size,
            "sha256": sha256(target),
            "origen_mtime": stamp(source),
        }
    except Exception as error:  # noqa: BLE001
        err.append(f"problem: {backend}: {error}")
        if archived.is_file():
            err.append(f"problem: {backend}: the previous copy is archived in {archived}")
        return None
    finally:
        temporary.unlink(missing_ok=True)


def run(args, dao_factory=None, extractor=None) -> int:
    origen, referencia = Path(args.origen), Path(args.referencia)
    refuse_folders(args.origen, args.referencia)
    if not origen.is_dir() or not referencia.is_dir():
        raise UsageError(
            f"refused: folder not found: {origen if not origen.is_dir() else referencia}"
        )
    refuse_backends(origen, referencia, args.backends)
    password = os.environ.get(args.password_env, "")
    if args.aplicar and not password:
        raise UsageError(f"refused: environment variable {args.password_env} is empty")
    if args.aplicar and not args.erd_dir:
        raise UsageError("refused: --erd-dir is required with --aplicar")
    manifest_path = Path(args.manifiesto) if args.manifiesto else referencia / MANIFEST_NAME
    manifest = (
        json.loads(manifest_path.read_text(encoding="utf-8-sig")) if manifest_path.is_file() else {}
    )
    retired = manifest.get("retirados", {})
    for backend in args.backends:
        if backend in retired:
            raise UsageError(f"refused: retired backend: {backend} ({retired[backend]})")
    out, err = [], []
    if not args.aplicar:
        out += [plan_line(b, origen, referencia, manifest) for b in args.backends]
        out.append("dry run: nothing written; use --aplicar to refresh")
    else:
        if dao_factory is None:
            import win32com.client

            def dao_factory():
                return win32com.client.Dispatch("DAO.DBEngine.120")

        extractor = extractor or extract_erd
        dao = dao_factory()
        archive = (
            referencia.parent
            / f"{referencia.name}-archivo"
            / datetime.now().strftime("%Y%m%d-%H%M%S")
        )
        entries = {}
        for backend in args.backends:
            entry = refresh_backend(backend, origen, referencia, archive, password, dao, out, err)
            if entry:
                entries[backend] = entry
                out.append(f"refreshed: {backend}: {entry['bytes']} bytes sha256 {entry['sha256']}")
        if entries:
            manifest["fecha"] = datetime.now().isoformat(timespec="seconds")
            manifest["origen"] = str(origen)
            manifest.setdefault("backends", {}).update(entries)
            manifest_path.write_text(json.dumps(manifest, indent=2) + "\n", encoding="utf-8")
            out.append(f"manifest: {manifest_path}")
        for backend in entries:
            erd_out = Path(args.erd_dir) / backend
            code, text = extractor(referencia / f"{backend}.accdb", erd_out, password)
            if code != 0:
                err.append(f"problem: {backend}: ERD extraction failed ({code}): {text.strip()}")
                continue
            if args.erd_anterior:
                previous, current = (
                    load_erd(Path(args.erd_anterior), backend),
                    load_erd(Path(args.erd_dir), backend),
                )
                if previous is None or current is None:
                    err.append(f"problem: {backend}: no erd.json to compare")
                    continue
                diff = erd_diff(previous, current)
                out.append(f"erd: {backend}: {len(diff)} differences")
                out += [f"erd: {backend}: {line}" for line in diff]
    for line in out:
        print(mask(line, password))
    for line in err:
        print(mask(line, password), file=sys.stderr)
    return 1 if err else 0


def main(argv=None, dao_factory=None, extractor=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--origen", default=DEFAULT_ORIGEN)
    parser.add_argument("--referencia", default=DEFAULT_REFERENCIA)
    parser.add_argument("--backends", nargs="+", required=True, help="names without .accdb")
    parser.add_argument("--erd-dir", help="new ERD folder; required with --aplicar")
    parser.add_argument("--erd-anterior", help="folder with the previous <backend>/erd.json")
    parser.add_argument("--password-env", default="ACCDB_PASSWORD")
    parser.add_argument("--aplicar", action="store_true")
    parser.add_argument("--manifiesto", help="default: <referencia>/manifiesto-referencia.json")
    args = parser.parse_args(argv)
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    try:
        return run(args, dao_factory, extractor)
    except UsageError as error:
        print(f"error: {error}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
