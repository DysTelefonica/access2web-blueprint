"""Refresh the rehearsal reference copy from the shared folder (#1961).

Archives what it replaces, copies the chosen backends and writes the SHA-256 manifest.
Dry run by default. Usage: scripts/pg-ensayo/README.md; reference: fase-0/copia-referencia.md.
Exit 1 if a problem was reported; 2 on usage errors or a refusal.
"""

import argparse
import hashlib
import json
import os
import shutil
import sys
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
from make_shims import mask  # noqa: E402

DEFAULT_ORIGEN = r"C:\00repos\datos"
DEFAULT_REFERENCIA = r"C:\00repos\access2web-datos"
MANIFEST_NAME = "manifiesto-referencia.json"


class UsageError(Exception):
    """Exit 2: a refusal or wrong arguments."""


def _norm(folder: str) -> str:
    return os.path.normcase(os.path.abspath(folder))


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


def refresh_backend(backend, origen, referencia, archive, password, out, err) -> dict | None:
    source, target = origen / f"{backend}.accdb", referencia / f"{backend}.accdb"
    temporary = referencia / f"{backend}.accdb.refresco-tmp"
    try:
        if target.is_file():
            archive.mkdir(parents=True, exist_ok=True)
            shutil.move(str(target), str(archive / target.name))
            out.append(f"archive: {backend}: {archive / target.name}")
        shutil.copyfile(source, temporary)
        os.replace(temporary, target)
        return {
            "bytes": target.stat().st_size,
            "sha256": sha256(target),
            "origen_mtime": stamp(source),
        }
    except Exception as error:  # noqa: BLE001
        err.append(f"problem: {backend}: {error}")
        return None
    finally:
        temporary.unlink(missing_ok=True)


def run(args) -> int:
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
    manifest_path = Path(args.manifiesto) if args.manifiesto else referencia / MANIFEST_NAME
    manifest = (
        json.loads(manifest_path.read_text(encoding="utf-8-sig")) if manifest_path.is_file() else {}
    )
    out, err = [], []
    if not args.aplicar:
        out += [plan_line(b, origen, referencia, manifest) for b in args.backends]
        out.append("dry run: nothing written; use --aplicar to refresh")
    else:
        archive = (
            referencia.parent
            / f"{referencia.name}-archivo"
            / datetime.now().strftime("%Y%m%d-%H%M%S")
        )
        entries = {}
        for backend in args.backends:
            entry = refresh_backend(backend, origen, referencia, archive, password, out, err)
            if entry:
                entries[backend] = entry
                out.append(f"refreshed: {backend}: {entry['bytes']} bytes sha256 {entry['sha256']}")
        if entries:
            manifest["fecha"] = datetime.now().isoformat(timespec="seconds")
            manifest["origen"] = str(origen)
            manifest.setdefault("backends", {}).update(entries)
            manifest_path.write_text(json.dumps(manifest, indent=2) + "\n", encoding="utf-8")
            out.append(f"manifest: {manifest_path}")
    for line in out:
        print(mask(line, password))
    for line in err:
        print(mask(line, password), file=sys.stderr)
    return 1 if err else 0


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--origen", default=DEFAULT_ORIGEN)
    parser.add_argument("--referencia", default=DEFAULT_REFERENCIA)
    parser.add_argument("--backends", nargs="+", required=True, help="names without .accdb")
    parser.add_argument("--password-env", default="ACCDB_PASSWORD")
    parser.add_argument("--aplicar", action="store_true")
    parser.add_argument("--manifiesto", help="default: <referencia>/manifiesto-referencia.json")
    args = parser.parse_args(argv)
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    try:
        return run(args)
    except UsageError as error:
        print(f"error: {error}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
