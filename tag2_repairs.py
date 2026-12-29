"""Re-check live warnings, preview deterministic corrections, then apply the same plan."""
import codecs
import hashlib
import json
import os
from pathlib import Path
from threading import Lock
from uuid import uuid4

from fastapi import HTTPException
from pydantic import BaseModel, Field

from tag2_images import (
    IMAGE_EXTENSIONS, _all_mask_files, _clear_thumbnail_cache_for_path,
    _get_crop_backup_path, _normalize_image_key,
)
from tag2_metadata import METADATA_FIELD_NAMES, _normalize_metadata_dict
from tag2_profiles import PROFILES, profile_artifacts
from tag2_warnings import FORMATS, inspect_sample

_repair_lock = Lock()


class RepairRequest(BaseModel):
    paths: list[str] = Field(min_length=1, max_length=10000)
    # No token means preview only. Never accept destination paths from a client.
    token: str | None = None
    fixes: dict[str, list[str]] | None = None


def _read_record(path):
    def unique(pairs):
        record = dict(pairs)
        if len(record) != len(pairs):
            raise ValueError(f"Duplicate metadata keys in {path.name}")
        return record
    record = json.loads(path.read_text(encoding="utf-8"), object_pairs_hook=unique)
    if not isinstance(record, dict):
        raise ValueError(f"Expected a metadata object in {path.name}")
    return record


def _local(path, root):
    if not path.is_relative_to(root) or path.resolve() != root.resolve() / path.relative_to(root):
        raise ValueError(f"Skipping link outside the dataset: {path.name}")
    if path.is_symlink():
        raise ValueError(f"Skipping symbolic link: {path.name}")


def _companions(source, dest):
    # The stem-only caption and mask keep their names. Check even absent source
    # files so the renamed target cannot accidentally inherit orphaned overrides.
    for suffix in (".meta.json", *(".mask" + ext for ext in FORMATS)):
        yield Path(str(source) + suffix), Path(str(dest) + suffix)
    yield from profile_artifacts(source, dest, include_missing=True)


def _link_updates(root, renamed):
    folders = [root, *(root / ".tag2" / name for name in (*PROFILES, "shared"))]
    for folder in folders:
        if not folder.is_dir():
            continue
        _local(folder, root)
        for path in sorted(folder.glob("*.meta.json")):
            _local(path, root)
            record = _read_record(path)
            changed = False
            variants = record.get("variants", [])
            if not isinstance(variants, list):
                raise ValueError(f"Check variants in {path.name} before renaming files")
            for row in [record, *variants]:
                refs = row.get("references", []) if isinstance(row, dict) else None
                if not isinstance(refs, list) or not all(isinstance(s, str) for s in refs):
                    raise ValueError(f"Check references in {path.name} before renaming files")
                for i, name in enumerate(refs):
                    ref = Path(name.replace("\\", "/"))
                    new = renamed.get(root / ref)
                    if new:
                        refs[i] = str(new) if ref.is_absolute() else new.relative_to(root).as_posix()
                        changed = True
            if changed:
                yield path, (json.dumps(record, ensure_ascii=False, indent=2) + "\n").encode()


def _plan(root, paths, request, crops):
    moves, writes, renamed, problems = {}, {}, {}, []
    candidates = {}
    for image in paths:
        if image.parent != root or image.suffix.lower() not in IMAGE_EXTENSIONS:
            raise ValueError("Select images in a single dataset folder")
        _local(image, root)
        for issue in inspect_sample(image)["issues"]:
            fix = issue.get("repair")
            if fix and (request.fixes is None or fix in request.fixes.get(str(image), [])):
                candidates[Path(issue["repair_path"])] = (fix, image)

    destinations = set()

    def reserve(pairs):
        pending = {}
        for src, dst in pairs:
            _local(src, root)
            _local(dst, root)
            if os.path.lexists(dst) or dst in destinations or dst in pending.values():
                raise ValueError(f"Destination already in use: {dst.relative_to(root)}")
            if src.is_file():
                pending[src] = dst
        moves.update(pending)
        destinations.update(pending.values())

    # Name corrections first so a corrected metadata name follows its image.
    for src, (fix, _) in candidates.items():
        if fix not in FORMATS:
            continue
        try:
            _local(src, root)
            if src.parent not in (root, root / ".references") or src.stem.lower().endswith(".mask"):
                raise ValueError("Only local images and library references can be renamed")
            if (_normalize_image_key(str(src)) in crops or Path(_get_crop_backup_path(str(src))).exists()
                    or any(backup.exists() for _, backup in _all_mask_files(str(src)))):
                raise ValueError("Finish or undo the reversible crop before renaming")
            dst = src.with_suffix(fix)
            reserve([(src, dst), *_companions(src, dst)])
            renamed[src] = dst
        except ValueError as exc:
            problems.append(f"{src.name} — {exc}")

    for src, (fix, owner) in candidates.items():
        try:
            _local(src, root)
            if fix == "bom":
                content = src.read_bytes()
                if content.startswith(codecs.BOM_UTF8):
                    writes[src] = content[len(codecs.BOM_UTF8):]
            elif fix == "metadata":
                record = _read_record(src)
                _normalize_metadata_dict(record)
                if not record or set(record) - set(METADATA_FIELD_NAMES):
                    raise ValueError("Unrecognized metadata fields")
                peers = [p for p in root.iterdir() if p.stem == owner.stem and p.suffix.lower() in IMAGE_EXTENSIONS]
                if peers != [owner]:
                    raise ValueError("Ambiguous image stem")
                reserve([(src, Path(str(renamed.get(owner, owner)) + ".meta.json"))])
        except ValueError as exc:
            problems.append(f"{src.name} — {exc}")
    if renamed:
        writes.update(_link_updates(root, renamed))
    return moves, writes, renamed, problems


def _replace_bytes(path, content):
    tmp = path.with_name(f".tag2-{uuid4().hex}.tmp")
    try:
        tmp.write_bytes(content)
        tmp.replace(path)
    finally:
        tmp.unlink(missing_ok=True)


def _move(src, dst):
    # Reserve the destination exclusively, including on platforms where rename
    # normally overwrites existing files.
    with dst.open("xb"):
        pass
    try:
        src.replace(dst)
    except OSError:
        dst.unlink(missing_ok=True)
        raise


def _apply(moves, writes):
    done, backups = [], {}
    try:
        for src, dst in moves.items():
            _move(src, dst)
            done.append((src, dst))
        for src, data in writes.items():
            dst = moves.get(src, src)
            old = dst.read_bytes()
            _replace_bytes(dst, data)
            backups[dst] = old
    except OSError:
        for dst, data in backups.items():
            _replace_bytes(dst, data)
        for src, dst in reversed(done):
            _move(dst, src)
        raise


def repair_samples(paths, request, crops):
    root = paths[0].parent
    with _repair_lock:
        try:
            moves, writes, renamed, skipped = _plan(root, paths, request, crops)
            changes = [f"{src.relative_to(root)} → {dst.relative_to(root)}" for src, dst in moves.items()]
            changes.extend(("Update links in " if src.name.endswith(".meta.json") else "Remove UTF-8 BOM from ")
                           + str(moves.get(src, src).relative_to(root)) for src in writes)
            digest = hashlib.sha256(json.dumps([str(root), changes]).encode())
            for path in dict.fromkeys([*moves, *writes]):
                stat = path.stat()
                digest.update(str((stat.st_ino, stat.st_mtime_ns, stat.st_size)).encode())
                digest.update(writes.get(path, b""))
            token = digest.hexdigest()
            if request.token is not None:
                if token != request.token or not changes:
                    raise HTTPException(409, "The files changed. Review the repairs again.")
                _apply(moves, writes)
                for path in (*renamed, *renamed.values()):
                    _clear_thumbnail_cache_for_path(str(path))
            return dict(token=token, changes=changes, skipped=skipped,
                        renamed={str(src): str(dst) for src, dst in renamed.items()})
        except (ValueError, OSError) as exc:
            raise HTTPException(400, str(exc)) from exc
