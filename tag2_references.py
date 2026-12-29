"""Image references are data, never recursive sample links. Shared by all image profiles."""
from collections import Counter
import hashlib
import io
import json
from pathlib import Path
import re
from threading import Lock
from uuid import uuid4
from typing import Literal

from fastapi import APIRouter, File, Form, HTTPException, UploadFile
from pydantic import BaseModel
from PIL import Image, ImageOps

from tag2_metadata import _read_metadata_file, _metadata_for_update, _write_metadata_file
from tag2_profiles import PROFILES, REGION_ROLES, active_profile, profile_file, region_file
from tag2_captions import _get_caption_path
from tag2_variants import all_references, selected_id, variant_row


router = APIRouter(prefix="/api/references")
FORMATS = {".png": "PNG", ".jpg": "JPEG", ".jpeg": "JPEG", ".webp": "WEBP"}
import_lock = Lock()


def image_file(path):
    return (path.suffix.lower() in FORMATS and not path.stem.lower().endswith(".mask")
            and not path.name.startswith(".") and path.is_file())


def target_path(path):
    target = Path(path).resolve()
    if not image_file(target):
        raise HTTPException(400, "Select a PNG, JPEG or WebP target")
    return target


def library_path(target):
    folder = target.parent / ".references"
    if folder.resolve() != target.parent.resolve() / folder.name or folder.is_symlink():
        raise ValueError("Reference library must be a local directory")
    return folder


def resolve_ref(target, name):
    path = Path(name.replace("\\", "/"))
    if not path.is_absolute():
        if ".." in path.parts or path.anchor:
            raise ValueError("Use a local relative path or a full absolute path")
        path = target.parent / path
    return path.resolve()


def ref_info(target, names):
    seen = set()
    rows = []
    for i, name in enumerate(names, 1):
        row = dict(name=name, index=i)
        try:
            path = resolve_ref(target, name)
            if not image_file(path):
                raise ValueError("Missing or unsupported reference")
            if path.samefile(target):
                raise ValueError("Self-reference")
            if path in seen:
                raise ValueError("Duplicate reference")
            seen.add(path)
            row.update(path=str(path), version=path.stat().st_mtime_ns)
        except (ValueError, RuntimeError, OSError) as exc:
            row["error"] = str(exc)
        rows.append(row)
    return rows


def import_reference(target, filename, data):
    if not data:
        raise ValueError("Empty file")
    with Image.open(io.BytesIO(data)) as img:
        ext = {"PNG": ".png", "JPEG": ".jpg", "WEBP": ".webp"}.get(img.format)
        if not ext or getattr(img, "is_animated", False):
            raise ValueError("Use still PNG, JPEG or WebP images")
        img.load()
    key = hashlib.sha256(data).hexdigest()
    if key == hashlib.sha256(target.read_bytes()).hexdigest():
        raise ValueError("This file is the target itself")
    stem = re.sub(r"[^\w .-]", "_", Path(filename).stem).strip(". ")[:64] or "image"
    root = library_path(target)
    with import_lock:
        root.mkdir(exist_ok=True)
        for previous in root.glob("*-" + key[:16] + ext):
            if previous.is_file() and not previous.is_symlink() and previous.read_bytes() == data:
                return previous.relative_to(target.parent).as_posix()
        dest = root / f"{stem}-{key[:16]}{ext}"
        # Never overwrite manually managed files.
        with dest.open("xb") as file:
            file.write(data)
    return dest.relative_to(target.parent).as_posix()


def crop_aligned_sources(target, names, aligned, size, crop):
    """Create new library entries only for explicitly selected, aligned sources."""
    updated = list(names)
    box = (crop["x"], crop["y"], crop["x"] + crop["w"], crop["y"] + crop["h"])
    if not set(aligned).issubset(names):
        raise ValueError("References changed. Reload the sample.")
    for row in ref_info(target, names):
        if row.get("error"):
            raise ValueError(row["error"])
        if row["name"] not in aligned:
            continue
        with Image.open(row["path"]) as raw:
            image = ImageOps.exif_transpose(raw)
            if image.size != size:
                raise ValueError(f"Picture {row['index']} is not aligned with the target dimensions")
            buf = io.BytesIO()
            image.convert("RGBA" if "A" in image.getbands() or "transparency" in image.info else "RGB").crop(box).save(buf, "PNG")
        updated[row["index"] - 1] = import_reference(target, Path(row["path"]).stem + "-crop", buf.getvalue())
    if len(set(updated)) != len(updated):
        raise ValueError("Crop would produce duplicate references")
    return updated


@router.post("/import")
def upload(path: str = Form(...), files: list[UploadFile] = File(...)):
    target = target_path(path)
    try:
        return {"names": [import_reference(target, f.filename or "image", f.file.read()) for f in files]}
    except (ValueError, OSError, Image.DecompressionBombError) as exc:
        raise HTTPException(400, f"Could not import reference: {exc}") from exc


@router.get("")
def inspect_references(path: str):
    target = target_path(path)
    return reference_data(target, selected_id(path))


def reference_data(target, key):
    meta = _read_metadata_file(str(target))
    row = variant_row(meta, key)
    roles = [role for role in REGION_ROLES if region_file(target, role).is_file()]
    return {"items": ref_info(target, row.get("references", [])), "roles": roles, "metadata": meta, "variant": key}


class VariantUpdate(BaseModel):
    path: str
    action: Literal["duplicate", "delete", "settings"]
    mode: Literal["random", "expand"] | None = None
    weight: float | None = None


@router.post("/variants")
async def update_variant(data: VariantUpdate):
    target = target_path(data.path)
    key = selected_id(data.path)
    try:
        meta = _metadata_for_update(str(target))
        row = variant_row(meta, key)
        if data.action == "duplicate":
            caption = _get_caption_path(str(target))
            text = row["caption"] if key else (caption.read_text(encoding="utf-8").rstrip("\r\n") if caption.is_file() else "")
            key = uuid4().hex
            meta.setdefault("variants", []).append(dict(id=key, caption=text, references=row.get("references", [])))
        elif data.action == "delete":
            if not key:
                raise ValueError("The original caption cannot be deleted. Set its weight to zero to skip it.")
            meta["variants"].remove(row)
            key = ""
            if not meta["variants"]:
                meta.pop("variant_weight", None)
                meta.pop("variant_mode", None)
            elif meta.get("variant_weight", 1) == 0 and not any(v["weight"] > 0 for v in meta["variants"]):
                raise ValueError("Enable another variant before deleting this one.")
        else:
            if data.mode is not None:
                meta["variant_mode"] = data.mode
            if data.weight is not None:
                row["weight" if key else "variant_weight"] = data.weight
            if meta.get("variant_weight", 1) == 0 and not any(v["weight"] > 0 for v in meta.get("variants", [])):
                raise ValueError("At least one variant needs a positive weight.")
        _write_metadata_file(str(target), meta)
        return reference_data(target, key)
    except (ValueError, OSError) as exc:
        raise HTTPException(400, str(exc)) from exc


class ReferenceUpdate(BaseModel):
    path: str
    references: list[str]
    previous: list[str]


@router.put("")
async def set_references(data: ReferenceUpdate):
    target = target_path(data.path)
    try:
        meta = _metadata_for_update(str(target))
        selected = variant_row(meta, selected_id(data.path))
        if selected.get("references", []) != data.previous:
            raise HTTPException(409, "References changed in another tab. Reload and retry.")
        previous_errors = Counter((r["name"], r["error"]) for r in ref_info(target, data.previous) if "error" in r)
        for row in ref_info(target, data.references):
            if row.get("error"):
                # Allow the user to repair several broken slots one at a time.
                key = (row["name"], row["error"])
                if previous_errors[key]:
                    previous_errors[key] -= 1
                    continue
                raise ValueError(f"Picture {row['index']}: {row['error']} ({row['name']})")
            with Image.open(row["path"]) as img:
                if img.format not in FORMATS.values() or getattr(img, "is_animated", False):
                    raise ValueError("Unsupported image")
                img.verify()
        selected["references"] = data.references
        _write_metadata_file(str(target), meta)
        return reference_data(target, selected_id(data.path))
    except (ValueError, OSError, SyntaxError) as exc:
        raise HTTPException(400, str(exc)) from exc


@router.get("/library")
def library(path: str, folder: str = ""):
    target = target_path(path)
    try:
        base = Path(folder).resolve(strict=True) if folder else library_path(target)
        uses = Counter()
        for source in target.parent.iterdir():
            if image_file(source):
                for name in all_references(_read_metadata_file(str(source))):
                    try:
                        uses[resolve_ref(source, name)] += 1
                    except (OSError, RuntimeError, ValueError):
                        continue
        result = []
        if base.is_dir():
            for source in sorted(base.iterdir()):
                if image_file(source) and not source.samefile(target):
                    name = source.relative_to(target.parent).as_posix() if source.is_relative_to(target.parent) else str(source)
                    result.append(dict(name=name, path=str(source), count=uses[source.resolve()]))
        return result
    except (ValueError, OSError) as exc:
        raise HTTPException(400, str(exc)) from exc


def portable_sources(target, destination):
    """Include referenced library files in partial clones and copies, across all overrides."""
    sidecars = [Path(f"{target}.meta.json")] + [profile_file(target, p, ".meta.json") for p in PROFILES]
    for sidecar in sidecars:
        if not sidecar.is_file():
            continue
        try:
            record = json.loads(sidecar.read_text(encoding="utf-8"))
        except (ValueError, OSError):
            continue
        if not isinstance(record, dict):
            continue
        for name in dict.fromkeys(all_references(record)):
            if not name.startswith(".references/"):
                continue
            src = resolve_ref(target, name)
            if not src.is_relative_to(library_path(target)) or not image_file(src):
                raise HTTPException(400, f"Invalid reference {name} in {sidecar}")
            yield src, destination.parent / src.relative_to(target.parent)
