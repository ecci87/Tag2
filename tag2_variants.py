"""The original caption file remains variant 1. Extra captions live in metadata."""
from contextvars import ContextVar
from pathlib import Path

from fastapi import HTTPException

from tag2_metadata import _metadata_for_update


selected_variants = ContextVar("selected_variants", default={})


def variant_row(meta, key):
    if not key:
        return meta
    for row in meta.get("variants", []):
        if row["id"] == key:
            return row
    raise HTTPException(409, "This variant no longer exists. Reload the sample.")


def selected_id(path):
    selected = selected_variants.get()
    return selected.get(Path(path), "") if selected else ""


def caption_variant(path):
    key = selected_id(path)
    if not key:
        return None, None
    try:
        meta = _metadata_for_update(str(path))
        return meta, variant_row(meta, key)
    except (OSError, ValueError) as exc:
        raise HTTPException(400, str(exc)) from exc


def all_references(meta):
    # Copies also inspect raw sidecars, including ones produced by other tools.
    extra = meta.get("variants")
    for row in [meta] + (extra if isinstance(extra, list) else []):
        names = row.get("references") if isinstance(row, dict) else None
        if isinstance(names, list):
            yield from (name for name in names if isinstance(name, str))
