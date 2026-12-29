"""Per-media metadata sidecar helpers."""

from __future__ import annotations

import json
import math
from pathlib import Path
from uuid import uuid4

from tag2_profiles import sidecar


METADATA_NUMERIC_FIELD_NAMES = ("seed", "min_t", "max_t", "sampling_frequency")
METADATA_FIELD_NAMES = METADATA_NUMERIC_FIELD_NAMES + (
    "caption_dropout_enabled",
    "caption_dropout_caption",
)


SAMPLE_FIELDS = ("references", "origin_id", "split", "scale_label", "detail_visible", "concepts",
                 "variants", "variant_mode", "variant_weight")
METADATA_FIELD_NAMES += SAMPLE_FIELDS


def _get_metadata_path(media_path: str) -> Path:
    """Return the sidecar path for a media metadata JSON file."""
    media = Path(media_path)
    return sidecar(media, ".meta.json", media.with_name(f"{media.name}.meta.json"))


def _parse_int_field(field_name: str, value: object) -> int:
    """Parse an integer metadata field from JSON-compatible input."""
    if isinstance(value, bool):
        raise ValueError(f"{field_name} must be an integer")
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        if not math.isfinite(value) or not value.is_integer():
            raise ValueError(f"{field_name} must be an integer")
        return int(value)
    if isinstance(value, str):
        text = value.strip()
        if not text:
            raise ValueError(f"{field_name} must be an integer")
        try:
            parsed = float(text)
        except ValueError as exc:
            raise ValueError(f"{field_name} must be an integer") from exc
        if not math.isfinite(parsed) or not parsed.is_integer():
            raise ValueError(f"{field_name} must be an integer")
        return int(parsed)
    raise ValueError(f"{field_name} must be an integer")


def _parse_float_field(field_name: str, value: object) -> float:
    """Parse a numeric metadata field from JSON-compatible input."""
    if isinstance(value, bool):
        raise ValueError(f"{field_name} must be a number")
    if isinstance(value, (int, float)):
        parsed = float(value)
    elif isinstance(value, str):
        text = value.strip()
        if not text:
            raise ValueError(f"{field_name} must be a number")
        try:
            parsed = float(text)
        except ValueError as exc:
            raise ValueError(f"{field_name} must be a number") from exc
    else:
        raise ValueError(f"{field_name} must be a number")

    if not math.isfinite(parsed):
        raise ValueError(f"{field_name} must be a finite number")
    return parsed


def _parse_bool_field(field_name: str, value: object) -> bool:
    """Parse a boolean metadata field from JSON-compatible input."""
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        numeric_value = float(value)
        if numeric_value in {0.0, 1.0}:
            return bool(int(numeric_value))
        raise ValueError(f"{field_name} must be a boolean")
    if isinstance(value, str):
        text = value.strip().lower()
        if text in {"true", "1", "yes", "on"}:
            return True
        if text in {"false", "0", "no", "off"}:
            return False
    raise ValueError(f"{field_name} must be a boolean")


def _parse_caption_text_field(field_name: str, value: object) -> str:
    """Parse a caption-dropout replacement caption from JSON-compatible input."""
    if isinstance(value, str):
        return value.strip()
    if isinstance(value, list):
        for raw_item in value:
            text = str(raw_item or "").strip()
            if text:
                return text
        return ""
    raise ValueError(f"{field_name} must be a string or list of strings")


def _normalize_metadata_dict(metadata: object) -> dict:
    """Normalize sparse metadata fields and validate cross-field constraints."""
    if metadata is None:
        return {}
    if not isinstance(metadata, dict):
        raise ValueError("Metadata must be a JSON object")

    # Retain extensions from other tools across sparse edits and profile overrides.
    normalized = {k: v for k, v in metadata.items()
                  if k not in METADATA_FIELD_NAMES and k != "caption_dropout_captions"}
    mode = metadata.get("variant_mode", "random")
    if mode not in ("random", "expand"):
        raise ValueError("variant_mode must be random or expand")
    if mode != "random":
        normalized["variant_mode"] = mode
    primary = _parse_float_field("variant_weight", metadata.get("variant_weight", 1))
    if primary < 0:
        raise ValueError("variant_weight must be nonnegative")
    if primary != 1:
        normalized["variant_weight"] = primary
    rows = metadata.get("variants", [])
    if not isinstance(rows, list):
        raise ValueError("variants must be an array")
    ids = set()
    for i, row in enumerate(rows, 2):
        if not isinstance(row, dict) or not isinstance(row.get("caption"), str):
            raise ValueError(f"Variant {i} needs a string caption")
        key = row.get("id", f"row-{i}")
        if not isinstance(key, str) or not key or key in ids:
            raise ValueError(f"Variant {i} needs a unique ID")
        ids.add(key)
        weight = _parse_float_field("weight", row.get("weight", 1))
        refs = row.get("references", [])
        if weight < 0 or not isinstance(refs, list) or not all(isinstance(s, str) and s.strip() for s in refs):
            raise ValueError(f"Invalid weight or references for variant {i}")
        normalized.setdefault("variants", []).append({**row, "id":key, "references":refs, "weight":weight})
    for key in ("references", "concepts"):
        values = metadata.get(key)
        if values is not None:
            if not isinstance(values, list) or not all(isinstance(s, str) and s.strip() for s in values):
                raise ValueError(f"{key} must contain non-empty strings")
            if values:
                normalized[key] = values
    for key in ("origin_id", "split", "scale_label"):
        if metadata.get(key):
            normalized[key] = str(metadata[key]).strip()
    if metadata.get("detail_visible") is not None:
        normalized["detail_visible"] = _parse_bool_field("detail_visible", metadata["detail_visible"])
    for field_name in METADATA_NUMERIC_FIELD_NAMES:
        if field_name not in metadata:
            continue
        value = metadata.get(field_name)
        if value is None:
            continue
        if field_name == "sampling_frequency":
            parsed = _parse_float_field(field_name, value)
            if parsed < 0:
                raise ValueError("sampling_frequency must be greater than or equal to 0")
            normalized[field_name] = parsed
        else:
            normalized[field_name] = _parse_int_field(field_name, value)

    if metadata.get("caption_dropout_enabled") is not None:
        enabled = _parse_bool_field("caption_dropout_enabled", metadata.get("caption_dropout_enabled"))
        normalized["caption_dropout_enabled"] = enabled

    caption_dropout_source = None
    if "caption_dropout_caption" in metadata:
        caption_dropout_source = metadata.get("caption_dropout_caption")
    elif "caption_dropout_captions" in metadata:
        caption_dropout_source = metadata.get("caption_dropout_captions")
    if caption_dropout_source is not None:
        caption = _parse_caption_text_field("caption_dropout_caption", caption_dropout_source)
        if caption:
            normalized["caption_dropout_caption"] = caption

    min_t = normalized.get("min_t")
    max_t = normalized.get("max_t")
    if min_t is not None and max_t is not None and min_t > max_t:
        raise ValueError("min_t must be less than or equal to max_t")
    return normalized


def _metadata_for_update(media_path: str) -> dict:
    path = _get_metadata_path(media_path)
    if not path.exists():
        return {}
    return _normalize_metadata_dict(json.loads(path.read_text(encoding="utf-8")))


def _read_metadata_file(media_path: str) -> dict:
    """Read and normalize a per-media metadata sidecar."""
    metadata_path = _get_metadata_path(media_path)
    if not metadata_path.exists():
        return {}

    try:
        raw = json.loads(metadata_path.read_text(encoding="utf-8"))
    except Exception:
        return {}

    try:
        return _normalize_metadata_dict(raw)
    except ValueError:
        return {}


def _write_metadata_file(media_path: str, metadata: object) -> dict:
    """Write sparse metadata JSON or remove the sidecar when empty."""
    normalized = _normalize_metadata_dict(metadata)
    metadata_path = sidecar(media_path, ".meta.json", Path(f"{media_path}.meta.json"), write=True)

    # An empty object explicitly clears inherited metadata for this target.
    if not normalized and metadata_path.parent == Path(media_path).parent:
        metadata_path.unlink(missing_ok=True)
        return {}

    temp_path = metadata_path.with_name(f"{metadata_path.name}.{uuid4().hex}.tmp")
    temp_path.write_text(json.dumps(normalized, indent=2) + "\n", encoding="utf-8")
    temp_path.replace(metadata_path)
    return normalized


def _apply_metadata_changes(metadata: object, changes: object) -> dict:
    """Merge sparse metadata changes into an existing metadata record."""
    current = _normalize_metadata_dict(metadata)
    if not isinstance(changes, dict):
        raise ValueError("Metadata changes must be a JSON object")

    merged = dict(current)
    for field_name in METADATA_FIELD_NAMES:
        if field_name not in changes:
            continue
        value = changes.get(field_name)
        if value is None:
            merged.pop(field_name, None)
        else:
            merged[field_name] = value
    return _normalize_metadata_dict(merged)
