"""Fast checks on saved Tag2 samples. No model or training environment required."""
from functools import lru_cache
import json
from pathlib import Path
import re

from PIL import Image

from tag2_images import VIDEO_EXTENSIONS
from tag2_metadata import METADATA_FIELD_NAMES, _get_metadata_path, _normalize_metadata_dict
from tag2_captions import _get_caption_path
from tag2_profiles import active_profile, profile_file, region_file
from tag2_references import ref_info
from tag2_variants import all_references

FORMATS = {".jpg": "JPEG", ".jpeg": "JPEG", ".png": "PNG", ".webp": "WEBP"}


@lru_cache(maxsize=4096)
def _inspect_image(path, mtime_ns, size, mask):
    # Cache measurements only, never the pixels. Re-check changes after a save.
    with Image.open(path) as raw:
        raw.load()
        width, height = raw.size
        if raw.getexif().get(274) in (5, 6, 7, 8):
            width, height = height, width
        rgb = raw if raw.mode == "RGB" else raw.convert("RGB")
        info = dict(width=width, height=height, format=raw.format, mode=raw.mode,
                    animated=getattr(raw, "is_animated", False))
        if mask:
            gray = rgb.convert("L")
            info["range"] = gray.getextrema()
            info["transparent"] = "A" in raw.getbands() and raw.getchannel("A").getextrema()[0] < 255
        else:
            info["solid"] = all(lo == hi for lo, hi in rgb.getextrema())
        return info


def inspect_sample(path: Path):
    issues = []

    def add(title, message, file=path, *, review=False, repair=None):
        issue = dict(title=title, message=message, file=file.name, review=review)
        if repair:
            issue["repair"] = repair
            issue["repair_path"] = str(file)
        issues.append(issue)

    def image_info(file, mask=False):
        try:
            stat = file.stat()
            info = _inspect_image(file, stat.st_mtime_ns, stat.st_size, mask)
        except Exception as exc:
            add("Unreadable mask" if mask else "Unreadable image", f"Check or re-export this file. {exc}", file)
            return None
        expected = FORMATS.get(file.suffix.lower())
        if expected and info["format"] != expected:
            extension = {"WEBP": ".webp", "JPEG": ".jpg", "PNG": ".png"}.get(info["format"])
            local = file.parent == path.parent or file.parent == path.parent / ".references"
            fix = extension if local and not mask and not info["animated"] else None
            add("Wrong file extension", f"Found {info['format']} data in a {expected} file. Re-export or rename it.", file, repair=fix)
        if info["animated"]:
            add("Animated image", "Only the first frame trains. Export stills or use a video.", file)
        if info["mode"] in ("CMYK", "F", "I") or info["mode"].startswith("I;"):
            add("Color conversion", f"{info['mode']} becomes 8-bit RGB. Check the colors and highlights.", file, review=True)
        return info

    video = path.suffix.lower() in VIDEO_EXTENSIONS
    source = None
    if not video:
        if path.suffix.lower() not in FORMATS:
            add("Unsupported format", "AI Toolkit skips this extension. Export as PNG, JPEG or WebP.")
        source = image_info(path)
        if source and source["solid"]:
            add("Single-color image", "Check for a blank export or a mask saved as a training image.")
    elif not path.stat().st_size:
        add("Empty video", "The video contains no data.")
    if re.search(r"[_-]mask$", path.stem, re.I):
        add("Possible mask", "AI Toolkit treats this as a target. Use the .mask.png suffix for masks.", review=True)

    # Same-folder priority in toolkit.dataset_paths.iter_mask_paths.
    masks = []
    for stem in (path.stem + ".mask", path.name + ".mask", path.stem):
        for ext in FORMATS:
            candidate = path.parent / (stem + ext)
            if candidate != path and candidate.is_file():
                masks.append(candidate)
    if not video and active_profile.get():
        override = profile_file(path, active_profile.get(), ".mask.png")
        if override.is_file():
            masks = [override]
    if masks:
        mask = masks[0]
        if len(masks) > 1:
            add("Competing masks", "This mask takes priority over " + ", ".join(m.name for m in masks[1:]) + ".", mask)
        if not video and mask.stem == path.stem:
            add("Mask is also a target", "Same-stem images can train as each other's masks. Rename one or use .mask.png.", mask)
        info = image_info(mask, mask=True)
        if info:
            if source and (source["width"], source["height"]) != (info["width"], info["height"]):
                same = source["width"] * info["height"] == source["height"] * info["width"]
                add("Mask size mismatch", f"{info['width']} × {info['height']} mask on a "
                    f"{source['width']} × {source['height']} image. Check alignment.", mask, review=same)
            if info["transparent"]:
                add("Mask transparency", "The loader uses RGB brightness. Flatten the alpha channel into grayscale.", mask)
            lo, hi = info["range"]
            if lo == hi:
                add("Single-color mask", f"Every pixel is {lo}/255. This mask gives no spatial focus.", mask)
            elif hi - lo <= 3:
                add("Low mask contrast", f"Values span {lo}–{hi} out of 255. Check the exported range.", mask, review=True)

    text = ""
    caption = _get_caption_path(str(path))
    try:
        text = caption.read_text(encoding="utf-8")
        if not text.strip():
            add("Empty caption", "Enter a caption or check your default caption.", caption, review=True)
        elif any(c in text for c in ("\x00", "\ufffd", "\ufeff")):
            bom = text.startswith("\ufeff") and not any(c in text[1:] for c in ("\x00", "\ufffd", "\ufeff"))
            add("Caption encoding", "Save the caption as UTF-8 without a BOM.", caption, repair="bom" if bom else None)
        elif "|" in text and text.count("{") != text.count("}"):
            add("Caption alternatives", "Check the unmatched braces.", caption, review=True)
    except FileNotFoundError:
        add("Missing caption", "Add a caption unless you use a default or trigger only.", caption, review=True)
    except (OSError, UnicodeError):
        add("Unreadable caption", "Check permissions and save as UTF-8.", caption)

    sidecar = _get_metadata_path(str(path))
    meta = {}

    def unique_keys(pairs):
        obj = {}
        for key, value in pairs:
            if key in obj:
                add("Duplicate metadata key", f"Only the last value of {key} is used.", sidecar)
            obj[key] = value
        return obj

    if sidecar.exists():
        try:
            raw = json.loads(sidecar.read_text(encoding="utf-8"), object_pairs_hook=unique_keys)
            if not isinstance(raw, dict):
                raise ValueError("Expected a JSON object")
            meta = _normalize_metadata_dict({key: value for key, value in raw.items() if value is not None})
            extra = raw.keys() - set(METADATA_FIELD_NAMES) - {"caption_dropout_captions"}
            if extra:
                add("Unused fields", "Ignored by AI Toolkit: " + ", ".join(sorted(extra)), sidecar, review=True)
        except (ValueError, OSError, OverflowError, RecursionError) as exc:
            add("Invalid metadata", f"All fields fall back to defaults. {exc}", sidecar)
    else:
        for wrong in (path.with_suffix(".meta.json"), Path(str(path) + ".json")):
            if wrong.is_file():
                add("Misnamed metadata", f"Rename to {sidecar.name} to apply these settings.", wrong, review=True,
                    repair="metadata" if wrong == path.with_suffix(".meta.json") and not video else None)
    for key in ("min_t", "max_t"):
        if key in meta and not 0 <= meta[key] <= 999:
            add("Noise bound out of range", f"{key}={meta[key]} is clamped to 0–999.", sidecar)
    weight = meta.get("sampling_frequency", 1)
    if weight == 0:
        add("Excluded from training", "Sampling frequency is zero. Raise it to include this sample.", sidecar, review=True)
    elif not 0.01 <= weight <= 100:
        add("Extreme sampling frequency", f"Check the weight of {weight:g} against others in this bucket.", sidecar, review=True)
    if meta.get("caption_dropout_caption") and not meta.get("caption_dropout_enabled"):
        add("Inactive dropout caption", "Enable caption dropout to use this replacement.", sidecar, review=True)
    if not video:
        for index, variant in enumerate([meta, *meta.get("variants", [])], 1):
            refs = variant.get("references", [])
            label = f"Variant {index} · " if meta.get("variants") else ""
            prompt = text if index == 1 else variant["caption"]
            if index > 1 and not prompt.strip():
                add("Empty caption", label + "Enter a caption.", sidecar, review=True)
            for row in ref_info(path, refs):
                if row.get("error"):
                    add("Invalid reference", label + f"Picture {row['index']} · {row['name']} · {row['error']}")
                else:
                    image_info(Path(row["path"]))
            if active_profile.get() == "mmh3i" or (refs and re.search(r"<\s*picture", prompt, re.I)):
                tags = set(re.findall(r"<\s*picture[^<>\n]*(?:>|$)", prompt, re.I | re.M))
                expected = {f"<Picture {i}>" for i in range(1, len(refs)+1)}
                if tags != expected:
                    add("Picture number", label + f"Expected {sorted(expected)}. Found {sorted(tags)}.", caption if index == 1 else sidecar)
        for role in ("detail", "guard", "preserve"):
            mask = region_file(path, role)
            if mask.is_file():
                info = image_info(mask, mask=True)
                if info and source and (info["width"], info["height"]) != (source["width"], source["height"]):
                    add("Mask size mismatch", f"The {role} mask is misaligned.", mask)
    overrides = []
    if not video and active_profile.get():
        for label, suffix in (("Caption", ".txt"), ("Mask", ".mask.png"), ("Metadata", ".meta.json")):
            if profile_file(path, active_profile.get(), suffix).is_file():
                overrides.append(label)
    return dict(issues=issues, overrides=overrides, min_t=meta.get("min_t"), max_t=meta.get("max_t"), excluded=weight == 0,
                caption_path=str(caption), reference_count=len(set(all_references(meta))))
