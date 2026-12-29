"""Request-local image sidecars. No global mutable active folder or model."""
from contextvars import ContextVar
from pathlib import Path

PROFILES = ("zib", "zit", "mmh3i")
REGION_ROLES = ("detail", "guard", "preserve")
active_profile = ContextVar("tag2_profile", default="")
mask_role = ContextVar("mask_role", default="weight")


def region_file(media, role, *, write=False, profile=None):
    if role not in REGION_ROLES:
        raise ValueError("Invalid region role")
    media = Path(media)
    profile = (active_profile.get() or "shared") if profile is None else profile
    if profile not in (*PROFILES, "shared"):
        raise ValueError("Invalid mask profile")
    base = media.parent / ".tag2"
    name = f"{media.name}.{role}.png"
    path = base / profile / name
    if write:
        path.parent.mkdir(parents=True, exist_ok=True)
    elif not path.exists():
        return base / "shared" / name
    return path


IMAGE_SUFFIXES = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff", ".gif"}


def profile_file(media, profile, suffix):
    path = Path(media)
    if profile not in PROFILES:
        raise ValueError("Unknown image profile")
    return path.parent / ".tag2" / profile / (path.name + suffix)


def sidecar(media, suffix, shared, *, write=False):
    profile = active_profile.get()
    if not profile or Path(media).suffix.lower() not in IMAGE_SUFFIXES:
        return shared
    path = profile_file(media, profile, suffix)
    if write:
        path.parent.mkdir(parents=True, exist_ok=True)
        return path
    return path if path.is_file() else shared


def profile_artifacts(source, target, *, include_missing=False):
    """Include all profiles. Rename checks also need destinations of absent overrides."""
    if source.suffix.lower() not in IMAGE_SUFFIXES:
        return
    for profile in PROFILES:
        for suffix in (".txt", ".meta.json", ".mask.png"):
            path = profile_file(source, profile, suffix)
            if include_missing or path.is_file():
                yield path, profile_file(target, profile, suffix)
    for profile in ("shared", *PROFILES):
        for role in REGION_ROLES:
            path = source.parent / ".tag2" / profile / f"{source.name}.{role}.png"
            if include_missing or path.is_file():
                yield path, target.parent / ".tag2" / profile / f"{target.name}.{role}.png"
