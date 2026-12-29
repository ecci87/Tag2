"""Exercise the same two-step repairs used by the live warning dialog."""
import codecs
import json
from pathlib import Path

from fastapi.testclient import TestClient
from PIL import Image
import pytest

import server
import tag2_repairs


@pytest.fixture
def sample(tmp_path, monkeypatch):
    monkeypatch.setattr(server, "CONFIG_PATH", str(tmp_path / "settings.json"))
    image = tmp_path / "source.jpg"
    Image.new("RGB", (72, 48), "green").save(image, "WEBP")
    image.with_suffix(".txt").write_bytes(b"shared")
    with TestClient(server.app) as client:
        yield client, image


def repair(client, image, **params):
    return client.post("/api/sample-checks/repair?tag2_profile=mmh3i",
                       json={"paths": [str(image)], **params})


def test_extension_preserves_pixels_sidecars_and_links(sample):
    client, image = sample
    data = image.read_bytes()
    root = image.parent
    for profile in ("mmh3i", "zit", "shared"):
        (root / ".tag2" / profile).mkdir(parents=True)
    files = ("source.jpg.meta.json", "source.jpg.mask.png", ".tag2/shared/source.jpg.guard.png",
             ".tag2/zit/source.jpg.detail.png", ".tag2/mmh3i/source.jpg.mask.png")
    for name in files:
        (root / name).write_bytes(b'{"seed":7}' if name.endswith(".json") else b"mask")
    (root / ".tag2/mmh3i/source.jpg.txt").write_bytes(codecs.BOM_UTF8 + b"test\r\n")
    linked = root / ".tag2/zit/other.png.meta.json"
    record = {"references": ["source.jpg"], "extra": 7,
              "variants": [{"references": ["source.jpg", "elsewhere.png"]}]}
    linked.write_text(json.dumps(record))
    plan = repair(client, image).json()
    assert plan["changes"] and not plan["skipped"]
    assert image.read_bytes() == data and json.loads(linked.read_text()) == record
    result = repair(client, image, token=plan["token"])
    assert result.status_code == 200, result.text
    assert not image.exists() and image.with_suffix(".webp").read_bytes() == data
    assert image.with_suffix(".txt").read_bytes() == b"shared"
    assert (root / ".tag2/mmh3i/source.webp.txt").read_bytes() == b"test\r\n"
    for name in files:
        assert not (root / name).exists() and (root / name.replace(".jpg", ".webp")).exists()
    assert json.loads(linked.read_text()) == json.loads(json.dumps(record).replace(".jpg", ".webp"))


def test_library_variant_reference_and_other_targets(sample):
    client, image = sample
    library = image.parent / ".references"
    library.mkdir()
    src = library / "view.png"
    src.write_bytes(image.read_bytes())
    sidecar = Path(str(image) + ".meta.json")
    sidecar.write_text(json.dumps({"variants": [{"id": "v1", "caption": "Use <Picture 1>",
                                                 "references": [".references/view.png"]}]}))
    other = image.parent / "other.png.meta.json"
    other.write_text('{"references":[".references/view.png"]}')
    plan = repair(client, image).json()
    result = repair(client, image, token=plan["token"])
    assert result.status_code == 200, result.text
    assert not src.exists() and src.with_suffix(".webp").exists()
    for path in (other, image.parent / "source.webp.meta.json"):
        assert ".references/view.webp" in path.read_text()


def test_collision_does_not_overwrite_or_adopt_orphan(sample):
    client, image = sample
    for dest in (image.with_suffix(".webp"), image.parent / "source.webp.meta.json"):
        dest.write_bytes(b"keep")
        plan = repair(client, image).json()
        assert not plan["changes"] and plan["skipped"]
        assert repair(client, image, token=plan["token"]).status_code == 409
        assert image.exists() and dest.read_bytes() == b"keep"
        dest.unlink()


def test_stale_preview_and_restricted_fixes(sample):
    client, image = sample
    caption = image.with_suffix(".txt")
    caption.write_bytes(codecs.BOM_UTF8 + b"test")
    params = {"fixes": {str(image): ["bom", "other.jpg"]}}
    plan = repair(client, image, **params).json()
    assert len(plan["changes"]) == 1 and not plan["renamed"]
    caption.write_bytes(codecs.BOM_UTF8 + b"changed")
    assert repair(client, image, token=plan["token"], **params).status_code == 409
    assert caption.read_bytes() == codecs.BOM_UTF8 + b"changed" and image.exists()


def test_misnamed_metadata_follows_rename(sample):
    client, image = sample
    old = image.with_suffix(".meta.json")
    old.write_bytes(b'{"seed":1234}')
    plan = repair(client, image).json()
    assert repair(client, image, token=plan["token"]).is_success
    assert not old.exists()
    assert (image.parent / "source.webp.meta.json").read_bytes() == b'{"seed":1234}'


def test_failed_move_restores_original_files(sample, monkeypatch):
    client, image = sample
    sidecar = Path(str(image) + ".meta.json")
    sidecar.write_bytes(b'{"seed":7}')
    plan = repair(client, image).json()
    move = tag2_repairs._move

    def fail(src, dst):
        if src == sidecar:
            raise OSError("test failure")
        move(src, dst)

    monkeypatch.setattr(tag2_repairs, "_move", fail)
    assert repair(client, image, token=plan["token"]).status_code == 400
    assert image.exists() and not image.with_suffix(".webp").exists()
    assert sidecar.read_bytes() == b'{"seed":7}'
