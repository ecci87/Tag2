"""Cross-route inheritance and dataset checks, using only temporary media."""
import io
import json

import pytest
from fastapi.testclient import TestClient
from PIL import Image

import server


@pytest.fixture
def sample(tmp_path, monkeypatch):
    monkeypatch.setattr(server, "CONFIG_PATH", str(tmp_path / "settings.json"))
    path = tmp_path / "study.png"
    Image.linear_gradient("L").resize((64, 64)).save(path)
    path.with_suffix(".txt").write_text("shared caption", encoding="utf-8")
    path.with_suffix(".png.meta.json").write_text('{"sampling_frequency": 2}', encoding="utf-8")
    with TestClient(server.app) as client:
        yield client, path, tmp_path / ".tag2" / "mmh3i"


def test_annotation_overrides_are_independent(sample):
    client, path, root = sample
    name = str(path)
    params = {"path": name, "tag2_profile": "mmh3i"}
    assert client.get("/api/media/meta", params=params).json() == {"sampling_frequency": 2}
    assert client.get("/api/caption", params=params).json()["free_text"] == "shared caption"
    assert not root.exists()
    assert client.post("/api/media/meta/apply?tag2_profile=mmh3i", json={
        "paths": [name], "changes": {"max_t": 100}
    }).is_success
    assert json.loads((root / "study.png.meta.json").read_text()) == {"sampling_frequency": 2, "max_t": 100}
    result = client.post("/api/sample-checks?tag2_profile=mmh3i", json={"paths": [name]}).json()[name]
    assert result["overrides"] == ["Metadata"]
    assert result["max_t"] == 100
    assert client.get("/api/caption", params=params).json()["free_text"] == "shared caption"
    for text in ["profile caption", ""]:
        assert client.post("/api/caption/save?tag2_profile=mmh3i", json={
            "image_path": name, "free_text": text, "enabled_captions": []
        }).is_success
        assert client.get("/api/caption", params=params).json()["free_text"].rstrip("\n") == text
    assert client.post("/api/media/meta/save?tag2_profile=mmh3i", json={"path": name, "metadata": {}}).is_success
    assert client.get("/api/media/meta", params=params).json() == {}
    for target in ["", "zib", "zit"]:
        other = dict(params, tag2_profile=target)
        assert client.get("/api/caption", params=other).json()["free_text"] == "shared caption"
        assert client.get("/api/media/meta", params=other).json() == {"sampling_frequency": 2}
    assert client.get("/api/media/meta", params=dict(params, tag2_profile="../")).status_code == 400


def test_mask_inherits_until_first_save(sample):
    client, path, root = sample
    params = {"path": str(path), "tag2_profile": "mmh3i"}
    shared = path.with_suffix(".png.mask.png")
    assert not client.get("/api/mask", params=dict(params, ensure=True)).json()["exists"]
    assert not shared.exists() and not root.exists()
    Image.new("L", (64, 64), 100).save(shared)
    original = shared.read_bytes()
    assert client.get("/api/mask", params=dict(params, ensure=True)).json()["exists"]
    assert not root.exists()
    mask = io.BytesIO()
    Image.new("L", (64, 64), 210).save(mask, format="PNG")
    assert client.post("/api/mask?tag2_profile=mmh3i", data={"image_path": str(path)},
                       files={"mask": ("mask.png", mask.getvalue(), "image/png")}).is_success
    assert shared.read_bytes() == original
    assert (root / "study.png.mask.png").is_file()
    for target, value in [("mmh3i", 210), ("zib", 100), ("", 100)]:
        response = client.get("/api/mask/image", params=dict(params, tag2_profile=target))
        assert Image.open(io.BytesIO(response.content)).getextrema() == (value, value)


def test_preset_rename_and_duplicate_only_touch_existing_captions(sample):
    client, path, root = sample
    folder = str(path.parent)
    assert client.post("/api/settings", json={
        "folder": folder, "sections": [{"name": "", "sentences": ["Old"]}]
    }).is_success
    root.mkdir(parents=True)
    (root / "study.png.txt").write_text("Old\n")
    response = client.post("/api/caption/rename-preset", json={
        "folder": folder, "old_sentence": "Old", "new_sentence": "Updated"
    })
    assert response.json()["touched_caption_files"] == 1
    assert (root / "study.png.txt").read_text().strip() == "Updated"
    assert client.post("/api/image/duplicate", json={"image_path": str(path), "new_name": "copy"}).is_success
    assert (root / "copy.png.txt").read_text().strip() == "Updated"
    assert (path.parent / "copy.txt").read_text().strip() == "shared caption"
    assert not (root.parent / "zib").exists()


def test_rotation_keeps_profile_and_shared_masks_aligned(sample):
    client, path, root = sample
    Image.new("RGB", (80, 50), "red").save(path)
    root.mkdir(parents=True)
    masks = [root / "study.png.mask.png", path.with_suffix(".mask.png"), path.with_suffix(".png.mask.png")]
    for index, mask in enumerate(masks):
        Image.new("L", (80, 50), index * 64).save(mask)
    assert client.post("/api/rotate", json={"image_path": str(path), "direction": "right"}).is_success
    for index, mask in enumerate(masks):
        with Image.open(mask) as rotated:
            assert rotated.size == (50, 80)
            assert rotated.getpixel((0, 0)) == index * 64


def test_checks_and_settings(sample):
    client, path, root = sample
    Image.new("L", (12, 16), 0).save(path.with_suffix(".png.mask.png"))
    path.with_suffix(".png.meta.json").write_text("{")
    issues = client.post("/api/sample-checks", json={"paths": [str(path)]}).json()[str(path)]["issues"]
    assert {"Mask size mismatch", "Single-color mask", "Invalid metadata"} <= {i["title"] for i in issues}
    assert client.get("/api/settings").json()["disabled_sample_warnings"] == []
    settings = {"disabled_sample_warnings": ["constant-mask", "mask-size"]}
    assert client.post("/api/settings", json=settings).is_success
    assert client.post("/api/settings", json={"thumb_size": 160}).is_success
    assert client.get("/api/settings").json()["disabled_sample_warnings"] == settings["disabled_sample_warnings"]
