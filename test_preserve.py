"""Round-trip both mask roles without reading a user's images or videos."""
from io import BytesIO
from pathlib import Path

from fastapi.testclient import TestClient
from PIL import Image
import pytest

import server
from tag2_images import _all_video_masks


@pytest.fixture
def client(tmp_path, monkeypatch):
    monkeypatch.setattr(server, "CONFIG_PATH", str(tmp_path / "settings.json"))
    monkeypatch.setattr(server, "_probe_video_info", lambda *args, **kwargs: {
        "width": 64, "height": 48, "fps": 24, "duration": 3.0})
    with TestClient(server.app) as session:
        yield session


def save(client, path, value, frame=None, profile=None):
    data = {"media_path": str(path)}
    params = {"role": "preserve"}
    if frame is not None:
        data["frame_index"] = str(frame)
    if profile:
        params["tag2_profile"] = profile
    buf = BytesIO()
    Image.new("L", (64, 48), value).save(buf, "PNG")
    res = client.post("/api/mask", params=params, data=data, files={"mask": ("mask.png", buf.getvalue(), "image/png")})
    assert res.status_code == 200, res.text
    return Path(res.json()["path"])


def test_image_preserve_profile_and_fallback(client, tmp_path):
    image = tmp_path / "view.png"
    Image.new("RGB", (64, 48), "green").save(image)
    shared = save(client, image, 170)
    assert shared == tmp_path / ".tag2/shared/view.png.preserve.png"
    params = dict(path=str(image), role="preserve", tag2_profile="mmh3i")
    assert client.get("/api/mask", params=params).json()["path"] == str(shared)
    override = save(client, image, 230, profile="mmh3i")
    assert override == tmp_path / ".tag2/mmh3i/view.png.preserve.png"
    assert Image.open(shared).getpixel((0, 0)) == 170
    assert Image.open(override).getpixel((0, 0)) == 230
    assert not client.get("/api/mask", params=dict(params, role="weight")).json()["exists"]


def test_preserve_timeline_separate_from_weight(client, tmp_path):
    video = tmp_path / "clip[1].mp4"
    video.write_bytes(b"synthetic")
    params = dict(path=str(video), role="preserve", frame_index=0, ensure=True)
    key = client.get("/api/mask", params=params).json()
    assert Image.open(key["path"]).getpixel((0, 0)) == 0
    path = save(client, video, 200, frame=0, profile="mmh3i")
    assert path.name.startswith("clip[1].mp4.preserve.mask.f")
    params.update(frame_index=12)
    assert client.get("/api/mask", params=params).json()["frame_index"] == 0
    clone = client.get("/api/mask", params=dict(params, create_new=True)).json()
    assert clone["source_frame_index"] == 0 and clone["mask_count"] == 2
    assert Image.open(clone["path"]).getpixel((0, 0)) == 200
    weight = client.get("/api/mask", params=dict(params, role="weight")).json()
    assert weight["mask_count"] == 1
    assert Image.open(weight["path"]).getpixel((0, 0)) == 128
    save(client, video, 0, frame=12)
    for frame, expected in [(0, 200), (9, 200), (11, 200), (12, 0), (13, 0), (71, 0)]:
        raw = client.get("/api/mask/image", params=dict(params, frame_index=frame, ensure=False))
        assert Image.open(BytesIO(raw.content)).getpixel((0, 0)) == expected
    assert len(list(_all_video_masks(video))) == 3
    artifacts, _ = server._build_move_artifacts_for_media(video, tmp_path / "new.mp4", {})
    assert len([a for a in artifacts if ".preserve.mask.f" in a["target"].name]) == 2
