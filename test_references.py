"""Exercise portable edit samples without accessing any personal images."""
import io
import json
from pathlib import Path
import shutil

from fastapi.testclient import TestClient
from PIL import Image
import pytest

import server


def pixels(value):
    out = io.BytesIO()
    Image.new("RGB", (72, 48), value).save(out, "PNG")
    return out.getvalue()


@pytest.fixture
def sample(tmp_path, monkeypatch):
    monkeypatch.setattr(server, "CONFIG_PATH", str(tmp_path / "settings.json"))
    target = tmp_path / "collection" / "sample.png"
    target.parent.mkdir()
    target.write_bytes(pixels("green"))
    target.with_suffix(".txt").write_text("From <Picture 1> and <Picture 2>")
    Path(str(target) + ".meta.json").write_text('{"seed":7,"extension":"keep","caption_dropout_enabled":false}')
    with TestClient(server.app) as client:
        yield client, target


def upload(client, target):
    result = client.post("/api/references/import", data={"path": str(target)}, files=[
        ("files", ("../shot.png", pixels("red"), "image/png")),
        ("files", ("shot.png", pixels("blue"), "image/png")),
    ])
    assert result.status_code == 200, result.text
    return result.json()["names"]


def test_caption_and_references_are_isolated_by_variant_and_profile(sample):
    from urllib.parse import quote
    client, target = sample
    path = str(target)
    names = upload(client, target)
    params = {"tag2_profile": "mmh3i"}
    url = "/api/references/variants"
    first = target.with_suffix(".txt").read_text()
    assert client.put("/api/references", params=params, json=dict(path=path, references=names, previous=[])).is_success
    cloned = client.post(url, params=params, json=dict(path=path, action="duplicate")).json()
    key = cloned["variant"]
    headers = {"x-tag2-variants":quote(json.dumps({path:key}))}
    assert key and cloned["metadata"]["variants"][0]["caption"] == first
    assert client.put("/api/references", params=params, headers=headers,
                      json=dict(path=path, references=names[1:], previous=names)).is_success
    assert client.post("/api/caption/save", params=params, headers=headers,
                       json=dict(image_path=path, enabled_captions=[], free_text="B <Picture 1>")).is_success
    saved = client.post(url, params=params, headers=headers,
                        json=dict(path=path, action="settings", mode="expand", weight=2)).json()
    assert saved["metadata"]["variant_mode"] == "expand"
    assert saved["metadata"]["references"] == names
    assert saved["metadata"]["variants"] == [dict(id=key, references=names[1:], caption="B <Picture 1>", weight=2)]
    assert client.get("/api/caption", params=dict(params, path=path)).json()["free_text"] == first
    assert client.get("/api/caption", params=dict(params, path=path), headers=headers).json()["free_text"] == "B <Picture 1>"
    assert client.post("/api/media/meta/save", params=params, json=dict(path=path, metadata={"seed":42})).is_success
    assert client.post(url, params=params, headers=headers, json=dict(path=path, action="settings", weight=-1)).status_code == 400
    assert client.post(url, params=params, headers=headers, json=dict(path=path, action="delete")).is_success
    assert client.post("/api/caption/save", params=params, headers=headers,
                       json=dict(image_path=path, enabled_captions=[], free_text="stale")).status_code == 409
    assert client.get("/api/caption", params=dict(params, path=path)).json()["free_text"] == first
    assert target.with_suffix(".txt").read_text() == first
    assert not list(target.parent.glob("sample-*.png"))
    assert "variants" not in server._read_metadata_file(path)


def test_variant_only_references_are_checked_and_copied(sample):
    client, target = sample
    names = upload(client, target)
    target.with_suffix(".txt").write_text("Text only")
    server._write_metadata_file(str(target), {"variants": [
        {"caption": "From <Picture 1>", "references":names[:1]},
        {"caption": "From <Picture 2>", "references":names[:1]},
    ]})
    result = client.post("/api/sample-checks", json={"paths":[str(target)]}).json()[str(target)]
    assert result["reference_count"] == 1
    assert "Variant 3" in str(result["issues"]) and "Variant 2" not in str(result["issues"])
    clone = target.parent.with_name("copy")
    assert list(server.portable_sources(target, clone / target.name)) == [
        (target.parent / names[0], clone / names[0])]


def test_import_copy_move_and_unlink(sample):
    client, target = sample
    names = upload(client, target)
    assert upload(client, target) == names and names[0] != names[1]
    assert all(n.startswith(".references/") for n in names)
    assert (target.parent / names[0]).read_bytes() == pixels("red")
    assert len(list((target.parent / ".references").iterdir())) == 2
    params = {"tag2_profile": "mmh3i"}
    def update(new, old):
        return client.put("/api/references", params=params, json={
            "path": str(target), "references": new, "previous": old})
    assert update(names, []).is_success
    assert update([], []).status_code == 409
    assert update(names[::-1], names).is_success
    assert client.post("/api/media/meta/save", params=params, json={
        "path": str(target), "metadata": {"seed": 12, "caption_dropout_enabled": False}}).is_success
    assert client.get("/api/media/meta", params={"path":str(target)}).json()["seed"] == 7
    meta = client.get("/api/media/meta", params=dict(params, path=str(target))).json()
    assert meta == {"seed": 12, "references": names[::-1], "extension":"keep","caption_dropout_enabled":False}
    assert [r["count"] for r in client.get("/api/references/library", params=dict(params, path=str(target))).json()] == [1,1]
    dest = target.parent.with_name("moved")
    shutil.copytree(target.parent, dest)
    moved = dest / target.name
    rows = client.get("/api/references", params=dict(params, path=str(moved))).json()["items"]
    assert [Path(row["path"]) for row in rows] == [dest / n for n in names[::-1]]
    assert update([], names[::-1]).is_success
    assert all((target.parent / r).is_file() for r in names)


def test_invalid_references_and_caption_warnings(sample):
    client, target = sample
    names = upload(client, target)
    for refs in ([target.name], ["../unrelated.png"], ["missing.png"], [names[0], names[0]]):
        result = client.put("/api/references", json={"path":str(target), "references":refs, "previous":[]})
        assert result.status_code == 400
    assert client.post("/api/references/import", data={"path":str(target)},
                       files={"files": ("test.png", b"broken", "image/png")}).status_code == 400
    target.with_suffix(".txt").write_text("<Picture 7>")
    Path(str(target) + ".meta.json").write_text(json.dumps({"references":names}))
    (target.parent / names[0]).unlink()
    issues = client.post("/api/sample-checks?tag2_profile=mmh3i", json={"paths":[str(target)]}).json()[str(target)]["issues"]
    assert {"Invalid reference", "Picture number"} <= {x["title"] for x in issues}


def test_crop_variant_masks_and_overrides(sample):
    client, target = sample
    names = upload(client, target)
    params = {"tag2_profile":"mmh3i"}
    detail = Image.new("L", (72,48), 0)
    detail.paste(255, (5,8,15,12))
    out = io.BytesIO()
    detail.save(out, "PNG")
    assert client.post("/api/mask", params=dict(params, role="detail"), data={"image_path": str(target)},
                       files={"mask": ("mask.png", out.getvalue(), "image/png")}).is_success
    assert client.post("/api/mask/guard", params=dict(params, path=str(target), radius=3, feather=0)).is_success
    assert not Path(str(target) + ".mask.png").exists()
    assert client.post("/api/media/meta/apply", params=params, json={"paths":[str(target)],
        "changes":{"origin_id":"scene", "references":names, "split":"train"}}).json()["ok"]
    result = client.post("/api/crop/variant", params=params, json={
        "path":str(target), "new_name":"crop.png", "scale_label":"close",
        "crop":{"x":4,"y":6,"w":26,"h":20}})
    assert result.is_success, result.text
    cropped = Path(result.json()["path"])
    for role in ("detail","guard"):
        image = client.get("/api/mask/image", params=dict(params, path=str(cropped), role=role))
        mask = Image.open(io.BytesIO(image.content))
        assert mask.size == (26,20)
        assert mask.getpixel((0,2)) == (255 if role == "guard" else 0)
    assert Image.open(target).size == (72,48)
    assert Image.open(target.parent / names[0]).size == (72,48)
    meta = client.get("/api/media/meta", params=dict(params, path=str(cropped))).json()
    assert meta["references"] == names and meta["scale_label"] == "close" and meta["origin_id"] == "scene"
    clone = server._prepare_clone_plan(str(target.parent), "new", [str(target), str(cropped)])
    assert len([src for src, dst in clone["copy_items"] if src.parent.name == ".references"]) == 2


def test_separate_crop_for_aligned_input(sample):
    client, target = sample
    names = upload(client, target)
    assert client.post("/api/media/meta/apply", json={"paths":[str(target)], "changes":{
        "references":names, "origin_id":"pair"}}).json()["ok"]
    params = {"path":str(target), "new_name":"variant.png", "crop":{"x":4,"y":1,"w":26,"h":20},
              "aligned":[names[0]]}
    response = client.post("/api/crop/variant?tag2_profile=mmh3i", json=params)
    assert response.is_success, response.text
    variant = Path(response.json()["path"])
    refs = client.get("/api/references", params={"path":str(variant),"tag2_profile":"mmh3i"}).json()["items"]
    assert [Image.open(row["path"]).size for row in refs] == [(26,20), (72,48)]
    assert [row["name"] for row in refs] == [refs[0]["name"], names[1]]
    assert refs[0]["name"] != names[0]
    assert Image.open(target.parent / names[0]).size == (72,48)
    assert server._read_metadata_file(str(target))["references"] == names


def test_repair_several_broken_slots(sample):
    client, target = sample
    missing = [".references/one.png", ".references/two.png"]
    server._write_metadata_file(str(target), {"references": missing})
    payload = {"path":str(target), "references":missing[1:], "previous":missing}
    assert client.put("/api/references", json=payload).is_success
    assert server._read_metadata_file(str(target))["references"] == missing[1:]
