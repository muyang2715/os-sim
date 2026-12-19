from __future__ import annotations

from fastapi.testclient import TestClient

from webos.app import create_webos_app


def test_webos_desktop_plugins_drive_and_wol() -> None:
    app = create_webos_app(swap_host="", router_host="127.0.0.1")
    with TestClient(app) as client:
        idx = client.get("/")
        assert idx.status_code == 200
        assert "MuyokOS" in idx.text

        pl = client.get("/api/plugins")
        assert pl.status_code == 200
        ids = {p["id"] for p in pl.json()["plugins"]}
        assert {
            "clipboard_sync",
            "os_sim_app",
            "qr_airdrop",
            "quick_bookmarks",
            "web_terminal",
            "pomodoro_focus",
        }.issubset(ids)

        # Verify new plugin APIs
        assert client.get("/api/plugins/qr_airdrop/info").status_code == 200
        assert client.get("/api/plugins/quick_bookmarks/list").status_code == 200
        assert client.get("/api/plugins/web_terminal/presets").status_code == 200
        assert client.get("/api/plugins/pomodoro_focus/todos").status_code == 200

        # Test hot-loaded clipboard plugin API
        add_clip = client.post("/api/plugins/clipboard_sync/items", json={"text": "hello-webos"})
        assert add_clip.status_code == 200
        clips = client.get("/api/plugins/clipboard_sync/items").json()["items"]
        assert any(c["text"] == "hello-webos" for c in clips)
        clip_id = next(c["id"] for c in clips if c["text"] == "hello-webos")
        assert client.delete(f"/api/plugins/clipboard_sync/items/{clip_id}").status_code == 200

        # Test Drive upload-raw, list, stream, delete
        up = client.post("/api/drive/upload-raw?name=sample_test.txt", content=b"webos-drive-ok")
        assert up.status_code == 200
        lst = client.get("/api/drive/list").json()["files"]
        assert any(f["name"] == "sample_test.txt" for f in lst)
        st = client.get("/api/drive/stream?name=sample_test.txt")
        assert st.status_code == 200 and st.content == b"webos-drive-ok"
        assert client.delete("/api/drive/file?name=sample_test.txt").status_code == 200

        # Test WOL validation
        bad_wol = client.post("/api/router/wol", json={"mac": "bad"})
        assert bad_wol.status_code == 400
        ok_wol = client.post("/api/router/wol", json={"mac": "AA:BB:CC:DD:EE:FF"})
        assert ok_wol.status_code == 200
