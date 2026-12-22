import json
import click, pytest, requests
import petpooja as pp


class Resp:
    def __init__(self, code, cookies=()):
        self.status_code, self.ok, self.text = code, code < 400, ""
        self.cookies = list(cookies)


@pytest.fixture
def portal(tmp_path, monkeypatch):
    monkeypatch.setattr(pp, "HOME", tmp_path)
    monkeypatch.setattr(pp, "STATE", tmp_path / "session.json")
    monkeypatch.setattr(pp, "_lock", None)
    pp.STATE.write_text(json.dumps({"cookies": [
        {"name": "S", "value": "old", "domain": ".petpooja.com", "path": "/"}]}))
    return pp.Portal()


def test_renews_once_saves_cookie_and_repeats(portal, monkeypatch):
    log = []

    def fake(method, url, **kw):
        log.append(url)
        if url.startswith(pp.BILLING):
            portal.s.cookies.set("S", "new", domain=".petpooja.com", path="/")
            return Resp(200, ["S"])
        return Resp(200 if portal.s.cookies.get("S") == "new" else 401)

    monkeypatch.setattr(portal.s, "request", fake)
    assert portal.call("GET", pp.API + "/x").ok
    assert len(log) == 3
    assert json.loads(pp.STATE.read_text(encoding="utf-8"))["cookies"][0]["value"] == "new"


def test_really_signed_out(portal, monkeypatch):
    monkeypatch.setattr(portal.s, "request", lambda m, u, **k: Resp(302 if u.startswith(pp.BILLING) else 401))
    with pytest.raises(click.ClickException, match="login"):
        portal.call("GET", pp.API + "/x")
