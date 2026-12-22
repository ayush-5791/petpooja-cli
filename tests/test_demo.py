"""The demo runs the real commands end to end as a separate program, so it also proves the install on each system."""
import json, os, re, subprocess, sys

import pytest

import petpooja as pp


@pytest.fixture
def demo(tmp_path):
    def run(*a, ok=True, flag="--demo"):
        env = {**os.environ, "PETPOOJA_HOME": str(tmp_path)}
        r = subprocess.run([sys.executable, "-m", "petpooja", *([flag] if flag else []), *a], env=env, capture_output=True, encoding="utf-8")
        assert (r.returncode == 0) == ok, r.stdout + r.stderr
        return r.stdout + r.stderr
    return run


def test_every_reading_command(demo, tmp_path):
    assert "Net sales" in demo("insights", "--days", "14")
    assert "Paneer" in demo("variance") and "Cost above the selling price: 1" in demo("food-cost", "--from", "2026-01-01", "--to", "2026-01-07")
    for a in (["items"], ["areas"], ["sales"], ["compare"], ["stock", "--negative"], ["movement"], ["recipes", "--missing"], ["reports"]):
        assert demo(*a)
    demo("report", "5", "--csv", str(tmp_path / "d.csv"))
    assert (tmp_path / "d.csv").read_bytes().count(b"\r\n") == 2 and b"\r\r" not in (tmp_path / "d.csv").read_bytes()


def test_change_with_rupee_and_hindi_text_survives_the_plan_file(demo):
    words = "₹ मसाला डोसा"
    plan = re.search(r"apply (\w{8})", demo("set", "Masala Dosa", "--description", words))[1]
    assert words in demo("plans", plan)
    assert "Done and read back" in demo("apply", plan, "--yes")
    assert json.loads(demo("items", "Masala Dosa", "--json"))[0]["Description"] == words


def test_switch_and_area_prices(demo):
    for a in (["switch", "Samosa", "--off"], ["switch", "Samosa", "--off", "--area", "Swiggy"], ["reprice", "--category", "Snacks", "--percent", "5", "--area", "Zomato"]):
        plan = re.search(r"apply (\w{8})", demo(*a))[1]
        assert "Done and read back" in demo("apply", plan, "--yes")


def test_a_demo_plan_cannot_reach_a_real_menu(demo):
    plan = re.search(r"apply (\w{8})", demo("set", "Samosa", "--price", "35"))[1]
    assert "No plan" in demo("apply", plan, "--yes", ok=False, flag=None)


def test_edge_is_used_when_chrome_is_missing():
    from playwright.sync_api import Error
    tried = []

    class P:
        class chromium:
            @staticmethod
            def launch_persistent_context(folder, channel, headless):
                tried.append(channel)
                if channel == "chrome":
                    raise Error("Chromium distribution 'chrome' is not found at C:\\x")
                return "edge"
    assert pp.open_browser(P, "x") == "edge" and tried == ["chrome", "msedge"]


@pytest.mark.skipif(not os.environ.get("PETPOOJA_BROWSER_TEST"), reason="opens a real browser window")
def test_real_browser_opens(tmp_path):
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        ctx = pp.open_browser(p, tmp_path / "profile")
        page = ctx.new_page()
        page.goto("data:text/html,<title>ok</title>")
        assert page.title() == "ok"
        ctx.close()
