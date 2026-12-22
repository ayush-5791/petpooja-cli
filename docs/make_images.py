"""Redraws the README pictures from real demo output. Needs Chrome and ffmpeg.  Run: python docs/make_images.py"""
import html, os, re, subprocess, sys, tempfile
from pathlib import Path

from playwright.sync_api import sync_playwright

OUT = Path(__file__).parent / "images"
HOME = tempfile.mkdtemp()
CSS = """*{box-sizing:border-box;margin:0}body{background:#0e1f1a;font-family:-apple-system,'Segoe UI',Inter,Arial,sans-serif;color:#f6f1e4}
.term{background:#0a1512;border:1px solid #28443a;border-radius:14px;overflow:hidden}
.bar{height:38px;background:#142a23;display:flex;align-items:center;gap:8px;padding:0 16px}.bar i{width:12px;height:12px;border-radius:50%;background:#37574b}
pre{font:17px/1.5 Menlo,Consolas,monospace;padding:20px 24px;color:#d9e5dd;white-space:pre}
.p{color:#f2b544;font-weight:700}.g{color:#6fd39b}.r{color:#ff8a72}.d{color:#7f998d}
h1{font-size:76px;letter-spacing:-2px;line-height:1.04}h1 b{color:#f2b544}.sub{font-size:28px;line-height:1.4;color:#b9cbc1;margin-top:24px}
.tag{display:inline-block;border:1px solid #37574b;border-radius:99px;padding:8px 18px;font-size:19px;color:#b9cbc1;margin:26px 8px 0 0}"""


def demo(*args):
    r = subprocess.run([sys.executable, "-m", "petpooja", "--demo", *args], capture_output=True, encoding="utf-8",
                       env={**os.environ, "PETPOOJA_HOME": HOME})
    return re.sub(r"Backup: .*", "Backup: ~/.petpooja/backups/20261222-101500", r.stdout + r.stderr).rstrip()


def paint(text):
    t = html.escape(text)
    t = re.sub(r"(?m)(?<=\s)(\+[\d,.]+%?)", r"<span class=g>\1</span>", t)
    t = re.sub(r"(?m)(?<=\s)(-[\d,.]+%?)(?=\s|$)", r"<span class=r>\1</span>", t)
    t = re.sub(r"(Done and read back[^\n]*)", r"<span class=g>\1</span>", t)
    return re.sub(r"(?m)^(Note:[^\n]*|Nothing sent yet[^\n]*)", r"<span class=d>\1</span>", t)


def term(blocks, cursor=False):
    s = "\n\n".join(f"<span class=p>$</span> <b>{html.escape(c)}</b>" + (f"\n{paint(o)}" if o else "") for c, o in blocks)
    return f"<div class=term><div class=bar><i></i><i></i><i></i></div><pre>{s}{'█' if cursor else ''}</pre></div>"


def lines(text, n):
    return "\n".join(text.split("\n")[:n])


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    insights = demo("insights", "--top", "4")
    variance = demo("variance", "--from", "2026-12-01", "--to", "2026-12-21", "--top", "6")
    plan = demo("reprice", "--category", "South Indian", "--percent", "5", "--round", "5", "--area", "Zomato")
    pid = re.search(r"apply (\w{8})", plan)[1]
    applied = demo("apply", pid, "--yes")
    with sync_playwright() as p:
        b = p.chromium.launch(channel="chrome")

        def shot(name, body, w, h=None, scale=2):
            pg = b.new_page(viewport={"width": w, "height": h or 400}, device_scale_factor=scale)
            pg.set_content(f"<style>{CSS}</style><body>{body}</body>")
            pg.screenshot(path=str(name), full_page=h is None)
            pg.close()

        hero = term([("petpooja insights", lines(insights, 14))])
        left = ("<div><h1>Your Petpooja,<br><b>from the terminal.</b></h1><div class=sub>See what sells. Find missing stock.<br>"
                "Change the menu safely.</div><span class=tag>Unofficial</span><span class=tag>Mac</span><span class=tag>Windows</span>"
                "<span class=tag>Free and open source</span></div>")
        card = lambda size: (f"<div style='padding:56px 0 0 64px;height:{size}px;overflow:hidden;display:grid;"  # noqa: E731
                             f"grid-template-columns:640px 900px;gap:44px'>{left}<div style='margin-top:6px'>{hero}</div></div>")
        shot(OUT / "banner.png", card(500), 1280, 500)
        shot(OUT / "social-preview.png", card(640), 1280, 640, 1)
        pad = "<div style='padding:28px'>{}</div>"
        shot(OUT / "insights.png", pad.format(term([("petpooja insights", insights)])), 1120)
        shot(OUT / "variance.png", pad.format(term([("petpooja variance --from 2026-12-01 --to 2026-12-21",
                                                      variance)])), 1120)

        cmds = [("petpooja insights", lines(insights, 14)),
                ('petpooja reprice --category "South Indian" --percent 5 --round 5 --area Zomato', plan),
                (f"petpooja apply {pid} --yes", applied)]
        frames, tmp = [], Path(tempfile.mkdtemp())
        pg = b.new_page(viewport={"width": 1080, "height": 540})
        for c, o in cmds:
            for n in [*range(0, len(c), 4), len(c)]:
                frames.append((term([(c[:n], "")], True), 0.07))
            frames.append((term([(c, o)]), 4.0))
        listing = ""
        for n, (body, secs) in enumerate(frames):
            pg.set_content(f"<style>{CSS}.term{{height:500px}}</style><body><div style='padding:20px'>{body}</div></body>")
            pg.screenshot(path=str(tmp / f"{n:03}.png"))
            listing += f"file '{tmp / f'{n:03}.png'}'\nduration {secs}\n"
        (tmp / "list.txt").write_text(listing + f"file '{tmp / f'{len(frames) - 1:03}.png'}'\n")
        subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-f", "concat", "-safe", "0", "-i", str(tmp / "list.txt"), "-vf",
                        "fps=14,split[a][b];[a]palettegen=max_colors=64[p];[b][p]paletteuse=dither=none", str(OUT / "demo.gif")], check=True)
        b.close()


if __name__ == "__main__":
    main()
