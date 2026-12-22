"""Render HTML pages from the work folder to PNG with headless Chrome.

usage: python render.py 3d <name> [<name> ...]      -> assets/3d_<name>.png (transparent, cropped)
       python render.py page <file.html> <out.png> <w> <h> [query]
"""
import mimetypes, pathlib, sys
from playwright.sync_api import sync_playwright
from PIL import Image

ROOT = pathlib.Path(__file__).parent
ASSETS = ROOT / "assets"; ASSETS.mkdir(exist_ok=True)


def serve(route):
    rel = route.request.url.split("http://local/", 1)[1].split("?", 1)[0]
    f = ROOT / rel
    if not f.is_file():
        return route.fulfill(status=404, body="missing")
    ctype = mimetypes.guess_type(str(f))[0] or "application/octet-stream"
    if f.suffix == ".js":
        ctype = "text/javascript"
    route.fulfill(status=200, body=f.read_bytes(), headers={"Content-Type": ctype})


def crop(path, pad=16):
    im = Image.open(path).convert("RGBA")
    bbox = im.getchannel("A").point(lambda a: 255 if a > 6 else 0).getbbox()
    if bbox:
        l, t, r, b = bbox
        im = im.crop((max(0, l - pad), max(0, t - pad), min(im.width, r + pad), min(im.height, b + pad)))
    im.save(path)


def main():
    mode = sys.argv[1]
    with sync_playwright() as p:
        b = p.chromium.launch(channel="chrome", args=["--use-angle=swiftshader", "--enable-unsafe-swiftshader", "--ignore-gpu-blocklist"])
        if mode == "3d":
            for name in sys.argv[2:]:
                pg = b.new_page(viewport={"width": 1100, "height": 1100})
                pg.on("console", lambda m: print("console:", m.text) if m.type == "error" else None)
                pg.on("pageerror", lambda e: print("pageerror:", e))
                pg.route("http://local/**", serve)
                pg.goto(f"http://local/3d/scene.html?c={name}")
                pg.wait_for_function("window.__done === true", timeout=60000)
                out = ASSETS / f"3d_{name}.png"
                pg.locator("canvas").screenshot(path=str(out), omit_background=True)
                crop(out)
                print("wrote", out, Image.open(out).size)
                pg.close()
        else:
            html, out, w, h = sys.argv[2], sys.argv[3], int(sys.argv[4]), int(sys.argv[5])
            q = sys.argv[6] if len(sys.argv) > 6 else ""
            pg = b.new_page(viewport={"width": w, "height": h}, device_scale_factor=2)
            pg.on("pageerror", lambda e: print("pageerror:", e))
            pg.route("http://local/**", serve)
            pg.goto(f"http://local/{html}{q}")
            pg.wait_for_timeout(400)
            pg.screenshot(path=str(ROOT / out), omit_background=True)
            print("wrote", out)
        b.close()


main()
