# /// script
# requires-python = ">=3.10"
# dependencies = ["reportlab==5.1.3"]
# ///
"""Letter a comic from its silent drawings and one JSON file per language."""

import argparse
import json
from io import BytesIO
from pathlib import Path

from PIL import Image
from reportlab import rl_config
from reportlab.lib.colors import HexColor
from reportlab.lib.units import mm
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen.canvas import Canvas

ROOT = Path(__file__).resolve().parent
DEFAULT_EPISODE = ROOT / "episodes/01-ang-lawa"
COLORS = {k: HexColor(v) for k, v in json.loads((ROOT / "bible/palette.json").read_text()).items()}
WIDTH, HEIGHT = 1120, 1750
SCALE = 170 * mm / WIDTH
ART_X, ART_Y = 48, 107
BODY, DISPLAY = "ComicNeue", "Bangers"
JPEG_QUALITY = 94  # for --compact; the album may lower it


def read(path):
    return json.loads(path.read_text(encoding="utf-8"))


def lettering(c, text, box, size, minimum, font=BODY, color="ink", align="center"):
    """Fit intentional line breaks to a box and refuse illegibly small lettering."""
    x, y, w, h = box
    lines = text.splitlines()
    if not text.strip():
        raise ValueError(f"Empty lettering at {box}")
    missing = {
        ch for ch in text if ch != "\n" and ord(ch) not in pdfmetrics.getFont(font).face.charWidths
    }
    if missing:
        raise ValueError(f"Missing glyphs in {font}: {missing}")
    width = max(pdfmetrics.stringWidth(s, font, 1) for s in lines)
    size = min(size, w / width, h / (1.1 * len(lines)))
    if size < minimum:
        raise ValueError(f"Needs a larger box or shorter lines ({size:.1f}): {text!r}")
    c.setFont(font, size)
    c.setFillColor(COLORS[color])
    start = y + h / 2 + size * (0.32 - 0.55 * (len(lines) - 1))
    for n, line in enumerate(lines):
        baseline = HEIGHT - start - n * 1.1 * size
        if align == "left":
            c.drawString(x, baseline, line)
        elif align == "right":
            c.drawRightString(x + w, baseline, line)
        else:
            c.drawCentredString(x + w / 2, baseline, line)


def bubble(c, box, tip):
    """Rounded balloon with the tail integrated into its outline."""
    x, y, w, h = box
    tx, ty = tip
    radius = min(w * 0.3, h * 0.46)
    cx, cy = x + w / 2, y + h / 2
    if x <= tx <= x + w and y <= ty <= y + h:
        raise ValueError(f"Balloon covers its tail at {tip}")
    # Place the base on the side facing the speaker, clear of rounded corners.
    dx, dy = (tx - cx) / w, (ty - cy) / h
    side = (0 if dy < 0 else 2) if abs(dy) >= abs(dx) else (1 if dx > 0 else 3)
    corners = [(x, y), (x + w, y), (x + w, y + h), (x, y + h)]
    path = c.beginPath()
    path.moveTo(x + radius, HEIGHT - y)
    for i, (ax, ay) in enumerate(corners):
        bx, by = corners[(i + 1) % 4]
        ux, uy = [(1, 0), (0, 1), (-1, 0), (0, -1)][i]
        vx, vy = -uy, ux
        if i == side:
            length = w if ux else h
            spread = min(13, (length - 2 * radius) / 2)
            offset = ((tx - ax) * ux + (ty - ay) * uy) * 0.55 + length * 0.225
            pos = max(radius + spread, min(length - radius - spread, offset))
            path.lineTo(ax + ux * (pos - spread), HEIGHT - ay - uy * (pos - spread))
            path.lineTo(tx, HEIGHT - ty)
            path.lineTo(ax + ux * (pos + spread), HEIGHT - ay - uy * (pos + spread))
        path.lineTo(bx - ux * radius, HEIGHT - by + uy * radius)
        k = radius * 0.448
        path.curveTo(
            bx - ux * k,
            HEIGHT - by + uy * k,
            bx + vx * k,
            HEIGHT - by - vy * k,
            bx + vx * radius,
            HEIGHT - by - vy * radius,
        )
    path.close()
    c.setLineWidth(3.1)
    c.setLineJoin(1)
    c.setFillColor(COLORS["balloon"])
    c.setStrokeColor(COLORS["ink"])
    c.drawPath(path, fill=1, stroke=1)


def add_line(c, item, translation, bounds):
    # Translation overrides affect lettering only, never the underlying illustration.
    if isinstance(translation, dict):
        item = item | {k: translation[k] for k in ("box", "to") if k in translation}
        translation = translation["text"]
    px, py, pw, ph = bounds
    x, y, w, h = item["box"]
    if min(x, y) < 0 or x + w > pw or y + h > ph or min(w, h) <= 0:
        raise ValueError(f"Outside panel: {item['key']}")
    x, y = x + px + ART_X, y + py + ART_Y
    if "to" in item:
        tx, ty = item["to"]
        if not (0 <= tx <= pw and 0 <= ty <= ph):
            raise ValueError(f"Tail outside panel: {item['key']}")
        bubble(c, (x, y, w, h), (tx + px + ART_X, ty + py + ART_Y))
        lettering(c, translation, (x + 21, y + 12, w - 42, h - 24), 30, 22)
    elif item["kind"] == "inscription":
        lettering(c, translation, (x, y, w, h), item["size"], 22, color="paper")
    else:
        place = item["kind"] == "place"
        c.setFillColor(COLORS["ink"])
        c.rect(x + 4, HEIGHT - y - h - 4, w, h, fill=1, stroke=0)
        c.setFillColor(COLORS["ochre" if place else "paper"])
        c.setStrokeColor(COLORS["ink"])
        c.setLineWidth(2.6)
        c.rect(x, HEIGHT - y - h, w, h, fill=1)
        lettering(c, translation, (x + 15, y + 5, w - 30, h - 10), 26, 22)


def furniture(c, book, page, number, strings, edition):
    c.setFillColor(COLORS["paper"])
    c.rect(0, 0, WIDTH, HEIGHT, fill=1, stroke=0)
    # A sun reflected on the water, repeated as a small series mark.
    c.setFillColor(COLORS["ochre"])
    c.circle(84, HEIGHT - 53, 26, fill=1, stroke=0)
    c.setLineWidth(6)
    c.setLineCap(1)
    c.setStrokeColor(COLORS["lagoon"])
    for y in [62, 75]:
        c.bezier(54, HEIGHT - y, 74, HEIGHT - y + 12, 86, HEIGHT - y - 12, 114, HEIGHT - y)
    lettering(c, book["series"].upper(), (133, 16, 553, 81), 65, 40, DISPLAY, "ink", "left")
    lettering(
        c,
        strings["issue"].upper() + "  " + book["number"],
        (696, 15, 369, 29),
        22,
        18,
        BODY,
        "red",
        "right",
    )
    lettering(c, strings["title"], (598, 42, 467, 51), 37, 25, BODY, "ink", "right")
    c.setFillColor(COLORS["red"])
    c.circle(1033, 57, 32, fill=1, stroke=0)
    lettering(c, str(number), (1003, HEIGHT - 84, 60, 53), 39, 23, DISPLAY, "paper")
    ref = page["book"]
    target = ref[edition["edition"]]
    label = edition["label"].format(chapter=ref["chapter"], page=target)
    lettering(c, label.upper(), (55, 1654, 932, 33), 23, 18, BODY, "red", "left")
    lettering(c, strings[page["footer"] + ".note"], (55, 1684, 932, 39), 25, 20, BODY, "ink", "left")
    c.linkURL(f'{edition["url"]}#page={target}', (55, 27, 986, 96), relative=1, thickness=0)


def page_image(path, compact):
    """Keep vector lettering separate from the optional JPEG stream in the PDF."""
    if not compact:
        return ImageReader(str(path))
    data = BytesIO()
    with Image.open(path) as image:
        image.convert("RGB").save(data, format="JPEG", quality=JPEG_QUALITY, subsampling=0)
    data.seek(0)
    return ImageReader(data)


def render(folder, book, language, compact=False):
    strings, edition = load_language(folder, book, language)
    output = BytesIO()
    c = Canvas(output, pagesize=(WIDTH * SCALE, HEIGHT * SCALE), invariant=1, pageCompression=1)
    c.setTitle(f"{book['series']} • {strings['title']} ({language.stem})")
    c.setAuthor("Sébastien Michéa")
    for number, page in enumerate(book["pages"], 1):
        c.scale(SCALE, SCALE)
        draw_page(c, folder, book, page, number, strings, edition, compact)
        c.showPage()
    c.save()
    return output.getvalue()


def load_language(folder, book, language):
    """The strings and book edition of one translation, checked against the episode."""
    strings = read(language)
    editions = read(ROOT / "references/editions.json")
    edition = editions.get(language.stem, editions["en"])
    required = ["issue", "title"]
    for page in book["pages"]:
        required.append(page["footer"] + ".note")
        required.extend(item["key"] for panel in page["panels"] for item in panel["lines"])
    if len(set(required)) != len(required):
        raise ValueError("Duplicate dialogue key")
    if set(required) != set(strings):
        raise ValueError(f"{language.stem}: unmatched keys {set(required) ^ set(strings)}")
    return strings, edition


def draw_page(c, folder, book, page, number, strings, edition, compact=False):
    """One lettered page, in page units (WIDTH x HEIGHT), on an already scaled canvas."""
    furniture(c, book, page, number, strings, edition)
    art = folder / "panels" / page["art"]
    drawing = page_image(art, compact)
    aw, ah = drawing.getSize()
    for panel in page["panels"]:
        x, y, w, h = panel["rect"]
        if min(x, y) < 0 or min(w, h) <= 0 or x + w > aw or y + h > ah:
            raise ValueError(f"Invalid panel {panel['id']} in {art}")
        c.saveState()
        clip = c.beginPath()
        clip.rect(ART_X + x, HEIGHT - ART_Y - y - h, w, h)
        c.clipPath(clip, stroke=0)
        if "art" in panel:
            c.drawImage(
                page_image(folder / "panels" / panel["art"], compact), ART_X + x, HEIGHT - ART_Y - y - h, w, h
            )
        else:
            c.drawImage(drawing, ART_X, HEIGHT - ART_Y - ah, aw, ah)
        c.restoreState()
        for item in panel["lines"]:
            add_line(c, item, strings[item["key"]], panel["rect"])


def main():
    rl_config.useA85 = False
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("folder", type=Path, default=DEFAULT_EPISODE, nargs="?")
    parser.add_argument("--check", action="store_true", help="Render and validate without writing.")
    parser.add_argument("--compact", action="store_true", help="Embed full-resolution JPEGs in reading PDFs.")
    parser.add_argument("--lang", help="Render one language by filename stem, e.g. tl.")
    args = parser.parse_args()
    for alias, filename in [(BODY, "ComicNeue-Bold.ttf"), (DISPLAY, "Bangers-Regular.ttf")]:
        pdfmetrics.registerFont(TTFont(alias, str(ROOT / "fonts" / filename)))
    book = read(args.folder / "dialogues.json")
    translations = sorted((args.folder / "translations").glob("*.json"))
    if args.lang:
        translations = [p for p in translations if p.stem == args.lang]
    if not translations:
        parser.error("No translations found")
    results = {}
    for language in translations:
        path = args.folder / f"{book['slug']}-{language.stem}.pdf"
        results[path] = render(args.folder, book, language, args.compact)
        print(f"OK {path.name} ({len(book['pages'])} pages)")
    if not args.check:
        for path, data in results.items():
            path.write_bytes(data)


if __name__ == "__main__":
    main()
