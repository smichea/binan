# /// script
# requires-python = ">=3.10"
# dependencies = ["reportlab==5.1.3", "pillow"]
# ///
"""Assemble the twelve episodes of a season into a printable album.

    uv run build_album.py              # tl, en and fr
    uv run build_album.py --lang fr    # one language

Writes album/mga-bakas-ng-binan-1-<lang>-interior.pdf (pages with 3 mm bleed,
TrimBox set) and album/mga-bakas-ng-binan-1-<lang>-cover.pdf (back cover,
spine and front cover on one sheet, 3 mm bleed). The spine follows the page
count: PAPER_MM is the thickness of one sheet, to be checked with the printer.
"""

import argparse
import json
import subprocess
import tempfile
from io import BytesIO
from pathlib import Path

from PIL import Image
from reportlab import rl_config
from reportlab.graphics import renderPDF
from reportlab.graphics.barcode.qr import QrCodeWidget
from reportlab.graphics.shapes import Drawing
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen.canvas import Canvas
from reportlab.platypus import Frame, Paragraph

import build_comic as bc

ROOT = bc.ROOT
OUT = ROOT / "album"
SERIES = "Mga Bakas ng Biñan"
W = 170.0                      # trim width, mm (the episode pages)
H = bc.HEIGHT * bc.SCALE / mm  # trim height, mm (265.6)
BLEED = 3.0
PAPER_MM = 0.1                 # one sheet of 115 g/m² silk paper, about 0.1 mm
C = bc.COLORS
SITE = "https://smichea.github.io/binan/"
# Cover art: album/cover-art.png, generated with Figma AI (gpt-image) from the style bible.


# ---------------------------------------------------------------- helpers

def jpeg(image, quality=90):
    data = BytesIO()
    image.convert("RGB").save(data, format="JPEG", quality=quality)
    data.seek(0)
    return ImageReader(data)


def panel_crop(episode, art, panel_id):
    book = bc.read(ROOT / "episodes" / episode / "dialogues.json")
    for page in book["pages"]:
        for panel in page["panels"]:
            if page["art"] == art and panel["id"] == panel_id:
                x, y, w, h = panel["rect"]
                return Image.open(ROOT / "episodes" / episode / "panels" / art).crop((x, y, x + w, y + h))
    raise KeyError(panel_id)


def opener_panel(folder):
    """The widest landscape panel of an episode drawn on the page art."""
    book = bc.read(folder / "dialogues.json")
    best = None
    for page in book["pages"]:
        for panel in page["panels"]:
            if "art" in panel:
                continue
            x, y, w, h = panel["rect"]
            score = w * h * (1 if w > h else 0.6)
            if best is None or score > best[0]:
                best = (score, page["art"], panel["rect"])
    _, art, (x, y, w, h) = best
    return Image.open(folder / "panels" / art).crop((x, y, x + w, y + h))


def text(c, s, x, y, size, font=bc.BODY, color="ink", align="left", max_w=None):
    """One line of text at baseline y (mm); shrinks to max_w if given."""
    if max_w:
        size = min(size, max_w * mm / pdfmetrics.stringWidth(s, font, 1))
    c.setFont(font, size)
    c.setFillColor(C[color])
    draw = {"left": c.drawString, "center": c.drawCentredString, "right": c.drawRightString}[align]
    draw(x * mm, y * mm, s)
    return size


def paragraphs(c, items, x, y, w, h, size=11.5, align=TA_LEFT, color="ink", leading=1.32, space=2.2):
    """Flow paragraphs into a frame whose bottom-left corner is (x, y) mm. Fails if they overflow."""
    style = ParagraphStyle("p", fontName=bc.BODY, fontSize=size, leading=size * leading,
                           textColor=C[color], alignment=align, spaceAfter=space * mm)
    story = [Paragraph(s, style) for s in items]
    frame = Frame(x * mm, y * mm, w * mm, h * mm, 0, 0, 0, 0, showBoundary=0)
    frame.addFromList(story, c)
    if story:
        raise ValueError(f"Text overflows its frame: {items[0][:40]!r}…")


def sun(c, x, y, r):
    """The series mark: a sun over two waves, centred on (x, y) mm, radius r mm."""
    k = r / 26
    c.setFillColor(C["ochre"])
    c.circle(x * mm, y * mm, r * mm, fill=1, stroke=0)
    c.setLineWidth(6 * k * mm / 2.83)
    c.setLineCap(1)
    c.setStrokeColor(C["lagoon"])
    for dy in (9, 22):
        yy = y - dy * k
        c.bezier((x - 30 * k) * mm, yy * mm, (x - 10 * k) * mm, (yy + 12 * k) * mm,
                 (x + 2 * k) * mm, (yy - 12 * k) * mm, (x + 30 * k) * mm, yy * mm)


def season_badge(c, lines, x, y, r):
    """A tilted red roundel: 'SEASON' / big number / episode count."""
    c.saveState()
    c.translate(x * mm, y * mm)
    c.rotate(10)
    c.setFillColor(C["ink"])
    c.circle(0.5 * mm, -0.6 * mm, r * mm, fill=1, stroke=0)
    c.setFillColor(C["red"])
    c.setStrokeColor(C["paper"])
    c.setLineWidth(1.6)
    c.circle(0, 0, r * mm, fill=1, stroke=1)
    c.setFillColor(C["paper"])
    for s, size, dy, font in [(lines[0], r * 1.0, r * 0.5, bc.DISPLAY), (lines[1], r * 2.5, -r * 0.3, bc.DISPLAY),
                              (lines[2], r * 0.7, -r * 0.7, bc.BODY)]:
        size = min(size, 1.55 * r * mm / pdfmetrics.stringWidth(s, font, 1))
        c.setFont(font, size)
        c.drawCentredString(0, dy * mm, s)
    c.restoreState()


def outlined(c, s, x, y, size, max_w, font=bc.DISPLAY, fill="paper", stroke=2.6):
    """Centred text with an ink outline and a soft shadow, legible over a picture."""
    size = min(size, max_w * mm / pdfmetrics.stringWidth(s, font, 1))
    t = c.beginText()
    for dx, dy, mode, col, lw in [(0.5, -0.5, 2, "ink", stroke), (0, 0, 2, "ink", stroke), (0, 0, 0, fill, 0)]:
        c.saveState()
        c.setFont(font, size)
        c.setLineWidth(lw)
        c.setLineJoin(1)
        c.setStrokeColor(C["ink"])
        c.setFillColor(C[col])
        t = c.beginText()
        t.setTextRenderMode(mode)
        t.setFont(font, size)
        w = pdfmetrics.stringWidth(s, font, size)
        t.setTextOrigin((x + dx) * mm - w / 2, (y + dy) * mm)
        t.textOut(s)
        c.drawText(t)
        c.restoreState()


def picture(c, image, x, y, w, h=None, border=True):
    iw, ih = image.size
    h = h or w * ih / iw
    c.drawImage(jpeg(image), x * mm, y * mm, w * mm, h * mm)
    if border:
        c.setStrokeColor(C["ink"])
        c.setLineWidth(0.6)
        c.rect(x * mm, y * mm, w * mm, h * mm, fill=0, stroke=1)
    return h


def qr(c, url, x, y, size):
    widget = QrCodeWidget(url, barLevel="M")
    bx, by, bw, bh = widget.getBounds()
    d = Drawing(size * mm, size * mm, transform=[size * mm / (bw - bx), 0, 0, size * mm / (bh - by), 0, 0])
    d.add(widget)
    renderPDF.draw(d, c, x * mm, y * mm)


def badge(c, label, x, y, r, color="red", size=None):
    c.setFillColor(C[color])
    c.circle(x * mm, y * mm, r * mm, fill=1, stroke=0)
    text(c, label, x, y - r * 0.36, size or r * 2.0, bc.DISPLAY, "paper", "center")


def background(c, color="paper"):
    c.setFillColor(C[color])
    c.rect(-BLEED * mm, -BLEED * mm, (W + 2 * BLEED) * mm, (H + 2 * BLEED) * mm, fill=1, stroke=0)


def folio(c, n):
    text(c, str(n), W / 2, 9, 9, bc.BODY, "lagoon", "center")


def book_cover(edition):
    """Page 1 of the full book edition as an image."""
    pdf = ROOT.parent / "book" / "word" / f"history_{'tagalog' if edition == 'tl' else 'english'}.pdf"
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run(["pdftoppm", "-r", "110", "-png", "-f", "1", "-l", "1", "-singlefile", str(pdf),
                        f"{tmp}/c"], check=True)
        return Image.open(f"{tmp}/c.png").copy()


# ---------------------------------------------------------------- pages

class Album:
    def __init__(self, lang, texts):
        self.lang, self.t = lang, texts[lang]
        self.chapters = texts["chapters"]
        self.episodes = sorted(p for p in (ROOT / "episodes").iterdir() if (p / "dialogues.json").exists())
        self.page = 0
        self.openers = {}
        info = []
        for folder in self.episodes:
            book = bc.read(folder / "dialogues.json")
            language = folder / "translations" / f"{lang}.json"
            strings, edition = bc.load_language(folder, book, language)
            tl_title = bc.read(folder / "translations" / "tl.json")["title"]
            info.append(dict(folder=folder, book=book, strings=strings, edition=edition, tl_title=tl_title))
        self.info = info
        self.pages = 4 + 9 * len(info) + 2
        if self.pages % 2:
            raise ValueError("Odd page count")
        first = 5
        for n, _ in enumerate(info):
            self.openers[n] = first + 9 * n

    def start(self, c):
        self.page += 1
        w, h = (W + 2 * BLEED) * mm, (H + 2 * BLEED) * mm
        c.setPageSize((w, h))
        c.setTrimBox((BLEED * mm, BLEED * mm, w - BLEED * mm, h - BLEED * mm))
        c.setBleedBox((0, 0, w, h))
        c.saveState()
        c.translate(BLEED * mm, BLEED * mm)

    def end(self, c):
        c.restoreState()
        c.showPage()

    # --- front matter
    def title_page(self, c):
        t = self.t
        background(c)
        sun(c, W / 2, H - 40, 15)
        text(c, SERIES.upper(), W / 2, H - 78, 60, bc.DISPLAY, "ink", "center", max_w=150)
        text(c, t["subtitle"], W / 2, H - 90, 15, bc.BODY, "red", "center", max_w=150)
        text(c, f'{t["season"]} · {t["tagline"]}', W / 2, H - 100, 12, bc.BODY, "lagoon", "center", max_w=150)
        sheet = Image.open(ROOT / "bible/characters/lira-igo.png")
        lira, igo = sheet.crop((20, 0, 300, 660)), sheet.crop((790, 0, 1050, 660))
        hh = 105
        c.drawImage(jpeg(lira), (W / 2 - 4 - hh * 280 / 660) * mm, 42 * mm, hh * 280 / 660 * mm, hh * mm)
        c.drawImage(jpeg(igo), (W / 2 + 4) * mm, 42 * mm, hh * 260 / 660 * mm, hh * mm)
        text(c, t["after"], W / 2, 30, 11, bc.BODY, "ink", "center", max_w=150)
        text(c, t["author"], W / 2, 20, 14, bc.DISPLAY, "ink", "center")

    def colophon(self, c):
        background(c)
        lines = [self.t["colophon"][0]] + self.t["colophon"][1:]
        paragraphs(c, [f"<b>{lines[0]}</b>"] + lines[1:], 20, 20, W - 40, 110, size=9, color="ink", space=1.6)

    def intro(self, c):
        t = self.t
        background(c)
        text(c, t["intro_title"].upper(), 20, H - 32, 34, bc.DISPLAY, "ink", max_w=W - 40)
        sheet = Image.open(ROOT / "bible/characters/lira-igo.png")
        h = picture(c, sheet, 20, H - 40 - 87, W - 40, border=False)
        paragraphs(c, t["intro"], 20, 18, W - 40, H - 40 - h - 26, size=11.5)
        folio(c, self.page)

    def contents(self, c):
        t = self.t
        background(c)
        text(c, t["toc_title"].upper(), 20, H - 32, 34, bc.DISPLAY, "ink")
        row, top = 17.4, H - 44
        for n, e in enumerate(self.info):
            y = top - (n + 1) * row
            thumb = opener_panel(e["folder"])
            picture(c, thumb, 20, y + 1.6, 25, 14.4)
            badge(c, e["book"]["number"], 54, y + 8.8, 4.6, size=11)
            text(c, e["strings"]["title"], 62, y + 9.8, 14, bc.DISPLAY, "ink", max_w=82)
            if self.lang != "tl":
                text(c, e["tl_title"], 62, y + 4.2, 9.5, bc.BODY, "lagoon", max_w=82)
            text(c, str(self.openers[n]), W - 20, y + 7.6, 12, bc.BODY, "red", "right")
        folio(c, self.page)

    # --- episodes
    def opener(self, c, n, e):
        t = self.t
        background(c)
        sun(c, 28, H - 26, 8)
        text(c, SERIES.upper(), 42, H - 29.5, 13, bc.DISPLAY, "ink")
        text(c, f'{e["strings"]["issue"].upper()} {e["book"]["number"]}', W / 2, H - 62, 26, bc.DISPLAY, "red", "center")
        text(c, e["strings"]["title"].upper(), W / 2, H - 84, 44, bc.DISPLAY, "ink", "center", max_w=W - 30)
        if self.lang != "tl":
            text(c, e["tl_title"], W / 2, H - 95, 14, bc.BODY, "lagoon", "center")
        img = opener_panel(e["folder"])
        ph = (W + 2 * BLEED) * img.size[1] / img.size[0]
        c.drawImage(jpeg(img), -BLEED * mm, (H - 101 - ph) * mm, (W + 2 * BLEED) * mm, ph * mm)
        paragraphs(c, [t["blurbs"][n]], 18, 24, W - 36, H - 101 - ph - 5 - 24, size=13, align=TA_CENTER)
        text(c, f'{t["sources_head"][1]} : {self.chapters[n]}'.replace(" :", ":" if self.lang != "fr" else " :"),
             W / 2, 16, 10.5, bc.BODY, "red", "center", max_w=W - 36)
        folio(c, self.page)

    def episode_page(self, c, e, number, page):
        background(c)
        c.scale(bc.SCALE, bc.SCALE)
        bc.draw_page(c, e["folder"], e["book"], page, number, e["strings"], e["edition"], compact=True)

    # --- back matter
    def going_further(self, c):
        t = self.t
        background(c)
        text(c, t["more_title"].upper(), 20, H - 32, 34, bc.DISPLAY, "ink", max_w=W - 40)
        cover = book_cover(self.lang)
        cw = 52
        ch = picture(c, cover, 20, H - 46 - cw * cover.size[1] / cover.size[0], cw)
        paragraphs(c, t["more"][:2], 80, H - 46 - ch, W - 100, ch, size=11.5)
        paragraphs(c, [f"<i>{t['more'][2]}</i>"], 20, 105, W - 40, H - 56 - ch - 4 - 105, size=12, color="red")
        ed = bc.read(ROOT / "references/editions.json")[self.lang if self.lang != "fr" else "en"]
        for i, (label, url) in enumerate([(t["book_label"], ed["url"]),
                                          (t["read_label"], f"{SITE}comics/?lang={self.lang}")]):
            x = 34 + i * 70
            qr(c, url, x, 68, 30)
            text(c, label, x + 15, 63, 11, bc.BODY, "ink", "center")
        heads = Image.open(ROOT / "bible/characters/lira-igo.png").crop((0, 660, 1536, 1024))
        picture(c, heads, 20, 18, W - 40, border=False)
        folio(c, self.page)

    def sources(self, c):
        t = self.t
        background(c)
        text(c, t["sources_title"].upper(), 20, H - 32, 30, bc.DISPLAY, "ink", max_w=W - 40)
        head = t["sources_head"]
        top = H - 46
        text(c, head[0], 20, top, 10, bc.BODY, "red")
        text(c, head[1], W - 20, top, 10, bc.BODY, "red", "right")
        for n, e in enumerate(self.info):
            y = top - 9 - n * 14.5
            c.setStrokeColor(C["lagoon"])
            c.setLineWidth(0.3)
            c.line(20 * mm, (y + 6.8) * mm, (W - 20) * mm, (y + 6.8) * mm)
            text(c, f'{e["book"]["number"]}  {e["strings"]["title"]}', 20, y, 13, bc.BODY, "ink", max_w=90)
            text(c, self.chapters[n], W - 20, y, 11, bc.BODY, "ink", "right", max_w=55)
        folio(c, self.page)

    def interior(self, path):
        c = Canvas(str(path), invariant=1, pageCompression=1)
        c.setTitle(f"{SERIES} · {self.t['season']} ({self.lang})")
        c.setAuthor(self.t["author"])
        for draw in (self.title_page, self.colophon, self.intro, self.contents):
            self.start(c); draw(c); self.end(c)
        for n, e in enumerate(self.info):
            self.start(c); self.opener(c, n, e); self.end(c)
            for number, page in enumerate(e["book"]["pages"], 1):
                self.start(c); self.episode_page(c, e, number, page); self.end(c)
        for draw in (self.going_further, self.sources):
            self.start(c); draw(c); self.end(c)
        c.save()
        if self.page != self.pages:
            raise ValueError(f"{self.page} pages, expected {self.pages}")

    # --- cover
    def cover(self, path):
        t = self.t
        spine = round(self.pages / 2 * PAPER_MM + 0.5, 1)
        cw, ch = 2 * W + spine + 2 * BLEED, H + 2 * BLEED
        c = Canvas(str(path), pagesize=(cw * mm, ch * mm), invariant=1, pageCompression=1)
        c.setTitle(f"{SERIES} · {t['season']} ({self.lang}) · cover")
        c.setTrimBox((BLEED * mm, BLEED * mm, (cw - BLEED) * mm, (ch - BLEED) * mm))
        c.setFillColor(C["paper"])
        c.rect(0, 0, cw * mm, ch * mm, fill=1, stroke=0)

        # front cover, origin at its trim corner
        c.saveState()
        c.translate((BLEED + W + spine) * mm, BLEED * mm)
        art = Image.open(OUT / "cover-art.png")
        aw = (H + 2 * BLEED) * art.size[0] / art.size[1]   # full height, sides cropped evenly
        c.saveState()
        clip = c.beginPath()
        clip.rect(0, -BLEED * mm, (W + BLEED) * mm, (H + 2 * BLEED) * mm)
        c.clipPath(clip, stroke=0)
        c.drawImage(jpeg(art, 94), (W / 2 - aw / 2) * mm, -BLEED * mm, aw * mm, (H + 2 * BLEED) * mm)
        c.restoreState()
        outlined(c, SERIES.upper(), W / 2, H - 34, 62, W - 24)
        outlined(c, t["subtitle"], W / 2, H - 47, 20, W - 40, font=bc.BODY, fill="ochre", stroke=1.1)
        season_badge(c, t["badge"], 27, H - 70, 14)
        author = t["author"].upper()
        size = 17
        aw2 = pdfmetrics.stringWidth(author, bc.DISPLAY, size) / mm
        outlined(c, author, W - 12 - aw2 / 2, 11, size, 80, fill="red", stroke=0.8)
        c.restoreState()

        # spine
        c.setFillColor(C["lagoon"])
        c.rect((BLEED + W) * mm, 0, spine * mm, ch * mm, fill=1, stroke=0)
        if spine >= 5:
            c.saveState()
            c.translate((BLEED + W + spine / 2) * mm, (BLEED + H / 2) * mm)
            c.rotate(-90)
            label = f"{SERIES.upper()} · {t['season'].upper()}"
            size = min(spine * 0.62 * 2.83, 160 * mm / pdfmetrics.stringWidth(label, bc.DISPLAY, 1))
            c.setFont(bc.DISPLAY, size)
            c.setFillColor(C["paper"])
            c.drawCentredString(0, -size * 0.35, label)
            c.restoreState()

        # back cover
        c.saveState()
        c.translate(BLEED * mm, BLEED * mm)
        paragraphs(c, [t["back_blurb"]], 16, H - 52, W - 32, 40, size=12)
        tw, gap = (W - 32 - 2 * 4) / 3, 4
        th = tw * 0.58
        for n, e in enumerate(self.info):
            col, row = n % 3, n // 3
            x = 16 + col * (tw + gap)
            y = H - 54 - (row + 1) * (th + 9)
            picture(c, opener_panel(e["folder"]), x, y + 5, tw, th)
            text(c, f'{e["book"]["number"]} · {e["strings"]["title"]}', x, y + 1.2, 8.5, bc.BODY, "ink", max_w=tw)
        cover = book_cover(self.lang)
        bw = 30
        bh = picture(c, cover, 16, 26, bw)
        paragraphs(c, [f'<b>{t["book_label"]}</b>', t["back_book"]], 52, 26, W - 52 - 50, bh, size=10)
        qr(c, SITE, W - 16 - 28, 30, 28)
        text(c, "smichea.github.io/binan", W - 16 - 14, 26, 7.5, bc.BODY, "ink", "center")
        text(c, f'{t["audience"]} · CC0', 16, 14, 9, bc.BODY, "lagoon")
        c.restoreState()
        c.save()
        return spine


def main():
    rl_config.useA85 = False
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--lang", help="tl, en or fr")
    parser.add_argument("--cover-only", action="store_true", help="Rebuild the covers only")
    parser.add_argument("--quality", type=int, default=86, help="JPEG quality of the page art")
    args = parser.parse_args()
    bc.JPEG_QUALITY = args.quality
    for alias, filename in [(bc.BODY, "ComicNeue-Bold.ttf"), (bc.DISPLAY, "Bangers-Regular.ttf")]:
        pdfmetrics.registerFont(TTFont(alias, str(ROOT / "fonts" / filename)))
    from reportlab.lib.fonts import addMapping
    for bold in (0, 1):
        for italic in (0, 1):
            addMapping(bc.BODY, bold, italic, bc.BODY)
    texts = json.loads((OUT / "texts.json").read_text(encoding="utf-8"))
    for lang in [args.lang] if args.lang else ["tl", "en", "fr"]:
        album = Album(lang, texts)
        inside = OUT / f"mga-bakas-ng-binan-1-{lang}-interior.pdf"
        if not args.cover_only:
            album.interior(inside)
        spine = album.cover(OUT / f"mga-bakas-ng-binan-1-{lang}-cover.pdf")
        print(f"OK {lang}: {album.pages} pages, cover with {spine} mm spine" + (" (cover only)" if args.cover_only else ""))


if __name__ == "__main__":
    main()
