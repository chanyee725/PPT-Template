"""Rough slide previews for when LibreOffice is not installed.

    python tools/preview.py templates/interim-report.pptx preview

Draws shape boxes, fills and wrapped text, with charts as empty frames. It
centres text across and up and down (PREVIEW_DPI=144 for a sharper picture), so use it to catch overlaps and
crowding, not to judge the final look. Writes slide-NN.png and sheet-N.png
(six slides per sheet).
"""

import math
import os
import re
import subprocess
import sys
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Emu

DPI = int(os.environ.get("PREVIEW_DPI", "72"))
S = DPI / 72  # pixels per point
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"


def font_path(*patterns: str) -> str:
    """The first pattern fc-match really has; it never fails, it substitutes."""
    for pattern in patterns:
        out = subprocess.run(
            ["fc-match", "-f", "%{family}\t%{file}", pattern],
            capture_output=True,
            text=True,
        ).stdout
        family, _, path = out.partition("\t")
        if pattern.split(":")[0].lower() in family.lower():
            return path
    return path


SANS = font_path("Pretendard", "NanumGothic", "Noto Sans CJK KR")
BOLD = font_path("Pretendard:bold", "NanumGothic:bold", "Noto Sans CJK KR:bold")


def scheme(deck) -> dict:
    colors = {}
    for rel in deck.slide_masters[0].part.rels.values():
        if rel.reltype.endswith("/theme"):
            xml = rel.target_part.blob.decode("utf-8")
            colors = dict(re.findall(r'<a:(\w+)><a:srgbClr val="(\w{6})"/>', xml))
    alias = {"tx1": "dk1", "bg1": "lt1", "tx2": "dk2", "bg2": "lt2"}
    out = {k: colors.get(v, "FF00FF") for k, v in alias.items()}
    out.update(colors)
    return out


def colour(el, sch):
    if el is None:
        return None
    for c in el.iter():
        if c.tag == A + "srgbClr":
            return "#" + c.get("val")
        if c.tag == A + "schemeClr":
            return "#" + sch.get(c.get("val"), "FF00FF")
    return None


def fill_and_line(shape, sch):
    sppr = shape._element.find(".//" + P + "spPr")
    fill = line = None
    if sppr is None:
        return None, None
    for c in sppr:
        if c.tag == A + "solidFill":
            fill = colour(c, sch)
        if c.tag == A + "ln" and c.find(A + "noFill") is None:
            line = colour(c, sch)
    return fill, line


def layout(text_frame, w, sch):
    """Wrapped lines per paragraph: [(text, font, ink, center, height)]."""
    lines = []
    for para in text_frame.paragraphs:
        runs = para.runs
        run = runs[0] if runs else None
        pt = run.font.size.pt if run is not None and run.font.size else 14
        ink = "#222222"
        if run is not None:
            ink = colour(run._r.find(".//" + A + "solidFill"), sch) or ink
        bold = run is not None and run.font.bold
        font = ImageFont.truetype(BOLD if bold else SANS, max(6, int(pt * S)))
        center = para.alignment is not None and int(para.alignment) == 2
        line = ""
        for word in "".join(r.text for r in runs).split(" "):
            trial = (line + " " + word).strip()
            if font.getlength(trial) > w and line:
                lines.append((line, font, ink, center, pt * 1.25 * S))
                line = word
            else:
                line = trial
        lines.append((line, font, ink, center, pt * 1.25 * S))
    return lines


def write(d, text_frame, x, y, w, h, sch):
    lines = layout(text_frame, w, sch)
    body = text_frame._txBody.find(A + "bodyPr")
    anchor = body.get("anchor") if body is not None else None
    total = sum(l[4] for l in lines)
    if anchor == "ctr":
        y += (h - total) / 2
    elif anchor == "b":
        y += h - total
    for text, font, ink, center, lh in lines:
        dx = (w - font.getlength(text)) / 2 if center else 0
        d.text((x + dx, y), text, fill=ink, font=font)
        y += lh


def wrap(d, text, x, y, w, pt, font_file, ink, center=False):
    font = ImageFont.truetype(font_file, max(6, int(pt * S)))

    def offset(line):
        return (w - font.getlength(line)) / 2 if center else 0

    for para in text.split("\n"):
        line = ""
        for word in para.split(" "):
            trial = (line + " " + word).strip()
            if font.getlength(trial) > w and line:
                d.text((x + offset(line), y), line, fill=ink, font=font)
                y += pt * 1.25 * S
                line = word
            else:
                line = trial
        d.text((x + offset(line), y), line, fill=ink, font=font)
        y += pt * 1.25 * S


def line_style(shape):
    """(dashed, head at start, head at end) of a line shape."""
    ln = shape._element.find(".//" + A + "ln")
    if ln is None:
        return False, False, False
    dash = ln.find(A + "prstDash")
    dashed = dash is not None and dash.get("val") != "solid"

    def head(tag):
        el = ln.find(A + tag)
        return el is not None and el.get("type", "none") != "none"

    return dashed, head("headEnd"), head("tailEnd")


def draw_line(d, p0, p1, ink, width, dashed, start, end):
    (x0, y0), (x1, y1) = p0, p1
    length = math.hypot(x1 - x0, y1 - y0) or 1
    ux, uy = (x1 - x0) / length, (y1 - y0) / length
    if dashed:
        step, t = 4 * S, 0.0
        while t < length:
            u = min(t + step, length)
            d.line([x0 + ux * t, y0 + uy * t, x0 + ux * u, y0 + uy * u], fill=ink, width=width)
            t += 2 * step
    else:
        d.line([x0, y0, x1, y1], fill=ink, width=width)
    size = 5 * S
    for on, (tx, ty), sgn in ((start, p0, -1), (end, p1, 1)):
        if on:
            bx, by = tx - sgn * ux * size, ty - sgn * uy * size
            d.polygon([(tx, ty), (bx - uy * size / 2, by + ux * size / 2), (bx + uy * size / 2, by - ux * size / 2)], fill=ink)


def draw(d, shapes, sch):
    for sh in shapes:
        if sh.left is None:
            continue
        x, y, w, h = [
            Emu(v).inches * DPI for v in (sh.left, sh.top, sh.width, sh.height)
        ]
        if sh.shape_type == MSO_SHAPE_TYPE.TABLE:
            yy = y
            for r, row in enumerate(sh.table.rows):
                xx, rh = x, Emu(row.height).inches * DPI
                for ci, cell in enumerate(row.cells):
                    cw = Emu(sh.table.columns[ci].width).inches * DPI
                    if r == 0:
                        d.rectangle([xx, yy, xx + cw, yy + rh], fill="#" + sch["lt2"])
                    wrap(d, cell.text, xx + 6 * S, yy + 4 * S, cw - 12 * S, 13, SANS, "#222222")
                    xx += cw
                d.line([x, yy + rh, x + w, yy + rh], fill="#CCCCCC")
                yy += rh
            continue
        if sh.has_chart:
            d.rectangle([x, y, x + w, y + h], outline="#BBBBBB")
            d.text((x + 5, y + 5), "[chart]", fill="#999999")
            continue
        fill, line = fill_and_line(sh, sch)
        geom = sh._element.find(".//" + A + "prstGeom")
        kind = geom.get("prst") if geom is not None else "rect"
        if kind == "line":
            dashed, start, end = line_style(sh)
            p0, p1 = (x, y), (x + w, y + h)
            if round(sh.rotation) % 180 == 90:  # a level line turned upright
                cx, cy = x + w / 2, y + h / 2
                p0, p1 = (cx, cy - w / 2), (cx, cy + w / 2)
                if round(sh.rotation) % 360 == 270:
                    p0, p1 = p1, p0
            if sh._element.find(".//" + A + "xfrm").get("flipV") == "1":
                p0, p1 = (p0[0], p1[1]), (p1[0], p0[1])
            draw_line(d, p0, p1, line or "#888888", max(1, int(S)), dashed, start, end)
        elif kind == "ellipse":
            d.ellipse([x, y, x + w, y + h], fill=fill, outline=line)
        elif fill or line:
            radius = 6 * S if "round" in kind.lower() else 0
            box = [x, y, x + max(w, 1), y + max(h, 1)]
            d.rounded_rectangle(box, radius=radius, fill=fill, outline=line)
        if sh.has_text_frame and sh.text_frame.text.strip():
            write(d, sh.text_frame, x, y, w, h, sch)


def main() -> None:
    deck = Presentation(sys.argv[1])
    out = Path(sys.argv[2] if len(sys.argv) > 2 else "preview")
    out.mkdir(parents=True, exist_ok=True)
    sch = scheme(deck)
    size = (
        int(Emu(deck.slide_width).inches * DPI),
        int(Emu(deck.slide_height).inches * DPI),
    )
    pages = []
    for n, slide in enumerate(deck.slides, 1):
        img = Image.new("RGB", size, "white")
        d = ImageDraw.Draw(img)
        bg = colour(slide.slide_layout._element.find(".//" + P + "bg"), sch)
        if bg:
            d.rectangle([0, 0, *size], fill=bg)
        draw(d, [s for s in slide.slide_layout.shapes if not s.is_placeholder], sch)
        draw(d, slide.shapes, sch)
        path = out / f"slide-{n:02d}.png"
        img.save(path)
        pages.append(path)
    w, h = size
    for k in range(0, len(pages), 6):
        sheet = Image.new("RGB", (w * 2 + 10, (h + 10) * 3), "#777777")
        for i, p in enumerate(pages[k : k + 6]):
            sheet.paste(Image.open(p), ((i % 2) * (w + 10), (i // 2) * (h + 10)))
        sheet.save(out / f"sheet-{k // 6}.png")
    print(f"{len(pages)} slides -> {out}")


if __name__ == "__main__":
    main()
