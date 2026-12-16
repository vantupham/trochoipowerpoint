#!/usr/bin/env python3
"""Phu luc in duoc: the goi y cho tat ca tro, lay tu docs/GoiY.txt.

    python3 tools/make_phuluc.py docs/PhuLuc_GoiY_40_tro.pdf
"""
import sys
from pathlib import Path

from reportlab.lib.colors import HexColor
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (BaseDocTemplate, Frame, KeepTogether, PageTemplate, Paragraph, Spacer, Table,
                                TableStyle)

sys.path.insert(0, str(Path(__file__).parent))
from make_ribbon import GAMES, GROUPS  # noqa: E402

FD = "/usr/share/fonts/truetype/dejavu/"
pdfmetrics.registerFont(TTFont("DV", FD + "DejaVuSans.ttf"))
pdfmetrics.registerFont(TTFont("DVB", FD + "DejaVuSans-Bold.ttf"))
pdfmetrics.registerFontFamily("DV", normal="DV", bold="DVB")

NAVY = HexColor("#1F3864")
ACC = HexColor("#1E88E5")
GREY = HexColor("#666666")

st = {
    "h0": ParagraphStyle("h0", fontName="DVB", fontSize=20, leading=26, textColor=NAVY, spaceAfter=4),
    "sub": ParagraphStyle("sub", fontName="DV", fontSize=10, leading=14, textColor=GREY, spaceAfter=10),
    "grp": ParagraphStyle("grp", fontName="DVB", fontSize=14, leading=18, textColor=ACC, spaceBefore=6, spaceAfter=4),
    "h": ParagraphStyle("h", fontName="DVB", fontSize=12, leading=15, textColor=NAVY),
    "lv": ParagraphStyle("lv", fontName="DV", fontSize=8.5, leading=11, textColor=GREY),
    "b": ParagraphStyle("b", fontName="DV", fontSize=8.8, leading=11.6),
    "k": ParagraphStyle("k", fontName="DVB", fontSize=8.8, leading=11.6, textColor=NAVY),
}


def esc(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def parse(path):
    data, cur = {}, None
    for line in Path(path).read_text(encoding="utf-8").splitlines():
        if not line.strip() or line.startswith("#"):
            continue
        if line.startswith("["):
            cur = line.strip("[] \t")
            data[cur] = {"MUC": [], "Y": [], "BAM": [], "MEO": [], "MON": [], "LOP": []}
            continue
        parts = line.split("\t")
        if cur and parts[0] in data[cur]:
            data[cur][parts[0]].append(parts[1:])
    return data


def card(code, name, level, macro, d):
    rows = []
    head = [Paragraph(esc(name), st["h"]),
            Paragraph(esc("Cấp học: " + level + ("   ·   cần lưu .pptm" if macro else "")), st["lv"])]
    rows.append([head, ""])

    def add(label, items):
        if items:
            rows.append([Paragraph(label, st["k"]), [Paragraph(esc(x), st["b"]) for x in items]])

    add("Dùng để", [" ".join(p) for p in d["MUC"]])
    add("Ý tưởng", ["• " + p[0] + ": " + (p[1] if len(p) > 1 else "") for p in d["Y"]])
    add("Bấm vào đâu", [p[0] for p in d["BAM"]])
    add("Mẹo nhập", ["• " + p[0] for p in d["MEO"]])
    add("Ví dụ theo môn", ["• " + p[0] for p in d["MON"]])
    add("Khi lên lớp", ["• " + p[0] for p in d["LOP"]])
    t = Table(rows, colWidths=[30 * mm, 150 * mm])
    t.setStyle(TableStyle([
        ("SPAN", (0, 0), (1, 0)),
        ("BACKGROUND", (0, 0), (1, 0), HexColor("#E3F2FD")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("BOX", (0, 0), (-1, -1), 0.8, ACC),
        ("LINEBELOW", (0, 0), (-1, -2), 0.3, HexColor("#BBDEFB")),
        ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    return KeepTogether([t, Spacer(1, 6)])


def footer(c, doc):
    c.setFont("DV", 8)
    c.setFillColor(GREY)
    c.drawString(15 * mm, 10 * mm, f"Trò chơi lớp học · Phụ lục: gợi ý tùy chỉnh {len(GAMES)} trò")
    c.drawRightString(195 * mm, 10 * mm, "Trang %d" % doc.page)


def main():
    out = sys.argv[1]
    data = parse(Path(__file__).parent.parent / "docs" / "GoiY.txt")
    doc = BaseDocTemplate(out, pagesize=A4, leftMargin=15 * mm, rightMargin=15 * mm, topMargin=14 * mm, bottomMargin=16 * mm,
                          title=f"Phụ lục: gợi ý tùy chỉnh {len(GAMES)} trò", author="Phạm Văn Tú")
    frame = Frame(doc.leftMargin, doc.bottomMargin, doc.width, doc.height, id="f")
    doc.addPageTemplates([PageTemplate(id="p", frames=[frame], onPage=footer)])
    story = [Paragraph(f"Phụ lục: gợi ý tùy chỉnh cho {len(GAMES)} trò chơi", st["h0"]),
             Paragraph("In ra để tra nhanh khi soạn bài. Mỗi thẻ có: trò dùng để làm gì, các ý tưởng biến tấu "
                       "(trong hộp Tùy chỉnh có nút Thử ngay), tùy chọn nằm ở thẻ nào, mẹo nhập, ví dụ theo môn và "
                       "cách dẫn dắt khi lên lớp.", st["sub"])]
    n = 0
    for gcode, glabel, _, gdesc in GROUPS:
        items = [g for g in GAMES if g[2] == gcode]
        if not items:
            continue
        story.append(Paragraph(esc(glabel + ": " + gdesc), st["grp"]))
        for code, name, _, level, macro, _ in items:
            if code in data:
                story.append(card(code, name, level, macro, data[code]))
                n += 1
    doc.build(story)
    print("ok", n, "the ->", out)


if __name__ == "__main__":
    main()
