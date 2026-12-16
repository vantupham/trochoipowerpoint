"""Vẽ ảnh xem trước thẻ Ribbon từ ribbon/customUI.xml và ribbon/icons/.

Cách chạy:
    python tools/make_ribbon_preview.py ribbon/customUI.xml ribbon/ribbon_preview.png

Ảnh đọc trực tiếp nhóm, nút, nhãn và icon trong customUI.xml nên luôn khớp
Ribbon thật (kể cả số trò trong nhãn nhóm). Bố cục mô phỏng Office:
nút lớn icon 32 px, nút nhỏ icon 16 px xếp 3 dòng một cột.
"""
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

NS = ""  # đặt theo thẻ gốc của customUI.xml (2006 hoặc 2009)
SCALE = 2
TAB_TITLE = "Trò chơi lớp học"

BG = (243, 243, 243)
TAB_BG = (255, 255, 255)
TEXT = (38, 38, 38)
MUTED = (96, 96, 96)
LINE = (214, 214, 214)
ACCENT = (196, 62, 28)  # màu thẻ PowerPoint

LARGE_ICON = 32
SMALL_ICON = 16
LARGE_MIN_W = 44
PAD_X = 6
GROUP_PAD = 6
SMALL_ROWS = 3
SMALL_ROW_H = 22
BODY_H = 74
GROUP_LABEL_H = 20
TAB_H = 30
FONT_PX = 12
ARROW_W = 10
ONE_LINE_MAX = 76


def s(v):
    return int(round(v * SCALE))


def load_font(bold=False):
    names = ["segoeuib.ttf", "seguisb.ttf"] if bold else ["segoeui.ttf"]
    for name in names + ["DejaVuSans.ttf"]:
        for folder in ("C:/Windows/Fonts", "/usr/share/fonts/truetype/dejavu"):
            p = Path(folder) / name
            if p.exists():
                return ImageFont.truetype(str(p), s(FONT_PX))
    return ImageFont.load_default()


FONT = load_font()
FONT_B = load_font(bold=True)


def text_w(text, font=FONT):
    return font.getlength(text) / SCALE


def icon(icons_dir, name, size):
    p = icons_dir / f"{name}.png"
    if not p.exists():
        raise FileNotFoundError(f"Thiếu icon {p}")
    return Image.open(p).convert("RGBA").resize((s(size), s(size)), Image.LANCZOS)


def split_label(label: str) -> list[str]:
    """Chia nhãn nút lớn như Office: nhãn ngắn một dòng, nhãn dài ngắt tại khoảng trắng gần giữa."""
    words = label.split(" ")
    if len(words) == 1 or text_w(label) + ARROW_W <= ONE_LINE_MAX:
        return [label]
    best = min(range(1, len(words)),
               key=lambda i: abs(text_w(" ".join(words[:i])) - text_w(" ".join(words[i:]))))
    return [" ".join(words[:best]), " ".join(words[best:])]


def draw_arrow(draw: ImageDraw.ImageDraw, x: float, y: float) -> None:
    """Tam giác thả xuống của nút menu (phông Segoe UI không có ký tự ▾)."""
    draw.polygon([(s(x), s(y)), (s(x + 6), s(y)), (s(x + 3), s(y + 3.5))], fill=TEXT)


def build_items(group):
    """Đọc phần tử của một nhóm thành danh sách mục cần vẽ."""
    items, smalls = [], []

    def flush():
        if smalls:
            items.append(("smalls", list(smalls)))
            smalls.clear()

    for el in group:
        tag = el.tag.replace(NS, "")
        if tag == "separator":
            flush()
            items.append(("sep", None))
        elif tag in ("button", "menu"):
            if el.get("size") == "large":
                flush()
                items.append(("large", (el.get("label"), el.get("image"), tag == "menu")))
            else:
                smalls.append((el.get("label"), el.get("image")))
    flush()
    return items


def item_width(kind, data):
    if kind == "sep":
        return 9
    if kind == "large":
        lines = split_label(data[0])
        arrow = ARROW_W if data[2] else 0
        return max(LARGE_MIN_W, max(text_w(t) for t in lines) + arrow + PAD_X * 2)
    cols = [data[i:i + SMALL_ROWS] for i in range(0, len(data), SMALL_ROWS)]
    return sum(max(SMALL_ICON + 4 + text_w(lbl) + PAD_X * 2 for lbl, _ in col) for col in cols)


def draw_item(img, draw, icons_dir, kind, data, x, y0, w):
    if kind == "sep":
        draw.line([(s(x + 4), s(y0 + 4)), (s(x + 4), s(y0 + BODY_H - 4))], fill=LINE, width=s(1))
        return
    if kind == "large":
        label, image, is_menu = data
        img.alpha_composite(icon(icons_dir, image, LARGE_ICON), (s(x + (w - LARGE_ICON) / 2), s(y0 + 4)))
        lines = split_label(label)
        for i, line in enumerate(lines):
            is_last = i == len(lines) - 1
            arrow = ARROW_W if is_menu and is_last else 0
            left = x + (w - text_w(line) - arrow) / 2
            ty = y0 + 40 + i * 15
            draw.text((s(left), s(ty)), line, font=FONT, fill=TEXT, anchor="lt")
            if arrow:
                draw_arrow(draw, left + text_w(line) + 4, ty + 7)
        return
    cx = x
    for c in range(0, len(data), SMALL_ROWS):
        col = data[c:c + SMALL_ROWS]
        cw = max(SMALL_ICON + 4 + text_w(lbl) + PAD_X * 2 for lbl, _ in col)
        for r, (label, image) in enumerate(col):
            ry = y0 + 4 + r * SMALL_ROW_H
            img.alpha_composite(icon(icons_dir, image, SMALL_ICON), (s(cx + PAD_X), s(ry + 3)))
            draw.text((s(cx + PAD_X + SMALL_ICON + 4), s(ry + 11)), label, font=FONT, fill=TEXT, anchor="lm")
        cx += cw


def render(xml_path, out_path):
    global NS
    root = ET.parse(xml_path).getroot()
    NS = root.tag[: root.tag.index("}") + 1] if root.tag.startswith("{") else ""
    icons_dir = Path(xml_path).parent / "icons"
    groups = []
    for g in root.iter(NS + "group"):
        items = [(k, d, item_width(k, d)) for k, d in build_items(g)]
        content_w = sum(w for _, _, w in items)
        width = max(content_w, text_w(g.get("label")) + 12) + GROUP_PAD * 2
        groups.append((g.get("label"), items, width, content_w))

    total_w = sum(w for _, _, w, _ in groups) + 8
    total_h = TAB_H + BODY_H + GROUP_LABEL_H + 8
    img = Image.new("RGBA", (s(total_w), s(total_h)), BG + (255,))
    draw = ImageDraw.Draw(img)

    # Thẻ Ribbon đang chọn
    tab_w = text_w(TAB_TITLE, FONT_B) + 24
    draw.rectangle([0, s(TAB_H - 1), s(total_w), s(total_h)], fill=TAB_BG)
    draw.line([(0, s(TAB_H - 1)), (s(total_w), s(TAB_H - 1))], fill=LINE, width=s(1))
    draw.rectangle([s(8), s(4), s(8 + tab_w), s(TAB_H - 1)], fill=TAB_BG, outline=LINE, width=s(1))
    draw.line([(s(9), s(TAB_H - 1)), (s(7 + tab_w), s(TAB_H - 1))], fill=TAB_BG, width=s(2))
    draw.text((s(8 + tab_w / 2), s(TAB_H / 2 + 2)), TAB_TITLE, font=FONT_B, fill=ACCENT, anchor="mm")
    draw.line([(s(16), s(TAB_H - 3)), (s(tab_w), s(TAB_H - 3))], fill=ACCENT, width=s(2))

    x = 4
    y0 = TAB_H + 2
    for label, items, width, content_w in groups:
        ix = x + GROUP_PAD + (width - GROUP_PAD * 2 - content_w) / 2
        for kind, data, w in items:
            draw_item(img, draw, icons_dir, kind, data, ix, y0, w)
            ix += w
        draw.text((s(x + width / 2), s(y0 + BODY_H + GROUP_LABEL_H / 2)), label,
                  font=FONT, fill=MUTED, anchor="mm")
        draw.line([(s(x + width), s(y0 + 4)), (s(x + width), s(y0 + BODY_H + GROUP_LABEL_H - 2))],
                  fill=LINE, width=s(1))
        x += width

    img.convert("RGB").save(out_path, optimize=True)
    print(f"Đã ghi {out_path} ({img.width}x{img.height})")


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit("Cách dùng: python tools/make_ribbon_preview.py ribbon/customUI.xml ribbon/ribbon_preview.png")
    render(sys.argv[1], sys.argv[2])
