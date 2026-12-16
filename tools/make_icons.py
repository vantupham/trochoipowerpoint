#!/usr/bin/env python3
"""Ve bo icon Ribbon (PNG 32x32, nen trong suot) cho add-in Tro choi lop hoc.

Ve o 256 px roi thu nho de net mem. Cach dung:
    python3 tools/make_icons.py ribbon/icons
"""
import math
import sys
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

S = 256
FONT = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"

RED = (229, 57, 53)
ORANGE = (255, 152, 0)
YELLOW = (255, 193, 7)
GREEN = (46, 160, 67)
BLUE = (30, 136, 229)
PURPLE = (142, 36, 170)
TEAL = (0, 137, 123)
NAVY = (31, 56, 100)
GREY = (120, 120, 120)
WHITE = (255, 255, 255)
DARK = (55, 55, 55)


def canvas():
    img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    return img, ImageDraw.Draw(img)


def font(px):
    return ImageFont.truetype(FONT, px)


def text_c(d, xy, s, px, fill):
    f = font(px)
    d.text(xy, s, font=f, fill=fill, anchor="mm")


def rrect(d, box, r, fill, outline=None, w=0):
    d.rounded_rectangle(box, radius=r, fill=fill, outline=outline, width=w)


def check(d, cx, cy, sz, w, fill):
    d.line([(cx - sz * 0.45, cy), (cx - sz * 0.1, cy + sz * 0.35), (cx + sz * 0.5, cy - sz * 0.35)], fill=fill, width=w, joint="curve")


def cross(d, cx, cy, sz, w, fill):
    d.line([(cx - sz / 2, cy - sz / 2), (cx + sz / 2, cy + sz / 2)], fill=fill, width=w)
    d.line([(cx - sz / 2, cy + sz / 2), (cx + sz / 2, cy - sz / 2)], fill=fill, width=w)


# --- Dung hay sai: dau tich xanh va dau nhan do ---------------------------
def dungsai():
    img, d = canvas()
    d.ellipse((8, 8, 148, 148), fill=GREEN)
    check(d, 78, 80, 90, 22, WHITE)
    d.ellipse((108, 108, 248, 248), fill=RED, outline=WHITE, width=10)
    cross(d, 178, 178, 60, 22, WHITE)
    return img


# --- Trac nghiem loai tru: 4 o A B C D, o dung mau xanh ---------------------
def loaitru():
    img, d = canvas()
    tiles = [("A", 8, 8, GREY), ("B", 136, 8, GREEN), ("C", 8, 136, GREY), ("D", 136, 136, GREY)]
    for ch, x, y, col in tiles:
        rrect(d, (x, y, x + 112, y + 112), 22, col)
        text_c(d, (x + 56, y + 58), ch, 76, WHITE)
    return img


# --- Hop qua bi mat --------------------------------------------------------
def hopqua():
    img, d = canvas()
    rrect(d, (28, 112, 228, 244), 14, RED)          # than hop
    rrect(d, (16, 76, 240, 124), 12, (198, 40, 40))  # nap hop
    d.rectangle((110, 76, 146, 244), fill=YELLOW)    # ruy bang doc
    # no
    d.ellipse((58, 20, 128, 84), outline=YELLOW, width=18)
    d.ellipse((128, 20, 198, 84), outline=YELLOW, width=18)
    d.ellipse((112, 60, 144, 92), fill=ORANGE)
    text_c(d, (178, 182), "?", 70, WHITE)
    return img


# --- O chu: luoi o, cot tu khoa to vang --------------------------------------
def ochu():
    img, d = canvas()
    cell = 78
    # (cot bat dau, so o) moi hang; cot 1 la cot tu khoa (to vang)
    rows = [(0, 3), (1, 2), (0, 3)]
    letters = {(0, 1): "A", (1, 1): "B", (2, 1): "C"}
    x0, y0 = 12, 12
    for r, (start, cnt) in enumerate(rows):
        for col in range(start, start + cnt):
            x, y = x0 + col * cell, y0 + r * cell
            fill = YELLOW if col == 1 else WHITE
            d.rectangle((x, y, x + cell - 6, y + cell - 6), fill=fill, outline=NAVY, width=8)
            if (r, col) in letters:
                text_c(d, (x + (cell - 6) / 2, y + (cell - 6) / 2 + 3), letters[(r, col)], 56, NAVY)
    return img


# --- Manh ghep bi an: buc anh, mot so manh con che ---------------------------
def manhghep():
    img, d = canvas()
    rrect(d, (8, 8, 248, 248), 20, (135, 206, 250))
    d.ellipse((150, 30, 210, 90), fill=YELLOW)                         # mat troi
    d.polygon([(8, 220), (90, 110), (170, 220)], fill=GREEN)           # nui
    d.polygon([(100, 220), (180, 130), (248, 220)], fill=(56, 142, 60))
    d.rectangle((8, 210, 248, 248), fill=(56, 142, 60))
    # 4 manh, 2 manh con che
    d.rectangle((8, 8, 128, 128), fill=PURPLE)
    text_c(d, (68, 70), "1", 70, WHITE)
    d.rectangle((128, 128, 248, 248), fill=ORANGE)
    text_c(d, (188, 190), "4", 70, WHITE)
    d.line([(128, 8), (128, 248)], fill=WHITE, width=6)
    d.line([(8, 128), (248, 128)], fill=WHITE, width=6)
    return img


# --- Lat the tri nho: the up va the ngua ------------------------------------
def latthe():
    img, d = canvas()
    # the up (phia sau, nghieng)
    back = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    bd = ImageDraw.Draw(back)
    rrect(bd, (30, 40, 140, 200), 16, BLUE, WHITE, 8)
    text_c(bd, (85, 122), "?", 80, WHITE)
    back = back.rotate(12, resample=Image.BICUBIC, center=(85, 120))
    img.alpha_composite(back)
    # the ngua (phia truoc, nghieng)
    front = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    fd = ImageDraw.Draw(front)
    rrect(fd, (116, 56, 226, 216), 16, WHITE, ORANGE, 10)
    fd.ellipse((141, 96, 201, 156), fill=RED)          # hinh tren mat the
    fd.polygon([(171, 166), (151, 196), (191, 196)], fill=GREEN)
    front = front.rotate(-10, resample=Image.BICUBIC, center=(171, 136))
    img.alpha_composite(front)
    return img


# --- Lat cap tim hinh: luoi o so, mot cap da mo lo anh phia sau -------------
def latcap():
    img, d = canvas()
    rrect(d, (8, 8, 248, 248), 20, (135, 206, 250))
    d.ellipse((150, 26, 214, 90), fill=YELLOW)
    d.polygon([(8, 236), (96, 120), (180, 236)], fill=GREEN)
    d.polygon([(110, 236), (186, 140), (248, 236)], fill=(56, 142, 60))
    cols = [RED, BLUE, PURPLE, ORANGE, TEAL, None, RED, None, BLUE]
    k = 0
    for r in range(3):
        for c in range(3):
            col = cols[k]
            k += 1
            if col is None:
                continue
            x0, y0 = 8 + c * 80, 8 + r * 80
            d.rectangle((x0, y0, x0 + 80, y0 + 80), fill=col, outline=WHITE, width=5)
            text_c(d, (x0 + 40, y0 + 42), str(k), 52, WHITE)
    return img


# --- Cho thu an: dau tho va cu ca rot ---------------------------------------
def chothuan():
    img, d = canvas()
    d.ellipse((40, 10, 80, 110), fill=(236, 236, 236), outline=GREY, width=4)
    d.ellipse((100, 10, 140, 110), fill=(236, 236, 236), outline=GREY, width=4)
    d.ellipse((20, 70, 160, 200), fill=(236, 236, 236), outline=GREY, width=4)
    d.ellipse((55, 115, 72, 135), fill=DARK)
    d.ellipse((108, 115, 125, 135), fill=DARK)
    d.ellipse((72, 150, 108, 180), fill=(240, 98, 146))
    d.polygon([(150, 120), (246, 200), (176, 236)], fill=ORANGE)
    d.polygon([(150, 120), (130, 80), (160, 104)], fill=GREEN)
    d.polygon([(150, 120), (170, 74), (172, 110)], fill=GREEN)
    return img


# --- Ghep tranh: khung 2x2, mot manh dang roi ra ----------------------------
def gheptranh():
    img, d = canvas()
    rrect(d, (8, 40, 176, 208), 10, (135, 206, 250))
    d.ellipse((110, 56, 160, 106), fill=YELLOW)
    d.polygon([(8, 208), (70, 120), (140, 208)], fill=GREEN)
    d.rectangle((92, 124, 176, 208), fill=(243, 243, 243))
    d.line([(92, 40), (92, 208)], fill=WHITE, width=6)
    d.line([(8, 124), (176, 124)], fill=WHITE, width=6)
    piece = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    pd = ImageDraw.Draw(piece)
    pd.rectangle((150, 130, 240, 220), fill=(56, 142, 60), outline=WHITE, width=6)
    piece = piece.rotate(-14, resample=Image.BICUBIC, center=(195, 175))
    img.alpha_composite(piece)
    return img


# --- Nem bong vao ro ------------------------------------------------------------
def nembong():
    img, d = canvas()
    rrect(d, (60, 8, 220, 100), 8, WHITE, GREY, 6)
    d.rectangle((110, 40, 170, 90), outline=RED, width=5)
    d.ellipse((90, 92, 190, 116), outline=ORANGE, width=10)
    d.polygon([(96, 108), (184, 108), (166, 170), (114, 170)], outline=GREY, fill=(240, 240, 240))
    d.ellipse((20, 150, 110, 240), fill=ORANGE, outline=(93, 55, 22), width=5)
    d.arc((20, 150, 110, 240), 200, 340, fill=(93, 55, 22), width=5)
    d.line([(65, 150), (65, 240)], fill=(93, 55, 22), width=5)
    return img


# --- Can thang bang -------------------------------------------------------------
def canbang():
    img, d = canvas()
    d.polygon([(128, 70), (100, 220), (156, 220)], fill=(120, 144, 156))
    d.rounded_rectangle((70, 220, 186, 240), radius=8, fill=(84, 110, 122))
    d.line([(28, 90), (228, 50)], fill=(69, 90, 100), width=14)
    d.ellipse((116, 58, 140, 82), fill=YELLOW)
    d.line([(28, 90), (8, 160)], fill=GREY, width=4)
    d.line([(28, 90), (48, 160)], fill=GREY, width=4)
    d.line([(228, 50), (208, 120)], fill=GREY, width=4)
    d.line([(228, 50), (248, 120)], fill=GREY, width=4)
    d.polygon([(0, 160), (56, 160), (46, 178), (10, 178)], fill=ORANGE)
    d.polygon([(200, 120), (256, 120), (246, 138), (210, 138)], fill=BLUE)
    d.rectangle((12, 118, 44, 160), fill=YELLOW)
    d.polygon([(214, 90), (242, 90), (248, 120), (208, 120)], fill=DARK)
    return img


# --- Di cho: to tien va vi -------------------------------------------------------
def dicho():
    img, d = canvas()
    rrect(d, (20, 100, 236, 236), 24, (121, 85, 72))
    rrect(d, (150, 140, 236, 196), 14, (93, 64, 55))
    d.ellipse((176, 156, 200, 180), fill=YELLOW)
    note = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    nd = ImageDraw.Draw(note)
    nd.rectangle((40, 30, 200, 110), fill=(56, 142, 60), outline=WHITE, width=6)
    text_c(nd, (120, 72), "10K", 52, WHITE)
    note = note.rotate(10, resample=Image.BICUBIC, center=(120, 70))
    img.alpha_composite(note)
    return img


# --- Truc thoi gian ---------------------------------------------------------------
def tructg():
    img, d = canvas()
    d.line([(10, 140), (236, 140)], fill=NAVY, width=12)
    d.polygon([(236, 120), (256, 140), (236, 160)], fill=NAVY)
    for x, col, up in [(50, RED, True), (128, GREEN, False), (200, BLUE, True)]:
        d.ellipse((x - 14, 126, x + 14, 154), fill=col, outline=WHITE, width=4)
        if up:
            rrect(d, (x - 40, 30, x + 40, 100), 10, col)
            d.line([(x, 100), (x, 126)], fill=col, width=5)
        else:
            rrect(d, (x - 40, 180, x + 40, 250), 10, col)
            d.line([(x, 154), (x, 180)], fill=col, width=5)
    return img


# --- Vong quay may man --------------------------------------------------------
def vongquay():
    img, d = canvas()
    cx, cy, r = 128, 140, 108
    cols = [RED, ORANGE, YELLOW, GREEN, BLUE, PURPLE]
    for i, c in enumerate(cols):
        d.pieslice((cx - r, cy - r, cx + r, cy + r), -90 + i * 60, -30 + i * 60, fill=c)
    d.ellipse((cx - r, cy - r, cx + r, cy + r), outline=WHITE, width=6)
    d.ellipse((cx - 26, cy - 26, cx + 26, cy + 26), fill=WHITE, outline=DARK, width=6)
    d.polygon([(cx - 26, 6), (cx + 26, 6), (cx, 52)], fill=DARK)   # kim chi
    return img


# --- Bang diem thi dua: cup vang ----------------------------------------------
def bangdiem():
    img, d = canvas()
    d.pieslice((52, -40, 204, 150), 0, 180, fill=YELLOW)              # mieng cup
    d.rectangle((52, 20, 204, 56), fill=YELLOW)
    d.arc((14, 30, 80, 110), 90, 270, fill=ORANGE, width=14)          # quai trai
    d.arc((176, 30, 242, 110), -90, 90, fill=ORANGE, width=14)        # quai phai
    d.rectangle((112, 146, 144, 196), fill=ORANGE)                    # than
    rrect(d, (64, 192, 192, 244), 10, NAVY)                           # de
    text_c(d, (128, 82), "1", 70, ORANGE)
    return img


# --- Tao / Cap nhat: dua phep ---------------------------------------------------
def generate():
    # Nut chinh: hinh tron cam do dam, mui ten lam moi trang, ngoi sao vang
    img, d = canvas()
    d.ellipse((6, 6, 250, 250), fill=(216, 67, 21))
    d.ellipse((6, 6, 250, 250), outline=(150, 40, 10), width=8)
    cx, cy, r, w = 128, 132, 72, 30
    box = (cx - r, cy - r, cx + r, cy + r)
    d.arc(box, 200, 330, fill=WHITE, width=w)
    d.arc(box, 20, 150, fill=WHITE, width=w)
    def head(ang_deg, direction):
        a = math.radians(ang_deg)
        px, py = cx + r * math.cos(a), cy + r * math.sin(a)
        tx, ty = -math.sin(a) * direction, math.cos(a) * direction
        nx, ny = math.cos(a), math.sin(a)
        L, Wd = 46, 34
        d.polygon([(px + tx * L, py + ty * L), (px + nx * Wd, py + ny * Wd), (px - nx * Wd, py - ny * Wd)], fill=WHITE)
    head(330, 1)
    head(150, 1)
    pts = []
    for k in range(10):
        ang = math.pi / 5 * k - math.pi / 2
        rr = 34 if k % 2 == 0 else 14
        pts.append((cx + rr * math.cos(ang), cy + 2 + rr * math.sin(ang)))
    d.polygon(pts, fill=(255, 214, 0))
    return img


def customize():
    # Ba thanh truot (tuy chinh) tren nen tim
    img, d = canvas()
    rrect(d, (10, 10, 246, 246), 40, PURPLE)
    for k, (y, x) in enumerate([(70, 160), (128, 90), (186, 140)]):
        d.line([(44, y), (212, y)], fill=WHITE, width=16)
        d.ellipse((x - 26, y - 26, x + 26, y + 26), fill=YELLOW, outline=WHITE, width=8)
    return img


# --- Choi thu: man hinh co nut phat ------------------------------------------------
def play():
    img, d = canvas()
    rrect(d, (12, 28, 244, 192), 18, NAVY)
    rrect(d, (28, 44, 228, 176), 10, WHITE)
    d.polygon([(104, 72), (104, 148), (166, 110)], fill=GREEN)
    d.rectangle((116, 192, 140, 220), fill=NAVY)
    rrect(d, (72, 216, 184, 236), 8, NAVY)
    return img


# --- Xoa tro choi: thung rac ------------------------------------------------------
def delete():
    img, d = canvas()
    rrect(d, (40, 44, 216, 72), 8, RED)
    rrect(d, (96, 20, 160, 48), 8, RED)
    d.polygon([(56, 80), (200, 80), (186, 240), (70, 240)], fill=RED)
    for x in (98, 128, 158):
        d.line([(x, 104), (x, 216)], fill=WHITE, width=12)
    return img


# --- Huong dan: dau hoi ----------------------------------------------------------
def helpicon():
    img, d = canvas()
    d.ellipse((12, 12, 244, 244), fill=BLUE)
    text_c(d, (128, 134), "?", 170, WHITE)
    return img


# ===================== Giai doan 2 =====================
def star_pts(cx, cy, r, n=5, inner=0.45, rot=-math.pi / 2):
    pts = []
    for k in range(n * 2):
        ang = rot + math.pi / n * k
        rr = r if k % 2 == 0 else r * inner
        pts.append((cx + rr * math.cos(ang), cy + rr * math.sin(ang)))
    return pts


# --- Bang o diem: luoi o diem ---------------------------------------------------
def bango():
    img, d = canvas()
    heads = [BLUE, PURPLE, TEAL]
    for c in range(3):
        x = 8 + c * 82
        rrect(d, (x, 8, x + 76, 52), 8, heads[c])
        for r in range(2):
            y = 60 + r * 96
            rrect(d, (x, y, x + 76, y + 88), 10, YELLOW if (c + r) % 2 == 0 else ORANGE)
            text_c(d, (x + 38, y + 46), str((r + 1) * 1), 58, NAVY)
    return img


# --- Ai nhanh hon: dong ho bam gio ----------------------------------------------
def nhanh():
    img, d = canvas()
    rrect(d, (104, 6, 152, 34), 6, DARK)
    d.rectangle((120, 30, 136, 52), fill=DARK)
    d.ellipse((24, 44, 232, 252), fill=RED)
    d.ellipse((44, 64, 212, 232), fill=WHITE)
    d.pieslice((44, 64, 212, 232), -90, 30, fill=(255, 205, 210))
    d.line([(128, 148), (128, 88)], fill=DARK, width=14)
    d.line([(128, 148), (172, 172)], fill=DARK, width=14)
    d.ellipse((116, 136, 140, 160), fill=DARK)
    return img


# --- Dien tu: cau co cho trong va but --------------------------------------------
def dientu():
    img, d = canvas()
    rrect(d, (8, 40, 248, 216), 18, WHITE, BLUE, 10)
    d.line([(36, 100), (100, 100)], fill=DARK, width=14)
    rrect(d, (112, 70, 220, 124), 10, GREEN)
    text_c(d, (166, 98), "ab", 46, WHITE)
    d.line([(36, 160), (220, 160)], fill=DARK, width=14)
    return img


# --- Hai qua: qua tao --------------------------------------------------------------
def haiqua():
    img, d = canvas()
    d.ellipse((24, 64, 140, 236), fill=RED)
    d.ellipse((116, 64, 232, 236), fill=RED)
    d.ellipse((60, 90, 196, 240), fill=RED)
    d.rectangle((120, 22, 136, 80), fill=(121, 85, 72))
    d.ellipse((138, 18, 222, 62), fill=GREEN)
    d.ellipse((52, 104, 92, 150), fill=(255, 138, 128))
    return img


# --- Xep chu: o chu xao tron --------------------------------------------------------
def xepchu():
    img, d = canvas()
    for i, (ch, col) in enumerate([("C", BLUE), ("A", ORANGE), ("T", GREEN)]):
        x = 8 + i * 82
        rrect(d, (x, 20, x + 76, 96), 12, col)
        text_c(d, (x + 38, 60), ch, 56, WHITE)
    d.line([(64, 112), (128, 150), (192, 112)], fill=DARK, width=12)
    d.polygon([(110, 150), (146, 150), (128, 172)], fill=DARK)
    for i, ch in enumerate("ACT"):
        x = 8 + i * 82
        rrect(d, (x, 172, x + 76, 248), 12, WHITE, NAVY, 8)
        text_c(d, (x + 38, 212), ch, 52, NAVY)
    return img


# --- Doan chu cai: o trong va phim ----------------------------------------------------
def doanchu():
    img, d = canvas()
    for i, ch in enumerate(["H", "", "A"]):
        x = 8 + i * 82
        rrect(d, (x, 16, x + 76, 100), 10, GREEN if ch else WHITE, NAVY, 8)
        if ch:
            text_c(d, (x + 38, 60), ch, 56, WHITE)
    for i, (ch, col) in enumerate([("A", BLUE), ("B", GREY), ("C", BLUE)]):
        x = 8 + i * 82
        rrect(d, (x, 140, x + 76, 216), 12, col)
        text_c(d, (x + 38, 180), ch, 52, WHITE)
    d.line([(96, 140), (168, 216)], fill=WHITE, width=10)
    return img


# --- The ghi nho: the hai mat voi mui ten lat -------------------------------------------
def theghinho():
    img, d = canvas()
    rrect(d, (20, 40, 160, 220), 18, PURPLE, WHITE, 8)
    text_c(d, (90, 130), "A", 90, WHITE)
    rrect(d, (120, 20, 244, 180), 18, WHITE, PURPLE, 10)
    text_c(d, (182, 100), "B", 80, PURPLE)
    d.arc((60, 150, 220, 260), 200, 340, fill=ORANGE, width=14)
    d.polygon([(200, 186), (232, 196), (206, 224)], fill=ORANGE)
    return img


# --- Noi cap: hai cot noi day --------------------------------------------------------------
def noicap():
    img, d = canvas()
    cols = [RED, BLUE, GREEN]
    for i in range(3):
        y = 20 + i * 80
        rrect(d, (8, y, 80, y + 56), 10, cols[i])
        rrect(d, (176, y, 248, y + 56), 10, WHITE, NAVY, 6)
    d.line([(80, 48), (176, 208)], fill=RED, width=12)
    d.line([(80, 128), (176, 48)], fill=BLUE, width=12)
    d.line([(80, 208), (176, 128)], fill=GREEN, width=12)
    return img


# --- Phan loai: hai gio va muc roi vao -------------------------------------------------------
def phanloai():
    img, d = canvas()
    rrect(d, (10, 10, 90, 66), 10, ORANGE)
    rrect(d, (166, 10, 246, 66), 10, PURPLE)
    d.polygon([(4, 132), (122, 132), (106, 248), (20, 248)], fill=BLUE)
    d.polygon([(134, 132), (252, 132), (236, 248), (150, 248)], fill=GREEN)
    d.line([(50, 70), (60, 124)], fill=DARK, width=10)
    d.polygon([(44, 118), (76, 118), (62, 138)], fill=DARK)
    d.line([(206, 70), (196, 124)], fill=DARK, width=10)
    d.polygon([(180, 118), (212, 118), (194, 138)], fill=DARK)
    return img


# --- Sap xep thu tu: bac thang 1-2-3 ------------------------------------------------------------
def sapxep():
    img, d = canvas()
    for i, (h, col) in enumerate([(80, BLUE), (150, ORANGE), (220, GREEN)]):
        x = 10 + i * 82
        rrect(d, (x, 244 - h, x + 76, 244), 10, col)
        text_c(d, (x + 38, 244 - h + 36), str(i + 1), 54, WHITE)
    return img


# --- Boc tham: hop tham va la tham ------------------------------------------------------------------
def boctham():
    img, d = canvas()
    rrect(d, (24, 110, 232, 248), 16, BLUE)
    rrect(d, (76, 100, 180, 124), 10, NAVY)
    paper = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    pd = ImageDraw.Draw(paper)
    rrect(pd, (84, 6, 184, 120), 8, WHITE, ORANGE, 8)
    text_c(pd, (134, 62), "?", 70, ORANGE)
    paper = paper.rotate(-12, resample=Image.BICUBIC, center=(134, 64))
    img.alpha_composite(paper)
    d = ImageDraw.Draw(img)
    rrect(d, (24, 116, 232, 248), 16, BLUE)
    text_c(d, (128, 186), "?", 80, WHITE)
    return img


# --- Dua ve dich: co dich ca ro ----------------------------------------------------------------------
def duavedich():
    img, d = canvas()
    d.rectangle((40, 10, 56, 250), fill=DARK)
    sq = 34
    for r in range(4):
        for c in range(5):
            col = DARK if (r + c) % 2 == 0 else WHITE
            d.rectangle((56 + c * sq, 14 + r * sq, 56 + (c + 1) * sq, 14 + (r + 1) * sq), fill=col)
    d.rectangle((56, 14, 56 + 5 * sq, 14 + 4 * sq), outline=DARK, width=4)
    d.ellipse((120, 176, 196, 252), fill=RED, outline=WHITE, width=6)
    return img


# --- Doi tro: hai mui ten vong -----------------------------------------------------------------------
def switch():
    img, d = canvas()
    d.arc((24, 24, 232, 232), 200, 340, fill=BLUE, width=28)
    d.polygon([(210, 70), (250, 120), (190, 126)], fill=BLUE)
    d.arc((24, 24, 232, 232), 20, 160, fill=ORANGE, width=28)
    d.polygon([(46, 186), (6, 136), (66, 130)], fill=ORANGE)
    return img


# --- Thu vien: chong sach ------------------------------------------------------------------------------
def library():
    img, d = canvas()
    for i, col in enumerate([RED, BLUE, GREEN]):
        x = 20 + i * 62
        rrect(d, (x, 30, x + 52, 240), 8, col)
        d.rectangle((x + 8, 60, x + 44, 72), fill=WHITE)
    book = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    bd = ImageDraw.Draw(book)
    rrect(bd, (190, 40, 236, 244), 8, ORANGE)
    book = book.rotate(-14, resample=Image.BICUBIC, center=(212, 240))
    img.alpha_composite(book)
    d = ImageDraw.Draw(img)
    d.rectangle((6, 240, 250, 252), fill=(121, 85, 72))
    return img


def libsave():
    img, d = canvas()
    rrect(d, (20, 20, 236, 236), 22, BLUE)
    d.rectangle((64, 20, 192, 96), fill=WHITE)
    d.rectangle((150, 34, 176, 84), fill=BLUE)
    rrect(d, (52, 136, 204, 236), 10, WHITE)
    d.line([(76, 172), (180, 172)], fill=GREY, width=8)
    d.line([(76, 204), (180, 204)], fill=GREY, width=8)
    return img


def libopen():
    img, d = canvas()
    d.polygon([(10, 60), (90, 60), (110, 84), (230, 84), (230, 230), (10, 230)], fill=ORANGE)
    d.polygon([(40, 120), (250, 120), (222, 230), (10, 230)], fill=YELLOW)
    return img


def folder():
    img, d = canvas()
    d.polygon([(10, 50), (100, 50), (124, 80), (246, 80), (246, 230), (10, 230)], fill=(255, 179, 0))
    rrect(d, (10, 96, 246, 230), 12, YELLOW)
    return img


def importxl():
    img, d = canvas()
    rrect(d, (70, 10, 246, 246), 16, WHITE, GREEN, 10)
    for y in (70, 120, 170):
        d.line([(110, y), (226, y)], fill=GREEN, width=8)
    d.line([(168, 40), (168, 220)], fill=GREEN, width=8)
    rrect(d, (6, 62, 128, 194), 14, GREEN)
    text_c(d, (67, 130), "X", 90, WHITE)
    return img


def sample():
    img, d = canvas()
    rrect(d, (20, 10, 236, 246), 16, WHITE, GREEN, 10)
    rrect(d, (20, 10, 236, 70), 16, GREEN)
    for r in range(3):
        for c in range(3):
            d.rectangle((44 + c * 62, 92 + r * 48, 96 + c * 62, 128 + r * 48), fill=(200, 230, 201))
    return img


def picture():
    img, d = canvas()
    rrect(d, (10, 34, 222, 214), 18, WHITE, BLUE, 12)
    d.rectangle((26, 50, 206, 198), fill=(187, 222, 251))
    d.ellipse((140, 62, 184, 106), fill=YELLOW)
    d.polygon([(26, 198), (92, 110), (150, 198)], fill=GREEN)
    d.polygon([(110, 198), (160, 140), (206, 198)], fill=(27, 120, 50))
    d.ellipse((168, 160, 250, 242), fill=ORANGE)
    d.line([(209, 178), (209, 224)], fill=WHITE, width=12)
    d.line([(186, 201), (232, 201)], fill=WHITE, width=12)
    return img


def dohinh():
    img, d = canvas()
    rrect(d, (10, 30, 170, 170), 14, WHITE, BLUE, 10)
    d.rectangle((24, 44, 156, 156), fill=(187, 222, 251))
    d.polygon([(24, 156), (78, 86), (130, 156)], fill=GREEN)
    d.ellipse((110, 54, 144, 88), fill=YELLOW)
    d.ellipse((126, 112, 250, 236), fill=ORANGE)
    text_c(d, (188, 176), "?", 96, WHITE)
    return img


def haithat():
    img, d = canvas()
    for k, (col, y) in enumerate(((GREEN, 14), (GREEN, 92), (RED, 170))):
        rrect(d, (14, y, 242, y + 70), 14, col)
        if k < 2:
            check(d, 50, y + 35, 46, 12, WHITE)
        else:
            cross(d, 50, y + 35, 36, 12, WHITE)
        for j in range(2):
            d.line([(90, y + 24 + j * 22), (220 - j * 40, y + 24 + j * 22)], fill=WHITE, width=9)
    return img


def leothang():
    img, d = canvas()
    d.line([(60, 10), (60, 246)], fill=(141, 85, 36), width=16)
    d.line([(150, 10), (150, 246)], fill=(141, 85, 36), width=16)
    for y in (40, 95, 150, 205):
        d.line([(60, y), (150, y)], fill=(166, 104, 48), width=12)
    for k, y in enumerate((20, 75, 130, 185)):
        rrect(d, (172, y, 246, y + 44), 10, ORANGE if k == 0 else (BLUE if k < 3 else GREEN))
    return img


def mecung():
    img, d = canvas()
    rrect(d, (8, 8, 248, 248), 20, WHITE, NAVY, 12)
    w = 14
    for seg in [((8, 70), (170, 70)), ((86, 70), (86, 170)), ((86, 170), (190, 170)), ((190, 120), (190, 248)),
                ((140, 120), (248, 120)), ((40, 120), (40, 210)), ((40, 210), (130, 210))]:
        d.line(list(seg), fill=NAVY, width=w)
    d.ellipse((24, 18, 64, 58), fill=RED)
    star = star_pts(220, 214, 26)
    d.polygon(star, fill=YELLOW)
    return img


def khobau():
    img, d = canvas()
    rrect(d, (20, 110, 236, 236), 14, (141, 85, 36), (93, 55, 22), 8)
    d.pieslice((20, 40, 236, 180), 180, 360, fill=(166, 104, 48), outline=(93, 55, 22), width=8)
    d.rectangle((20, 104, 236, 124), fill=(255, 193, 7))
    rrect(d, (108, 112, 148, 160), 8, YELLOW, (93, 55, 22), 5)
    d.polygon(star_pts(196, 52, 34), fill=YELLOW)
    return img


def matthu():
    img, d = canvas()
    rrect(d, (10, 50, 246, 220), 14, (255, 248, 225), (141, 110, 99), 10)
    d.line([(10, 54), (128, 140), (246, 54)], fill=(141, 110, 99), width=10)
    text_c(d, (78, 188), "A=1", 44, NAVY)
    text_c(d, (188, 188), "?", 60, RED)
    return img


def hinhgiong():
    img, d = canvas()
    rrect(d, (8, 70, 110, 186), 14, WHITE, ORANGE, 8)
    d.polygon(star_pts(59, 128, 38), fill=ORANGE)
    for k, (y, col) in enumerate(((10, BLUE), (96, ORANGE), (182, PURPLE))):
        rrect(d, (140, y, 246, y + 66), 12, WHITE, GREEN if k == 1 else (200, 200, 200), 6)
        if k == 1:
            d.polygon(star_pts(193, y + 33, 26), fill=col)
        else:
            d.ellipse((171, y + 11, 215, y + 55), fill=col)
    return img


def ghepbong():
    img, d = canvas()
    d.ellipse((14, 60, 116, 162), fill=ORANGE)
    d.ellipse((30, 24, 60, 70), fill=ORANGE)
    d.ellipse((70, 24, 100, 70), fill=ORANGE)
    d.ellipse((140, 94, 242, 196), fill=DARK)
    d.ellipse((156, 58, 186, 104), fill=DARK)
    d.ellipse((196, 58, 226, 104), fill=DARK)
    d.line([(110, 230), (150, 230)], fill=GREEN, width=10)
    return img


def demso():
    img, d = canvas()
    for k in range(3):
        d.polygon(star_pts(44 + k * 56, 60, 30), fill=YELLOW)
    rrect(d, (60, 120, 200, 240), 20, BLUE)
    text_c(d, (130, 182), "3", 100, WHITE)
    return img


def bienmat():
    img, d = canvas()
    d.ellipse((10, 90, 80, 160), fill=RED)
    d.rectangle((96, 90, 160, 160), outline=(170, 170, 170), width=6)
    text_c(d, (128, 125), "?", 60, (170, 170, 170))
    d.polygon([(206, 90), (246, 160), (166, 160)], fill=GREEN)
    d.arc((40, 20, 216, 90), 200, 340, fill=NAVY, width=10)
    return img


def nhanbiet():
    img, d = canvas()
    rrect(d, (10, 10, 120, 120), 16, RED)
    text_c(d, (65, 67), "A", 84, WHITE)
    rrect(d, (136, 10, 246, 120), 16, BLUE)
    text_c(d, (191, 67), "5", 84, WHITE)
    d.ellipse((14, 140, 120, 246), fill=YELLOW)
    d.polygon([(191, 136), (246, 246), (136, 246)], fill=GREEN)
    return img


def nghetieng():
    img, d = canvas()
    d.polygon([(20, 96), (70, 96), (130, 40), (130, 216), (70, 160), (20, 160)], fill=BLUE)
    for r in (40, 75, 110):
        d.arc((130 - r + 20, 128 - r, 130 + r + 20, 128 + r), 300, 60, fill=ORANGE, width=14)
    return img


def diemkhac():
    img, d = canvas()
    for x in (8, 134):
        rrect(d, (x, 40, x + 114, 216), 10, (187, 222, 251), NAVY, 6)
        d.polygon([(x + 6, 210), (x + 56, 130), (x + 108, 210)], fill=GREEN)
    d.ellipse((150, 60, 190, 100), fill=YELLOW)
    d.ellipse((138, 46, 204, 114), outline=RED, width=10)
    return img


def gannhan():
    img, d = canvas()
    d.rectangle((54, 120, 74, 236), fill=(141, 85, 36))
    d.ellipse((8, 20, 120, 140), fill=GREEN)
    for y, t in ((40, "1"), (150, "2")):
        d.ellipse((96, y, 140, y + 44), fill=ORANGE)
        text_c(d, (118, y + 22), t, 30, WHITE)
        d.line([(140, y + 22), (160, y + 22)], fill=DARK, width=6)
        rrect(d, (160, y, 248, y + 44), 8, WHITE, DARK, 5)
    return img


def mamnon():
    img, d = canvas()
    d.ellipse((30, 30, 226, 226), fill=YELLOW)
    d.ellipse((80, 90, 104, 114), fill=DARK)
    d.ellipse((152, 90, 176, 114), fill=DARK)
    d.arc((76, 110, 180, 190), 20, 160, fill=DARK, width=12)
    d.ellipse((60, 130, 88, 150), fill=(255, 138, 128))
    d.ellipse((168, 130, 196, 150), fill=(255, 138, 128))
    return img


def keoco():
    img, d = canvas()
    d.line([(10, 140), (246, 140)], fill=(161, 110, 60), width=14)
    d.ellipse((112, 114, 144, 166), fill=RED)
    rrect(d, (6, 96, 70, 186), 12, RED)
    rrect(d, (186, 96, 250, 186), 12, BLUE)
    d.line([(128, 60), (128, 220)], fill=DARK, width=5)
    return img


def trongcay():
    img, d = canvas()
    d.ellipse((20, 206, 236, 246), fill=(139, 195, 74))
    d.rectangle((114, 120, 142, 222), fill=(121, 85, 72))
    d.ellipse((40, 14, 216, 150), fill=GREEN)
    for x, y in ((90, 60), (150, 50), (120, 100), (170, 100)):
        d.ellipse((x, y, x + 26, y + 26), fill=RED)
    return img


def coontap():
    img, d = canvas()
    for k in range(4):
        for j in range(4):
            col = (BLUE, ORANGE, GREEN, PURPLE)[(k + j) % 4]
            d.rectangle((8 + j * 46, 70 + k * 46, 50 + j * 46, 112 + k * 46), fill=col)
    rrect(d, (170, 10, 246, 86), 14, WHITE, DARK, 6)
    for x, y in ((190, 30), (226, 66), (208, 48)):
        d.ellipse((x - 8, y - 8, x + 8, y + 8), fill=DARK)
    return img


def thoathiem():
    img, d = canvas()
    rrect(d, (40, 10, 216, 246), 10, (141, 85, 36), (93, 55, 22), 8)
    d.ellipse((168, 120, 190, 142), fill=YELLOW)
    rrect(d, (96, 70, 160, 130), 8, YELLOW)
    d.arc((104, 36, 152, 96), 180, 360, fill=GREY, width=10)
    return img


def timtu():
    img, d = canvas()
    rrect(d, (8, 8, 248, 248), 14, WHITE, NAVY, 8)
    letters = "MEOXCHOGAVIT"
    for k in range(9):
        r, c = divmod(k, 3)
        text_c(d, (52 + c * 76, 52 + r * 76), letters[k], 50, NAVY)
    d.rounded_rectangle((18, 24, 238, 80), radius=26, outline=ORANGE, width=8)
    return img


def congcu():
    img, d = canvas()
    d.ellipse((10, 30, 190, 210), fill=WHITE, outline=RED, width=14)
    d.line([(100, 120), (100, 60)], fill=DARK, width=10)
    d.line([(100, 120), (146, 140)], fill=DARK, width=10)
    rrect(d, (80, 8, 120, 30), 6, RED)
    for k in range(3):
        d.ellipse((170 + (k % 2) * 30, 150 + k * 30, 210 + (k % 2) * 30, 190 + k * 30), fill=(BLUE, GREEN, ORANGE)[k])
    return img


def printer():
    img, d = canvas()
    rrect(d, (66, 10, 190, 90), 8, WHITE, NAVY, 10)
    rrect(d, (14, 80, 242, 190), 22, NAVY)
    d.ellipse((196, 104, 216, 124), fill=GREEN)
    rrect(d, (60, 150, 196, 248), 8, WHITE, NAVY, 10)
    for y in (180, 210):
        d.line([(84, y), (172, y)], fill=BLUE, width=10)
    return img


def lock():
    img, d = canvas()
    d.arc((62, 14, 194, 146), 180, 360, fill=GREY, width=26)
    d.line([(75, 80), (75, 120)], fill=GREY, width=26)
    d.line([(181, 80), (181, 120)], fill=GREY, width=26)
    rrect(d, (34, 108, 222, 246), 22, ORANGE)
    d.ellipse((110, 146, 146, 182), fill=WHITE)
    d.rectangle((120, 170, 136, 214), fill=WHITE)
    return img


# --- Kiem tra cai dat: khien xanh co dau tich ---------------------------------
def checksetup():
    img, d = canvas()
    d.polygon([(128, 14), (228, 52), (222, 140), (128, 242), (34, 140), (28, 52)], fill=GREEN)
    check(d, 128, 128, 120, 24, WHITE)
    return img


ICONS = {
    "ic_dungsai": dungsai, "ic_loaitru": loaitru, "ic_hopqua": hopqua, "ic_ochu": ochu,
    "ic_manhghep": manhghep, "ic_latthe": latthe, "ic_latcap": latcap, "ic_chothuan": chothuan, "ic_gheptranh": gheptranh, "ic_nembong": nembong, "ic_canbang": canbang, "ic_dicho": dicho, "ic_tructg": tructg, "ic_vongquay": vongquay, "ic_bangdiem": bangdiem,
    "ic_bango": bango, "ic_nhanh": nhanh, "ic_dientu": dientu, "ic_haiqua": haiqua,
    "ic_xepchu": xepchu, "ic_doanchu": doanchu, "ic_theghinho": theghinho, "ic_noicap": noicap,
    "ic_phanloai": phanloai, "ic_sapxep": sapxep, "ic_boctham": boctham, "ic_duavedich": duavedich,
    "ic_generate": generate,
    "ic_customize": customize, "ic_play": play, "ic_delete": delete, "ic_help": helpicon, "ic_check": checksetup,
    "ic_switch": switch, "ic_library": library, "ic_libsave": libsave, "ic_libopen": libopen,
    "ic_folder": folder, "ic_import": importxl, "ic_sample": sample,
    "ic_picture": picture, "ic_print": printer, "ic_lock": lock,
    "ic_dohinh": dohinh, "ic_haithat": haithat, "ic_leothang": leothang, "ic_mecung": mecung,
    "ic_khobau": khobau, "ic_matthu": matthu,
    "ic_hinhgiong": hinhgiong, "ic_ghepbong": ghepbong, "ic_demso": demso, "ic_bienmat": bienmat,
    "ic_nhanbiet": nhanbiet, "ic_nghetieng": nghetieng, "ic_diemkhac": diemkhac, "ic_gannhan": gannhan,
    "ic_mamnon": mamnon,
    "ic_keoco": keoco, "ic_trongcay": trongcay, "ic_coontap": coontap, "ic_thoathiem": thoathiem,
    "ic_timtu": timtu, "ic_congcu": congcu,
}


def main():
    out = Path(sys.argv[1])
    out.mkdir(parents=True, exist_ok=True)
    per = 12
    nrow = (len(ICONS) + per - 1) // per
    sheet = Image.new("RGBA", (per * 80 + 16, nrow * 80 + 16), (243, 243, 243, 255))
    for i, (name, fn) in enumerate(ICONS.items()):
        big = fn()
        small = big.resize((32, 32), Image.LANCZOS)
        small.save(out / f"{name}.png")
        sheet.alpha_composite(big.resize((64, 64), Image.LANCZOS), (16 + (i % per) * 80, 16 + (i // per) * 80))
    sheet.save(out.parent / "icons_preview.png")
    print("ok", len(ICONS), "icons ->", out)


if __name__ == "__main__":
    main()
