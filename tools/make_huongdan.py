#!/usr/bin/env python3
"""Huong dan cai dat cho giao vien (PDF), co cho chen anh chup man hinh.

    python3 tools/make_huongdan.py docs/HuongDanCaiDat.pdf

Anh chup: dat file PNG/JPG vao docs/anh_caidat/ theo ten trong ANH (vd 01_tai_ve.png).
Thieu anh thi in khung xam ghi noi dung can chup.
"""
import re
import sys
from pathlib import Path

from reportlab.lib.colors import HexColor
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (Image, KeepTogether, PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table,
                                TableStyle)

def find_dejavu_dir() -> Path:
    """Tim thu muc co DejaVuSans.ttf: Linux, Windows, hoac ban di kem matplotlib."""
    candidates = [Path("/usr/share/fonts/truetype/dejavu"), Path("C:/Windows/Fonts")]
    try:
        import matplotlib
        candidates.append(Path(matplotlib.__file__).parent / "mpl-data" / "fonts" / "ttf")
    except ImportError:
        pass
    for d in candidates:
        if (d / "DejaVuSans.ttf").exists() and (d / "DejaVuSans-Bold.ttf").exists():
            return d
    sys.exit("Khong tim thay phong DejaVuSans.ttf (cai fonts-dejavu hoac: pip install matplotlib)")


FD = find_dejavu_dir()
pdfmetrics.registerFont(TTFont("DV", str(FD / "DejaVuSans.ttf")))
pdfmetrics.registerFont(TTFont("DVB", str(FD / "DejaVuSans-Bold.ttf")))
pdfmetrics.registerFontFamily("DV", normal="DV", bold="DVB")

NAVY = HexColor("#1F3864")
ACC = HexColor("#1E88E5")
GREY = HexColor("#666666")
WARN_BG = HexColor("#FFF4E5")
WARN_LINE = HexColor("#F59E0B")
ROOT = Path(__file__).resolve().parent.parent
IMG_DIR = ROOT / "docs" / "anh_caidat"
VERSION = re.search(r'APP_VERSION As String = "([^"]+)"', (ROOT / "src" / "modMain.bas").read_text(encoding="utf-8")).group(1)
URL = "https://github.com/vantupham/trochoipowerpoint/releases/latest"

st = {
    "t": ParagraphStyle("t", fontName="DVB", fontSize=22, leading=28, textColor=NAVY, spaceAfter=4),
    "sub": ParagraphStyle("sub", fontName="DV", fontSize=10.5, leading=15, textColor=GREY, spaceAfter=10),
    "h": ParagraphStyle("h", fontName="DVB", fontSize=15, leading=20, textColor=ACC, spaceBefore=10, spaceAfter=6),
    "b": ParagraphStyle("b", fontName="DV", fontSize=10.5, leading=15, spaceAfter=4),
    "li": ParagraphStyle("li", fontName="DV", fontSize=10.5, leading=15, leftIndent=14, bulletIndent=2, spaceAfter=3),
    "step": ParagraphStyle("step", fontName="DVB", fontSize=11.5, leading=16, textColor=NAVY, spaceBefore=6, spaceAfter=2),
    "cell": ParagraphStyle("cell", fontName="DV", fontSize=9, leading=12),
    "cellb": ParagraphStyle("cellb", fontName="DVB", fontSize=9, leading=12, textColor=NAVY),
    "ph": ParagraphStyle("ph", fontName="DV", fontSize=9.5, leading=13, textColor=GREY, alignment=1),
}


def P(t, s="b"):
    return Paragraph(t, st[s])


def bullets(items):
    return [Paragraph(x, st["li"], bulletText="•") for x in items]


def shot(fname, what):
    """Anh chup that neu co, khong thi khung giu cho."""
    for ext in ("", ".png", ".jpg"):
        p = IMG_DIR / (fname + ext)
        if p.suffix and p.exists():
            img = Image(str(p))
            w, h = img.imageWidth, img.imageHeight
            maxw, maxh = 160 * mm, 95 * mm
            k = min(maxw / w, maxh / h)
            img.drawWidth, img.drawHeight = w * k, h * k
            return img
    t = Table([[Paragraph("[Ảnh chụp: " + what + "]<br/>(docs/anh_caidat/" + fname + ".png)", st["ph"])]],
              colWidths=[160 * mm], rowHeights=[30 * mm])
    t.setStyle(TableStyle([("BOX", (0, 0), (-1, -1), 0.8, HexColor("#BBBBBB")),
                           ("BACKGROUND", (0, 0), (-1, -1), HexColor("#F3F3F3")),
                           ("VALIGN", (0, 0), (-1, -1), "MIDDLE")]))
    return t


def box(title, lines, bg=WARN_BG, line=WARN_LINE):
    inner = [Paragraph("<b>" + title + "</b>", st["b"])] + bullets(lines)
    t = Table([[inner]], colWidths=[170 * mm])
    t.setStyle(TableStyle([("BOX", (0, 0), (-1, -1), 1.2, line), ("BACKGROUND", (0, 0), (-1, -1), bg),
                           ("LEFTPADDING", (0, 0), (-1, -1), 8), ("RIGHTPADDING", (0, 0), (-1, -1), 8),
                           ("TOPPADDING", (0, 0), (-1, -1), 6), ("BOTTOMPADDING", (0, 0), (-1, -1), 6)]))
    return t


def step(n, title, body, fname=None, what=None):
    out = [P(f"Bước {n}. {title}", "step")]
    out += [P(x) for x in body]
    if fname:
        out.append(Spacer(1, 2 * mm))
        out.append(shot(fname, what))
    out.append(Spacer(1, 3 * mm))
    return KeepTogether(out)


def table(rows, widths):
    data = [[Paragraph(c, st["cellb"] if i == 0 else st["cell"]) for c in r] for i, r in enumerate(rows)]
    t = Table(data, colWidths=widths, repeatRows=1)
    t.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, HexColor("#BBBBBB")),
                           ("BACKGROUND", (0, 0), (-1, 0), HexColor("#E3F2FD")),
                           ("VALIGN", (0, 0), (-1, -1), "TOP")]))
    return t


def footer(c, doc):
    c.saveState()
    c.setFont("DV", 8)
    c.setFillColor(GREY)
    c.drawString(20 * mm, 10 * mm, f"Trò chơi lớp học {VERSION} · Hướng dẫn cài đặt · Tác giả: Phạm Văn Tú")
    c.drawRightString(190 * mm, 10 * mm, f"Trang {doc.page}")
    c.restoreState()


def build(out):
    s = []
    s.append(P("Hướng dẫn cài đặt Trò chơi lớp học", "t"))
    s.append(P(f"Add-in PowerPoint miễn phí cho giáo viên · phiên bản {VERSION} · Tác giả: Phạm Văn Tú · "
               "Video hướng dẫn: kênh YouTube @phamvantu", "sub"))
    s.append(P("Cài đặt mất khoảng 2 phút: giải nén, bấm đúp <b>1_CaiDat.bat</b>, mở PowerPoint. "
               "Không cần quyền quản trị, không phải vào Trust Center."))

    s.append(P("Trước khi cài", "h"))
    s.append(table([
        ["Cần có", "Ghi chú"],
        ["Windows 10 hoặc 11", "Windows 7, 8 có thể chạy nhưng không còn được kiểm thử."],
        ["Microsoft PowerPoint 2010 trở lên", "Khuyên dùng 2016, 2019, 2021 hoặc Microsoft 365. Bản 32 hay 64 bit đều được."],
        ["Không hỗ trợ", "PowerPoint cho Mac, PowerPoint Online (trình duyệt), điện thoại, WPS Office. "
                         "Bài trò chơi không macro (.pptx) vẫn trình chiếu được trên các nền tảng này."],
    ], [55 * mm, 115 * mm]))
    s.append(Spacer(1, 4 * mm))
    s.append(box("CẢNH BÁO AN TOÀN, đọc trước khi cài", [
        f"Chỉ tải từ trang chính thức: {URL} hoặc liên kết trong video của kênh @phamvantu. "
        "Tệp .ppam, .pptm có macro từ người lạ có thể chứa mã độc. Nếu nhận gói qua kênh khác, "
        "đối chiếu mã SHA-256 với tệp SHA256SUMS.txt trên trang tải.",
        "Trình cài thay đổi cài đặt PowerPoint của tài khoản Windows đang dùng: thêm hai thư mục tin cậy, "
        "đăng ký add-in và (nếu bạn đồng ý) bật quyền chèn macro. Không sửa gì ngoài PowerPoint.",
        "Quyền chèn macro (AccessVBOM) làm giảm an toàn: khi bật, macro bất kỳ đang chạy trong PowerPoint "
        "đều sửa được mã VBA của tệp khác. Chỉ bật trên máy cá nhân, không mở tệp .pptm lạ.",
        "Thư mục tin cậy chạy macro mà không hỏi: chỉ lưu vào đó tệp do bạn tạo hoặc từ người tin cậy.",
        "Phần mềm diệt virus có thể báo nhầm vì trình cài sửa registry của Office. Mã nguồn công khai trên GitHub. "
        "Không tắt diệt virus; chỉ chọn Allow cho riêng tệp này khi chắc chắn tải từ nguồn chính thức.",
        "Máy trường, máy phòng máy: quản trị viên có thể chặn macro. Hỏi bộ phận tin học trước khi cài.",
        "Sao lưu bài giảng quan trọng trước khi tạo trò chơi (add-in chèn và xóa slide).",
    ]))

    s.append(PageBreak())
    s.append(P("Cài đặt", "h"))
    s.append(step(1, "Tải gói cài đặt",
                  [f"Vào {URL}, bấm tệp <b>TroChoiLopHoc-{VERSION}-CaiDat.zip</b> trong mục Assets. "
                   "Không tải mục Source code (đó là mã nguồn cho người phát triển)."],
                  "01_tai_ve", "trang GitHub Releases, khoanh đỏ tệp ...-CaiDat.zip"))
    s.append(step(2, "Giải nén",
                  ["Mở thư mục Downloads, <b>chuột phải</b> tệp zip, chọn <b>Extract All...</b> rồi bấm <b>Extract</b>. "
                   "Không bấm đúp thẳng vào tệp bên trong zip: trình cài sẽ thiếu tệp."],
                  "02_giai_nen", "menu chuột phải có Extract All và hộp Extract"))
    s.append(step(3, "Đóng PowerPoint",
                  ["Lưu bài đang làm và đóng mọi cửa sổ PowerPoint. Nếu quên, trình cài sẽ nhắc và chờ."]))
    s.append(step(4, "Chạy 1_CaiDat.bat",
                  ["Trong thư mục vừa giải nén, bấm đúp <b>1_CaiDat.bat</b>. Một cửa sổ đen hiện ra và chạy từng bước, "
                   "mỗi bước có dòng [ĐẠT] màu xanh, [CẢNH BÁO] màu vàng hoặc [LỖI] màu đỏ.",
                   "Nếu Windows hiện hộp <b>“Windows protected your PC”</b>: bấm <b>More info</b> rồi <b>Run anyway</b>. "
                   "Nếu hiện <b>“Open File – Security Warning”</b>: bấm <b>Run</b>."],
                  "04_smartscreen", "hộp Windows protected your PC, khoanh More info và Run anyway"))
    s.append(step(5, "Chọn quyền chèn macro",
                  ["Trình cài hỏi có bật quyền chèn macro vào bài giảng không.",
                   "Gõ <b>C</b> rồi Enter nếu là máy cá nhân và muốn dùng đủ 47 trò (Vòng quay, Bốc thăm, Bảng điểm, "
                   "Kéo co, Cờ ôn tập, Thoát hiểm, Tìm từ, Công cụ lớp học và các trò kéo thả cần quyền này).",
                   "Gõ <b>K</b> nếu chỉ cần 32 trò không macro. Muốn đổi ý: chạy lại 1_CaiDat.bat."],
                  "05_hoi_macro", "cửa sổ cài đặt ở câu hỏi quyền chèn macro"))
    s.append(step(6, "Hoàn tất",
                  ["Thấy khung <b>CÀI ĐẶT XONG</b> màu xanh. Gõ C để mở PowerPoint ngay.",
                   "Trên thanh Ribbon có thẻ <b>Trò chơi lớp học</b> là cài thành công. "
                   "Bấm nút <b>Kiểm tra cài đặt</b> ở cuối thẻ để xem lại mọi mục."],
                  "06_ribbon", "thẻ Trò chơi lớp học trên Ribbon và nút Kiểm tra cài đặt"))

    s.append(PageBreak())
    s.append(P("Trò chơi đầu tiên trong 2 phút", "h"))
    s += bullets([
        "Mở bài giảng, chọn slide muốn chèn trò chơi phía sau.",
        "Trên thẻ Trò chơi lớp học, bấm <b>Đúng hay Sai</b>. Add-in chèn một slide nhập liệu (slide ẩn) có sẵn ví dụ.",
        "Sửa nội dung trong bảng. Ô tùy chọn có danh sách thì gõ số.",
        "Bấm <b>Tạo / Cập nhật</b>, rồi <b>Chơi thử</b>.",
    ])
    s.append(P("Lưu và chia sẻ bài", "h"))
    s += bullets([
        "<b>Trò không macro:</b> lưu .pptx như bình thường. Máy khác mở được, không cần cài add-in.",
        "<b>Trò có macro và cách chơi Kéo thả:</b> lưu dạng <b>.pptm</b> (File > Save As > PowerPoint Macro-Enabled "
        "Presentation) vào thư mục <b>Documents\\Bài giảng có trò chơi</b>. Trình cài đã đặt thư mục này là tin cậy "
        "nên macro chạy ngay khi mở. Lưu .pptx sẽ mất macro và các nút không bấm được.",
        "<b>Nhận tệp .pptm qua Zalo, email:</b> chuột phải tệp > Properties > tích <b>Unblock</b> > OK "
        "(hoặc chép vào thư mục Bài giảng có trò chơi), rồi mở và bấm Enable Content nếu được hỏi.",
    ])
    s.append(shot("07_unblock", "hộp Properties của tệp .pptm, khoanh ô Unblock"))
    s.append(P("Cập nhật và gỡ cài đặt", "h"))
    s += bullets([
        "<b>Cập nhật:</b> tải gói mới, giải nén, bấm 1_CaiDat.bat. Thư viện trò chơi và mặc định của bạn "
        "(trong Documents\\TroChoiLopHoc) được giữ nguyên. Nút Kiểm tra cài đặt mở trang tải bản mới nhất.",
        "<b>Gỡ cài đặt:</b> đóng PowerPoint, bấm đúp 2_GoCaiDat.bat (hoặc GoCaiDat.bat trong thư mục cài "
        "%APPDATA%\\Microsoft\\AddIns\\TroChoiLopHoc). Trình gỡ hỏi có tắt quyền chèn macro và có xóa thư viện không.",
    ])

    s.append(PageBreak())
    s.append(P("Xử lý sự cố", "h"))
    s.append(table([
        ["Hiện tượng", "Nguyên nhân", "Cách xử lý"],
        ["Cửa sổ đen báo KHÔNG TÌM THẤY THƯ MỤC “tep” hoặc mở rồi tắt ngay",
         "Chưa giải nén, đang bấm trong file zip", "Giải nén (Bước 2) rồi chạy lại 1_CaiDat.bat trong thư mục đã giải nén."],
        ["Không thấy thẻ Trò chơi lớp học", "Cài khi PowerPoint đang mở, hoặc add-in bị tắt",
         "Đóng PowerPoint, chạy lại 1_CaiDat.bat. Vẫn không thấy: File > Options > Add-ins > Manage: "
         "PowerPoint Add-ins > Go, tích TroChoiLopHoc."],
        ["Thanh đỏ “SECURITY RISK – Microsoft has blocked macros”", "Tệp mang dấu tải từ Internet",
         "Đóng tệp, Properties > Unblock, hoặc chép vào Documents\\Bài giảng có trò chơi."],
        ["Báo cần quyền truy cập dự án VBA khi tạo trò", "Chưa bật quyền chèn macro",
         "Chạy lại 1_CaiDat.bat và gõ C, hoặc PowerPoint > File > Options > Trust Center > "
         "Trust Center Settings > Macro Settings > tích Trust access to the VBA project object model."],
        ["Nút trong trò không bấm được khi trình chiếu", "Lưu .pptx làm mất macro, hoặc chưa bật macro",
         "Lưu lại dạng .pptm vào thư mục Bài giảng có trò chơi, mở lại."],
        ["Diệt virus chặn 1_CaiDat.bat", "Báo nhầm vì sửa registry Office",
         "Kiểm tra mã SHA-256, chọn Allow cho riêng tệp này nếu tải từ nguồn chính thức."],
        ["Trình cài báo quản trị viên đã chặn macro", "Máy trường có chính sách nhóm",
         "Dùng trò không macro, nhờ bộ phận tin học, hoặc cài trên máy cá nhân."],
        ["Trình cài báo không tìm thấy PowerPoint", "Máy chỉ có WPS, Office Online hoặc chưa cài Office",
         "Cài Microsoft PowerPoint 2010 trở lên cho Windows."],
    ], [52 * mm, 45 * mm, 73 * mm]))
    s.append(Spacer(1, 5 * mm))
    s.append(P("Cần hỗ trợ", "h"))
    s.append(P("Gửi ảnh chụp màn hình lỗi và tệp nhật ký <b>Documents\\TroChoiLopHoc\\caidat_log.txt</b> "
               "qua mục Issues trên trang GitHub của dự án hoặc bình luận dưới video trên kênh @phamvantu."))

    doc = SimpleDocTemplate(out, pagesize=A4, leftMargin=20 * mm, rightMargin=20 * mm,
                            topMargin=18 * mm, bottomMargin=18 * mm,
                            title="Hướng dẫn cài đặt Trò chơi lớp học", author="Phạm Văn Tú")
    doc.build(s, onFirstPage=footer, onLaterPages=footer)
    print("ok ->", out)


if __name__ == "__main__":
    build(sys.argv[1])
