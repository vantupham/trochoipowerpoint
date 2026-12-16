#!/usr/bin/env python3
"""Tao file Excel mau (moi tro mot trang) tu GameTitle/GameCols/GameSamples trong src/modMain.bas.

Cach dung: python3 tools/make_sample_xlsx.py src/modMain.bas samples/MauNhapLieu.xlsx
"""
import re
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill


def vba_expr_to_py(expr):
    """Chuyen bieu thuc Array(U("..."), "x", ...) thanh list Python."""
    out, i = [], 0
    expr = expr.replace(" _\n", " ").replace("_\n", " ")
    while i < len(expr):
        if expr.startswith("Array(", i):
            out.append("[")
            i += 6
        elif expr.startswith('U("', i):
            j = i + 3
            s = ""
            while True:
                if expr[j] == '"' and expr[j + 1:j + 2] == '"':
                    s += '"'
                    j += 2
                elif expr[j] == '"':
                    break
                else:
                    s += expr[j]
                    j += 1
            out.append(repr(s))
            i = j + 2  # bo dau " va )
        elif expr[i] == '"':
            j = i + 1
            s = ""
            while True:
                if expr[j] == '"' and expr[j + 1:j + 2] == '"':
                    s += '"'
                    j += 2
                elif expr[j] == '"':
                    break
                else:
                    s += expr[j]
                    j += 1
            out.append(repr(s))
            i = j + 1
        elif expr[i] == ")":
            out.append("]")
            i += 1
        else:
            out.append(expr[i])
            i += 1
    return eval("".join(out))


def func_body(src, name):
    m = re.search(r"Function %s\(.*?\n(.*?)\nEnd Function" % name, src, re.S)
    return m.group(1)


def cases(body, var):
    res = {}
    # dang mot dong: Case "X": var = expr
    for m in re.finditer(r'Case "(\w+)": %s = (.+)' % var, body):
        res[m.group(1)] = m.group(2).strip()
    # dang nhieu dong: Case "X"\n var = expr (co the noi tiep " _")
    for m in re.finditer(r'Case "(\w+)"\n\s+%s = ((?:.*_\n)*.*)' % var, body):
        res[m.group(1)] = m.group(2).strip()
    return res


def main():
    src = Path(sys.argv[1]).read_text(encoding="utf-8")
    out = Path(sys.argv[2])
    order = re.findall(r'"(\w+)"', func_body(src, "GameList"))
    titles = {k: vba_expr_to_py(v) for k, v in cases(func_body(src, "GameTitle"), "GameTitle").items()}
    cols = {k: vba_expr_to_py(v) for k, v in cases(func_body(src, "GameCols"), "GameCols").items()}
    samples = {k: vba_expr_to_py(v) for k, v in cases(func_body(src, "GameSamples"), "GameSamples").items()}

    wb = Workbook()
    ws = wb.active
    ws.title = "Hướng dẫn"
    head = Font(bold=True, color="FFFFFF")
    fill = PatternFill("solid", fgColor="1565C0")
    lines = [
        "FILE MẪU NHẬP LIỆU - TRÒ CHƠI LỚP HỌC",
        "",
        "Mỗi trang tính ứng với một trò chơi (tên trang = tên trò). Dòng 1 là tiêu đề cột, giữ nguyên thứ tự cột.",
        "Cách dùng: sửa hoặc thêm nội dung vào trang của trò cần dùng, lưu file.",
        "Trong PowerPoint: chọn trò trên thẻ Trò chơi lớp học, bấm Nhập Excel > Nhập từ Excel / CSV, chọn file này.",
        "Add-in tự lấy đúng trang có tên trùng với trò đang nhập; nếu không có thì lấy trang đang mở.",
        "Có thể lưu một trang thành CSV (File > Save As > CSV UTF-8) để nhập trên máy không cài Excel.",
    ]
    for i, t in enumerate(lines, 1):
        ws.cell(row=i, column=1, value=t)
    ws["A1"].font = Font(bold=True, size=14, color="1565C0")
    ws.column_dimensions["A"].width = 110

    for g in order:
        name = titles[g][:31]
        sh = wb.create_sheet(name)
        for c, h in enumerate(cols[g], 1):
            cell = sh.cell(row=1, column=c, value=h)
            cell.font = head
            cell.fill = fill
            cell.alignment = Alignment(wrap_text=True, vertical="center")
            sh.column_dimensions[cell.column_letter].width = 38 if c == 1 else 24
        for r, row in enumerate(samples.get(g, []), 2):
            for c, v in enumerate(row, 1):
                if v != "":
                    sh.cell(row=r, column=c, value=v)
        sh.freeze_panes = "A2"
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    print("ok", out, len(order), "trang tro choi")


if __name__ == "__main__":
    main()
