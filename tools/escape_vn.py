#!/usr/bin/env python3
"""Chuyen file .bas UTF-8 (src/) thanh .bas chi co ASCII (build/) de nhap vao VBA.

- Chuoi co dau tieng Viet phai nam trong U("..."): ky tu ngoai ASCII -> \\uXXXX.
- Chu thich (sau dau ') co dau -> bo dau.
- Doi xuong dong thanh CRLF (VBE yeu cau).
- Kiem tra can bang khoi lenh co ban (Sub/Function/If/For/Do/With/Select).

Cach dung: python3 tools/escape_vn.py src build
"""
import re
import sys
import unicodedata
from pathlib import Path


def strip_accents(s: str) -> str:
    s = s.replace("đ", "d").replace("Đ", "D")
    s = unicodedata.normalize("NFD", s)
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    return "".join(ch if ord(ch) < 128 else "?" for ch in s)


def split_line(line: str):
    """Tra ve danh sach (kind, text): kind = code | str | comment."""
    parts, i, buf = [], 0, ""
    while i < len(line):
        ch = line[i]
        if ch == '"':
            if buf:
                parts.append(("code", buf))
                buf = ""
            j = i + 1
            while j < len(line):
                if line[j] == '"':
                    if j + 1 < len(line) and line[j + 1] == '"':
                        j += 2
                        continue
                    break
                j += 1
            parts.append(("str", line[i:j + 1]))
            i = j + 1
            continue
        if ch == "'":
            if buf:
                parts.append(("code", buf))
            parts.append(("comment", line[i:]))
            return parts
        buf += ch
        i += 1
    if buf:
        parts.append(("code", buf))
    return parts


def convert(path: Path, errors: list) -> str:
    out_lines = []
    for no, line in enumerate(path.read_text(encoding="utf-8").splitlines(), 1):
        parts = split_line(line)
        out = ""
        for kind, text in parts:
            if kind == "str":
                if any(ord(c) > 127 for c in text):
                    if "U(" not in out:
                        errors.append(f"{path.name}:{no}: chuoi co dau nhung khong nam trong U(...)")
                    text = "".join(c if ord(c) < 128 else "\\u%04x" % ord(c) for c in text)
                out += text
            elif kind == "comment":
                out += strip_accents(text)
            else:
                if any(ord(c) > 127 for c in text):
                    errors.append(f"{path.name}:{no}: ky tu ngoai ASCII trong ma lenh")
                out += text
        out_lines.append(out)
    return "\r\n".join(out_lines) + "\r\n"


BLOCKS = [
    (re.compile(r"^(public |private )?(sub|function) ", re.I), re.compile(r"^end (sub|function)\b", re.I), "Sub/Function"),
    (re.compile(r"^for\b", re.I), re.compile(r"^next\b", re.I), "For/Next"),
    (re.compile(r"^do\b", re.I), re.compile(r"^loop\b", re.I), "Do/Loop"),
    (re.compile(r"^with\b", re.I), re.compile(r"^end with\b", re.I), "With"),
    (re.compile(r"^select case\b", re.I), re.compile(r"^end select\b", re.I), "Select"),
]


def check_blocks(name: str, text: str, errors: list):
    stack = []
    pending, start = "", 0
    for no0, raw in enumerate(text.split("\r\n"), 1):
        code = "".join(t for k, t in split_line(raw) if k != "comment").strip()
        # Gop cac dong noi tiep bang " _"
        if not pending:
            start = no0
        if code.endswith(" _"):
            pending += code[:-1] + " "
            continue
        code = (pending + code).strip()
        pending = ""
        no = start
        if not code:
            continue
        low = code.lower()
        if low.startswith("#"):
            continue
        if low.startswith("declare ") or " declare " in low:
            continue
        # If khoi: dong ket thuc bang Then
        if re.match(r"^(if|elseif)\b", low):
            if low.startswith("if") and low.endswith("then"):
                stack.append(("If", no))
            continue
        if re.match(r"^end if\b", low):
            if not stack or stack[-1][0] != "If":
                errors.append(f"{name}:{no}: End If khong khop (dang mo {stack[-1] if stack else None})")
            else:
                stack.pop()
            continue
        matched = False
        for opener, closer, label in BLOCKS:
            if closer.match(low):
                if not stack or stack[-1][0] != label:
                    errors.append(f"{name}:{no}: dong {label} khong khop (dang mo {stack[-1] if stack else None})")
                else:
                    stack.pop()
                matched = True
                break
            if opener.match(low):
                # Do/For mot dong co ":" va Loop/Next tren cung dong thi bo qua
                stack.append((label, no))
                matched = True
                break
    for label, no in stack:
        errors.append(f"{name}:{no}: khoi {label} chua dong")


def main():
    src, dst = Path(sys.argv[1]), Path(sys.argv[2])
    dst.mkdir(parents=True, exist_ok=True)
    errors = []
    for p in sorted(list(src.glob("*.bas")) + list(src.glob("*.cls")) + list(src.glob("*.frmcode"))):
        text = convert(p, errors)
        check_blocks(p.name, text, errors)
        (dst / p.name).write_bytes(text.encode("ascii"))
        print(f"ok  {p.name} -> {dst / p.name}")
    if errors:
        print("\n".join(errors))
        sys.exit(1)


if __name__ == "__main__":
    main()
