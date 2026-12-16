#!/usr/bin/env python3
"""Kiem tra tinh ma VBA (thay cho Debug > Compile khi khong co PowerPoint).

- Ten chua khai bao (Option Explicit) hoac goi ham khong ton tai
- Ten bien trung ham co san cua VBA (vd. mId che Mid)
- Ten trung lap giua cac module (Public)
Cach dung: python3 tools/lint_vba.py src
"""
import re
import sys
from pathlib import Path

KEYWORDS = """dim as long string integer single double boolean byte variant object date currency
if then else elseif end for each in to step next do loop while until wend with select case is not and or xor mod like
exit sub function public private byval byref optional set let goto on error resume call new type const declare lib
ptrsafe option explicit attribute redim preserve static global true false nothing empty null me collection
shape slide effect sequence table presentation addin freeformbuilder textrange shaperange open input output close
line print get any property friend event raiseevents implements withevents compare binary text base""".split()

BUILTINS = """choose curdir curdir$ len mid mid$ left left$ right right$ instr instrrev replace split join ubound lbound cstr clng cdbl cint csng cbool cvar
val str str$ isnumeric trim trim$ ltrim rtrim ucase ucase$ lcase lcase$ int fix rnd randomize iif array chrw chrw$ chr chr$ ascw asc abs
sqr cos sin atn tan exp log format format$ now timer doevents environ environ$ dir dir$ freefile eof createobject isarray isempty
iserror isobject err application activepresentation activewindow slideshowwindows rgb sgn space space$ string$ strconv
strptr vba unload clnglng clngptr typename vartype isnull round hex hex$ msgbox debug kill mkdir filelen addressof""".split()

TYPES = {"themet"}


def strip(line):
    out, i, in_s = "", 0, False
    while i < len(line):
        ch = line[i]
        if ch == '"':
            if in_s and i + 1 < len(line) and line[i + 1] == '"':
                i += 2
                continue
            in_s = not in_s
            out += '""' if not in_s else ""
            i += 1
            continue
        if in_s:
            i += 1
            continue
        if ch == "'":
            break
        out += ch
        i += 1
    return out


def logical_lines(text):
    buf, start = "", 0
    for no, raw in enumerate(text.splitlines(), 1):
        code = strip(raw)
        if not buf:
            start = no
        if code.rstrip().endswith(" _"):
            buf += code.rstrip()[:-1] + " "
            continue
        buf += code
        yield start, buf
        buf = ""


_PROC_HEAD = re.compile(r"^(?:(public|private|friend)\s+)?(?:static\s+)?(sub|function)\s+(\w+)\s*\(", re.I)


class _ProcMatch:
    def __init__(self, m, params):
        self._m, self._p = m, params

    def group(self, i):
        return self._p if i == 4 else self._m.group(i)


class _ProcRe:
    """Khop dong khai bao Sub/Function, lay danh sach tham so co ngoac long nhau."""

    def match(self, c):
        m = _PROC_HEAD.match(c)
        if not m:
            return None
        depth, j = 1, m.end()
        while j < len(c) and depth:
            depth += {"(": 1, ")": -1}.get(c[j], 0)
            j += 1
        return _ProcMatch(m, c[m.end():j - 1])


PROC_RE = _ProcRe()
DECL_RE = re.compile(r"^(?:dim|static|private|public|global|const|redim(?:\s+preserve)?)\s+(.*)$", re.I)
TYPE_RE = re.compile(r"^(?:public\s+|private\s+)?type\s+(\w+)", re.I)
DECLARE_RE = re.compile(r"^(?:public\s+|private\s+)?declare\s+(?:ptrsafe\s+)?(?:sub|function)\s+(\w+)", re.I)


def names_in_decl(s):
    names = []
    depth, cur = 0, ""
    for ch in s:
        if ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
        if ch == "," and depth == 0:
            names.append(cur)
            cur = ""
        else:
            cur += ch
    names.append(cur)
    out = []
    for n in names:
        n = n.strip()
        n = re.sub(r"^(optional|byval|byref|paramarray|withevents)\s+", "", n, flags=re.I)
        n = re.sub(r"^(optional|byval|byref|paramarray)\s+", "", n, flags=re.I)
        m = re.match(r"(\w+)", n)
        if m:
            out.append(m.group(1).lower())
    return out


def split_args(s):
    out, depth, cur = [], 0, ""
    for ch in s:
        if ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
        if ch == "," and depth == 0:
            out.append(cur)
            cur = ""
        else:
            cur += ch
    if cur.strip() or out:
        out.append(cur)
    return out


def check_arity(mods, errors):
    sigs = {}
    for m, lines in mods.items():
        for no, code in lines:
            mp = PROC_RE.match(code.strip())
            if mp:
                params = [x for x in split_args(mp.group(4)) if x.strip()]
                req = sum(1 for x in params if not re.match(r"\s*optional\b", x, re.I))
                sigs[mp.group(3).lower()] = (req, len(params), m, (mp.group(1) or "public").lower())
    for m, lines in mods.items():
        for no, code in lines:
            c = code.strip()
            if PROC_RE.match(c) or DECL_RE.match(c):
                continue
            # dang goi co ngoac: Name(...)
            for mt in re.finditer(r"(?<![\w.])(\w+)\(", c):
                name = mt.group(1).lower()
                if name not in sigs:
                    continue
                depth, j = 1, mt.end()
                while j < len(c) and depth:
                    depth += {"(": 1, ")": -1}.get(c[j], 0)
                    j += 1
                n = len([a for a in split_args(c[mt.end():j - 1])])
                req, tot, mm, vis = sigs[name]
                if not (req <= n <= tot):
                    errors.append(f"{m}:{no}: goi {mt.group(1)} voi {n} doi so (can {req}-{tot})")
            # dang lenh: Name a, b   (sau Then/Else hoac dau dong)
            for part in re.split(r"\bthen\b|\belse\b|:(?!=)", c, flags=re.I):
                ms = re.match(r"\s*(?:call\s+)?(\w+)(\s+(.*))?$", part, re.I)
                if not ms:
                    continue
                name = ms.group(1).lower()
                if name not in sigs or "=" in (ms.group(3) or "").split(",")[0][:1]:
                    continue
                rest = (ms.group(3) or "").strip()
                if rest.startswith("=") or rest.startswith("("):
                    continue
                n = len(split_args(rest)) if rest else 0
                req, tot, mm, vis = sigs[name]
                if not (req <= n <= tot):
                    errors.append(f"{m}:{no}: lenh {ms.group(1)} voi {n} doi so (can {req}-{tot})")


def check_decl_order(mods, errors):
    """Khai bao cap module (bien, hang, Declare, Type) phai nam truoc thu tuc dau tien."""
    proc = re.compile(r"^(Public |Private |Friend )?(Static )?(Sub|Function|Property) ", re.I)
    decl = re.compile(r"^(Public|Private|Dim|Const|Global)\s+(?!Sub\b|Function\b|Property\b|Static\b)", re.I)
    for m, lines in mods.items():
        inside = False
        seen = False
        for no, line in lines:
            t = line.strip()
            if proc.match(t):
                inside = True
                seen = True
            elif re.match(r"^End (Sub|Function|Property)\b", t, re.I):
                inside = False
            elif seen and not inside and decl.match(t):
                errors.append(f"{m}:{no}: khai bao cap module nam sau thu tuc: {t[:60]}")


def main():
    src = Path(sys.argv[1])
    mods = {}
    public, errors = {}, []
    for p in sorted(list(src.glob("*.bas")) + list(src.glob("*.cls")) + list(src.glob("*.frmcode"))):
        mods[p.stem] = list(logical_lines(p.read_text(encoding="utf-8")))
        if p.suffix in (".cls", ".frmcode"):
            TYPES.add(p.stem.lower())
    # Pass 1: public symbols, module symbols
    modsyms = {}
    for m, lines in mods.items():
        syms, in_proc, in_type = set(), False, False
        for no, code in lines:
            c = code.strip()
            low = c.lower()
            if TYPE_RE.match(c) and not low.startswith("type "):
                pass
            mt = TYPE_RE.match(c)
            if mt and not PROC_RE.match(c):
                TYPES.add(mt.group(1).lower())
                in_type = True
                continue
            if in_type:
                if low.startswith("end type"):
                    in_type = False
                continue
            md = DECLARE_RE.match(c)
            if md:
                syms.add(md.group(1).lower())
                continue
            mp = PROC_RE.match(c)
            if mp:
                name = mp.group(3).lower()
                vis = (mp.group(1) or "public").lower()
                if vis == "public":
                    if name in public and public[name] != m:
                        errors.append(f"{m}: Public {name} trung voi module {public[name]}")
                    public[name] = m
                syms.add(name)
                in_proc = True
                continue
            if re.match(r"^end (sub|function)\b", low):
                in_proc = False
                continue
            if not in_proc:
                dm = DECL_RE.match(c)
                if dm:
                    for n in names_in_decl(re.sub(r"\s*=.*$", "", dm.group(1)) if low.startswith(("const", "private const", "public const")) else dm.group(1)):
                        syms.add(n)
                        if low.startswith(("public", "global")):
                            public[n] = m
                mc = re.match(r"^(?:public\s+|private\s+)?const\s+(\w+)", c, re.I)
                if mc:
                    syms.add(mc.group(1).lower())
                    if low.startswith("public"):
                        public[mc.group(1).lower()] = m
        modsyms[m] = syms
    # Pass 2: inside procedures
    for m, lines in mods.items():
        local, in_proc, pname, alt_branch = set(), False, "", False
        for no, code in lines:
            c = code.strip()
            low = c.lower()
            mp = PROC_RE.match(c)
            if mp:
                in_proc, pname = True, mp.group(3)
                local = set(names_in_decl(mp.group(4)))
                local.add(pname.lower())
                for n in local:
                    if n in BUILTINS:
                        errors.append(f"{m}:{no}: tham so {n} trung ham co san")
                continue
            if re.match(r"^end (sub|function)\b", low):
                in_proc = False
                continue
            if not in_proc or not c:
                continue
            # Bien dich co dieu kien: cac nhanh #ElseIf/#Else duoc khai bao lai cung ten
            if low.startswith("#"):
                if low.startswith(("#elseif", "#else")):
                    alt_branch = True
                elif low.startswith("#end if"):
                    alt_branch = False
                continue
            if alt_branch and DECL_RE.match(c):
                continue
            dm = DECL_RE.match(c)
            if dm and not low.startswith("redim"):
                for n in names_in_decl(dm.group(1)):
                    if n in local:
                        errors.append(f"{m}:{no}: khai bao trung: {n} (trong {pname})")
                    if n in BUILTINS or n in KEYWORDS:
                        errors.append(f"{m}:{no}: bien {n} trung ten co san/tu khoa")
                    local.add(n)
                # still check initializers? skip
                continue
            if low.startswith("redim"):
                c = re.sub(r"^redim(\s+preserve)?\s+", "", c, flags=re.I)
            # remove labels and goto targets
            c = re.sub(r"^\w+:\s*$", "", c)
            c = re.sub(r"\b(goto|resume)\s+\w+", "", c, flags=re.I)
            c = re.sub(r"\w+\s*:=", "", c)  # named args
            c = re.sub(r"&H[0-9A-Fa-f]+&?", "0", c)
            for mt in re.finditer(r"(?<![\w.#])([A-Za-z_]\w*)\$?", c):
                name = mt.group(1).lower()
                # member access (with block .X) - preceded by dot handled by lookbehind
                pre = c[:mt.start()].rstrip()
                if pre.endswith("."):
                    continue
                if name in KEYWORDS or name in BUILTINS or name in TYPES:
                    continue
                if name.startswith(("mso", "pp", "vb")):
                    continue
                if name in local or name in modsyms[m] or name in public:
                    continue
                errors.append(f"{m}:{no}: ten chua khai bao: {mt.group(1)} (trong {pname})")
    check_arity(mods, errors)
    check_decl_order(mods, errors)
    if errors:
        print("\n".join(sorted(set(errors))))
        sys.exit(1)
    print("lint ok:", ", ".join(mods))


if __name__ == "__main__":
    main()
