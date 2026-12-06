#!/usr/bin/env python3
"""Pure in-memory .docx parser with OMML -> LaTeX conversion.

Reads a .docx archive directly from disk without creating any temporary files.
Extracts paragraphs, headings, basic list numbering, tables, superscript/subscript runs,
Word built-in equations (OMML -> LaTeX), and explicit markers for embedded OLE/WMF/image items.
"""

from __future__ import annotations

import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
V_NS = "urn:schemas-microsoft-com:vml"
O_NS = "urn:schemas-microsoft-com:office:office"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"

W = f"{{{W_NS}}}"
M = f"{{{M_NS}}}"
R = f"{{{R_NS}}}"
A = f"{{{A_NS}}}"
V = f"{{{V_NS}}}"
O = f"{{{O_NS}}}"
MC = f"{{{MC_NS}}}"

MAX_OUTPUT_CHARS = 60000

MATH_CHAR_MAP = {
    "\u2212": "-",       # minus sign
    "\u00d7": r"\times ",
    "\u00f7": r"\div ",
    "\u00b1": r"\pm ",
    "\u2213": r"\mp ",
    "\u2264": r"\le ",
    "\u2265": r"\ge ",
    "\u2260": r"\ne ",
    "\u2248": r"\approx ",
    "\u2261": r"\equiv ",
    "\u221e": r"\infty ",
    "\u22c5": r"\cdot ",
    "\u00b7": r"\cdot ",
    "\u2202": r"\partial ",
    "\u2207": r"\nabla ",
    "\u222b": r"\int ",
    "\u222c": r"\iint ",
    "\u222d": r"\iiint ",
    "\u222e": r"\oint ",
    "\u2211": r"\sum ",
    "\u220f": r"\prod ",
    "\u2192": r"\to ",
    "\u2190": r"\leftarrow ",
    "\u2194": r"\leftrightarrow ",
    "\u21d2": r"\Rightarrow ",
    "\u21d4": r"\Leftrightarrow ",
    "\u2208": r"\in ",
    "\u2209": r"\notin ",
    "\u2282": r"\subset ",
    "\u2286": r"\subseteq ",
    "\u222a": r"\cup ",
    "\u2229": r"\cap ",
    "\u2205": r"\emptyset ",
    "\u2200": r"\forall ",
    "\u2203": r"\exists ",
    "\u03b1": r"\alpha ",
    "\u03b2": r"\beta ",
    "\u03b3": r"\gamma ",
    "\u03b4": r"\delta ",
    "\u03b5": r"\epsilon ",
    "\u03f5": r"\epsilon ",
    "\u03b6": r"\zeta ",
    "\u03b7": r"\eta ",
    "\u03b8": r"\theta ",
    "\u03bb": r"\lambda ",
    "\u03bc": r"\mu ",
    "\u03c0": r"\pi ",
    "\u03c1": r"\rho ",
    "\u03c3": r"\sigma ",
    "\u03c4": r"\tau ",
    "\u03c6": r"\phi ",
    "\u03c8": r"\psi ",
    "\u03c9": r"\omega ",
    "\u0393": r"\Gamma ",
    "\u0394": r"\Delta ",
    "\u0398": r"\Theta ",
    "\u039b": r"\Lambda ",
    "\u03a0": r"\Pi ",
    "\u03a3": r"\Sigma ",
    "\u03a6": r"\Phi ",
    "\u03a8": r"\Psi ",
    "\u03a9": r"\Omega ",
    "\u2026": r"\dots ",
    "\u22ef": r"\cdots ",
    "\u00b0": r"^\circ ",
}

ACCENT_MAP = {
    "\u0302": r"\hat",
    "^": r"\hat",
    "\u0304": r"\bar",
    "\u00af": r"\bar",
    "\u203e": r"\overline",
    "\u0303": r"\tilde",
    "~": r"\tilde",
    "\u20d7": r"\vec",
    "\u2192": r"\vec",
    "\u0307": r"\dot",
    "\u0308": r"\ddot",
    "\u0306": r"\breve",
    "\u030c": r"\check",
}

NARY_MAP = {
    "\u222b": r"\int",
    "\u222c": r"\iint",
    "\u222d": r"\iiint",
    "\u222e": r"\oint",
    "\u2211": r"\sum",
    "\u220f": r"\prod",
    "\u2210": r"\coprod",
    "\u22c2": r"\bigcap",
    "\u22c3": r"\bigcup",
}


@dataclass
class ParseStats:
    omml_count: int = 0
    ole_items: List[str] = field(default_factory=list)
    vector_images: List[str] = field(default_factory=list)
    raster_images: List[str] = field(default_factory=list)


def _local(tag: str) -> str:
    if "}" in tag:
        return tag.split("}", 1)[1]
    return tag


def _attr(elem: ET.Element, ns: str, name: str, default: Optional[str] = None) -> Optional[str]:
    val = elem.get(f"{{{ns}}}{name}")
    if val is not None:
        return val
    return elem.get(name, default)


def _escape_math_text(text: str) -> str:
    out: List[str] = []
    for ch in text:
        if ch in MATH_CHAR_MAP:
            out.append(MATH_CHAR_MAP[ch])
        else:
            out.append(ch)
    return "".join(out)


def _escape_delim(ch: str) -> str:
    if not ch:
        return "."
    if ch in ("{", "}"):
        return "\\" + ch
    if ch == "\u230a":
        return r"\lfloor "
    if ch == "\u230b":
        return r"\rfloor "
    if ch == "\u2308":
        return r"\lceil "
    if ch == "\u2309":
        return r"\rceil "
    if ch == "\u27e8" or ch == "\u2329":
        return r"\langle "
    if ch == "\u27e9" or ch == "\u232a":
        return r"\rangle "
    if ch == "\u2016":
        return r"\|"
    return ch


def _omml_to_latex(elem: ET.Element) -> str:
    tag = _local(elem.tag)

    if tag in ("oMath", "oMathPara", "e", "num", "den", "deg", "sub", "sup", "lim", "fName", "box", "borderBox", "phant"):
        parts = [_omml_to_latex(child) for child in elem if _local(child.tag) not in (
            "oMathParaPr", "rPr", "ctrlPr", "fPr", "radPr", "sSupPr", "sSubPr",
            "sSubSupPr", "sPrePr", "dPr", "naryPr", "funcPr", "limLowPr", "limUppPr",
            "mPr", "accPr", "barPr", "eqArrPr", "boxPr", "borderBoxPr", "groupChrPr", "phantPr"
        )]
        if tag == "oMathPara":
            return " ".join(p for p in parts if p)
        return "".join(parts)

    if tag == "r":
        texts = []
        for child in elem:
            ctag = _local(child.tag)
            if ctag == "t" and child.text:
                texts.append(_escape_math_text(child.text))
            elif ctag == "br":
                texts.append(r" \\ ")
        return "".join(texts)

    if tag == "t":
        return _escape_math_text(elem.text or "")

    if tag == "f":
        fpr = elem.find(f"{M}fPr")
        ftype = None
        if fpr is not None:
            t_el = fpr.find(f"{M}type")
            if t_el is not None:
                ftype = _attr(t_el, M_NS, "val")
        num = elem.find(f"{M}num")
        den = elem.find(f"{M}den")
        num_s = _omml_to_latex(num).strip() if num is not None else ""
        den_s = _omml_to_latex(den).strip() if den is not None else ""
        if ftype == "noBar":
            return f"\\binom{{{num_s}}}{{{den_s}}}"
        if ftype == "lin":
            return f"{num_s}/{den_s}"
        return f"\\frac{{{num_s}}}{{{den_s}}}"

    if tag == "rad":
        rpr = elem.find(f"{M}radPr")
        deg_hide = False
        if rpr is not None:
            dh = rpr.find(f"{M}degHide")
            if dh is not None:
                v = _attr(dh, M_NS, "val", "1")
                deg_hide = v in ("1", "on", "true", None)
        deg = elem.find(f"{M}deg")
        e = elem.find(f"{M}e")
        deg_s = _omml_to_latex(deg).strip() if (deg is not None and not deg_hide) else ""
        e_s = _omml_to_latex(e).strip() if e is not None else ""
        if deg_s:
            return f"\\sqrt[{deg_s}]{{{e_s}}}"
        return f"\\sqrt{{{e_s}}}"

    if tag == "sSup":
        e = elem.find(f"{M}e")
        sup = elem.find(f"{M}sup")
        e_s = _omml_to_latex(e).strip() if e is not None else ""
        sup_s = _omml_to_latex(sup).strip() if sup is not None else ""
        return f"{{{e_s}}}^{{{sup_s}}}"

    if tag == "sSub":
        e = elem.find(f"{M}e")
        sub = elem.find(f"{M}sub")
        e_s = _omml_to_latex(e).strip() if e is not None else ""
        sub_s = _omml_to_latex(sub).strip() if sub is not None else ""
        return f"{{{e_s}}}_{{{sub_s}}}"

    if tag == "sSubSup":
        e = elem.find(f"{M}e")
        sub = elem.find(f"{M}sub")
        sup = elem.find(f"{M}sup")
        e_s = _omml_to_latex(e).strip() if e is not None else ""
        sub_s = _omml_to_latex(sub).strip() if sub is not None else ""
        sup_s = _omml_to_latex(sup).strip() if sup is not None else ""
        return f"{{{e_s}}}_{{{sub_s}}}^{{{sup_s}}}"

    if tag == "sPre":
        e = elem.find(f"{M}e")
        sub = elem.find(f"{M}sub")
        sup = elem.find(f"{M}sup")
        e_s = _omml_to_latex(e).strip() if e is not None else ""
        sub_s = _omml_to_latex(sub).strip() if sub is not None else ""
        sup_s = _omml_to_latex(sup).strip() if sup is not None else ""
        return f"{{}}_{{{sub_s}}}^{{{sup_s}}}{{{e_s}}}"

    if tag == "d":
        dpr = elem.find(f"{M}dPr")
        beg = "("
        end = ")"
        sep = "|"
        if dpr is not None:
            bc = dpr.find(f"{M}begChr")
            ec = dpr.find(f"{M}endChr")
            sc = dpr.find(f"{M}sepChr")
            if bc is not None:
                beg = _attr(bc, M_NS, "val", "") or ""
            if ec is not None:
                end = _attr(ec, M_NS, "val", "") or ""
            if sc is not None:
                sep = _attr(sc, M_NS, "val", "|") or "|"
        inner_items = [_omml_to_latex(c).strip() for c in elem.findall(f"{M}e")]
        joined = f" {sep} ".join(inner_items)
        return f"\\left{_escape_delim(beg)}{joined}\\right{_escape_delim(end)}"

    if tag == "nary":
        npr = elem.find(f"{M}naryPr")
        op = r"\int"
        if npr is not None:
            ch = npr.find(f"{M}chr")
            if ch is not None:
                raw_ch = _attr(ch, M_NS, "val", "\u222b") or "\u222b"
                op = NARY_MAP.get(raw_ch, _escape_math_text(raw_ch).strip())
        sub = elem.find(f"{M}sub")
        sup = elem.find(f"{M}sup")
        e = elem.find(f"{M}e")
        res = op
        sub_s = _omml_to_latex(sub).strip() if sub is not None else ""
        sup_s = _omml_to_latex(sup).strip() if sup is not None else ""
        e_s = _omml_to_latex(e).strip() if e is not None else ""
        if sub_s:
            res += f"_{{{sub_s}}}"
        if sup_s:
            res += f"^{{{sup_s}}}"
        return f"{res} {e_s}".strip()

    if tag == "func":
        fname = elem.find(f"{M}fName")
        e = elem.find(f"{M}e")
        fn_s = _omml_to_latex(fname).strip() if fname is not None else ""
        e_s = _omml_to_latex(e).strip() if e is not None else ""
        if fn_s in ("sin", "cos", "tan", "cot", "sec", "csc", "log", "ln", "lim", "exp", "max", "min", "det"):
            fn_s = "\\" + fn_s
        return f"{fn_s} {e_s}".strip()

    if tag == "limLow":
        e = elem.find(f"{M}e")
        lim = elem.find(f"{M}lim")
        e_s = _omml_to_latex(e).strip() if e is not None else ""
        lim_s = _omml_to_latex(lim).strip() if lim is not None else ""
        if e_s in ("lim", r"\lim"):
            return f"\\lim_{{{lim_s}}}"
        return f"\\underset{{{lim_s}}}{{{e_s}}}"

    if tag == "limUpp":
        e = elem.find(f"{M}e")
        lim = elem.find(f"{M}lim")
        e_s = _omml_to_latex(e).strip() if e is not None else ""
        lim_s = _omml_to_latex(lim).strip() if lim is not None else ""
        return f"\\overset{{{lim_s}}}{{{e_s}}}"

    if tag == "acc":
        apr = elem.find(f"{M}accPr")
        acc_cmd = r"\hat"
        if apr is not None:
            ch = apr.find(f"{M}chr")
            if ch is not None:
                raw_ch = _attr(ch, M_NS, "val", "\u0302") or "\u0302"
                acc_cmd = ACCENT_MAP.get(raw_ch, r"\hat")
        e = elem.find(f"{M}e")
        e_s = _omml_to_latex(e).strip() if e is not None else ""
        return f"{acc_cmd}{{{e_s}}}"

    if tag == "bar":
        bpr = elem.find(f"{M}barPr")
        pos = "top"
        if bpr is not None:
            p_el = bpr.find(f"{M}pos")
            if p_el is not None:
                pos = _attr(p_el, M_NS, "val", "top") or "top"
        e = elem.find(f"{M}e")
        e_s = _omml_to_latex(e).strip() if e is not None else ""
        cmd = r"\underline" if pos == "bot" else r"\overline"
        return f"{cmd}{{{e_s}}}"

    if tag == "groupChr":
        gpr = elem.find(f"{M}groupChrPr")
        pos = "bot"
        if gpr is not None:
            p_el = gpr.find(f"{M}pos")
            if p_el is not None:
                pos = _attr(p_el, M_NS, "val", "bot") or "bot"
        e = elem.find(f"{M}e")
        e_s = _omml_to_latex(e).strip() if e is not None else ""
        cmd = r"\overbrace" if pos == "top" else r"\underbrace"
        return f"{cmd}{{{e_s}}}"

    if tag == "m":
        rows = []
        for mr in elem.findall(f"{M}mr"):
            cells = [_omml_to_latex(c).strip() for c in mr.findall(f"{M}e")]
            rows.append(" & ".join(cells))
        return r"\begin{matrix}" + r" \\ ".join(rows) + r"\end{matrix}"

    if tag == "eqArr":
        lines = [_omml_to_latex(c).strip() for c in elem.findall(f"{M}e")]
        return r"\begin{aligned}" + r" \\ ".join(lines) + r"\end{aligned}"

    # Fallback: recurse children
    return "".join(_omml_to_latex(child) for child in elem)


def _to_roman(n: int, upper: bool = False) -> str:
    vals = [(1000, "m"), (900, "cm"), (500, "d"), (400, "cd"),
            (100, "c"), (90, "xc"), (50, "l"), (40, "xl"),
            (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")]
    res = []
    x = max(1, n)
    for v, s in vals:
        while x >= v:
            res.append(s)
            x -= v
    out = "".join(res)
    return out.upper() if upper else out


def _to_letter(n: int, upper: bool = False) -> str:
    x = max(1, n)
    chars = []
    while x > 0:
        x -= 1
        chars.append(chr((ord("A") if upper else ord("a")) + (x % 26)))
        x //= 26
    return "".join(reversed(chars))


def _format_num(n: int, num_fmt: str) -> str:
    if num_fmt == "decimal":
        return str(n)
    if num_fmt == "lowerLetter":
        return _to_letter(n, upper=False)
    if num_fmt == "upperLetter":
        return _to_letter(n, upper=True)
    if num_fmt == "lowerRoman":
        return _to_roman(n, upper=False)
    if num_fmt == "upperRoman":
        return _to_roman(n, upper=True)
    if num_fmt == "bullet":
        return "-"
    return str(n)


class NumberingTracker:
    def __init__(self, numbering_xml: Optional[bytes]) -> None:
        self.abstract_lvls: Dict[str, Dict[int, Tuple[str, str, int]]] = {}
        self.num_to_abstract: Dict[str, str] = {}
        self.counters: Dict[Tuple[str, int], int] = {}
        if not numbering_xml:
            return
        try:
            root = ET.fromstring(numbering_xml)
        except ET.ParseError:
            return
        for abs_el in root.findall(f"{W}abstractNum"):
            abs_id = _attr(abs_el, W_NS, "abstractNumId")
            if not abs_id:
                continue
            lvls: Dict[int, Tuple[str, str, int]] = {}
            for lvl in abs_el.findall(f"{W}lvl"):
                ilvl_s = _attr(lvl, W_NS, "ilvl", "0")
                try:
                    ilvl = int(ilvl_s or "0")
                except ValueError:
                    continue
                nf_el = lvl.find(f"{W}numFmt")
                lt_el = lvl.find(f"{W}lvlText")
                st_el = lvl.find(f"{W}start")
                num_fmt = _attr(nf_el, W_NS, "val", "decimal") if nf_el is not None else "decimal"
                lvl_text = _attr(lt_el, W_NS, "val", f"%{ilvl + 1}.") if lt_el is not None else f"%{ilvl + 1}."
                try:
                    start = int(_attr(st_el, W_NS, "val", "1") or "1") if st_el is not None else 1
                except ValueError:
                    start = 1
                lvls[ilvl] = (num_fmt or "decimal", lvl_text or f"%{ilvl + 1}.", start)
            self.abstract_lvls[abs_id] = lvls
        for num_el in root.findall(f"{W}num"):
            num_id = _attr(num_el, W_NS, "numId")
            abs_ref = num_el.find(f"{W}abstractNumId")
            if num_id and abs_ref is not None:
                abs_id = _attr(abs_ref, W_NS, "val")
                if abs_id:
                    self.num_to_abstract[num_id] = abs_id

    def next_prefix(self, num_id: str, ilvl: int) -> str:
        abs_id = self.num_to_abstract.get(num_id)
        if not abs_id or abs_id not in self.abstract_lvls:
            return ""
        lvl_info = self.abstract_lvls[abs_id].get(ilvl)
        if not lvl_info:
            return ""
        num_fmt, lvl_text, start = lvl_info
        if num_fmt == "none":
            return ""
        if num_fmt == "bullet":
            return ("  " * ilvl) + "- "
        key = (num_id, ilvl)
        if key not in self.counters:
            self.counters[key] = start
        else:
            self.counters[key] += 1
        # Reset deeper levels
        for k in list(self.counters.keys()):
            if k[0] == num_id and k[1] > ilvl:
                del self.counters[k]
        result = lvl_text
        for lv in range(ilvl + 1):
            placeholder = f"%{lv + 1}"
            if placeholder in result:
                lv_fmt = self.abstract_lvls[abs_id].get(lv, ("decimal", "", 1))[0]
                lv_val = self.counters.get((num_id, lv), self.abstract_lvls[abs_id].get(lv, ("decimal", "", 1))[2])
                result = result.replace(placeholder, _format_num(lv_val, lv_fmt))
        return ("  " * ilvl) + result + " "


def _load_rels(zf: zipfile.ZipFile, rels_path: str) -> Dict[str, str]:
    rels: Dict[str, str] = {}
    if rels_path not in zf.namelist():
        return rels
    try:
        root = ET.fromstring(zf.read(rels_path))
    except ET.ParseError:
        return rels
    for rel in root:
        rid = rel.get("Id")
        target = rel.get("Target")
        if rid and target:
            rels[rid] = target
    return rels


def _extract_run(run_el: ET.Element, rels: Dict[str, str], stats: ParseStats) -> str:
    rpr = run_el.find(f"{W}rPr")
    vert_align = None
    if rpr is not None:
        va = rpr.find(f"{W}vertAlign")
        if va is not None:
            vert_align = _attr(va, W_NS, "val")

    parts: List[str] = []
    for child in run_el:
        ctag = _local(child.tag)
        if ctag == "t":
            txt = child.text or ""
            if vert_align == "superscript" and txt.strip():
                parts.append(f"^{{{txt}}}")
            elif vert_align == "subscript" and txt.strip():
                parts.append(f"_{{{txt}}}")
            else:
                parts.append(txt)
        elif ctag == "tab":
            parts.append("\t")
        elif ctag in ("br", "cr"):
            parts.append("\n")
        elif ctag == "sym":
            ch = _attr(child, W_NS, "char")
            if ch:
                parts.append(f"[symbol:0x{ch}]")
        elif ctag == "object":
            ole = child.find(f".//{O}OLEObject")
            img = child.find(f".//{V}imagedata")
            ole_target = None
            prog_id = None
            img_target = None
            if ole is not None:
                rid = _attr(ole, R_NS, "id")
                prog_id = ole.get("ProgID", "OLEObject")
                ole_target = rels.get(rid, rid) if rid else "unknown"
            if img is not None:
                irid = _attr(img, R_NS, "id")
                img_target = rels.get(irid, irid) if irid else None
            desc_parts = []
            if ole_target:
                desc_parts.append(f"{prog_id}:{ole_target}")
                stats.ole_items.append(f"{prog_id} ({ole_target})")
            if img_target:
                desc_parts.append(f"预览图:{img_target}")
                if img_target.lower().endswith((".wmf", ".emf")):
                    stats.vector_images.append(img_target)
                else:
                    stats.raster_images.append(img_target)
            if desc_parts:
                parts.append(f"[未解析的嵌入对象/矢量图: {', '.join(desc_parts)}]")
        elif ctag == "pict":
            img = child.find(f".//{V}imagedata")
            if img is not None:
                irid = _attr(img, R_NS, "id")
                img_target = rels.get(irid, irid) if irid else "unknown"
                if img_target.lower().endswith((".wmf", ".emf")):
                    stats.vector_images.append(img_target)
                    parts.append(f"[未解析的矢量图: {img_target}]")
                else:
                    stats.raster_images.append(img_target)
                    parts.append(f"[图片: {img_target}]")
        elif ctag == "drawing":
            blips = child.findall(f".//{A}blip")
            for blip in blips:
                brid = _attr(blip, R_NS, "embed") or _attr(blip, R_NS, "link")
                target = rels.get(brid, brid) if brid else "unknown"
                if target.lower().endswith((".wmf", ".emf")):
                    stats.vector_images.append(target)
                    parts.append(f"[未解析的矢量图: {target}]")
                else:
                    stats.raster_images.append(target)
                    parts.append(f"[图片: {target}]")
        elif ctag == "AlternateContent":
            # Prefer mc:Choice if present, else mc:Fallback
            choice = child.find(f"{MC}Choice")
            branch = choice if choice is not None else child.find(f"{MC}Fallback")
            if branch is not None:
                parts.append(_extract_inline_children(branch, rels, stats))
    return "".join(parts)


def _extract_inline_children(container: ET.Element, rels: Dict[str, str], stats: ParseStats) -> str:
    parts: List[str] = []
    for child in container:
        ctag = _local(child.tag)
        if ctag == "r":
            parts.append(_extract_run(child, rels, stats))
        elif ctag == "oMath":
            latex = _omml_to_latex(child).strip()
            stats.omml_count += 1
            if latex:
                parts.append(f"${latex}$")
        elif ctag == "oMathPara":
            latex = _omml_to_latex(child).strip()
            stats.omml_count += 1
            if latex:
                parts.append(f"\n$${latex}$$\n")
        elif ctag == "hyperlink":
            rid = _attr(child, R_NS, "id")
            url = rels.get(rid) if rid else None
            inner = _extract_inline_children(child, rels, stats).strip()
            if url and inner:
                parts.append(f"[{inner}]({url})")
            else:
                parts.append(inner)
        elif ctag in ("ins", "smartTag", "sdt", "sdtContent", "fldSimple"):
            parts.append(_extract_inline_children(child, rels, stats))
        elif ctag == "AlternateContent":
            choice = child.find(f"{MC}Choice")
            branch = choice if choice is not None else child.find(f"{MC}Fallback")
            if branch is not None:
                parts.append(_extract_inline_children(branch, rels, stats))
    return "".join(parts)


def _extract_paragraph(
    p_el: ET.Element,
    rels: Dict[str, str],
    numbering: NumberingTracker,
    stats: ParseStats,
) -> str:
    ppr = p_el.find(f"{W}pPr")
    heading_prefix = ""
    list_prefix = ""

    if ppr is not None:
        pstyle = ppr.find(f"{W}pStyle")
        if pstyle is not None:
            sval = (_attr(pstyle, W_NS, "val", "") or "").lower()
            if sval.startswith("heading") and sval[7:].isdigit():
                level = min(6, max(1, int(sval[7:])))
                heading_prefix = "#" * level + " "
        num_pr = ppr.find(f"{W}numPr")
        if num_pr is not None:
            num_id_el = num_pr.find(f"{W}numId")
            ilvl_el = num_pr.find(f"{W}ilvl")
            if num_id_el is not None:
                num_id = _attr(num_id_el, W_NS, "val")
                ilvl_s = _attr(ilvl_el, W_NS, "val", "0") if ilvl_el is not None else "0"
                if num_id and num_id != "0":
                    try:
                        list_prefix = numbering.next_prefix(num_id, int(ilvl_s or "0"))
                    except ValueError:
                        list_prefix = ""

    text = _extract_inline_children(p_el, rels, stats).strip()
    if not text:
        return ""
    return f"{heading_prefix}{list_prefix}{text}"


def _extract_table(
    tbl_el: ET.Element,
    rels: Dict[str, str],
    numbering: NumberingTracker,
    stats: ParseStats,
) -> str:
    rows: List[List[str]] = []
    for tr in tbl_el.findall(f"{W}tr"):
        row_cells: List[str] = []
        for tc in tr.findall(f"{W}tc"):
            cell_lines = []
            for child in tc:
                ctag = _local(child.tag)
                if ctag == "p":
                    line = _extract_paragraph(child, rels, numbering, stats)
                    if line:
                        cell_lines.append(line)
            cell_text = " <br> ".join(cell_lines).replace("|", r"\|").replace("\n", " ")
            row_cells.append(cell_text)
        if row_cells:
            rows.append(row_cells)
    if not rows:
        return ""
    col_count = max(len(r) for r in rows)
    norm_rows = [r + [""] * (col_count - len(r)) for r in rows]
    md = [
        "| " + " | ".join(norm_rows[0]) + " |",
        "| " + " | ".join(["---"] * col_count) + " |",
    ]
    for r in norm_rows[1:]:
        md.append("| " + " | ".join(r) + " |")
    return "\n".join(md)


def parse_docx(path: str) -> str:
    if not os.path.isfile(path):
        raise FileNotFoundError(f"File not found: {path}")

    stats = ParseStats()
    blocks: List[str] = []

    with zipfile.ZipFile(path, "r") as zf:
        if "word/document.xml" not in zf.namelist():
            raise ValueError("Invalid .docx: missing word/document.xml")

        rels = _load_rels(zf, "word/_rels/document.xml.rels")
        num_bytes = zf.read("word/numbering.xml") if "word/numbering.xml" in zf.namelist() else None
        numbering = NumberingTracker(num_bytes)

        doc_root = ET.fromstring(zf.read("word/document.xml"))
        body = doc_root.find(f"{W}body")
        if body is None:
            return "(空文档)"

        for child in body:
            ctag = _local(child.tag)
            if ctag == "p":
                line = _extract_paragraph(child, rels, numbering, stats)
                if line:
                    blocks.append(line)
            elif ctag == "tbl":
                tbl_md = _extract_table(child, rels, numbering, stats)
                if tbl_md:
                    blocks.append(tbl_md)
            elif ctag == "sdt":
                sdt_content = child.find(f"{W}sdtContent")
                if sdt_content is not None:
                    for sub in sdt_content:
                        if _local(sub.tag) == "p":
                            line = _extract_paragraph(sub, rels, numbering, stats)
                            if line:
                                blocks.append(line)

    body_text = "\n\n".join(blocks)
    truncated = False
    if len(body_text) > MAX_OUTPUT_CHARS:
        body_text = body_text[:MAX_OUTPUT_CHARS] + "\n\n...[内容过长已截断]"
        truncated = True

    summary_lines = [
        "---",
        f"[docx-reader 解析统计] OMML 内置公式: {stats.omml_count} 个；"
        f"未解析的嵌入对象(OLE): {len(stats.ole_items)} 个；"
        f"未解析的矢量图(WMF/EMF): {len(stats.vector_images)} 张；"
        f"普通图片: {len(stats.raster_images)} 张"
        + ("；内容已截断" if truncated else ""),
    ]
    if stats.ole_items or stats.vector_images:
        summary_lines.append(
            "[注意] 以上标记为「未解析的嵌入对象/矢量图」的位置为二进制公式或矢量图，纯内存解析无法读取内容，严禁猜测。"
        )
    return body_text + "\n\n" + "\n".join(summary_lines)


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if len(sys.argv) < 2:
        sys.stderr.write("Usage: docx_parser.py <path-to-docx>\n")
        return 2
    try:
        print(parse_docx(sys.argv[1]))
        return 0
    except Exception as exc:
        sys.stderr.write(f"Error parsing docx: {exc}\n")
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
