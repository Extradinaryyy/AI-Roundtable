#!/usr/bin/env python3
"""Zero-dependency Markdown-to-DOCX exporter for AI Council summary reports.

Produces a clean, valid OOXML (.docx) archive using only Python stdlib
(`zipfile` + `struct` + XML) with human-friendly Chinese/English executive
typography, native Word OMML equations (`<m:oMath>`), proportional smart-width
tables, multi-line cells (`<br>`), callout cards, vector flowchart cards,
and embedded PNG/JPEG images.
"""

from __future__ import annotations

import os
from pathlib import Path
import re
import struct
from typing import Optional
from urllib.parse import unquote
import zipfile

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
_WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"

_LATEX_MAP = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ε", "varepsilon": "ε",
    "zeta": "ζ", "eta": "η", "theta": "θ", "vartheta": "ϑ", "iota": "ι", "kappa": "κ",
    "lambda": "λ", "mu": "μ", "nu": "ν", "xi": "ξ", "pi": "π", "rho": "ρ", "sigma": "σ",
    "tau": "τ", "upsilon": "υ", "phi": "φ", "varphi": "φ", "chi": "χ", "psi": "ψ", "omega": "ω",
    "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ", "Xi": "Ξ", "Pi": "Π",
    "Sigma": "Σ", "Upsilon": "Υ", "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω",
    "in": " ∈ ", "notin": " ∉ ", "subset": " ⊂ ", "subseteq": " ⊆ ", "cup": " ∪ ", "cap": " ∩ ",
    "sim": " ∼ ", "approx": " ≈ ", "equiv": " ≡ ", "propto": " ∝ ",
    "le": " ≤ ", "leq": " ≤ ", "ge": " ≥ ", "geq": " ≥ ", "ne": " ≠ ", "neq": " ≠ ",
    "pm": " ± ", "mp": " ∓ ", "times": " × ", "div": " ÷ ", "cdot": "·", "circ": "∘",
    "top": "⊤", "bot": "⊥", "perp": "⊥", "parallel": "∥",
    "to": " → ", "rightarrow": " → ", "leftarrow": " ← ", "Rightarrow": " ⇒ ", "leftrightarrow": " ↔ ",
    "infty": "∞", "partial": "∂", "nabla": "∇", "forall": "∀", "exists": "∃", "emptyset": "∅",
    "sum": "∑", "prod": "∏", "int": "∫", "dots": "…", "ldots": "…", "cdots": "⋯",
    "quad": "  ", "qquad": "    ",
    "log": "log", "exp": "exp", "min": "min", "max": "max", "sin": "sin", "cos": "cos",
    "tan": "tan", "lim": "lim", "sup": "sup", "inf": "inf", "arg": "arg", "Cov": "Cov", "Var": "Var",
}
_UPRIGHT_FUNCS = {
    "log", "exp", "min", "max", "sin", "cos", "tan", "lim", "sup", "inf", "arg", "Cov", "Var",
}
_BB_MAP = {"R": "ℝ", "N": "ℕ", "Z": "ℤ", "Q": "ℚ", "C": "ℂ", "E": "𝔼", "P": "ℙ"}
_CAL_MAP = {"N": "𝒩", "O": "𝒪", "L": "ℒ", "F": "ℱ", "P": "𝒫", "D": "𝒟", "S": "𝒮"}
_ACCENT_CHR = {
    "hat": "\u0302", "widehat": "\u0302",
    "bar": "\u0304", "overline": "\u0304",
    "tilde": "\u0303", "widetilde": "\u0303",
    "vec": "\u20d7", "dot": "\u0307",
}
_ALERT_META = {
    "NOTE": ("补充说明", "2B5B84", "F4F8FB"),
    "TIP": ("实操建议", "2A6F5B", "F3F9F7"),
    "IMPORTANT": ("关键要求", "2B5B84", "F4F8FB"),
    "WARNING": ("风险提示", "C46341", "FDF6F3"),
    "CAUTION": ("特别注意", "B83A2D", "FDF4F3"),
}


def _xml_esc(text: str) -> str:
    clean = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(text or ""))
    return (
        clean.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def _read_brace_arg(s: str, pos: int) -> tuple[str, int]:
    while pos < len(s) and s[pos].isspace():
        pos += 1
    if pos >= len(s):
        return "", pos
    if s[pos] == "{":
        pos += 1
        depth = 1
        start = pos
        while pos < len(s) and depth > 0:
            if s[pos] == "\\" and pos + 1 < len(s):
                pos += 2
                continue
            if s[pos] == "{":
                depth += 1
            elif s[pos] == "}":
                depth -= 1
            pos += 1
        end = pos - 1 if depth == 0 else pos
        return s[start:end], pos
    if s[pos] == "\\":
        m = re.match(r"\\([a-zA-Z]+|.)", s[pos:])
        if m:
            tok = m.group(0)
            pos += len(tok)
            cmd_name = m.group(1)
            if cmd_name in _ACCENT_CHR or cmd_name in (
                "text", "textrm", "textup", "operatorname", "mathrm", "mathbf", "bm",
                "boldsymbol", "mathbb", "mathcal", "sqrt", "boxed",
            ):
                sub_arg, pos = _read_brace_arg(s, pos)
                return f"{tok}{{{sub_arg}}}", pos
            return tok, pos
    return s[pos], pos + 1


def _read_paren_group(s: str, pos: int, open_ch: str, close_ch: str) -> tuple[str, int]:
    pos += 1
    depth = 1
    start = pos
    while pos < len(s) and depth > 0:
        if s[pos] == "\\" and pos + 1 < len(s):
            pos += 2
            continue
        if s[pos] == open_ch:
            depth += 1
        elif s[pos] == close_ch:
            depth -= 1
        pos += 1
    end = pos - 1 if depth == 0 else pos
    return s[start:end], pos


def _omml_run(text: str, *, normal: bool = False, bold: bool = False, size_half_pt: int = 21) -> str:
    if not text:
        return ""
    mrpr = "<m:rPr><m:nor/></m:rPr>" if normal else ""
    b_xml = "<w:b/><w:bCs/>" if bold else ""
    wrpr = (
        "<w:rPr>"
        '<w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math" w:eastAsia="Microsoft YaHei"/>'
        f'<w:color w:val="1C1C1A"/><w:sz w:val="{size_half_pt}"/><w:szCs w:val="{size_half_pt}"/>'
        f"{b_xml}<w:noProof/>"
        "</w:rPr>"
    )
    return f'<m:r>{mrpr}{wrpr}<m:t xml:space="preserve">{_xml_esc(text)}</m:t></m:r>'


def _latex_to_plain_text(src: str) -> str:
    """Convert simple LaTeX inside \\text{...} or fallback to readable plain text."""
    s = str(src or "").strip()
    out: list[str] = []
    pos = 0
    while pos < len(s):
        ch = s[pos]
        if ch == "\\":
            m = re.match(r"\\([a-zA-Z]+|.)", s[pos:])
            if not m:
                pos += 1
                continue
            cmd = m.group(1)
            pos += len(m.group(0))
            if cmd in ("!", "left", "right", "big", "Big", "bigg", "Bigg"):
                continue
            if cmd in (",", ";", ":", " "):
                out.append(" ")
                continue
            if cmd in ("{", "}", "_", "%", "$"):
                out.append(cmd)
                continue
            if cmd in ("text", "textrm", "textup", "operatorname", "mathrm", "mathbf", "bm", "boldsymbol", "boxed"):
                arg, pos = _read_brace_arg(s, pos)
                out.append(_latex_to_plain_text(arg))
                continue
            if cmd == "mathbb":
                arg, pos = _read_brace_arg(s, pos)
                out.append(_BB_MAP.get(arg.strip(), arg))
                continue
            if cmd == "mathcal":
                arg, pos = _read_brace_arg(s, pos)
                out.append(_CAL_MAP.get(arg.strip(), arg))
                continue
            out.append(_LATEX_MAP.get(cmd, cmd))
            continue
        if ch in ("{", "}"):
            pos += 1
            continue
        out.append(ch)
        pos += 1
    return "".join(out)


def _latex_nodes_omml(src: str, *, size_half_pt: int = 21) -> str:
    """Parse a LaTeX math fragment into inner OMML elements (children of <m:oMath> / <m:e>)."""
    s = str(src or "").strip()
    nodes: list[str] = []
    pos = 0

    def attach_scripts(base_xml: str, cur_pos: int) -> tuple[str, int]:
        sub_arg: Optional[str] = None
        sup_arg: Optional[str] = None
        while cur_pos < len(s):
            k = cur_pos
            while k < len(s) and s[k].isspace():
                k += 1
            if k < len(s) and s[k] == "_" and sub_arg is None:
                sub_arg, cur_pos = _read_brace_arg(s, k + 1)
            elif k < len(s) and s[k] == "^" and sup_arg is None:
                sup_arg, cur_pos = _read_brace_arg(s, k + 1)
            elif k < len(s) and s[k] == "'" and sup_arg is None:
                primes = []
                while k < len(s) and s[k] == "'":
                    primes.append("′")
                    k += 1
                sup_arg = "".join(primes)
                cur_pos = k
            else:
                break
        sub_sz = max(16, size_half_pt - 3)
        if sub_arg is not None and sup_arg is not None:
            sub_xml = _latex_nodes_omml(sub_arg, size_half_pt=sub_sz) or _omml_run(" ", size_half_pt=sub_sz)
            sup_xml = _latex_nodes_omml(sup_arg, size_half_pt=sub_sz) or _omml_run(" ", size_half_pt=sub_sz)
            return f"<m:sSubSup><m:e>{base_xml}</m:e><m:sub>{sub_xml}</m:sub><m:sup>{sup_xml}</m:sup></m:sSubSup>", cur_pos
        if sub_arg is not None:
            sub_xml = _latex_nodes_omml(sub_arg, size_half_pt=sub_sz) or _omml_run(" ", size_half_pt=sub_sz)
            return f"<m:sSub><m:e>{base_xml}</m:e><m:sub>{sub_xml}</m:sub></m:sSub>", cur_pos
        if sup_arg is not None:
            sup_xml = _latex_nodes_omml(sup_arg, size_half_pt=sub_sz) or _omml_run(" ", size_half_pt=sub_sz)
            return f"<m:sSup><m:e>{base_xml}</m:e><m:sup>{sup_xml}</m:sup></m:sSup>", cur_pos
        return base_xml, cur_pos

    while pos < len(s):
        ch = s[pos]
        if ch.isspace():
            pos += 1
            continue

        if ch == "{":
            grp, pos = _read_brace_arg(s, pos)
            inner = _latex_nodes_omml(grp, size_half_pt=size_half_pt)
            if inner:
                wrapped, pos = attach_scripts(inner, pos)
                nodes.append(wrapped)
            continue

        if ch == "(":
            grp, pos = _read_paren_group(s, pos, "(", ")")
            inner = _latex_nodes_omml(grp, size_half_pt=size_half_pt) or _omml_run(" ", size_half_pt=size_half_pt)
            delim = f"<m:d><m:e>{inner}</m:e></m:d>"
            wrapped, pos = attach_scripts(delim, pos)
            nodes.append(wrapped)
            continue

        if ch == "[":
            grp, pos = _read_paren_group(s, pos, "[", "]")
            inner = _latex_nodes_omml(grp, size_half_pt=size_half_pt) or _omml_run(" ", size_half_pt=size_half_pt)
            delim = f'<m:d><m:dPr><m:begChr m:val="["/><m:endChr m:val="]"/></m:dPr><m:e>{inner}</m:e></m:d>'
            wrapped, pos = attach_scripts(delim, pos)
            nodes.append(wrapped)
            continue

        if ch == "\\":
            m = re.match(r"\\([a-zA-Z]+|.)", s[pos:])
            if not m:
                pos += 1
                continue
            cmd = m.group(1)
            pos += len(m.group(0))

            if cmd in ("!", "left", "right", "big", "Big", "bigg", "Bigg", "displaystyle", "textstyle"):
                if cmd in ("left", "right") and pos < len(s):
                    if s[pos] == ".":
                        pos += 1
                    elif s[pos] == "\\" and s[pos:pos + 2] in (r"\{", r"\}", r"\|"):
                        nodes.append(_omml_run({"\\{": "{", "\\}": "}", "\\|": "‖"}[s[pos:pos + 2]], normal=True, size_half_pt=size_half_pt))
                        pos += 2
                continue
            if cmd in (",", ";", ":", " "):
                nodes.append(_omml_run(" ", normal=True, size_half_pt=size_half_pt))
                continue
            if cmd == "|":
                base = _omml_run("‖", normal=True, size_half_pt=size_half_pt)
                wrapped, pos = attach_scripts(base, pos)
                nodes.append(wrapped)
                continue
            if cmd in ("{", "}", "_", "%", "$", "#"):
                base = _omml_run(cmd, normal=True, size_half_pt=size_half_pt)
                wrapped, pos = attach_scripts(base, pos)
                nodes.append(wrapped)
                continue
            if cmd == "boxed":
                arg, pos = _read_brace_arg(s, pos)
                nodes.append(_latex_nodes_omml(arg, size_half_pt=size_half_pt))
                continue
            if cmd in ("frac", "dfrac", "tfrac"):
                num, pos = _read_brace_arg(s, pos)
                den, pos = _read_brace_arg(s, pos)
                num_xml = _latex_nodes_omml(num, size_half_pt=size_half_pt) or _omml_run(" ", size_half_pt=size_half_pt)
                den_xml = _latex_nodes_omml(den, size_half_pt=size_half_pt) or _omml_run(" ", size_half_pt=size_half_pt)
                frac_xml = f"<m:f><m:num>{num_xml}</m:num><m:den>{den_xml}</m:den></m:f>"
                wrapped, pos = attach_scripts(frac_xml, pos)
                nodes.append(wrapped)
                continue
            if cmd == "sqrt":
                deg_xml = ""
                deg_hide = '<m:radPr><m:degHide m:val="1"/></m:radPr>'
                while pos < len(s) and s[pos].isspace():
                    pos += 1
                if pos < len(s) and s[pos] == "[":
                    deg_str, pos = _read_paren_group(s, pos, "[", "]")
                    deg_xml = _latex_nodes_omml(deg_str, size_half_pt=max(16, size_half_pt - 4))
                    deg_hide = ""
                arg, pos = _read_brace_arg(s, pos)
                arg_xml = _latex_nodes_omml(arg, size_half_pt=size_half_pt) or _omml_run(" ", size_half_pt=size_half_pt)
                rad_xml = f"<m:rad>{deg_hide}<m:deg>{deg_xml}</m:deg><m:e>{arg_xml}</m:e></m:rad>"
                wrapped, pos = attach_scripts(rad_xml, pos)
                nodes.append(wrapped)
                continue
            if cmd in _ACCENT_CHR:
                arg, pos = _read_brace_arg(s, pos)
                arg_xml = _latex_nodes_omml(arg, size_half_pt=size_half_pt) or _omml_run(" ", size_half_pt=size_half_pt)
                chr_val = _ACCENT_CHR[cmd]
                acc_xml = f'<m:acc><m:accPr><m:chr m:val="{chr_val}"/></m:accPr><m:e>{arg_xml}</m:e></m:acc>'
                wrapped, pos = attach_scripts(acc_xml, pos)
                nodes.append(wrapped)
                continue
            if cmd in ("text", "textrm", "textup", "mathrm", "operatorname"):
                arg, pos = _read_brace_arg(s, pos)
                base = _omml_run(_latex_to_plain_text(arg), normal=True, size_half_pt=size_half_pt)
                wrapped, pos = attach_scripts(base, pos)
                nodes.append(wrapped)
                continue
            if cmd in ("mathbf", "bm", "boldsymbol"):
                arg, pos = _read_brace_arg(s, pos)
                base = _omml_run(_latex_to_plain_text(arg), normal=True, bold=True, size_half_pt=size_half_pt)
                wrapped, pos = attach_scripts(base, pos)
                nodes.append(wrapped)
                continue
            if cmd == "mathbb":
                arg, pos = _read_brace_arg(s, pos)
                base = _omml_run(_BB_MAP.get(arg.strip(), arg.strip()), normal=True, size_half_pt=size_half_pt)
                wrapped, pos = attach_scripts(base, pos)
                nodes.append(wrapped)
                continue
            if cmd == "mathcal":
                arg, pos = _read_brace_arg(s, pos)
                base = _omml_run(_CAL_MAP.get(arg.strip(), arg.strip()), size_half_pt=size_half_pt)
                wrapped, pos = attach_scripts(base, pos)
                nodes.append(wrapped)
                continue

            mapped = _LATEX_MAP.get(cmd, cmd)
            is_upright = cmd in _UPRIGHT_FUNCS or mapped.strip() in ("∈", "∉", "⊂", "⊆", "∪", "∩", "∼", "≈", "≡", "∝", "≤", "≥", "≠", "±", "×", "÷", "→", "←", "⇒", "↔", "∑", "∏", "∫")
            base = _omml_run(mapped, normal=is_upright, size_half_pt=size_half_pt)
            wrapped, pos = attach_scripts(base, pos)
            nodes.append(wrapped)
            continue

        if ch in ("_", "^"):
            base = _omml_run(" ", normal=True, size_half_pt=size_half_pt)
            wrapped, pos = attach_scripts(base, pos)
            nodes.append(wrapped)
            continue

        if ch == "}":
            pos += 1
            continue

        # Group contiguous digits (e.g. 0.5, 2048) or render single symbol
        num_m = re.match(r"\d+(?:\.\d+)?", s[pos:])
        if num_m:
            tok = num_m.group(0)
            pos += len(tok)
            base = _omml_run(tok, normal=True, size_half_pt=size_half_pt)
            wrapped, pos = attach_scripts(base, pos)
            nodes.append(wrapped)
            continue

        disp = "−" if ch == "-" else ("′" if ch == "'" else ch)
        is_norm = ch in ("=", "+", "-", ",", ";", ":", "/", "|", "<", ">", "!", "?") or ord(ch) > 0x2E80
        if ch in ("=", "+", "-"):
            disp = f" {disp} "
        pos += 1
        base = _omml_run(disp, normal=is_norm, size_half_pt=size_half_pt)
        wrapped, pos = attach_scripts(base, pos)
        nodes.append(wrapped)

    return "".join(nodes)


def latex_to_omml_inline(src: str, *, size_half_pt: int = 21) -> str:
    body = _latex_nodes_omml(src, size_half_pt=size_half_pt)
    if not body:
        return ""
    return f"<m:oMath>{body}</m:oMath>"


def latex_to_omml_block(src: str, *, size_half_pt: int = 22) -> str:
    body = _latex_nodes_omml(src, size_half_pt=size_half_pt)
    if not body:
        return ""
    return (
        "<w:p><w:pPr>"
        '<w:spacing w:before="120" w:after="140" w:line="340" w:lineRule="auto"/>'
        '<w:jc w:val="center"/>'
        "</w:pPr>"
        f"<m:oMathPara><m:oMath>{body}</m:oMath></m:oMathPara>"
        "</w:p>"
    )


def _is_true_code_token(tok: str) -> bool:
    """Only put monospace code styling on real filenames, paths, CLI flags, or code expressions."""
    t = tok.strip()
    if not t:
        return False
    if any(k in t for k in ("/", "\\", "--", "==", "!=", "<=", ">=", "()", ".py", ".pt", ".json", ".md", ".txt", ".docx", ".xlsx", ".pptx", ".h5ad", ".cmd", ".sh")):
        return True
    if "=" in t and not re.search(r"[\u4e00-\u9fff]", t):
        return True
    return False


def _make_run_xml(
    text: str,
    *,
    bold: bool = False,
    italic: bool = False,
    code: bool = False,
    term: bool = False,
    vert_align: Optional[str] = None,
    color: str = "1C1C1A",
    size_half_pt: int = 21,
) -> str:
    if not text:
        return ""
    rfonts = (
        '<w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:eastAsia="Microsoft YaHei"/>'
        if code
        else '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Microsoft YaHei"/>'
    )
    actual_color = "1E3A5F" if (term and color == "1C1C1A") else color
    props = [rfonts, f'<w:color w:val="{actual_color}"/>', f'<w:sz w:val="{size_half_pt}"/>', f'<w:szCs w:val="{size_half_pt}"/>']
    if bold:
        props.append("<w:b/><w:bCs/>")
    if italic:
        props.append("<w:i/><w:iCs/>")
    if code:
        props.append('<w:shd w:val="clear" w:color="auto" w:fill="F3F4F6"/>')
    if code or term or re.search(r"[A-Za-z]{2,}\d|\d[A-Za-z]|[_/]", text):
        props.append("<w:noProof/>")
    if vert_align in ("subscript", "superscript"):
        props.append(f'<w:vertAlign w:val="{vert_align}"/>')
    preserve = ' xml:space="preserve"' if (text.startswith(" ") or text.endswith(" ") or "  " in text) else ""
    return f'<w:r><w:rPr>{"".join(props)}</w:rPr><w:t{preserve}>{_xml_esc(text)}</w:t></w:r>'


_INLINE_TOK_RE = re.compile(
    r"(\x00I\d+\x00|`[^`\n]+`|\*\*[^*\n]+\*\*|\*[^*\n]+\*|<sub>[^<\n]+</sub>|<sup>[^<\n]+</sup>)"
)


def _preprocess_inline(raw: str) -> tuple[str, list[str]]:
    """Strip file:/// links, clean http links, remove stray HTML tags, and stash inline LaTeX formulas."""
    code_stash: list[str] = []

    def stash_code(m: re.Match[str]) -> str:
        code_stash.append(m.group(0))
        return f"\x00C{len(code_stash) - 1}\x00"

    s = re.sub(r"`[^`\n]+`", stash_code, raw or "")
    s = re.sub(r"\[([^\]]+)\]\(file:///[^\s)]+\)", lambda m: m.group(1), s)
    s = re.sub(
        r"\[([^\]]+)\]\((https?://[^\s)]+)\)",
        lambda m: m.group(1) if m.group(1) == m.group(2) else f"{m.group(1)} ({unquote(m.group(2))})",
        s,
    )
    # Strip stray inline HTML tags except <sub>/<sup> (<br> is split at paragraph/cell level)
    s = re.sub(r"</?(?!sub\b|sup\b)[a-zA-Z][a-zA-Z0-9]*\s*/?>", " ", s)

    math_stash: list[str] = []

    def stash_inline_math(expr: str) -> str:
        math_stash.append(expr)
        return f"\x00I{len(math_stash) - 1}\x00"

    s = re.sub(r"\\\((.+?)\\\)", lambda m: stash_inline_math(m.group(1)), s)
    s = re.sub(
        r"(^|[^\\$])\$(?!\s)([^$\n]+?)(?<!\s)\$(?!\d)",
        lambda m: m.group(1) + stash_inline_math(m.group(2)),
        s,
    )
    s = s.replace(r"\$", "$")

    for idx, tok in enumerate(code_stash):
        s = s.replace(f"\x00C{idx}\x00", tok)
    return s, math_stash


def _inline_runs_xml(
    raw: str,
    *,
    base_bold: bool = False,
    color: str = "1C1C1A",
    size_half_pt: int = 21,
    _math_stash: Optional[list[str]] = None,
) -> str:
    if _math_stash is None:
        text, math_stash = _preprocess_inline(raw)
    else:
        text, math_stash = raw, _math_stash

    parts: list[str] = []
    pos = 0
    for m in _INLINE_TOK_RE.finditer(text):
        if m.start() > pos:
            parts.append(_make_run_xml(text[pos:m.start()], bold=base_bold, color=color, size_half_pt=size_half_pt))
        tok = m.group(0)
        if tok.startswith("\x00I") and tok.endswith("\x00"):
            m_idx = int(tok[2:-1])
            parts.append(latex_to_omml_inline(math_stash[m_idx], size_half_pt=size_half_pt))
        elif tok.startswith("`") and tok.endswith("`"):
            inner_code = tok[1:-1]
            if _is_true_code_token(inner_code):
                parts.append(_make_run_xml(inner_code, bold=base_bold, code=True, color=color, size_half_pt=max(18, size_half_pt - 2)))
            else:
                parts.append(_make_run_xml(inner_code, bold=base_bold, term=True, color=color, size_half_pt=size_half_pt))
        elif tok.startswith("**") and tok.endswith("**"):
            inner = tok[2:-2]
            parts.append(_inline_runs_xml(inner, base_bold=True, color=color, size_half_pt=size_half_pt, _math_stash=math_stash))
        elif tok.startswith("*") and tok.endswith("*"):
            parts.append(_make_run_xml(tok[1:-1], bold=base_bold, italic=True, color=color, size_half_pt=size_half_pt))
        elif tok.startswith("<sub>") and tok.endswith("</sub>"):
            parts.append(_make_run_xml(tok[5:-6], bold=base_bold, vert_align="subscript", color=color, size_half_pt=size_half_pt))
        elif tok.startswith("<sup>") and tok.endswith("</sup>"):
            parts.append(_make_run_xml(tok[5:-6], bold=base_bold, vert_align="superscript", color=color, size_half_pt=size_half_pt))
        pos = m.end()
    if pos < len(text):
        parts.append(_make_run_xml(text[pos:], bold=base_bold, color=color, size_half_pt=size_half_pt))
    return "".join(parts) or _make_run_xml("", size_half_pt=size_half_pt)


def _para_xml(
    runs_xml: str,
    *,
    space_before: int = 0,
    space_after: int = 120,
    line: int = 340,
    left_indent: int = 0,
    hanging: int = 0,
    align: str = "left",
    keep_next: bool = False,
    border_bottom: Optional[str] = None,
    border_left: Optional[str] = None,
    fill: Optional[str] = None,
    style: Optional[str] = None,
) -> str:
    ppr: list[str] = []
    if style:
        ppr.append(f'<w:pStyle w:val="{style}"/>')
    if keep_next:
        ppr.append("<w:keepNext/>")
    borders = []
    if border_bottom:
        borders.append(f'<w:bottom w:val="single" w:sz="6" w:space="4" w:color="{border_bottom}"/>')
    if border_left:
        borders.append(f'<w:left w:val="single" w:sz="20" w:space="12" w:color="{border_left}"/>')
    if borders:
        ppr.append(f'<w:pBdr>{"".join(borders)}</w:pBdr>')
    if fill:
        ppr.append(f'<w:shd w:val="clear" w:color="auto" w:fill="{fill}"/>')
    ppr.append(f'<w:spacing w:before="{space_before}" w:after="{space_after}" w:line="{line}" w:lineRule="auto"/>')
    if left_indent or hanging:
        h_attr = f' w:hanging="{hanging}"' if hanging else ""
        ppr.append(f'<w:ind w:left="{left_indent}"{h_attr}/>')
    if align != "left":
        ppr.append(f'<w:jc w:val="{align}"/>')
    return f'<w:p><w:pPr>{"".join(ppr)}</w:pPr>{runs_xml}</w:p>'


def _visual_text_units(cell: str) -> float:
    """Estimate natural reading width of a cell (longest sub-line, CJK=2, ASCII=1)."""
    parts = re.split(r"<br\s*/?>|\n", cell or "", flags=re.IGNORECASE)
    best = 2.0
    for seg in parts:
        clean = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", seg)
        clean = re.sub(r"\$([^$]+)\$", lambda m: "M" * max(3, min(14, len(m.group(1)) // 3)), clean)
        clean = re.sub(r"[`*_]", "", clean).strip()
        units = sum(2.0 if ord(c) > 0x2E80 else 1.0 for c in clean)
        if units > best:
            best = units
    return best


def _compute_col_widths(headers: list[str], rows: list[list[str]], total_w: int = 9346) -> list[int]:
    ncols = max(len(headers), max((len(r) for r in rows), default=0), 1)
    if ncols == 1:
        return [total_w]

    weights: list[float] = []
    min_w = max(920, total_w // (ncols * 3))
    for idx in range(ncols):
        h_u = _visual_text_units(headers[idx] if idx < len(headers) else "")
        c_units = sorted(_visual_text_units(r[idx]) for r in rows if idx < len(r) and r[idx].strip())
        if c_units:
            p80 = c_units[min(len(c_units) - 1, int(len(c_units) * 0.8))]
        else:
            p80 = h_u
        eff = max(h_u * 1.15, min(p80, 56.0))
        weights.append(max(5.5, eff ** 0.78))

    w_sum = sum(weights) or 1.0
    raw_widths = [max(min_w, int(round(total_w * w / w_sum))) for w in weights]
    diff = total_w - sum(raw_widths)
    if diff != 0:
        widest = max(range(ncols), key=lambda k: raw_widths[k])
        raw_widths[widest] = max(min_w, raw_widths[widest] + diff)
    return raw_widths


def _cell_paragraphs_xml(raw_cell: str, *, is_head: bool, size_half_pt: int = 19) -> str:
    """Split <br> and newlines inside a table cell into clean separate Word paragraphs."""
    segments = [s.strip() for s in re.split(r"<br\s*/?>|\n", str(raw_cell or ""), flags=re.IGNORECASE)]
    segments = [s for s in segments if s]
    if not segments:
        return _para_xml(_make_run_xml("", size_half_pt=size_half_pt), space_before=20, space_after=20, line=270)

    paras: list[str] = []
    for idx, seg in enumerate(segments):
        sb = 24 if idx == 0 else 16
        sa = 24 if idx == len(segments) - 1 else 28
        bm = re.match(r"^[-*•]\s+(.*)$", seg)
        cb = re.match(r"^\[([ xX])\]\s+(.*)$", bm.group(1) if bm else seg)
        if cb:
            mark = "☑  " if cb.group(1).lower() == "x" else "☐  "
            runs = _make_run_xml(mark, color="2B5B84", size_half_pt=size_half_pt) + _inline_runs_xml(
                cb.group(2), base_bold=is_head, color="1C1C1A", size_half_pt=size_half_pt
            )
            paras.append(_para_xml(runs, space_before=sb, space_after=sa, line=275, left_indent=220, hanging=200))
        elif bm:
            runs = _make_run_xml("•  ", color="627D98", size_half_pt=size_half_pt) + _inline_runs_xml(
                bm.group(1), base_bold=is_head, color="1C1C1A", size_half_pt=size_half_pt
            )
            paras.append(_para_xml(runs, space_before=sb, space_after=sa, line=275, left_indent=200, hanging=180))
        else:
            runs = _inline_runs_xml(seg, base_bold=is_head, color="1C1C1A", size_half_pt=size_half_pt)
            paras.append(_para_xml(runs, space_before=sb, space_after=sa, line=280))
    return "".join(paras)


def _table_xml(headers: list[str], rows: list[list[str]]) -> str:
    ncols = max(len(headers), max((len(r) for r in rows), default=0), 1)
    total_w = 9346  # A4 11906 - 2*1280 twips
    col_widths = _compute_col_widths(headers, rows, total_w=total_w)
    grid = "".join(f'<w:gridCol w:w="{cw}"/>' for cw in col_widths)

    def build_row(cells: list[str], is_head: bool, row_idx: int = 0) -> str:
        tcs: list[str] = []
        for idx in range(ncols):
            cw = col_widths[idx]
            txt = cells[idx] if idx < len(cells) else ""
            if is_head:
                shd = '<w:shd w:val="clear" w:color="auto" w:fill="EEF2F6"/>'
            elif row_idx % 2 == 1:
                shd = '<w:shd w:val="clear" w:color="auto" w:fill="FAFBFD"/>'
            else:
                shd = ""
            p_xml = _cell_paragraphs_xml(txt, is_head=is_head, size_half_pt=19)
            valign = "center" if is_head else "top"
            tcs.append(
                f'<w:tc><w:tcPr><w:tcW w:w="{cw}" w:type="dxa"/>{shd}'
                '<w:tcMar><w:top w:w="95" w:type="dxa"/><w:bottom w:w="95" w:type="dxa"/>'
                '<w:left w:w="120" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tcMar>'
                f'<w:vAlign w:val="{valign}"/></w:tcPr>{p_xml}</w:tc>'
            )
        trpr = "<w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>" if is_head else "<w:trPr><w:cantSplit/></w:trPr>"
        return f'<w:tr>{trpr}{"".join(tcs)}</w:tr>'

    all_rows = build_row(headers, True, 0) + "".join(build_row(r, False, idx) for idx, r in enumerate(rows))
    return (
        "<w:tbl><w:tblPr>"
        f'<w:tblW w:w="{total_w}" w:type="dxa"/>'
        "<w:tblBorders>"
        '<w:top w:val="single" w:sz="8" w:space="0" w:color="2F3E46"/>'
        '<w:bottom w:val="single" w:sz="8" w:space="0" w:color="2F3E46"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="DCE2E8"/>'
        '<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        "</w:tblBorders>"
        '<w:tblLayout w:type="fixed"/>'
        f"</w:tblPr><w:tblGrid>{grid}</w:tblGrid>{all_rows}</w:tbl>"
        + _para_xml("", space_before=0, space_after=90, line=180)
    )


def _looks_like_ascii_flowchart(lang: str, code_body: str) -> bool:
    l_tag = (lang or "").strip().lower()
    if l_tag in ("flowchart", "pipeline", "diagram", "mermaid"):
        return True
    box_chars = sum(code_body.count(c) for c in "┌┐└┘├┤┬┴┼─│▼↓")
    step_hits = len(re.findall(r"第\s*\d+\s*步|Step\s*\d|阶段\s*\d", code_body, flags=re.IGNORECASE))
    return box_chars >= 4 or (box_chars >= 2 and step_hits >= 2)


def _parse_flowchart_rows(lang: str, code_body: str) -> list[list[tuple[str, str]]]:
    """Parse structured `flowchart` syntax or ASCII box-art into clean visual step cards."""
    l_tag = (lang or "").strip().lower()
    rows: list[list[tuple[str, str]]] = []

    if l_tag in ("flowchart", "pipeline", "diagram"):
        for raw in code_body.splitlines():
            line = raw.strip()
            if not line or line.startswith("#") or line in ("↓", "->", "-->", "|"):
                continue
            cols: list[tuple[str, str]] = []
            for part in line.split("||"):
                p = part.strip()
                if not p:
                    continue
                if "|" in p:
                    title, desc = p.split("|", 1)
                    cols.append((title.strip(), desc.strip()))
                else:
                    cols.append((p, ""))
            if cols:
                rows.append(cols[:2])
        return rows

    # Heuristic clean-up for legacy ASCII box-drawing flowcharts
    pending_parallel: Optional[list[list[str]]] = None
    for raw in code_body.splitlines():
        cleaned = re.sub(r"[┌┐└┘├┤┬┴┼─│╭╮╯╰═║▼↓↑←]+", "  ", raw).strip()
        if not cleaned:
            if pending_parallel:
                cols = []
                for bucket in pending_parallel:
                    cols.append((bucket[0], " ".join(bucket[1:])))
                rows.append(cols)
                pending_parallel = None
            continue
        parts = [p.strip() for p in re.split(r"\s{3,}", cleaned) if p.strip()]
        if len(parts) == 2:
            if pending_parallel is None:
                pending_parallel = [[parts[0]], [parts[1]]]
            else:
                pending_parallel[0].append(parts[0])
                pending_parallel[1].append(parts[1])
        else:
            if pending_parallel is not None:
                cols = [(b[0], " ".join(b[1:])) for b in pending_parallel]
                rows.append(cols)
                pending_parallel = None
            line_txt = " ".join(parts)
            if rows and len(rows[-1]) == 1 and not re.match(r"^(第\s*\d+\s*步|Step\s*\d|阶段\s*\d|验证|输出|输入)", line_txt):
                prev_t, prev_d = rows[-1][0]
                rows[-1][0] = (prev_t, f"{prev_d}；{line_txt}".strip("；"))
            elif "：" in line_txt:
                t, d = line_txt.split("：", 1)
                rows.append([(t.strip(), d.strip())])
            else:
                rows.append([(line_txt, "")])
    if pending_parallel is not None:
        rows.append([(b[0], " ".join(b[1:])) for b in pending_parallel])
    return rows


def _flowchart_cards_xml(rows: list[list[tuple[str, str]]]) -> str:
    """Render pipeline stages as crisp native Word vector cards with parallel branch support."""
    if not rows:
        return ""
    total_w = 9346
    gap_w = 346
    half_w = (total_w - gap_w) // 2
    out: list[str] = []

    def card_cell(width: int, title: str, desc: str, accent: str = "2B5B84") -> str:
        t_runs = _inline_runs_xml(title, base_bold=True, color="1E3A5F", size_half_pt=20)
        p_list = [_para_xml(t_runs, space_before=20, space_after=24 if desc else 20, line=280, keep_next=True)]
        if desc:
            d_runs = _inline_runs_xml(desc, color="3E4C59", size_half_pt=18)
            p_list.append(_para_xml(d_runs, space_before=0, space_after=20, line=265))
        return (
            f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/>'
            '<w:tcBorders>'
            f'<w:left w:val="single" w:sz="24" w:space="0" w:color="{accent}"/>'
            '<w:top w:val="single" w:sz="6" w:space="0" w:color="D5DCE4"/>'
            '<w:right w:val="single" w:sz="6" w:space="0" w:color="D5DCE4"/>'
            '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="D5DCE4"/>'
            '</w:tcBorders>'
            '<w:shd w:val="clear" w:color="auto" w:fill="F7F9FC"/>'
            '<w:tcMar><w:top w:w="110" w:type="dxa"/><w:bottom w:w="110" w:type="dxa"/>'
            '<w:left w:w="160" w:type="dxa"/><w:right w:w="140" w:type="dxa"/></w:tcMar>'
            f'</w:tcPr>{"".join(p_list)}</w:tc>'
        )

    for idx, row in enumerate(rows):
        if len(row) == 1:
            title, desc = row[0]
            accent = "C46341" if idx == len(rows) - 1 else "2B5B84"
            out.append(
                "<w:tbl><w:tblPr>"
                f'<w:tblW w:w="{total_w}" w:type="dxa"/><w:tblLayout w:type="fixed"/>'
                f'</w:tblPr><w:tblGrid><w:gridCol w:w="{total_w}"/></w:tblGrid>'
                f'<w:tr><w:trPr><w:cantSplit/></w:trPr>{card_cell(total_w, title, desc, accent=accent)}</w:tr>'
                "</w:tbl>"
            )
        else:
            (t1, d1), (t2, d2) = row[0], row[1]
            gap_tc = (
                f'<w:tc><w:tcPr><w:tcW w:w="{gap_w}" w:type="dxa"/>'
                '<w:tcBorders><w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/></w:tcBorders>'
                f'</w:tcPr>{_para_xml(_make_run_xml("", size_half_pt=16), space_before=0, space_after=0, line=200)}</w:tc>'
            )
            out.append(
                "<w:tbl><w:tblPr>"
                f'<w:tblW w:w="{total_w}" w:type="dxa"/><w:tblLayout w:type="fixed"/>'
                f'</w:tblPr><w:tblGrid><w:gridCol w:w="{half_w}"/><w:gridCol w:w="{gap_w}"/><w:gridCol w:w="{half_w}"/></w:tblGrid>'
                f'<w:tr><w:trPr><w:cantSplit/></w:trPr>{card_cell(half_w, t1, d1, accent="2A6F5B")}{gap_tc}{card_cell(half_w, t2, d2, accent="2A6F5B")}</w:tr>'
                "</w:tbl>"
            )
        if idx < len(rows) - 1:
            arrow_txt = "↙          并行推进          ↘" if len(rows[idx + 1]) == 2 and len(row) == 1 else (
                "↘          汇入主模型          ↙" if len(row) == 2 and len(rows[idx + 1]) == 1 else "↓"
            )
            out.append(
                _para_xml(
                    _make_run_xml(arrow_txt, bold=True, color="627D98", size_half_pt=18),
                    space_before=35,
                    space_after=35,
                    line=220,
                    align="center",
                    keep_next=True,
                )
            )
    out.append(_para_xml("", space_before=0, space_after=100, line=180))
    return "".join(out)


def _read_image_size(data: bytes, ext: str) -> tuple[int, int]:
    """Read pixel width & height of PNG or JPEG using only stdlib `struct`."""
    if ext == "png" and len(data) >= 24 and data[:8] == b"\x89PNG\r\n\x1a\n":
        w, h = struct.unpack(">II", data[16:24])
        return max(1, w), max(1, h)
    if ext in ("jpg", "jpeg") and len(data) > 4 and data[:2] == b"\xff\xd8":
        pos = 2
        while pos + 9 < len(data):
            if data[pos] != 0xFF:
                pos += 1
                continue
            marker = data[pos + 1]
            if marker == 0xFF:
                pos += 1
                continue
            if marker in (0xC0, 0xC1, 0xC2, 0xC3):
                h, w = struct.unpack(">HH", data[pos + 5:pos + 9])
                return max(1, w), max(1, h)
            if marker in (0xD8, 0xD9):
                pos += 2
                continue
            seg_len = struct.unpack(">H", data[pos + 2:pos + 4])[0]
            pos += 2 + max(2, seg_len)
    return (1200, 675)


def _image_para_xml(r_id: str, doc_pr_id: int, px_w: int, px_h: int, caption: str) -> str:
    max_cx = 5930000  # ~16.47 cm inside A4 text column (EMUs)
    cx = min(max_cx, int(px_w * 9525))
    cy = max(1, int(round(cx * (px_h / max(1, px_w)))))
    drawing = (
        f'<w:r><w:drawing><wp:inline xmlns:wp="{_WP_NS}" distT="0" distB="0" distL="0" distR="0">'
        f'<wp:extent cx="{cx}" cy="{cy}"/>'
        f'<wp:docPr id="{doc_pr_id}" name="Picture {doc_pr_id}" descr="{_xml_esc(caption)}"/>'
        f'<a:graphic xmlns:a="{_A_NS}">'
        '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        f'<pic:pic xmlns:pic="{_PIC_NS}">'
        '<pic:nvPicPr>'
        f'<pic:cNvPr id="{doc_pr_id}" name="Image {doc_pr_id}"/>'
        '<pic:cNvPicPr/>'
        '</pic:nvPicPr>'
        '<pic:blipFill>'
        f'<a:blip r:embed="{r_id}"/>'
        '<a:stretch><a:fillRect/></a:stretch>'
        '</pic:blipFill>'
        '<pic:spPr>'
        f'<a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        '</pic:spPr>'
        '</pic:pic>'
        '</a:graphicData>'
        '</a:graphic>'
        '</wp:inline></w:drawing></w:r>'
    )
    img_p = _para_xml(drawing, space_before=100, space_after=60 if caption else 120, line=240, align="center", keep_next=bool(caption))
    if caption:
        cap_p = _para_xml(
            _inline_runs_xml(caption, color="5C6B73", size_half_pt=18),
            space_before=0,
            space_after=130,
            line=260,
            align="center",
        )
        return img_p + cap_p
    return img_p


def _is_table_sep(line: str) -> bool:
    return bool(re.match(r"^\s*\|?\s*:?-{3,}:?\s*(\|\s*:?-{3,}:?\s*)+\|?\s*$", line or ""))


def _split_table_row(line: str) -> list[str]:
    return [c.strip() for c in line.strip().strip("|").split("|")]


def markdown_to_docx_parts(
    md_text: str,
    *,
    base_dir: Optional[Path] = None,
) -> tuple[str, list[tuple[str, str, bytes]]]:
    """Return `(document_xml, media_items)` where each media item is `(rId, media_filename, bytes)`."""
    text = str(md_text or "").replace("\r\n", "\n")
    media_items: list[tuple[str, str, bytes]] = []

    fences: list[tuple[str, str]] = []

    def stash_fence(m: re.Match[str]) -> str:
        fences.append((m.group(1).strip(), m.group(2).rstrip("\n")))
        return f"\n\x00F{len(fences) - 1}\x00\n"

    text = re.sub(r"```([^\n]*)\n([\s\S]*?)```", stash_fence, text)

    math_blocks: list[str] = []

    def stash_math(m: re.Match[str]) -> str:
        math_blocks.append(m.group(1).strip())
        return f"\n\x00M{len(math_blocks) - 1}\x00\n"

    text = re.sub(r"\$\$([\s\S]+?)\$\$", stash_math, text)
    text = re.sub(r"\\\[([\s\S]+?)\\\]", stash_math, text)

    lines = text.split("\n")
    blocks: list[str] = []
    i = 0
    first_h1_done = False

    while i < len(lines):
        raw_line = lines[i]
        t = raw_line.strip()
        if not t:
            i += 1
            continue

        fm = re.match(r"^\x00F(\d+)\x00$", t)
        if fm:
            f_lang, f_body = fences[int(fm.group(1))]
            if _looks_like_ascii_flowchart(f_lang, f_body):
                fc_rows = _parse_flowchart_rows(f_lang, f_body)
                if fc_rows:
                    blocks.append(_flowchart_cards_xml(fc_rows))
                    i += 1
                    continue
            code_lines = f_body.split("\n")
            for c_idx, cl in enumerate(code_lines):
                runs = _make_run_xml(cl or " ", code=True, color="1F2933", size_half_pt=18)
                blocks.append(
                    _para_xml(
                        runs,
                        space_before=70 if c_idx == 0 else 0,
                        space_after=90 if c_idx == len(code_lines) - 1 else 0,
                        line=250,
                        left_indent=180,
                        fill="F4F6F8",
                    )
                )
            i += 1
            continue

        mm = re.match(r"^\x00M(\d+)\x00$", t)
        if mm:
            expr = math_blocks[int(mm.group(1))]
            blocks.append(latex_to_omml_block(expr, size_half_pt=22))
            i += 1
            continue

        img_m = re.match(r"^!\[([^\]]*)\]\(([^)]+)\)$", t)
        if img_m:
            caption = img_m.group(1).strip()
            raw_src = unquote(img_m.group(2).strip())
            if raw_src.startswith("file:///"):
                raw_src = raw_src[8:] if re.match(r"^file:///[A-Za-z]:", raw_src) else raw_src[7:]
            img_path = Path(raw_src)
            if not img_path.is_absolute() and base_dir is not None:
                img_path = (base_dir / img_path).resolve()
            ext = img_path.suffix.lower().lstrip(".")
            if img_path.is_file() and ext in ("png", "jpg", "jpeg"):
                data = img_path.read_bytes()
                idx_num = len(media_items) + 1
                r_id = f"rIdImg{idx_num}"
                norm_ext = "jpeg" if ext == "jpg" else ext
                media_name = f"image{idx_num}.{norm_ext}"
                media_items.append((r_id, media_name, data))
                px_w, px_h = _read_image_size(data, ext)
                blocks.append(_image_para_xml(r_id, idx_num, px_w, px_h, caption))
                i += 1
                continue

        if re.match(r"^(-{3,}|\*{3,}|_{3,})$", t):
            blocks.append(_para_xml("", space_before=80, space_after=120, line=120, border_bottom="DCE2E8"))
            i += 1
            continue

        hm = re.match(r"^(#{1,4})\s+(.*)$", t)
        if hm:
            lvl = len(hm.group(1))
            htxt = hm.group(2).strip()
            if lvl == 1 and not first_h1_done:
                first_h1_done = True
                runs = _inline_runs_xml(htxt, base_bold=True, color="102A43", size_half_pt=36)
                blocks.append(
                    _para_xml(runs, space_before=0, space_after=220, line=380, keep_next=True, border_bottom="C46341", style="Heading1")
                )
            elif lvl == 1:
                runs = _inline_runs_xml(htxt, base_bold=True, color="102A43", size_half_pt=30)
                blocks.append(_para_xml(runs, space_before=280, space_after=130, line=340, keep_next=True, border_bottom="DCE2E8", style="Heading1"))
            elif lvl == 2:
                runs = _inline_runs_xml(htxt, base_bold=True, color="102A43", size_half_pt=26)
                blocks.append(_para_xml(runs, space_before=260, space_after=100, line=320, keep_next=True, border_bottom="E6ECF2", style="Heading2"))
            else:
                runs = _inline_runs_xml(htxt, base_bold=True, color="1F3A52", size_half_pt=23)
                blocks.append(_para_xml(runs, space_before=180, space_after=70, line=300, keep_next=True, style="Heading3"))
            i += 1
            continue

        if "|" in raw_line and i + 1 < len(lines) and _is_table_sep(lines[i + 1]):
            headers = _split_table_row(raw_line)
            i += 2
            rows: list[list[str]] = []
            while i < len(lines) and lines[i].strip() and "|" in lines[i]:
                rows.append(_split_table_row(lines[i]))
                i += 1
            blocks.append(_table_xml(headers, rows))
            continue

        if t.startswith(">"):
            q_lines: list[str] = []
            while i < len(lines) and lines[i].strip().startswith(">"):
                q_lines.append(re.sub(r"^>\s?", "", lines[i].strip()))
                i += 1
            alert_title: Optional[str] = None
            bdr_col = "2B5B84"
            fill_col = "F6F8FA"
            if q_lines:
                am = re.match(r"^\[!(NOTE|TIP|IMPORTANT|WARNING|CAUTION)\]\s*(.*)$", q_lines[0], flags=re.IGNORECASE)
                if am:
                    kind = am.group(1).upper()
                    alert_title, bdr_col, fill_col = _ALERT_META.get(kind, ("提示", "C46341", "FDF6F3"))
                    rest = am.group(2).strip()
                    q_lines = ([rest] if rest else []) + q_lines[1:]
            q_paragraphs = [seg.strip() for q in q_lines for seg in re.split(r"<br\s*/?>", q, flags=re.IGNORECASE) if seg.strip()]
            if alert_title:
                head_runs = _make_run_xml(f"▍{alert_title}", bold=True, color=bdr_col, size_half_pt=20)
                blocks.append(
                    _para_xml(
                        head_runs,
                        space_before=100,
                        space_after=30 if q_paragraphs else 100,
                        line=290,
                        left_indent=220,
                        border_left=bdr_col,
                        fill=fill_col,
                        keep_next=bool(q_paragraphs),
                    )
                )
            for q_idx, qp in enumerate(q_paragraphs):
                runs = _inline_runs_xml(qp, color="334E68", size_half_pt=20)
                blocks.append(
                    _para_xml(
                        runs,
                        space_before=90 if (q_idx == 0 and not alert_title) else 0,
                        space_after=110 if q_idx == len(q_paragraphs) - 1 else 45,
                        line=315,
                        left_indent=220,
                        border_left=bdr_col,
                        fill=fill_col,
                    )
                )
            continue

        bm = re.match(r"^(\s*)[-*+]\s+(.*)$", raw_line)
        if bm:
            depth = min(len(bm.group(1)) // 2, 2)
            body = bm.group(2)
            cb = re.match(r"^\[([ xX])\]\s+(.*)$", body)
            if cb:
                bullet = "☑  " if cb.group(1).lower() == "x" else "☐  "
                body = cb.group(2)
            else:
                bullet = "•  " if depth == 0 else "◦  "
            indent = 320 + depth * 280
            runs = _make_run_xml(bullet, color="2B5B84" if cb else "627D98", size_half_pt=21) + _inline_runs_xml(body)
            blocks.append(_para_xml(runs, space_before=24, space_after=70, line=330, left_indent=indent, hanging=240 if cb else 200))
            i += 1
            continue

        nm = re.match(r"^(\s*)(\d+)\.\s+(.*)$", raw_line)
        if nm:
            depth = min(len(nm.group(1)) // 2, 2)
            num_prefix = f"{nm.group(2)}. "
            indent = 340 + depth * 280
            runs = _make_run_xml(num_prefix, bold=True, color="1F3A52", size_half_pt=21) + _inline_runs_xml(nm.group(3))
            blocks.append(_para_xml(runs, space_before=28, space_after=75, line=330, left_indent=indent, hanging=240))
            i += 1
            continue

        p_lines: list[str] = []
        while (
            i < len(lines)
            and lines[i].strip()
            and not re.match(r"^(#{1,4}\s+|[-*+]\s+|\d+\.\s+|>\s?|-{3,}$|!\[[^\]]*\]\([^)]+\)$|\x00[FM]\d+\x00$)", lines[i].strip())
            and not ("|" in lines[i] and i + 1 < len(lines) and _is_table_sep(lines[i + 1]))
        ):
            p_lines.append(lines[i].strip())
            i += 1
        if p_lines:
            joined = " ".join(p_lines)
            for seg in re.split(r"<br\s*/?>", joined, flags=re.IGNORECASE):
                if seg.strip():
                    runs = _inline_runs_xml(seg.strip())
                    blocks.append(_para_xml(runs, space_before=0, space_after=125, line=345))

    sect = (
        "<w:sectPr>"
        '<w:footerReference w:type="default" r:id="rIdFooter1"/>'
        '<w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1220" w:right="1280" w:bottom="1200" w:left="1280" w:header="720" w:footer="680" w:gutter="0"/>'
        "</w:sectPr>"
    )
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{_W_NS}" xmlns:r="{_R_NS}" xmlns:m="{_M_NS}"><w:body>'
        + "".join(blocks)
        + sect
        + "</w:body></w:document>"
    )
    return doc_xml, media_items


def markdown_to_body_xml(md_text: str) -> str:
    """Backwards-compatible wrapper returning `word/document.xml` string."""
    doc_xml, _ = markdown_to_docx_parts(md_text)
    return doc_xml


def _build_content_types_xml(has_png: bool, has_jpeg: bool) -> str:
    img_defaults = []
    if has_png:
        img_defaults.append('  <Default Extension="png" ContentType="image/png"/>')
    if has_jpeg:
        img_defaults.append('  <Default Extension="jpeg" ContentType="image/jpeg"/>')
    extra = ("\n" + "\n".join(img_defaults)) if img_defaults else ""
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>{extra}
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
</Types>"""


_ROOT_RELS_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""


def _build_doc_rels_xml(media_items: list[tuple[str, str, bytes]]) -> str:
    img_rels = "".join(
        f'\n  <Relationship Id="{r_id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/{m_name}"/>'
        for r_id, m_name, _ in media_items
    )
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdStyles1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rIdFooter1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>{img_rels}
</Relationships>"""


_STYLES_XML = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="{_W_NS}">
  <w:docDefaults>
    <w:rPrDefault><w:rPr>
      <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Microsoft YaHei"/>
      <w:sz w:val="21"/><w:szCs w:val="21"/>
      <w:color w:val="1C1C1A"/>
      <w:lang w:val="en-US" w:eastAsia="zh-CN"/>
    </w:rPr></w:rPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="2"/></w:pPr></w:style>
</w:styles>"""

_FOOTER_XML = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="{_W_NS}">
  <w:p>
    <w:pPr><w:jc w:val="center"/></w:pPr>
    <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Microsoft YaHei"/><w:color w:val="829AB1"/><w:sz w:val="18"/></w:rPr><w:t xml:space="preserve">Roundtable 最终方案  ·  第 </w:t></w:r>
    <w:fldSimple w:instr=" PAGE "><w:r><w:rPr><w:color w:val="829AB1"/><w:sz w:val="18"/></w:rPr><w:t>1</w:t></w:r></w:fldSimple>
    <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Microsoft YaHei"/><w:color w:val="829AB1"/><w:sz w:val="18"/></w:rPr><w:t xml:space="preserve"> 页</w:t></w:r>
  </w:p>
</w:ftr>"""


def write_summary_docx(md_path: Path, docx_path: Optional[Path] = None) -> Path:
    """Convert a Markdown summary report into a clean .docx file atomically."""
    src = Path(md_path)
    dst = Path(docx_path) if docx_path else src.with_suffix(".docx")
    dst.parent.mkdir(parents=True, exist_ok=True)
    doc_xml, media_items = markdown_to_docx_parts(
        src.read_text(encoding="utf-8", errors="replace"),
        base_dir=src.parent,
    )
    has_png = any(m_name.endswith(".png") for _, m_name, _ in media_items)
    has_jpeg = any(m_name.endswith(".jpeg") for _, m_name, _ in media_items)

    tmp = dst.with_suffix(dst.suffix + ".tmp")
    with zipfile.ZipFile(tmp, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", _build_content_types_xml(has_png, has_jpeg).encode("utf-8"))
        zf.writestr("_rels/.rels", _ROOT_RELS_XML.encode("utf-8"))
        zf.writestr("word/_rels/document.xml.rels", _build_doc_rels_xml(media_items).encode("utf-8"))
        zf.writestr("word/styles.xml", _STYLES_XML.encode("utf-8"))
        zf.writestr("word/footer1.xml", _FOOTER_XML.encode("utf-8"))
        zf.writestr("word/document.xml", doc_xml.encode("utf-8"))
        for _, m_name, m_bytes in media_items:
            zf.writestr(f"word/media/{m_name}", m_bytes)
    try:
        os.replace(tmp, dst)
        return dst
    except PermissionError:
        alt = dst.with_name(f"{dst.stem}_新版{dst.suffix}")
        try:
            os.replace(tmp, alt)
            return alt
        except Exception:
            if tmp.exists():
                tmp.unlink(missing_ok=True)
            raise
