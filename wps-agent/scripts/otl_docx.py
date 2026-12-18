#!/usr/bin/env python3
"""把 otl_fetch.py 抓取的智能文档（.otl）模型导出为 Word（.docx）。

只依赖 Python 标准库：直接读写 OOXML 包，不依赖 python-docx、Word 或 WPS。
用法：

  python3 scripts/otl_fetch.py --file-id FILE_ID --out /tmp/wps-otl
  python3 scripts/otl_docx.py --input /tmp/wps-otl --out /tmp/doc.docx

渲染范围：标题（Heading 1-6，保留原编号）、正文与行内样式、有序/无序列表、
代码块、引用、分割线、图片（内嵌，含表格单元格里的图）、分栏、关联文档链接、
表格（固定布局、表头跨页重复、合并单元格）。

超宽表格：
  * 列宽按各列内容重算，普通表压进纵向版心（17cm）；表格用固定布局，Word 不会
    因为长内容把表撑出版心，长文本在单元格内换行；
  * 装不进纵向版心的表（列数 >=12，或自然宽度明显超出，或 10 列以上偏宽）单独切到
    A4 横向分节（版心 26.7cm），表格结束后再切回纵向；
  * 列数越多字号越小（9pt 起，最低 6.5pt），再配合列宽分配，避免宽表被裁切。
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import sys
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape as _xml_escape

import _wps


_wps.use_utf8_stdio()

# ---------------------------------------------------------------- 版面常量

TWIPS_PER_CM = 1440 / 2.54
PT_TO_CM = 2.54 / 72
A4_W_CM, A4_H_CM = 21.0, 29.7
PORTRAIT_CM = 17.0      # 纵向版心：A4 左右各 2.0cm
LANDSCAPE_CM = 26.7     # 横向版心：A4 左右各 1.5cm
BODY_PT = 10.5
HEADING_PT = {1: 16.0, 2: 14.0, 3: 12.0, 4: 11.0, 5: 10.5, 6: 10.5}
FONT_BODY = "Calibri"
FONT_BODY_EAST = "宋体"
FONT_HEAD = "微软雅黑"
FONT_CODE = "Consolas"
TABLE_CELL_MARGIN = {"top": 40, "left": 70, "bottom": 40, "right": 70}

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"

REL_STYLES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"
REL_SETTINGS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings"
REL_FOOTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer"
REL_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
REL_HYPERLINK = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"

_ILLEGAL_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")


def cm_twips(value: float) -> int:
    return int(round(value * TWIPS_PER_CM))


def esc(value) -> str:
    return _xml_escape(_ILLEGAL_XML.sub("", str(value)))


def attr(value) -> str:
    return esc(value).replace('"', "&quot;")


# ---------------------------------------------------------------- 公式降级

LATEX_MAP = {
    r"\times": "×", r"\cdot": "·", r"\div": "÷", r"\pm": "±",
    r"\le": "≤", r"\leq": "≤", r"\ge": "≥", r"\geq": "≥", r"\neq": "≠", r"\ne": "≠",
    r"\approx": "≈", r"\equiv": "≡", r"\sum": "Σ", r"\prod": "Π", r"\infty": "∞",
    r"\left": "", r"\right": "", r"\quad": " ", r"\qquad": " ", r"\,": " ", r"\;": " ", r"\!": "",
    r"\{": "{", r"\}": "}", r"\%": "%", r"\_": "_", r"\&": "&", r"\#": "#",
    r"\alpha": "α", r"\beta": "β", r"\gamma": "γ", r"\delta": "δ", r"\theta": "θ",
    r"\lambda": "λ", r"\mu": "μ", r"\pi": "π", r"\sigma": "σ", r"\omega": "ω",
    r"\Delta": "Δ", r"\Sigma": "Σ", r"\Omega": "Ω",
}


def latex_to_text(src: str) -> str:
    """把 LaTeX 公式降级为可读纯文本（不是 Word 公式对象）。"""
    s = str(src or "")
    s = re.sub(r"\\operatorname\{([^{}]*)\}", r"\1", s)
    s = re.sub(r"\\(?:text|mathrm|mathbf|mathit|textbf|boldsymbol)\{([^{}]*)\}", r"\1", s)
    s = re.sub(r"\\frac\{([^{}]*)\}\{([^{}]*)\}", r"(\1)/(\2)", s)
    s = re.sub(r"\\sqrt\{([^{}]*)\}", r"√(\1)", s)
    for key, value in LATEX_MAP.items():
        s = s.replace(key, value)
    s = re.sub(r"\^\s*\{([^{}]*)\}", lambda m: "^" + m.group(1), s)
    s = re.sub(r"_\s*\{([^{}]*)\}", lambda m: "_" + m.group(1), s)
    s = s.replace("{", "").replace("}", "")
    s = re.sub(r"\\([A-Za-z]+)", r"\1", s)
    s = re.sub(r"[ \t]+", " ", s)
    return s.strip()


# ---------------------------------------------------------------- 模型归一化

class Normalizer:
    """把 OTL 模型节点转成固定的中间块，渲染层不再关心原始字段。"""

    def __init__(self, otl_dir: Path):
        self.otl_dir = otl_dir
        self.img_by_key: dict[str, str] = {}
        self.ordered: dict[int, int] = {}
        self.missing_images = 0
        img_dir = otl_dir / "img"
        if img_dir.is_dir():
            for path in img_dir.iterdir():
                if path.is_file():
                    name = path.name
                    # otl_fetch.py 的命名：{序号:04d}_{sourceKey}.{ext}
                    match = re.match(r"^\d+_(.+)\.[A-Za-z0-9]+$", name)
                    if match:
                        self.img_by_key[match.group(1)] = f"img/{name}"

    def inline(self, content, out=None):
        out = [] if out is None else out
        for el in content or []:
            if not isinstance(el, dict):
                continue
            kind = el.get("type")
            if kind == "text":
                attrs = el.get("attrs") or {}
                run = {"t": "text", "text": str(el.get("content", ""))}
                for key in ("bold", "italic", "underline", "strike", "code", "sup", "sub"):
                    if attrs.get(key):
                        run[{"bold": "b", "italic": "i"}.get(key, key)] = True
                color = attrs.get("color")
                if isinstance(color, dict):
                    fill = str(color.get("fontColor") or "").strip().lstrip("#")
                    background = str(color.get("backgroundColor") or "").strip().lstrip("#")
                    if re.fullmatch(r"[0-9A-Fa-f]{6}", fill):
                        run["color"] = fill.upper()
                    if re.fullmatch(r"[0-9A-Fa-f]{6}", background):
                        run["bg"] = background.upper()
                size = attrs.get("fontSize")
                if isinstance(size, dict):
                    size = size.get("fontSize")
                if size is not None:
                    try:
                        value = float(size)
                        if 5 <= value <= 40:
                            run["size"] = value
                    except (TypeError, ValueError):
                        pass
                link = attrs.get("link")
                if isinstance(link, dict) and link.get("href"):
                    run["href"] = str(link["href"])
                out.append(run)
            elif kind == "emoji":
                out.append({"t": "text", "text": str((el.get("attrs") or {}).get("emoji", ""))})
            elif kind in ("br", "hardBreak"):
                out.append({"t": "br"})
            elif kind == "latex":
                out.append({"t": "text", "text": latex_to_text((el.get("attrs") or {}).get("latexStr", "")), "code": True})
            elif kind in ("picture", "processon"):
                attrs = el.get("attrs") or {}
                rel = self.img_by_key.get(str(attrs.get("sourceKey", "")))
                if rel:
                    out.append({"t": "img", "src": rel,
                                "w": attrs.get("renderWidth") or attrs.get("width") or 300,
                                "h": attrs.get("renderHeight") or attrs.get("height") or 200})
                else:
                    self.missing_images += 1
                    out.append({"t": "text", "text": "[图片]"})
            elif kind == "WPSDocument":
                # 关联文档卡片：输出为指向该文档的链接文字
                attrs = el.get("attrs") or {}
                name = str(attrs.get("wpsDocumentName") or "关联文档")
                link = str(attrs.get("wpsDocumentLink") or "")
                out.append({"t": "text", "text": name, "href": link} if link else {"t": "text", "text": name})
            elif kind == "paragraph":
                self.inline(el.get("content"), out)
            else:
                content = el.get("content")
                if isinstance(content, str):
                    out.append({"t": "text", "text": content})
                elif isinstance(content, list):
                    self.inline(content, out)
        return out

    @staticmethod
    def runs_text(runs) -> str:
        return "".join(r.get("text", "") for r in runs if r.get("t") == "text")

    def parse_blocks(self, nodes) -> list[dict]:
        blocks: list[dict] = []
        for node in nodes or []:
            if isinstance(node, dict):
                self.parse_one(node, blocks)
        return blocks

    def parse_one(self, node: dict, blocks: list[dict]) -> None:
        kind = node.get("type")
        attrs = node.get("attrs") or {}
        if kind in ("paragraph", "heading"):
            runs = self.inline(node.get("content"))
            list_attrs = attrs.get("listAttrs") if isinstance(attrs.get("listAttrs"), dict) else None
            block = {"kind": "heading" if kind == "heading" else "paragraph", "runs": runs,
                     "align": attrs.get("align") if attrs.get("align") in (2, 3) else 1}
            if kind == "heading":
                block["level"] = max(1, min(6, int(attrs.get("level") or 1)))
                if list_attrs and list_attrs.get("referenceSerialNum") is not None:
                    block["numPrefix"] = f"{list_attrs.get('referenceSerialNum')}."
            elif list_attrs:
                level = int(list_attrs.get("level") or 0)
                list_type = list_attrs.get("type")
                block["list"] = {"type": list_type, "level": level}
                if list_type == 2:
                    serial = list_attrs.get("referenceSerialNum")
                    if serial is None:
                        serial = self.ordered.get(level, 0) + 1
                        self.ordered[level] = serial
                    block["list"]["num"] = serial
                for deeper in [k for k in self.ordered if k > level]:
                    del self.ordered[deeper]
            else:
                self.ordered.clear()
            blocks.append(block)
        elif kind == "codeBlock":
            raw = "\n".join(str(el.get("content", "")) for el in (node.get("content") or [])
                            if isinstance(el, dict) and el.get("type") == "text")
            blocks.append({"kind": "code", "text": raw.rstrip("\n"), "lang": attrs.get("lang")})
            self.ordered.clear()
        elif kind == "blockQuote":
            blocks.append({"kind": "quote", "runs": self.inline(node.get("content"))})
            self.ordered.clear()
        elif kind == "hr":
            blocks.append({"kind": "hr"})
            self.ordered.clear()
        elif kind == "table":
            blocks.append(self.parse_table(node))
            self.ordered.clear()
        elif kind in ("picture", "processon", "pictureColumn"):
            runs = self.inline(node.get("content") if kind == "pictureColumn" else [node])
            blocks.append({"kind": "paragraph", "runs": runs, "align": 2, "isImage": True})
            self.ordered.clear()
        elif kind == "column":
            cols = []
            items = [item for item in (node.get("content") or []) if isinstance(item, dict)]
            for item in items:
                width = str((item.get("attrs") or {}).get("width") or "")
                try:
                    pct = float(width.rstrip("%")) if width.endswith("%") else 100.0 / max(1, len(items))
                except ValueError:
                    pct = 100.0 / max(1, len(items))
                cols.append({"pct": pct, "blocks": self.parse_blocks(item.get("content") or [])})
            blocks.append({"kind": "columns", "cols": cols})
            self.ordered.clear()
        elif kind == "latex":
            blocks.append({"kind": "paragraph", "align": 2,
                           "runs": [{"t": "text", "text": latex_to_text(attrs.get("latexStr", "")), "code": True}]})
            self.ordered.clear()
        elif kind == "WPSDocument":
            blocks.append({"kind": "linkdoc", "name": str(attrs.get("wpsDocumentName") or "关联文档"),
                           "url": str(attrs.get("wpsDocumentLink") or "")})
            self.ordered.clear()
        else:
            runs = self.inline(node.get("content")) if isinstance(node.get("content"), list) else []
            text = node.get("content") if isinstance(node.get("content"), str) else ""
            if runs or text:
                blocks.append({"kind": "paragraph", "runs": runs or [{"t": "text", "text": text}], "align": 1})

    def cell_paras(self, cell: dict) -> list[dict]:
        paras: list[dict] = []
        for child in cell.get("content") or []:
            if not isinstance(child, dict):
                continue
            if child.get("type") in ("paragraph", "heading") or isinstance(child.get("content"), list):
                paras.append({"runs": self.inline(child.get("content")),
                              "align": (child.get("attrs") or {}).get("align")})
            elif child.get("type") in ("picture", "processon"):
                paras.append({"runs": self.inline([child]), "align": 2})
            elif child.get("type") == "table":
                # 嵌套表降级为文本行，保持内容不丢
                for row in child.get("content") or []:
                    if not isinstance(row, dict):
                        continue
                    text = "\t".join(self.runs_text(self.inline(cell.get("content")))
                                     for cell in (row.get("content") or []) if isinstance(cell, dict))
                    paras.append({"runs": [{"t": "text", "text": text}], "align": 1})
        if not paras:
            paras.append({"runs": [], "align": None})
        return paras

    def parse_table(self, node: dict) -> dict:
        rows = []
        ncols = 0
        for row in node.get("content") or []:
            if not isinstance(row, dict):
                continue
            cells = []
            width = 0
            for cell in row.get("content") or []:
                if not isinstance(cell, dict):
                    continue
                attrs = cell.get("attrs") or {}
                cspan = max(1, int(attrs.get("colspan") or 1))
                rspan = max(1, int(attrs.get("rowspan") or 1))
                width += cspan
                cells.append({"cspan": cspan, "rspan": rspan, "paras": self.cell_paras(cell)})
            ncols = max(ncols, width)
            rows.append(cells)
        return {"kind": "table", "rows": rows, "ncols": ncols}


def normalize_model(model: dict, otl_dir: Path) -> dict:
    norm = Normalizer(otl_dir)
    title_runs = norm.inline(model.get("title") or [])
    title = norm.runs_text(title_runs).strip()
    blocks = norm.parse_blocks(model.get("mainBody") or [])
    return {"title": title, "blocks": blocks, "missing_images": norm.missing_images}


# ---------------------------------------------------------------- 表格列宽

def is_cjk(ch: str) -> bool:
    code = ord(ch)
    return code >= 0x2E80 or 0x2018 <= code <= 0x201F or code == 0x00B7 or 0xFF00 <= code <= 0xFFEF


def text_width_pt(text: str, font_pt: float) -> float:
    width = 0.0
    for ch in text:
        if is_cjk(ch):
            width += font_pt
        elif ch == " ":
            width += font_pt * 0.30
        elif ch.isascii() and (ch.isalnum()):
            width += font_pt * 0.62
        else:
            width += font_pt * 0.52
    return width


def runs_plain(runs) -> str:
    parts = []
    for run in runs or []:
        kind = run.get("t")
        if kind == "text":
            parts.append(str(run.get("text", "")))
        elif kind == "br":
            parts.append("\n")
    return "".join(parts)


def table_grid(table: dict) -> tuple[list[list[dict]], int, int]:
    """按 colspan/rowspan 铺出占位网格，返回 occ、行数、列数。"""
    rows = table.get("rows") or []
    nrows = len(rows)
    ncols = max(1, int(table.get("ncols") or 1))
    occ: list[list[dict | None]] = [[None] * ncols for _ in range(nrows)]
    for r in range(nrows):
        c = 0
        for cell in rows[r] or []:
            while c < ncols and occ[r][c] is not None:
                c += 1
            if c >= ncols:
                break
            cs = min(int(cell.get("cspan") or 1), ncols - c)
            rs = min(int(cell.get("rspan") or 1), nrows - r)
            for dr in range(rs):
                for dc in range(cs):
                    occ[r + dr][c + dc] = {"dr": dr, "dc": dc, "cs": cs, "rs": rs, "cell": cell, "empty": False}
            c += cs
    for r in range(nrows):
        for c in range(ncols):
            if occ[r][c] is None:
                occ[r][c] = {"dr": 0, "dc": 0, "cs": 1, "rs": 1, "cell": None, "empty": True}
    return occ, nrows, ncols


def _fit_widths(natural: list[float], minimum: list[float], target: float) -> list[float]:
    sum_nat = sum(natural)
    sum_min = sum(minimum)
    if sum_nat <= target:
        extra = target - sum_nat
        return [w + extra * (w / sum_nat) for w in natural]
    if sum_min >= target:
        return [target / len(natural)] * len(natural)
    remaining = target - sum_min
    flexible = sum_nat - sum_min
    return [minimum[i] + remaining * (natural[i] - minimum[i]) / flexible for i in range(len(natural))]


def plan_table(table: dict, avail_cm: float = PORTRAIT_CM, allow_landscape: bool = True) -> dict:
    """计算表格列宽、字号和是否横向。

    列宽单位 cm，总和精确等于版心宽度；横向表用 26.7cm，其余用 avail_cm。
    """
    occ, nrows, ncols = table_grid(table)
    base_fs = 6.5 if ncols >= 18 else 7.0 if ncols >= 15 else 7.5 if ncols >= 12 else 8.0 if ncols >= 10 else 8.5 if ncols >= 8 else 9.0
    cell_pad_cm = 0.2
    natural = [1.2] * ncols
    minimum = [1.0] * ncols

    for r in range(nrows):
        for c in range(ncols):
            entry = occ[r][c]
            if not entry or entry["dc"] != 0 or entry["dr"] != 0 or not entry["cell"]:
                continue
            cs = entry["cs"]
            max_line = 0.0
            max_token = 0.0
            for para in entry["cell"].get("paras") or []:
                plain = runs_plain(para.get("runs") or [])
                for line in plain.split("\n"):
                    max_line = max(max_line, text_width_pt(line, base_fs))
                    for token in re.split(r"[\s\u3000]+", line):
                        # 只按 ASCII 连续串估算不可折行的最小宽度（中文可逐字换行）
                        if len(token) > 4 and re.fullmatch(r"[\x21-\x7e]+", token):
                            max_token = max(max_token, text_width_pt(token, base_fs) * 0.92)
                if any(run.get("t") == "img" for run in (para.get("runs") or [])):
                    max_line = max(max_line, 120.0)
            need_cm = max_line * PT_TO_CM + cell_pad_cm
            if cs == 1:
                natural[c] = max(natural[c], need_cm)
                token_cm = max_token * PT_TO_CM + cell_pad_cm
                minimum[c] = max(minimum[c], min(token_cm, 4.2, max(need_cm, 1.0)))
            else:
                per = need_cm / cs
                for k in range(cs):
                    if c + k < ncols:
                        natural[c + k] = max(natural[c + k], per)

    nat = [min(max(v, 1.1), 6.5) for v in natural]
    low = [min(v, nat[i], 1.0) for i, v in enumerate(minimum)]
    total = sum(nat)

    # 仅真正装不进纵向版心的表改用横向页：列数 >=12，或自然宽度明显超出，或 10 列以上偏宽
    landscape = allow_landscape and (ncols >= 12 or total > PORTRAIT_CM * 1.3
                                     or (ncols >= 10 and total > PORTRAIT_CM * 1.1))
    width_cm = LANDSCAPE_CM if landscape else avail_cm
    font_pt = base_fs
    widths = _fit_widths(nat, low, width_cm)

    guard = 0
    while font_pt > 6.5 and guard < 4:
        # 压缩后平均每列小于 1.15cm 且列数多时，尝试降字号（最小 token 宽度也跟着降）
        if not (sum(nat) > width_cm and width_cm / ncols < 1.15):
            break
        font_pt -= 0.5
        scale = font_pt / base_fs
        nat = [max(0.9, v * 0.55 + 0.45 * v * scale) for v in nat]
        low = [max(0.85, v * 0.9) for v in low]
        widths = _fit_widths(nat, low, width_cm)
        guard += 1

    total_width = sum(widths)
    widths = [w * width_cm / total_width for w in widths]
    return {"occ": occ, "nrows": nrows, "ncols": ncols, "widths": widths,
            "fs": font_pt, "landscape": landscape, "width_cm": width_cm}


# ---------------------------------------------------------------- OOXML 包

class Package:
    """document.xml.rels 里的关系、内嵌图片与超链接。"""

    def __init__(self):
        self.rels: list[dict] = []
        self.media: list[tuple[str, bytes, str]] = []   # (文件名, 字节, 扩展名)
        self._media_by_path: dict[Path, str] = {}
        self._links: dict[str, str] = {}
        self._next = 1

    def _rid(self) -> str:
        rid = f"rId{self._next}"
        self._next += 1
        return rid

    def add_rel(self, rel_type: str, target: str, mode: str | None = None) -> str:
        rid = self._rid()
        self.rels.append({"id": rid, "type": rel_type, "target": target, "mode": mode})
        return rid

    def add_link(self, href: str) -> str:
        if href not in self._links:
            self._links[href] = self.add_rel(REL_HYPERLINK, href, "External")
        return self._links[href]

    def add_image(self, path: Path) -> str | None:
        """登记一张图片，返回关系 rId；不支持的格式返回 None。"""
        if path in self._media_by_path:
            return self._media_by_path[path]
        try:
            blob = path.read_bytes()
        except OSError:
            return None
        ext = image_ext(blob)
        if not ext:
            return None
        name = f"image{len(self.media) + 1}.{ext}"
        self.media.append((name, blob, ext))
        rid = self.add_rel(REL_IMAGE, f"media/{name}")
        self._media_by_path[path] = rid
        return rid


def image_ext(blob: bytes) -> str | None:
    if blob.startswith(b"\x89PNG\r\n\x1a\n"):
        return "png"
    if blob.startswith(b"\xff\xd8\xff"):
        return "jpeg"
    if blob.startswith(b"GIF8"):
        return "gif"
    if blob.startswith(b"BM"):
        return "bmp"
    return None


MEDIA_TYPES = {"png": "image/png", "jpeg": "image/jpeg", "gif": "image/gif", "bmp": "image/bmp"}


def run_xml(text, *, font=None, size=BODY_PT, bold=False, italic=False, underline=False,
            strike=False, color=None, bg=None, sup=False, sub=False) -> str:
    props = []
    if font:
        props.append(f'<w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:eastAsia="{font}" w:cs="{font}"/>')
    if bold:
        props.append("<w:b/><w:bCs/>")
    if italic:
        props.append("<w:i/><w:iCs/>")
    if strike:
        props.append("<w:strike/>")
    if color:
        props.append(f'<w:color w:val="{attr(color)}"/>')
    half = max(2, int(round(float(size) * 2)))
    props.append(f'<w:sz w:val="{half}"/><w:szCs w:val="{half}"/>')
    if underline:
        props.append('<w:u w:val="single"/>')
    if bg:
        props.append(f'<w:shd w:val="clear" w:color="auto" w:fill="{attr(bg)}"/>')
    if sup:
        props.append('<w:vertAlign w:val="superscript"/>')
    elif sub:
        props.append('<w:vertAlign w:val="subscript"/>')
    rpr = f"<w:rPr>{''.join(props)}</w:rPr>" if props else ""
    return f"<w:r>{rpr}{text_body(text)}</w:r>"


def text_body(text) -> str:
    parts = []
    for i, line in enumerate(str(text).split("\n")):
        if i:
            parts.append("<w:br/>")
        for j, segment in enumerate(line.split("\t")):
            if j:
                parts.append("<w:tab/>")
            if segment:
                parts.append(f'<w:t xml:space="preserve">{esc(segment)}</w:t>')
    return "".join(parts) or '<w:t xml:space="preserve"></w:t>'


def empty_para(size: float = BODY_PT) -> str:
    return ('<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
            f'<w:r><w:rPr><w:sz w:val="{max(2, int(round(size * 2)))}"/></w:rPr>'
            '<w:t xml:space="preserve"></w:t></w:r></w:p>')


def align_name(value) -> str:
    return "center" if value == 2 else "right" if value == 3 else "left"


class Renderer:
    def __init__(self, otl_dir: Path):
        self.otl_dir = otl_dir.resolve()
        self.pkg = Package()
        self.styles_rid = self.pkg.add_rel(REL_STYLES, "styles.xml")
        self.settings_rid = self.pkg.add_rel(REL_SETTINGS, "settings.xml")
        self.footer_rid = self.pkg.add_rel(REL_FOOTER, "footer1.xml")
        self.drawing_id = 0
        self.table_count = 0
        self.landscape_tables = 0
        self.embedded_images = 0
        self.image_count = 0

    # ---------- 行内 ----------

    def make_runs(self, runs, *, fs: float = BODY_PT, cell_cm: float | None = None,
                  in_table: bool = False, force_color: str | None = None, heading: bool = False) -> str:
        out: list[str] = []
        for run in runs or []:
            kind = run.get("t")
            if kind == "br":
                out.append(f'<w:r><w:rPr><w:sz w:val="{max(2, int(round(fs * 2)))}"/></w:rPr><w:br/></w:r>')
                continue
            if kind == "img":
                drawing = self._image_run(run, cell_cm=cell_cm, in_table=in_table)
                if drawing:
                    out.append(drawing)
                continue
            size = run.get("size") or fs
            size = max(6.0, min(36.0, float(size)))
            code = bool(run.get("code"))
            color = run.get("color") or force_color or ("1F1F1F" if heading else None)
            underline = bool(run.get("u"))
            href = run.get("href")
            if href:
                color = "0563C1"
                underline = True
            xml = run_xml(
                run.get("text", ""),
                font=FONT_CODE if code else (FONT_HEAD if heading else None),
                size=size,
                bold=heading or bool(run.get("b")),
                italic=bool(run.get("i")),
                underline=underline,
                strike=bool(run.get("s")),
                color=color,
                bg=run.get("bg") or ("F2F2F2" if code else None),
                sup=bool(run.get("sup")),
                sub=bool(run.get("sub")),
            )
            if href:
                rid = self.pkg.add_link(str(href))
                out.append(f'<w:hyperlink r:id="{rid}" w:history="1">{xml}</w:hyperlink>')
            else:
                out.append(xml)
        return "".join(out)

    def _image_run(self, run: dict, *, cell_cm: float | None, in_table: bool) -> str | None:
        self.image_count += 1
        rel = str(run.get("src") or "")
        path = (self.otl_dir / rel).resolve()
        try:
            inside = path.is_relative_to(self.otl_dir)
        except ValueError:
            inside = False
        if not inside or not path.is_file():
            return run_xml("[图片]", size=BODY_PT)
        rid = self.pkg.add_image(path)
        if not rid:
            return run_xml("[图片]", size=BODY_PT)
        avail_cm = max((cell_cm - 0.25), 1.2) if cell_cm is not None else (4.0 if in_table else PORTRAIT_CM)
        max_w_px = avail_cm / 2.54 * 96
        max_h_px = (18.0 if in_table else 21.0) / 2.54 * 96
        try:
            w = float(run.get("w") or 300)
            h = float(run.get("h") or 200)
        except (TypeError, ValueError):
            w, h = 300.0, 200.0
        if w <= 0 or h <= 0:
            w, h = 300.0, 200.0
        scale = min(1.0, max_w_px / w, max_h_px / h)
        w_px = max(8, int(round(w * scale)))
        h_px = max(8, int(round(h * scale)))
        cx, cy = w_px * 9525, h_px * 9525

        self.embedded_images += 1
        self.drawing_id += 1
        did = self.drawing_id
        name = attr(f"图片 {did}")
        return (
            f'<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">'
            f'<wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>'
            f'<wp:docPr id="{did}" name="图片 {did}" descr=""/>'
            '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>'
            f'<a:graphic><a:graphicData uri="{PIC_NS}">'
            f'<pic:pic><pic:nvPicPr><pic:cNvPr id="{did}" name="{name}"/><pic:cNvPicPr/></pic:nvPicPr>'
            f'<pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
            f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>'
            '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
        )

    # ---------- 段落类块 ----------

    @staticmethod
    def _para(runs_xml: str, *, style: str | None = None, align: str | None = None,
              spacing: str = "", ind: str = "", border: str = "", shading: str = "",
              keep_next: bool = False) -> str:
        ppr = []
        if style:
            ppr.append(f'<w:pStyle w:val="{style}"/>')
        if keep_next:
            ppr.append("<w:keepNext/>")
        if border:
            ppr.append(border)
        if shading:
            ppr.append(shading)
        if spacing:
            ppr.append(spacing)
        if ind:
            ppr.append(ind)
        if align:
            ppr.append(f'<w:jc w:val="{align}"/>')
        return f"<w:p><w:pPr>{''.join(ppr)}</w:pPr>{runs_xml}</w:p>"

    def render_heading(self, block: dict) -> str:
        level = max(1, min(6, int(block.get("level") or 1)))
        runs = list(block.get("runs") or [])
        if block.get("numPrefix"):
            runs = [{"t": "text", "text": block["numPrefix"] + " "}, *runs]
        xml = self.make_runs(runs, fs=HEADING_PT[level], heading=True)
        return self._para(xml, style=f"Heading{level}", align=align_name(block.get("align")), keep_next=True)

    def render_paragraph(self, block: dict, fs: float = BODY_PT) -> str:
        runs = block.get("runs") or []
        align = align_name(block.get("align"))
        if block.get("isImage"):
            return self._para(self.make_runs(runs, fs=fs), align=align,
                              spacing='<w:spacing w:before="120" w:after="120"/>')
        meaningful = any((r.get("t") == "text" and str(r.get("text", "")).strip()) or r.get("t") in ("img", "br")
                         for r in runs)
        if not meaningful:
            xml = f'<w:r><w:rPr><w:sz w:val="{max(2, int(round(fs * 2)))}"/></w:rPr><w:t xml:space="preserve"></w:t></w:r>'
            return self._para(xml, align=align,
                              spacing='<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>')
        if block.get("list"):
            level = int(block["list"].get("level") or 0)
            indent = cm_twips(0.75 * (level + 1))
            hanging = cm_twips(0.55)
            if block["list"].get("type") == 2:
                number = block["list"].get("num")
                marker = f"{1 if number is None else number}. "
            else:
                marker = "• "
            prefix = run_xml(marker, size=fs)
            xml = prefix + self.make_runs(runs, fs=fs)
            return self._para(xml, align=align,
                              spacing='<w:spacing w:before="20" w:after="60" w:line="280" w:lineRule="auto"/>',
                              ind=f'<w:ind w:left="{indent}" w:hanging="{hanging}"/>')
        xml = self.make_runs(runs, fs=fs)
        return self._para(xml, align=align,
                          spacing='<w:spacing w:before="40" w:after="100" w:line="290" w:lineRule="auto"/>')

    def render_code(self, block: dict) -> list[str]:
        parts = []
        for line in str(block.get("text") or "").split("\n"):
            xml = run_xml(line if line else " ", font=FONT_CODE, size=8.5, color="333333")
            parts.append(self._para(
                xml,
                spacing='<w:spacing w:before="0" w:after="0" w:line="230" w:lineRule="auto"/>',
                ind=f'<w:ind w:left="{cm_twips(0.25)}" w:right="{cm_twips(0.25)}"/>',
                shading='<w:shd w:val="clear" w:color="auto" w:fill="F5F5F5"/>',
            ))
        return parts

    def render_quote(self, block: dict) -> str:
        xml = self.make_runs(block.get("runs") or [], force_color="4A4A4A")
        border = ('<w:pBdr><w:left w:val="single" w:sz="18" w:space="8" w:color="B8C4CE"/></w:pBdr>')
        return self._para(
            xml, border=border,
            spacing='<w:spacing w:before="80" w:after="120" w:line="290" w:lineRule="auto"/>',
            ind=f'<w:ind w:left="{cm_twips(0.6)}" w:right="{cm_twips(0.4)}"/>',
        )

    def render_hr(self) -> str:
        border = '<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="BFBFBF"/></w:pBdr>'
        return self._para(run_xml("", size=2), border=border,
                          spacing='<w:spacing w:before="80" w:after="80"/>')

    def render_linkdoc(self, block: dict) -> str:
        runs = [run_xml("关联文档：", size=BODY_PT)]
        name = str(block.get("name") or "")
        url = str(block.get("url") or "")
        if url:
            rid = self.pkg.add_link(url)
            runs.append(f'<w:hyperlink r:id="{rid}" w:history="1">'
                        + run_xml(name or url, size=BODY_PT, color="0563C1", underline=True) + "</w:hyperlink>")
        else:
            runs.append(run_xml(name, size=BODY_PT))
        return self._para("".join(runs), spacing='<w:spacing w:before="60" w:after="100"/>')

    # ---------- 表格与分栏 ----------

    def render_table(self, table: dict, plan: dict | None = None) -> list[str]:
        if not (table.get("rows") or []):
            return [empty_para(BODY_PT)]
        plan = plan or plan_table(table)
        occ, nrows, ncols = plan["occ"], plan["nrows"], plan["ncols"]
        widths, fs, width_cm = plan["widths"], plan["fs"], plan["width_cm"]
        widths_dxa = [cm_twips(w) for w in widths]
        target_dxa = cm_twips(width_cm)
        widths_dxa[-1] += target_dxa - sum(widths_dxa)

        self.table_count += 1
        if plan["landscape"]:
            self.landscape_tables += 1

        margin = TABLE_CELL_MARGIN
        tc_mar = (f'<w:tcMar><w:top w:w="{margin["top"]}" w:type="dxa"/><w:left w:w="{margin["left"]}" w:type="dxa"/>'
                  f'<w:bottom w:w="{margin["bottom"]}" w:type="dxa"/><w:right w:w="{margin["right"]}" w:type="dxa"/></w:tcMar>')
        thin = 'w:val="single" w:sz="4" w:space="0" w:color="8C8C8C"'
        borders = ("<w:tblBorders>"
                   f"<w:top {thin}/><w:left {thin}/><w:bottom {thin}/><w:right {thin}/>"
                   f"<w:insideH {thin}/><w:insideV {thin}/></w:tblBorders>")
        tbl_pr = (f'<w:tblPr><w:tblW w:w="{target_dxa}" w:type="dxa"/>{borders}'
                  '<w:tblLayout w:type="fixed"/>'
                  f'<w:tblCellMar><w:top w:w="{margin["top"]}" w:type="dxa"/><w:left w:w="{margin["left"]}" w:type="dxa"/>'
                  f'<w:bottom w:w="{margin["bottom"]}" w:type="dxa"/><w:right w:w="{margin["right"]}" w:type="dxa"/></w:tblCellMar>'
                  '</w:tblPr>')
        grid = "<w:tblGrid>" + "".join(f'<w:gridCol w:w="{w}"/>' for w in widths_dxa) + "</w:tblGrid>"

        row_xml = []
        for r in range(nrows):
            tr_pr = "<w:trPr><w:tblHeader/></w:trPr>" if r == 0 else ""
            cells_xml = []
            c = 0
            while c < ncols:
                entry = occ[r][c]
                if entry is None or entry["dc"] != 0:
                    c += 1
                    continue
                cs = entry["cs"]
                span_dxa = sum(widths_dxa[c:min(c + cs, ncols)])
                span_cm = sum(widths[c:min(c + cs, ncols)])
                if entry["empty"] or not entry["cell"]:
                    tcpr = f'<w:tcW w:w="{span_dxa}" w:type="dxa"/>'
                    if cs > 1:
                        tcpr += f'<w:gridSpan w:val="{cs}"/>'
                    cells_xml.append(f"<w:tc><w:tcPr>{tcpr}{tc_mar}</w:tcPr>{empty_para(fs)}</w:tc>")
                    c += cs
                    continue

                continuation = entry["dr"] > 0
                cell = entry["cell"]
                paras = cell.get("paras") or []
                tcpr_parts = [f'<w:tcW w:w="{span_dxa}" w:type="dxa"/>']
                if cs > 1:
                    tcpr_parts.append(f'<w:gridSpan w:val="{cs}"/>')
                if entry["rs"] > 1:
                    tcpr_parts.append("<w:vMerge/>" if continuation else '<w:vMerge w:val="restart"/>')
                if r == 0 and entry["dr"] == 0:
                    tcpr_parts.append('<w:shd w:val="clear" w:color="auto" w:fill="EDF1F5"/>')
                tcpr_parts.append(tc_mar)
                if cs == 1 and any(p.get("align") == 2 for p in paras):
                    tcpr_parts.append('<w:vAlign w:val="center"/>')

                if continuation:
                    body = empty_para(fs)
                else:
                    rendered = []
                    for para in paras:
                        runs_xml = self.make_runs(para.get("runs") or [], fs=fs, cell_cm=span_cm, in_table=True)
                        rendered.append(self._para(
                            runs_xml, align=align_name(para.get("align")),
                            spacing='<w:spacing w:before="0" w:after="0" w:line="250" w:lineRule="auto"/>',
                        ))
                    body = "".join(rendered) if rendered else empty_para(fs)
                cells_xml.append(f"<w:tc><w:tcPr>{''.join(tcpr_parts)}</w:tcPr>{body}</w:tc>")
                c += cs
            row_xml.append(f"<w:tr>{tr_pr}{''.join(cells_xml)}</w:tr>")

        table_xml = f"<w:tbl>{tbl_pr}{grid}{''.join(row_xml)}</w:tbl>"
        spacer = self._para(run_xml("", size=4), spacing='<w:spacing w:before="0" w:after="60" w:line="240"/>')
        return [table_xml, spacer]

    def render_columns(self, block: dict) -> list[str]:
        cols = block.get("cols") or []
        if not cols:
            return []
        ncols = len(cols)
        total = PORTRAIT_CM
        widths = [total * (col.get("pct") or 100.0 / ncols) / 100.0 for col in cols]
        widths_dxa = [cm_twips(w) for w in widths]
        widths_dxa[-1] += cm_twips(total) - sum(widths_dxa)
        none = 'w:val="none" w:sz="0" w:space="0" w:color="auto"'
        borders = ("<w:tblBorders>"
                   f"<w:top {none}/><w:left {none}/><w:bottom {none}/><w:right {none}/>"
                   f"<w:insideH {none}/><w:insideV {none}/></w:tblBorders>")
        tbl_pr = (f'<w:tblPr><w:tblW w:w="{cm_twips(total)}" w:type="dxa"/>{borders}'
                  '<w:tblLayout w:type="fixed"/>'
                  '<w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:left w:w="60" w:type="dxa"/>'
                  '<w:bottom w:w="40" w:type="dxa"/><w:right w:w="60" w:type="dxa"/></w:tblCellMar></w:tblPr>')
        grid = "<w:tblGrid>" + "".join(f'<w:gridCol w:w="{w}"/>' for w in widths_dxa) + "</w:tblGrid>"
        tc_mar = ('<w:tcMar><w:top w:w="40" w:type="dxa"/><w:left w:w="60" w:type="dxa"/>'
                  '<w:bottom w:w="40" w:type="dxa"/><w:right w:w="60" w:type="dxa"/></w:tcMar>')
        cells = []
        for i, col in enumerate(cols):
            parts = self.blocks_to_xml(col.get("blocks") or [], {"fs": BODY_PT, "width_cm": widths[i], "in_table": True})
            if not parts:
                parts = [empty_para(BODY_PT)]
            cells.append(f'<w:tc><w:tcPr><w:tcW w:w="{widths_dxa[i]}" w:type="dxa"/>{tc_mar}</w:tcPr>{"".join(parts)}</w:tc>')
        table_xml = f"<w:tbl>{tbl_pr}{grid}<w:tr>{''.join(cells)}</w:tr></w:tbl>"
        spacer = self._para(run_xml("", size=4), spacing='<w:spacing w:before="0" w:after="60"/>')
        return [table_xml, spacer]

    # ---------- 块分发 ----------

    def blocks_to_xml(self, blocks: list[dict], ctx: dict) -> list[str]:
        fs = ctx.get("fs", BODY_PT)
        width_cm = ctx.get("width_cm", PORTRAIT_CM)
        in_table = ctx.get("in_table", False)
        out: list[str] = []
        for block in blocks or []:
            kind = block.get("kind")
            if kind == "table":
                plan = plan_table(block, avail_cm=width_cm, allow_landscape=False)
                out.extend(self.render_table(block, plan))
            elif kind == "columns":
                out.extend(self.render_columns(block))
            elif kind == "code":
                out.extend(self.render_code(block))
            elif kind == "quote":
                out.append(self.render_quote(block))
            elif kind == "hr":
                out.append(self.render_hr())
            elif kind == "linkdoc":
                out.append(self.render_linkdoc(block))
            elif kind == "heading":
                out.append(self.render_heading(block))
            else:
                out.append(self.render_paragraph(block, fs))
        return out

    def render_title(self, title: str) -> str:
        xml = run_xml(title, font=FONT_HEAD, size=20, bold=True, color="1A1A1A")
        return self._para(xml, align="center",
                          spacing='<w:spacing w:before="0" w:after="280" w:line="360" w:lineRule="auto"/>')

    def sect_pr(self, landscape: bool, *, section_break: bool) -> str:
        typ = '<w:type w:val="nextPage"/>' if section_break else ""
        if landscape:
            page = '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>'
            margin = ('<w:pgMar w:top="907" w:right="850" w:bottom="907" w:left="850" '
                      'w:header="454" w:footer="454" w:gutter="0"/>')
        else:
            page = '<w:pgSz w:w="11906" w:h="16838"/>'
            margin = ('<w:pgMar w:top="1247" w:right="1134" w:bottom="1134" w:left="1134" '
                      'w:header="567" w:footer="567" w:gutter="0"/>')
        return (f'<w:sectPr><w:footerReference w:type="default" r:id="{self.footer_rid}"/>{typ}'
                f'{page}{margin}<w:cols w:space="425"/><w:docGrid w:linePitch="312"/></w:sectPr>')

    def document_xml(self, doc: dict) -> tuple[str, list[dict]]:
        title = (doc.get("title") or "").strip()
        blocks = doc.get("blocks") or []
        sections: list[tuple[bool, list[str]]] = []
        current_landscape = False
        current_parts: list[str] = []
        if title:
            current_parts.append(self.render_title(title))

        top_ctx = {"fs": BODY_PT, "width_cm": PORTRAIT_CM, "in_table": False}
        for block in blocks:
            if block.get("kind") == "table":
                plan = plan_table(block, avail_cm=PORTRAIT_CM, allow_landscape=True)
                if plan["landscape"] != current_landscape:
                    if current_parts:
                        sections.append((current_landscape, current_parts))
                    current_landscape = plan["landscape"]
                    current_parts = []
                current_parts.extend(self.render_table(block, plan))
            else:
                if current_landscape:
                    if current_parts:
                        sections.append((current_landscape, current_parts))
                    current_landscape = False
                    current_parts = []
                current_parts.extend(self.blocks_to_xml([block], top_ctx))
        if current_parts:
            sections.append((current_landscape, current_parts))
        if not sections:
            sections.append((False, [empty_para(BODY_PT)]))

        body: list[str] = []
        for index, (landscape, parts) in enumerate(sections):
            body.extend(parts)
            if index < len(sections) - 1:
                # 分节符：一小段空段落承载 sectPr，高度压到 1pt
                body.append('<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>'
                            '<w:rPr><w:sz w:val="2"/></w:rPr>'
                            + self.sect_pr(landscape, section_break=True) + '</w:pPr></w:p>')
        final_landscape = sections[-1][0]
        body.append(self.sect_pr(final_landscape, section_break=False))

        xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
               f'<w:document xmlns:w="{W_NS}" xmlns:r="{R_NS}" xmlns:wp="{WP_NS}" xmlns:a="{A_NS}" xmlns:pic="{PIC_NS}">'
               f'<w:body>{"".join(body)}</w:body></w:document>')
        return xml, [{"landscape": landscape, "paragraphs": len(parts)} for landscape, parts in sections]


# ---------------------------------------------------------------- 固定部件

def styles_xml() -> str:
    def heading(level: int) -> str:
        size = int(round(HEADING_PT[level] * 2))
        before = 260 if level <= 2 else 180
        return (
            f'<w:style w:type="paragraph" w:styleId="Heading{level}">'
            f'<w:name w:val="heading {level}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>'
            '<w:uiPriority w:val="9"/><w:qFormat/>'
            f'<w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="{before}" w:after="110" w:line="310" w:lineRule="auto"/>'
            f'<w:outlineLvl w:val="{level - 1}"/></w:pPr>'
            f'<w:rPr><w:rFonts w:ascii="{FONT_BODY}" w:hAnsi="{FONT_BODY}" w:eastAsia="{FONT_HEAD}" w:cs="{FONT_BODY}"/>'
            f'<w:b/><w:bCs/><w:color w:val="1F1F1F"/><w:sz w:val="{size}"/><w:szCs w:val="{size}"/></w:rPr></w:style>'
        )

    headings = "".join(heading(level) for level in range(1, 7))
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<w:styles xmlns:w="{W_NS}">'
        '<w:docDefaults><w:rPrDefault><w:rPr>'
        f'<w:rFonts w:ascii="{FONT_BODY}" w:hAnsi="{FONT_BODY}" w:eastAsia="{FONT_BODY_EAST}" w:cs="{FONT_BODY}"/>'
        '<w:color w:val="1A1A1A"/><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr></w:rPrDefault>'
        '<w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="100" w:line="290" w:lineRule="auto"/></w:pPr></w:pPrDefault>'
        '</w:docDefaults>'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
        f'{headings}'
        '<w:style w:type="paragraph" w:styleId="Footer"><w:name w:val="footer"/><w:basedOn w:val="Normal"/>'
        '<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
        '<w:rPr><w:color w:val="808080"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr></w:style>'
        '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:uiPriority w:val="99"/>'
        '<w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>'
        '</w:styles>'
    )


def settings_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<w:settings xmlns:w="{W_NS}"><w:zoom w:percent="100"/><w:defaultTabStop w:val="420"/>'
        '<w:characterSpacingControl w:val="compressPunctuation"/>'
        '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>'
        '</w:settings>'
    )


def footer_xml() -> str:
    def field(instruction: str) -> str:
        rpr = '<w:rPr><w:color w:val="808080"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr>'
        return (f'<w:r>{rpr}<w:fldChar w:fldCharType="begin"/></w:r>'
                f'<w:r>{rpr}<w:instrText xml:space="preserve"> {instruction} </w:instrText></w:r>'
                f'<w:r>{rpr}<w:fldChar w:fldCharType="separate"/></w:r>'
                f'<w:r>{rpr}<w:t>1</w:t></w:r>'
                f'<w:r>{rpr}<w:fldChar w:fldCharType="end"/></w:r>')

    text = lambda value: run_xml(value, size=8, color="808080")  # noqa: E731
    runs = (text("第 ") + field("PAGE") + text(" 页 / 共 ") + field("NUMPAGES") + text(" 页"))
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<w:ftr xmlns:w="{W_NS}" xmlns:r="{R_NS}">'
            '<w:p><w:pPr><w:pStyle w:val="Footer"/><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr>'
            f'{runs}</w:p></w:ftr>')


def content_types_xml(extensions: set[str]) -> str:
    media = "".join(f'<Default Extension="{ext}" ContentType="{MEDIA_TYPES[ext]}"/>' for ext in sorted(extensions))
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        f'{media}'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
        '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
        '</Types>'
    )


def package_rels_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
        '</Relationships>'
    )


def document_rels_xml(pkg: Package) -> str:
    rels = []
    for rel in pkg.rels:
        mode = f' TargetMode="{rel["mode"]}"' if rel.get("mode") else ""
        rels.append(f'<Relationship Id="{rel["id"]}" Type="{rel["type"]}" Target="{attr(rel["target"])}"{mode}/>')
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + "".join(rels) + "</Relationships>")


def core_xml(title: str) -> str:
    stamp = dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        f'<dc:title>{esc(title or "文档")}</dc:title><dc:creator>WPS Agent Export</dc:creator>'
        '<cp:lastModifiedBy>WPS Agent Export</cp:lastModifiedBy>'
        f'<dcterms:created xsi:type="dcterms:W3CDTF">{stamp}</dcterms:created>'
        f'<dcterms:modified xsi:type="dcterms:W3CDTF">{stamp}</dcterms:modified>'
        '<dc:description>导出自 WPS 智能文档</dc:description></cp:coreProperties>'
    )


def app_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
        'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
        '<Application>WPS Agent Export</Application></Properties>'
    )


# ---------------------------------------------------------------- 入口

def convert_model(otl_dir: Path, out_path: Path, model: dict | None = None) -> dict:
    """把 otl_fetch.py 的输出目录转成 docx，返回统计信息。"""
    otl_dir = otl_dir.resolve()
    if model is None:
        model = json.loads((otl_dir / "otl.model.json").read_text(encoding="utf-8"))
    doc = normalize_model(model, otl_dir)
    renderer = Renderer(otl_dir)
    document, sections = renderer.document_xml(doc)

    pkg = renderer.pkg
    extensions = {ext for _, _, ext in pkg.media}
    parts: list[tuple[str, bytes | str]] = [
        ("[Content_Types].xml", content_types_xml(extensions)),
        ("_rels/.rels", package_rels_xml()),
        ("word/document.xml", document),
        ("word/styles.xml", styles_xml()),
        ("word/settings.xml", settings_xml()),
        ("word/footer1.xml", footer_xml()),
        ("word/_rels/document.xml.rels", document_rels_xml(pkg)),
        ("docProps/core.xml", core_xml(doc.get("title") or "")),
        ("docProps/app.xml", app_xml()),
    ]
    for name, blob, _ in pkg.media:
        parts.append((f"word/media/{name}", blob))

    out_path = out_path.resolve()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, data in parts:
            archive.writestr(name, data.encode("utf-8") if isinstance(data, str) else data)

    return {
        "ok": True,
        "out": str(out_path),
        "bytes": out_path.stat().st_size,
        "blocks": len(doc["blocks"]),
        "tables": renderer.table_count,
        "landscapeTables": renderer.landscape_tables,
        "sections": len(sections),
        "landscapeSections": sum(1 for section in sections if section["landscape"]),
        "images": renderer.embedded_images,
        "missingImages": doc.get("missing_images", 0) + renderer.image_count - renderer.embedded_images,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="把智能文档模型导出为 Word（.docx），超宽表格自动切横向分节")
    parser.add_argument("--input", type=Path, required=True,
                        help="otl_fetch.py 的输出目录（含 otl.model.json 与 img/），或直接指定 otl.model.json")
    parser.add_argument("--out", type=Path, required=True, help="输出 .docx 路径")
    args = parser.parse_args()

    source = args.input.resolve()
    if source.is_file():
        otl_dir = source.parent
        model = json.loads(source.read_text(encoding="utf-8"))
    else:
        otl_dir = source
        model_path = otl_dir / "otl.model.json"
        if not model_path.is_file():
            raise ValueError(f"{otl_dir} 下没有 otl.model.json，请先用 otl_fetch.py 抓取")
        model = json.loads(model_path.read_text(encoding="utf-8"))
    stats = convert_model(otl_dir, args.out, model)
    print(json.dumps(stats, ensure_ascii=False))


if __name__ == "__main__":
    _wps.run(main)
