#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
translate_paper.py -- 科研文献段落级翻译工作台（weekly-skill / sci-translate）

分工：脚本做确定性工作，Agent 做翻译和语义判断。

  脚本（确定性）
    * 读取 case.json / task.md / 材料，判断源语言、目标语言与翻译范围；
    * 分段清点：PDF 走内置版面引擎（多栏阅读顺序、跨栏/跨页续段合并、页眉页脚剔除、
      图题注/表题注/表头、脚注、公式、参考文献），docx/html/md/txt 按段落；
      每段有稳定段号（PDF：p页:b块，表头 T1:h0）和原文定位（页码、bbox、续段各部分）；
    * 术语：抽取候选；维护 glossary.tsv（locked/keep/candidate/ignore、语境、例外、禁用译法）；
      逐段校验术语是否按表执行，改译名时回填已译段落；
    * 保护项：数字+单位、引用编号 [1-3]、作者-年份引用、图/表/式/节编号（含中文标签对应）、
      名称/标识符、公式符号、URL/DOI/邮箱逐段核对；表头单元格数、疑似未译、句数/长度比异常；
    * 漏段、重复、错位（保护项指纹）检测；双语对照（md/html）、对齐 JSON、核验报告、
      result.json（按 output_contract 自动填写可识别字段，记录状态、不确定性与修订记录）。
  Agent（语义）
    * 逐批翻译（put 回写）；否定、情态、数量限定、因果、转折、条件、指代——脚本只提示，
      Agent 回原文逐项确认并用“== 已核对”记录；术语例外是否成立；原文缺损/歧义的处理。

子命令：init · glossary · next · put · check · finalize · show · status · scope · import · parse · demo
运行 `python3 translate_paper.py -h` 或见 README.md / SKILL.md。

依赖：Python >= 3.8；PDF 推荐 PyMuPDF，可退化到 pdfplumber / pdftotext / pypdf；
扫描件 OCR 需 tesseract + Pillow。docx/html/md/txt 只用标准库。
版面引擎与 parse_pdf.py 1.0.1 同源（VERSION/SCHEMA 指引擎版本，TP_VERSION 指本工具版本）。
"""
from __future__ import annotations

import io
import argparse
import bisect
import collections
import datetime as _dt
import difflib
import glob
import hashlib
import heapq
import html as _html
import json
import math
import os
import re
import shutil
import statistics
import subprocess
import sys
import tempfile
import time
import unicodedata
import warnings

warnings.filterwarnings("ignore")

VERSION = "1.0.1"
SCHEMA = "sci-pdf-parse/1.0"
COORDS = ("bbox = [x0, y0, x1, y1] in PDF points (1/72 inch), origin = top-left corner of the "
          "page as displayed; page = 1-based physical page index; page_label = printed label if any")

# ---------------------------------------------------------------------------
# lazy imports
# ---------------------------------------------------------------------------
_FZ = None


def get_fitz():
    """Return the PyMuPDF module (pymupdf or legacy fitz) or None.
    Set PDF_SKILL_NO_PYMUPDF=1 to force the fallback backends (for testing)."""
    global _FZ
    if os.environ.get("PDF_SKILL_NO_PYMUPDF") == "1":
        return None
    if _FZ is None:
        mod = False
        try:
            import pymupdf as mod  # type: ignore
        except Exception:
            try:
                import fitz as mod  # type: ignore
                if not hasattr(mod, "open"):
                    mod = False
            except Exception:
                mod = False
        if mod:
            try:
                mod.TOOLS.set_small_glyph_heights(True)
            except Exception:
                pass
            try:
                mod.TOOLS.mupdf_display_errors(False)
            except Exception:
                pass
        _FZ = mod
    return _FZ or None


def have_module(name):
    try:
        __import__(name)
        return True
    except Exception:
        return False


# ---------------------------------------------------------------------------
# small helpers
# ---------------------------------------------------------------------------
def now_iso():
    return _dt.datetime.now(_dt.timezone.utc).astimezone().isoformat(timespec="seconds")


def sha256_file(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def r1(v):
    return round(float(v), 1)


def rbox(b):
    if not b:
        return None
    return [r1(b[0]), r1(b[1]), r1(b[2]), r1(b[3])]


def ov1(a0, a1, b0, b1):
    return max(0.0, min(a1, b1) - max(a0, b0))


def union(boxes):
    boxes = [b for b in boxes if b]
    if not boxes:
        return None
    return (min(b[0] for b in boxes), min(b[1] for b in boxes),
            max(b[2] for b in boxes), max(b[3] for b in boxes))


def area(b):
    return max(0.0, b[2] - b[0]) * max(0.0, b[3] - b[1])


def inter_area(a, b):
    return ov1(a[0], a[2], b[0], b[2]) * ov1(a[1], a[3], b[1], b[3])


def expand(b, d):
    return (b[0] - d, b[1] - d, b[2] + d, b[3] + d)


def contains(outer, inner, tol=1.0):
    return (inner[0] >= outer[0] - tol and inner[1] >= outer[1] - tol and
            inner[2] <= outer[2] + tol and inner[3] <= outer[3] + tol)


def center_in(outer, inner, tol=0.0):
    cx, cy = (inner[0] + inner[2]) / 2, (inner[1] + inner[3]) / 2
    return outer[0] - tol <= cx <= outer[2] + tol and outer[1] - tol <= cy <= outer[3] + tol


def wmedian(pairs):
    pairs = sorted((v, w) for v, w in pairs if w > 0)
    if not pairs:
        return 0.0
    tot = sum(w for _, w in pairs)
    acc = 0.0
    for v, w in pairs:
        acc += w
        if acc >= tot / 2.0:
            return v
    return pairs[-1][0]


def clip_text(s, n):
    s = s or ""
    return s if len(s) <= n else s[: max(0, n - 1)] + "…"


LIG = {"\ufb00": "ff", "\ufb01": "fi", "\ufb02": "fl", "\ufb03": "ffi", "\ufb04": "ffl",
       "\ufb05": "st", "\ufb06": "st"}
ZERO_WIDTH = dict.fromkeys(map(ord, "\u200b\u200c\u200d\u2060\ufeff"), None)


def clean_text(s):
    if not s:
        return s or ""
    for k, v in LIG.items():
        if k in s:
            s = s.replace(k, v)
    return s.replace("\u00a0", " ").translate(ZERO_WIDTH)


def is_cjk(ch):
    if not ch:
        return False
    o = ord(ch[0])
    return (0x4E00 <= o <= 0x9FFF or 0x3400 <= o <= 0x4DBF or 0x3000 <= o <= 0x303F or
            0xFF00 <= o <= 0xFFEF or 0x3040 <= o <= 0x30FF or 0xAC00 <= o <= 0xD7AF or
            0x20000 <= o <= 0x2A6DF or 0xF900 <= o <= 0xFAFF)


MATH_CHARS = set("=<>+±∓×÷·∑∏∐∫∬∭∮√∞≈≠≡≤≥≪≫∈∉∋⊂⊃⊆⊇∪∩∧∨¬∀∃∄∂∇∆→←↔⇒⇐⇔↦⊕⊗⊙⊥∥∠∝∼≃≅⟨⟩‖^_′″∗⋅∘")


def is_mathish(ch):
    o = ord(ch)
    return (ch in MATH_CHARS or 0x0391 <= o <= 0x03C9 or 0x2200 <= o <= 0x22FF or
            0x27C0 <= o <= 0x27EF or 0x2980 <= o <= 0x2AFF or 0x1D400 <= o <= 0x1D7FF or
            0x2190 <= o <= 0x21FF or 0x03D0 <= o <= 0x03F6)


def bad_char(ch):
    o = ord(ch)
    if ch == "\ufffd" or 0xE000 <= o <= 0xF8FF or 0xF0000 <= o:
        return True
    return unicodedata.category(ch) in ("Cc", "Cs") and ch not in "\t\n\r"


BOLD_KEYS = ("bold", "black", "heavy", "semibold", "demi", "medi", "cmbx", "cmb10", "cmb12",
             "cmb9", "cmb8", "-bd", ",bd", "bdit", "sfbx", "lmroman10-bold")
ITALIC_KEYS = ("italic", "ital", "oblique", "cmti", "cmsl", "slant", "sfti")
MONO_KEYS = ("mono", "courier", "cmtt", "consol", "menlo", "inconsolata", "sftt", "txtt", "lmtt",
             "typewriter", "sourcecode", "source code", "firacode", "fira code")
MATH_KEYS = ("cmmi", "cmsy", "cmex", "cmbsy", "msam", "msbm", "math", "symbol", "mtmi", "mtsy",
             "mtex", "txmi", "txsy", "txex", "pxmi", "pxsy", "eufm", "eusm", "rsfs", "euclid",
             "mtextra", "mt extra", "asana", "xits", "ntxmi", "ntxsy", "rtxmi", "zplm", "esint",
             "wasy", "stixmath", "stixsize", "stixint", "stixvar", "stixnonuni", "cambria math",
             "cambriamath", "lmmath", "mathpi", "mathematicalpi")


def classify_font(fontname, flags=0):
    f = (fontname or "").lower()
    if "+" in f:
        f = f.split("+", 1)[1]
    bold = bool(flags & 16) or any(k in f for k in BOLD_KEYS)
    italic = bool(flags & 2) or any(k in f for k in ITALIC_KEYS)
    mono = bool(flags & 8) or any(k in f for k in MONO_KEYS)
    mathf = any(k in f for k in MATH_KEYS)
    return bold, italic, mono, mathf


# ---------------------------------------------------------------------------
# regexes for structure
# ---------------------------------------------------------------------------
RE_CAPTION = re.compile(
    r"^\s*(?P<kind>(?:Supplementary|Supp\.?|Extended\s+Data|Appendix)\s+(?:Figure|Fig\.?|Table|Tab\.?)"
    r"|Figure|FIGURE|Fig\.|FIG\.|Fig|FIG|Table|TABLE|Tab\.|Algorithm|ALGORITHM|Listing|LISTING"
    r"|Scheme|Chart|Plate|图|表|算法)\s*"
    r"(?P<num>(?:[A-Z]\.?)?\d{1,3}(?:[.\-–]\d{1,3})?[a-z]?|[IVXLC]{1,6}|[A-Z])(?![\w])\s*(?P<rest>.*)$",
    re.S)
CAPTION_KIND = {"figure": "Figure", "fig.": "Figure", "fig": "Figure", "图": "Figure",
                "table": "Table", "tab.": "Table", "表": "Table", "algorithm": "Algorithm",
                "算法": "Algorithm", "listing": "Listing", "scheme": "Scheme", "chart": "Chart",
                "plate": "Plate"}

RE_SEC = re.compile(
    r"^(?P<num>(?:\d{1,2}(?:\.\d{1,2}){0,4})\.?"
    r"|(?:[IVXLC]{1,6})\."
    r"|(?:[A-Z](?:\.\d{1,2}){1,4})\.?"
    r"|(?:[A-Z])\."
    r"|(?:Appendix|APPENDIX|Annex)\s+[A-Z0-9]{1,3}[.:]?"
    r"|第[一二三四五六七八九十百零〇\d]{1,4}[章节部篇]"
    r"|[一二三四五六七八九十]{1,3}[、.．]"
    r"|[（(][一二三四五六七八九十\d]{1,3}[)）])"
    r"\s*(?P<title>\S.*)$")
RE_APPX_LETTER = re.compile(r"^(?P<num>[A-Z])\s+(?P<title>[A-Z][A-Za-z].*)$")
KNOWN_HEADINGS = {
    "abstract", "introduction", "related work", "related works", "background", "preliminaries",
    "method", "methods", "methodology", "approach", "materials and methods", "methods and materials",
    "experiments", "experiment", "experimental setup", "experimental results", "experimental",
    "results", "results and discussion", "discussion", "evaluation", "analysis", "conclusion",
    "conclusions", "conclusion and future work", "conclusions and future work", "limitations",
    "future work", "acknowledgments", "acknowledgements", "acknowledgment", "acknowledgement",
    "references", "bibliography", "literature cited", "references and notes", "appendix",
    "appendices", "supplementary material", "supplementary materials", "supplementary information",
    "broader impact", "broader impacts", "ethics statement", "reproducibility statement",
    "author contributions", "data availability", "code availability", "competing interests",
    "funding", "declarations", "summary", "overview", "notation", "online methods",
    "摘要", "引言", "绪论", "前言", "相关工作", "方法", "实验", "结果", "讨论", "结论", "致谢",
    "参考文献", "附录", "结果与讨论", "材料与方法", "总结", "展望", "结论与展望"}
RE_REFS = re.compile(r"^(?:\d{1,2}\.?\s*|[IVX]{1,4}\.\s*)?(references|bibliography|literature cited|"
                     r"references and notes|works cited|参考文献|参 考 文 献)\s*:?$", re.I)
RE_ABSTRACT = re.compile(r"^\s*(abstract|summary|摘\s*要)\s*[—–\-:.：]?\s*", re.I)
RE_KEYWORDS = re.compile(r"^\s*(keywords?|key\s+words|index\s+terms|ccs\s+concepts|关键词|关键字)\s*[—–\-:.：]?",
                         re.I)
RE_PAGENUM = re.compile(r"^(?:[-–—]\s*)?(?:page\s*)?(?:\d{1,4}|[ivxlcdm]{1,7})(?:\s*(?:/|of)\s*\d{1,4})?"
                        r"(?:\s*[-–—])?$", re.I)
RE_EQNUM = re.compile(r"^\(\s*(?:[A-Z]{1,3}[.\-]?)?\d{1,3}(?:[.\-]\d{1,3})?[a-z]?\s*\)$|^\(\s*[ivx]{1,5}\s*\)$")
RE_BULLET = re.compile(r"^(?:[•◦▪▫●○■□►▸‣⁃–—\-*·]\s+|\(?[a-z]\)\s+|\(?[ivx]{1,4}\)\s+|\(\d{1,2}\)\s+|\d{1,2}\)\s+)")
RE_DOI = re.compile(r"\b(10\.\d{4,9}/[^\s\"<>]+)", re.I)
RE_ARXIV = re.compile(r"arXiv[:\s]*(\d{4}\.\d{4,5}(?:v\d+)?)", re.I)
RE_YEAR = re.compile(r"\b(19[5-9]\d|20[0-4]\d)[a-z]?\b")
RE_REF_NUM = re.compile(r"^\s*(\[\d{1,4}\]|\d{1,3}\.(?=\s)|\(\d{1,3}\))\s*")
RE_INSTITUTION = re.compile(
    r"(universit|institut|college|school|department|dept\.|faculty|laborator|\blab\b|academy|"
    r"cent(er|re)|hospital|corporation|\binc\.|ltd|gmbh|research|@|大学|学院|研究所|研究院|实验室|医院|公司|中心)",
    re.I)
TERMINAL_CHARS = ".!?。！？:："
COMPOUND_PREFIX = {"high", "low", "mid", "multi", "self", "well", "cross", "long", "short", "large", "small", "fine",
                   "coarse", "end", "real", "two", "three", "one", "single", "double", "zero", "few", "semi", "top",
                   "bottom", "left", "right", "state", "data", "task", "time", "open", "closed", "first", "second",
                   "third", "full", "half", "non", "post", "pre", "fast", "slow", "hand", "hard", "soft", "deep",
                   "wide", "max", "min", "word", "sentence", "token", "image", "pixel", "patch", "layer", "model",
                   "class", "label", "domain", "graph", "node", "edge", "user", "item"}


def ends_sentence(text):
    t = (text or "").rstrip()
    t = re.sub(r"[\"'”’)\]]+$", "", t)
    t = re.sub(r"\[\d+(?:[,–\-]\s*\d+)*\]$", "", t).rstrip()
    return bool(t) and t[-1] in TERMINAL_CHARS


def starts_lower(text):
    t = (text or "").lstrip()
    return bool(t) and (t[0].islower() or t[0] in ",;)]")


# ---------------------------------------------------------------------------
# core containers
# ---------------------------------------------------------------------------
class Word:
    __slots__ = ("text", "x0", "y0", "x1", "y1", "size", "font", "bold", "italic", "mono",
                 "mathf", "base", "lid", "segs", "conf", "rot")

    def __init__(self, text, x0, y0, x1, y1, size, font="", bold=False, italic=False, mono=False,
                 mathf=False, base=None, lid=None, segs=None, conf=None, rot=0):
        self.text = text
        self.x0, self.y0, self.x1, self.y1 = float(x0), float(y0), float(x1), float(y1)
        self.size = max(1.0, float(size or (y1 - y0) or 1.0))
        self.font = font or ""
        self.bold, self.italic, self.mono, self.mathf = bold, italic, mono, mathf
        self.base = float(base) if base is not None else self.y1 - 0.22 * (self.y1 - self.y0)
        self.lid = lid
        self.segs = segs
        self.conf = conf
        self.rot = rot

    def bbox(self):
        return (self.x0, self.y0, self.x1, self.y1)

    def marked(self):
        if not self.segs:
            return self.text
        out = []
        for t, s in self.segs:
            out.append(t if not s else ("^{%s}" % t if s == "^" else "_{%s}" % t))
        return "".join(out)

    def script_only(self):
        return bool(self.segs) and all(s for _, s in self.segs)


def join_words(ws, marked=False):
    out = []
    prev = None
    for w in ws:
        t = w.marked() if marked else w.text
        if prev is not None:
            a, b = prev.text[-1:], w.text[:1]
            if not (is_cjk(a) and is_cjk(b)):
                out.append(" ")
        out.append(t)
        prev = w
    return "".join(out)


class Line:
    __slots__ = ("words", "x0", "y0", "x1", "y1", "size", "base", "text", "bold", "italic", "mono",
                 "mathr", "kind", "used", "meta")

    def __init__(self, words):
        self.words = sorted(words, key=lambda w: w.x0)
        self.kind = None
        self.used = False
        self.meta = {}
        self.recompute()

    def recompute(self):
        ws = self.words
        self.x0 = min(w.x0 for w in ws)
        self.y0 = min(w.y0 for w in ws)
        self.x1 = max(w.x1 for w in ws)
        self.y1 = max(w.y1 for w in ws)
        main = [w for w in ws if not w.script_only()] or ws
        self.size = wmedian([(w.size, len(w.text)) for w in main]) or main[0].size
        self.base = wmedian([(w.base, len(w.text)) for w in main]) or main[0].base
        self.text = join_words(ws)
        n = float(sum(len(w.text) for w in ws)) or 1.0
        self.bold = sum(len(w.text) for w in ws if w.bold) / n
        self.italic = sum(len(w.text) for w in ws if w.italic) / n
        self.mono = sum(len(w.text) for w in ws if w.mono) / n
        self.mathr = sum(len(w.text) for w in ws if w.mathf) / n

    def bbox(self):
        return (self.x0, self.y0, self.x1, self.y1)

    @property
    def w(self):
        return self.x1 - self.x0

    def marked(self):
        return join_words(self.words, marked=True)

    def conf(self):
        cs = [w.conf for w in self.words if w.conf is not None]
        return (sum(cs) / len(cs)) if cs else None


class Unit:
    """A layout unit on a page: text block, table, figure, equation, caption."""
    __slots__ = ("lines", "x0", "y0", "x1", "y1", "type", "meta", "paras")

    def __init__(self, lines=None, typ="text", box=None, meta=None):
        self.lines = list(lines or [])
        self.type = typ
        self.meta = dict(meta or {})
        self.paras = None
        if box is not None:
            self.x0, self.y0, self.x1, self.y1 = box
        else:
            self.refresh()

    def refresh(self):
        if self.lines:
            b = union([l.bbox() for l in self.lines])
            self.x0, self.y0, self.x1, self.y1 = b

    def bbox(self):
        return (self.x0, self.y0, self.x1, self.y1)

    @property
    def size(self):
        if not self.lines:
            return 0.0
        return wmedian([(l.size, len(l.text)) for l in self.lines])


class PageData:
    def __init__(self, pno, width, height):
        self.pno = pno
        self.width = float(width)
        self.height = float(height)
        self.words = []
        self.rot_words = []
        self.images = []
        self.hrules = []
        self.vrules = []
        self.gboxes = []
        self.label = ""
        self.rotation = 0
        self.source = "text_layer"
        self.ocr = None
        self.garbled = 0.0
        self.nchars = 0
        self.warnings = []
        self.xf = None
        self.lines = []
        self.units = []
        self.frames = []
        self.tables = []
        self.figures = []
        self.furniture = []
        self.bbox_ok = True
        self.printed = None
        self.columns = 1


# ---------------------------------------------------------------------------
# backend: PyMuPDF
# ---------------------------------------------------------------------------
def mupdf_words(page, pd, fz):
    flags = getattr(fz, "TEXT_PRESERVE_WHITESPACE", 2) | getattr(fz, "TEXT_MEDIABOX_CLIP", 64)
    try:
        rd = page.get_text("rawdict", flags=flags)
    except Exception:
        rd = page.get_text("rawdict")
    lid = 0
    nchars = nbad = 0
    for b in rd.get("blocks", []):
        if b.get("type", 0) != 0:
            continue
        for l in b.get("lines", []):
            lid += 1
            d = l.get("dir", (1.0, 0.0))
            dx, dy = float(d[0]), float(d[1])
            horiz = dx > 0.98 and abs(dy) < 0.05
            rot = 0 if horiz else int(round(math.degrees(math.atan2(-dy, dx)) % 360))
            spans = [s for s in l.get("spans", []) if s.get("chars")]
            if not spans:
                continue
            cnt = collections.Counter()
            for s in spans:
                k = sum(1 for ch in s["chars"] if not ch["c"].isspace())
                if k:
                    cnt[round(float(s["size"]), 1)] += k
            if not cnt:
                continue
            main_size = max(cnt.items(), key=lambda kv: (kv[1], kv[0]))[0]
            bases = [ch["origin"][1] for s in spans if s["size"] >= 0.9 * main_size
                     for ch in s["chars"] if not ch["c"].isspace()]
            main_base = statistics.median(bases) if bases else spans[0]["chars"][0]["origin"][1]
            cur = None

            def flush():
                nonlocal cur
                if cur is None:
                    return
                text = "".join(cur["t"])
                if text:
                    segs = []
                    for t, sc in cur["segs"]:
                        if segs and segs[-1][1] == sc:
                            segs[-1][0] += t
                        else:
                            segs.append([t, sc])
                    has_script = any(sc for _, sc in segs)
                    n = len(text)
                    size = cur["sizes"].most_common(1)[0][0]
                    font = cur["fonts"].most_common(1)[0][0]
                    allscript = has_script and all(sc for _, sc in segs)
                    base = statistics.median(cur["bases"]) if (allscript or not horiz) else main_base
                    w = Word(text, cur["x0"], cur["y0"], cur["x1"], cur["y1"], size, font,
                             bold=cur["bold"] * 2 > n, italic=cur["italic"] * 2 > n,
                             mono=cur["mono"] * 2 > n, mathf=cur["math"] * 2 > n, base=base,
                             lid=lid, segs=[tuple(s) for s in segs] if has_script else None, rot=rot)
                    (pd.words if rot == 0 else pd.rot_words).append(w)
                cur = None

            for s in spans:
                size = float(s["size"])
                font = s.get("font", "")
                fl = int(s.get("flags", 0))
                script = ""
                if horiz:
                    oy = s["chars"][0]["origin"][1]
                    if size <= 0.86 * main_size:
                        if (fl & 1) or oy < main_base - 0.15 * main_size:
                            script = "^"
                        elif oy > main_base + 0.08 * main_size:
                            script = "_"
                    elif (fl & 1) and size < 0.97 * main_size:
                        script = "^"
                bold, italic, mono, mathf = classify_font(font, fl)
                for ch in s["chars"]:
                    c = ch["c"]
                    x0, y0, x1, y1 = ch["bbox"]
                    if c.isspace() or c in "\u200b\ufeff\u00ad" and c != "\u00ad":
                        flush()
                        continue
                    nchars += 1
                    if bad_char(c):
                        nbad += 1
                    c = LIG.get(c, c)
                    if cur is not None and horiz:
                        gap = x0 - cur["x1"]
                        if gap > 0.42 * max(size, cur["lastsize"]) or gap < -1.5 * size:
                            flush()
                    if cur is None:
                        cur = {"t": [], "x0": x0, "y0": y0, "x1": x1, "y1": y1,
                               "sizes": collections.Counter(), "fonts": collections.Counter(),
                               "segs": [], "bold": 0, "italic": 0, "mono": 0, "math": 0,
                               "bases": [], "lastsize": size}
                    cur["t"].append(c)
                    cur["segs"].append((c, script))
                    cur["x0"] = min(cur["x0"], x0)
                    cur["y0"] = min(cur["y0"], y0)
                    cur["x1"] = max(cur["x1"], x1)
                    cur["y1"] = max(cur["y1"], y1)
                    k = len(c)
                    cur["sizes"][round(size, 1)] += k
                    cur["fonts"][font] += k
                    cur["bold"] += k * bold
                    cur["italic"] += k * italic
                    cur["mono"] += k * mono
                    cur["math"] += k * mathf
                    cur["bases"].append(ch["origin"][1])
                    cur["lastsize"] = size
            flush()
    pd.nchars = nchars
    pd.garbled = (nbad / nchars) if nchars else 0.0


def mupdf_graphics(page, pd):
    W, H = pd.width, pd.height
    try:
        for info in page.get_image_info():
            bb = info.get("bbox")
            if bb and (bb[2] - bb[0]) > 3 and (bb[3] - bb[1]) > 3:
                b = (max(0, bb[0]), max(0, bb[1]), min(W, bb[2]), min(H, bb[3]))
                if area(b) > 0:
                    pd.images.append(b)
    except Exception:
        pass
    try:
        paths = page.get_cdrawings() if hasattr(page, "get_cdrawings") else page.get_drawings()
    except Exception:
        try:
            paths = page.get_drawings()
        except Exception:
            paths = []
    if len(paths) > 40000:
        pd.warnings.append({"code": "many_vector_paths", "message": "页面矢量路径过多（%d），仅分析前 40000 条" % len(paths)})
        paths = paths[:40000]
    for p in paths:
        r = p.get("rect")
        if r is None:
            continue
        try:
            x0, y0, x1, y1 = float(r[0]), float(r[1]), float(r[2]), float(r[3])
        except Exception:
            continue
        w, h = x1 - x0, y1 - y0
        if w * h > 0.85 * W * H:
            continue
        typ = p.get("type") or ""
        fill = p.get("fill")
        if typ == "f" and fill is not None:
            try:
                if all(float(c) > 0.97 for c in list(fill)[:3]):
                    continue
            except Exception:
                pass
        if x1 < 0 or y1 < 0 or x0 > W or y0 > H:
            continue
        x0, y0, x1, y1 = max(0.0, x0), max(0.0, y0), min(W, x1), min(H, y1)
        w, h = x1 - x0, y1 - y0
        if h <= 2.0 and w >= 6:
            pd.hrules.append((x0, (y0 + y1) / 2, x1))
            continue
        if w <= 2.0 and h >= 6:
            pd.vrules.append(((x0 + x1) / 2, y0, y1))
            continue
        items = p.get("items") or []
        if items and len(items) <= 600 and all(it and it[0] in ("l", "re") for it in items):
            rest = False
            for it in items:
                try:
                    if it[0] == "l":
                        a, b = it[1], it[2]
                        ax, ay, bx, by = float(a[0]), float(a[1]), float(b[0]), float(b[1])
                        if abs(ay - by) <= 1.0 and abs(ax - bx) >= 6:
                            pd.hrules.append((min(ax, bx), (ay + by) / 2, max(ax, bx)))
                        elif abs(ax - bx) <= 1.0 and abs(ay - by) >= 6:
                            pd.vrules.append(((ax + bx) / 2, min(ay, by), max(ay, by)))
                        else:
                            rest = True
                    else:
                        rr = it[1]
                        rx0, ry0, rx1, ry1 = float(rr[0]), float(rr[1]), float(rr[2]), float(rr[3])
                        rw, rh = rx1 - rx0, ry1 - ry0
                        if rh <= 2.0 and rw >= 6:
                            pd.hrules.append((rx0, (ry0 + ry1) / 2, rx1))
                        elif rw <= 2.0 and rh >= 6:
                            pd.vrules.append(((rx0 + rx1) / 2, ry0, ry1))
                        elif typ == "s":   # stroked rectangle outline = four rules
                            pd.hrules.append((rx0, ry0, rx1))
                            pd.hrules.append((rx0, ry1, rx1))
                            pd.vrules.append((rx0, ry0, ry1))
                            pd.vrules.append((rx1, ry0, ry1))
                        else:
                            rest = True
                except Exception:
                    rest = True
            if not rest:
                continue
        pd.gboxes.append((max(0, x0), max(0, y0), min(W, x1), min(H, y1)))


# ---------------------------------------------------------------------------
# backend: pdfplumber
# ---------------------------------------------------------------------------
def plumber_words(ppage, pd):
    try:
        words = ppage.extract_words(x_tolerance=1.5, y_tolerance=2.5, keep_blank_chars=False,
                                    use_text_flow=False, extra_attrs=["fontname", "size"])
    except TypeError:
        words = ppage.extract_words()
    nchars = nbad = 0
    lid = 0
    for w in words:
        t = clean_text(w.get("text", ""))
        if not t.strip():
            continue
        bad = len(re.findall(r"\(cid:\d+\)", t))
        nchars += len(t)
        nbad += bad * 6 + sum(1 for c in t if bad_char(c))
        fn = w.get("fontname", "")
        size = float(w.get("size") or (w["bottom"] - w["top"]))
        bold, italic, mono, mathf = classify_font(fn, 0)
        lid += 1
        word = Word(t, w["x0"], w["top"], w["x1"], w["bottom"], size, fn, bold, italic, mono, mathf,
                    base=w["bottom"] - 0.2 * (w["bottom"] - w["top"]), lid=None,
                    rot=0 if w.get("upright", True) else 90)
        (pd.words if word.rot == 0 else pd.rot_words).append(word)
    pd.nchars = nchars
    pd.garbled = nbad / nchars if nchars else 0.0
    W, H = pd.width, pd.height
    for im in getattr(ppage, "images", []) or []:
        try:
            pd.images.append((max(0, im["x0"]), max(0, im["top"]), min(W, im["x1"]), min(H, im["bottom"])))
        except Exception:
            pass
    for ln in getattr(ppage, "lines", []) or []:
        try:
            x0, x1, t, b = ln["x0"], ln["x1"], ln["top"], ln["bottom"]
            if b - t <= 2 and x1 - x0 >= 6:
                pd.hrules.append((x0, (t + b) / 2, x1))
            elif x1 - x0 <= 2 and b - t >= 6:
                pd.vrules.append(((x0 + x1) / 2, t, b))
        except Exception:
            pass
    for rc in (getattr(ppage, "rects", []) or []) + (getattr(ppage, "curves", []) or []):
        try:
            x0, x1, t, b = rc["x0"], rc["x1"], rc["top"], rc["bottom"]
            if b - t <= 2 and x1 - x0 >= 6:
                pd.hrules.append((x0, (t + b) / 2, x1))
            elif x1 - x0 <= 2 and b - t >= 6:
                pd.vrules.append(((x0 + x1) / 2, t, b))
            elif (x1 - x0) * (b - t) < 0.85 * W * H:
                pd.gboxes.append((x0, t, x1, b))
        except Exception:
            pass


# ---------------------------------------------------------------------------
# backend: poppler pdftotext -bbox-layout
# ---------------------------------------------------------------------------
RE_BBOX_PAGE = re.compile(r'<page width="([\d.]+)" height="([\d.]+)">(.*?)</page>', re.S)
RE_BBOX_LINE = re.compile(r"<line[^>]*>(.*?)</line>", re.S)
RE_BBOX_WORD = re.compile(r'<word xMin="([\d.\-]+)" yMin="([\d.\-]+)" xMax="([\d.\-]+)" yMax="([\d.\-]+)">(.*?)</word>', re.S)


def pdftotext_pages(path, password=None):
    cmd = ["pdftotext", "-bbox-layout", "-enc", "UTF-8"]
    if password:
        cmd += ["-upw", password]
    cmd += [path, "-"]
    try:
        out = subprocess.run(cmd, capture_output=True, encoding="utf-8", errors="replace", timeout=180).stdout
    except subprocess.TimeoutExpired:
        raise RuntimeError("pdftotext timed out") from None
    pages = []
    for i, m in enumerate(RE_BBOX_PAGE.finditer(out)):
        pd = PageData(i + 1, float(m.group(1)), float(m.group(2)))
        lid = 0
        nchars = 0
        for lm in RE_BBOX_LINE.finditer(m.group(3)):
            lid += 1
            for wm in RE_BBOX_WORD.finditer(lm.group(1)):
                x0, y0, x1, y1 = map(float, wm.group(1, 2, 3, 4))
                t = clean_text(_html.unescape(wm.group(5)))
                if not t.strip():
                    continue
                nchars += len(t)
                if (y1 - y0) > 2.2 * (x1 - x0) and (len(t) >= 2 or x1 < 0.08 * pd.width):  # vertical text (arXiv stamp)
                    pd.rot_words.append(Word(t, x0, y0, x1, y1, (x1 - x0) * 0.82, lid=lid, rot=90))
                    continue
                pd.words.append(Word(t, x0, y0, x1, y1, (y1 - y0) * 0.82, base=y1 - 0.2 * (y1 - y0), lid=lid))
        pd.nchars = nchars
        pages.append(pd)
    return pages


# ---------------------------------------------------------------------------
# OCR (tesseract)
# ---------------------------------------------------------------------------
def tesseract_info():
    exe = shutil.which("tesseract")
    if not exe:
        return None
    info = {"exe": exe, "version": "", "langs": []}
    try:
        v = subprocess.run([exe, "--version"], capture_output=True, text=True, timeout=20)
        info["version"] = (v.stdout or v.stderr).splitlines()[0].strip()
        ls = subprocess.run([exe, "--list-langs"], capture_output=True, text=True, timeout=20)
        info["langs"] = [x.strip() for x in (ls.stdout or "").splitlines()[1:] if x.strip()]
    except Exception:
        pass
    return info


def estimate_skew(gray):
    """Projection-profile skew estimate in degrees (PIL rotate convention, CCW positive)."""
    import numpy as np
    from PIL import Image
    w, h = gray.size
    sc = 900.0 / max(w, h)
    small = gray.resize((max(1, int(w * sc)), max(1, int(h * sc))))
    arr = np.asarray(small, dtype=np.uint8)
    thr = arr.mean() - 0.35 * arr.std()
    binimg = Image.fromarray(((arr < thr) * 255).astype(np.uint8))

    def score(a):
        r = np.asarray(binimg.rotate(a, resample=Image.NEAREST, expand=False, fillcolor=0), dtype=np.float32)
        s = r.sum(axis=1)
        return float(((s[1:] - s[:-1]) ** 2).sum())

    best = max(((score(a), a) for a in [x * 0.5 for x in range(-8, 9)]))[1]
    best = max(((score(best + d), best + d) for d in [x * 0.1 for x in range(-5, 6)]))[1]
    return round(best, 2)


def preprocess_for_ocr(img):
    from PIL import Image, ImageOps
    steps = []
    g = img.convert("L")
    steps.append("grayscale")
    g = ImageOps.autocontrast(g, cutoff=1)
    steps.append("autocontrast")
    angle = 0.0
    try:
        angle = estimate_skew(g)
        if abs(angle) >= 0.15:
            g = g.rotate(angle, resample=Image.BICUBIC, expand=False, fillcolor=255)
            steps.append("deskew(%+.2f°)" % angle)
        else:
            angle = 0.0
    except Exception:
        angle = 0.0
    return g, steps, angle


def run_tesseract(img, lang, dpi, tmpdir, psm=3, timeout=180):
    fd, path = tempfile.mkstemp(suffix=".png", dir=tmpdir)
    os.close(fd)
    try:
        img.save(path, dpi=(dpi, dpi))
        cmd = ["tesseract", path, "stdout", "-l", lang, "--psm", str(psm), "--dpi", str(dpi), "tsv"]
        env = dict(os.environ)
        env.setdefault("OMP_THREAD_LIMIT", "1")
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout, env=env)
        rows = []
        lines_box = {}
        for ln in res.stdout.splitlines()[1:]:
            parts = ln.split("\t")
            if len(parts) < 12:
                continue
            try:
                level = int(parts[0])
                key = (int(parts[2]), int(parts[3]), int(parts[4]))
                left, top, wd, ht = int(parts[6]), int(parts[7]), int(parts[8]), int(parts[9])
                conf = float(parts[10])
            except ValueError:
                continue
            text = parts[11] if len(parts) > 11 else ""
            if level == 4:
                lines_box[key] = (left, top, left + wd, top + ht)
            elif level == 5 and text.strip():
                rows.append((key, left, top, left + wd, top + ht, conf, text))
        return rows, lines_box, (res.stderr or "")[-300:]
    finally:
        try:
            os.remove(path)
        except Exception:
            pass


def deskew_inverse(angle, W, H):
    """Map a bbox from the deskewed analysis frame back to original page coordinates."""
    ca, sa = math.cos(math.radians(angle)), math.sin(math.radians(angle))
    cx, cy = W / 2.0, H / 2.0

    def inv(b):
        pts = []
        for x, y in ((b[0], b[1]), (b[2], b[1]), (b[0], b[3]), (b[2], b[3])):
            dx, dy = x - cx, y - cy
            pts.append((cx + ca * dx - sa * dy, cy + sa * dx + ca * dy))
        return (min(p[0] for p in pts), min(p[1] for p in pts), max(p[0] for p in pts), max(p[1] for p in pts))
    return inv


def ocr_words_from_rows(rows, lines_box, dpi, angle, img_size, pd):
    """Tesseract TSV rows -> Words in PDF points, in the (deskewed) image frame."""
    s = 72.0 / dpi
    hs = sorted(max(1, b[3] - b[1]) for b in lines_box.values()) or [12]
    med_h = hs[len(hs) // 2]
    # line heights depend on which glyphs occur (ascenders/descenders): use the paragraph median instead
    par_h = collections.defaultdict(list)
    for key, b in lines_box.items():
        par_h[key[:2]].append(max(1, b[3] - b[1]))
    par_med = {k: sorted(v)[len(v) // 2] for k, v in par_h.items()}
    words = []
    margin = collections.defaultdict(list)
    lid_map = {}
    for key, l, t, r, b, conf, text in rows:
        lb = lines_box.get(key, (l, t, r, b))
        lh = max(1, lb[3] - lb[1])
        lw = max(1, lb[2] - lb[0])
        if lh > 3.0 * med_h and lh > 2.5 * lw:
            margin[key].append((l * s, t * s, r * s, b * s, text))
            continue
        ph = max(lh, par_med.get(key[:2], lh)) if lh < 1.6 * par_med.get(key[:2], lh) else lh
        size = (ph * s) / 1.18
        lid = lid_map.setdefault(key, len(lid_map) + 1)
        y1 = lb[3] * s
        words.append(Word(clean_text(text), l * s, y1 - ph * s, r * s, y1, size, "OCR",
                          base=y1 - 0.2 * size, lid=lid, conf=round(conf, 1)))
    for key, ws in margin.items():
        pd.furniture.append({"kind": "margin", "text": " ".join(w[4] for w in ws),
                             "bbox": rbox(union([w[:4] for w in ws]))})
    if angle:
        pd.xf = {"rot": "deskew(%+.2f)" % angle, "inv": deskew_inverse(angle, pd.width, pd.height), "deskew": angle}
    return words


# ---------------------------------------------------------------------------
# geometry: lines
# ---------------------------------------------------------------------------
def build_lines(words, use_lid=True):
    """Group words into visual lines (split at column gutters / table gaps)."""
    if not words:
        return []
    ws = sorted(words, key=lambda w: (w.base, w.x0))
    bands = []
    for w in ws:
        if bands:
            b = bands[-1]
            tol = 0.32 * min(w.size, b["size"])
            if abs(w.base - b["base"]) <= tol:
                b["words"].append(w)
                b["base"] += (w.base - b["base"]) / len(b["words"])
                if not w.script_only():
                    b["size"] = max(b["size"], w.size) if len(b["words"]) < 3 else b["size"]
                continue
        bands.append({"base": w.base, "size": w.size, "words": [w]})
    # attach small raised/lowered word groups (super/subscripts that MuPDF put on their own line)
    # to the horizontally adjacent word of a neighbouring band
    for i, b in enumerate(bands):
        if not b["words"]:
            continue
        nbs = [j for j in (i - 1, i + 1, i - 2, i + 2) if 0 <= j < len(bands) and bands[j]["words"]]
        if not nbs:
            continue
        ref = max((x.size for j in nbs for x in bands[j]["words"]), default=0)
        ws_sorted = sorted(b["words"], key=lambda w: w.x0)
        groups = []
        for w in ws_sorted:
            if groups and w.x0 - groups[-1][-1].x1 <= 0.6 * max(w.size, groups[-1][-1].size):
                groups[-1].append(w)
            else:
                groups.append([w])
        for g in groups:
            gsize = max(w.size for w in g)
            if gsize > 0.88 * ref or len(g) > 6:
                continue
            gx0, gx1 = g[0].x0, max(w.x1 for w in g)
            gy0, gy1 = min(w.y0 for w in g), max(w.y1 for w in g)
            gbase = statistics.median(w.base for w in g)
            best = None
            for j in nbs:
                nb = bands[j]
                if abs(nb["base"] - gbase) > 1.05 * nb["size"]:
                    continue
                for x in nb["words"]:
                    if x.size < gsize * 1.1:
                        continue
                    gap = max(x.x0 - gx1, gx0 - x.x1)
                    vo = ov1(x.y0, x.y1, gy0 - 1, gy1 + 1)
                    if -1.0 <= gap <= 0.5 * nb["size"] and vo > 0:
                        key = (round(gap, 1), -vo)
                        if best is None or key < best[0]:
                            best = (key, j)
            if best is None:
                continue
            j = best[1]
            for w in g:
                b["words"].remove(w)
                if not w.segs:
                    w.segs = [(w.text, "^" if w.base < bands[j]["base"] else "_")]
                bands[j]["words"].append(w)
    bands = [b for b in bands if b["words"]]
    bands.sort(key=lambda b: b["base"])
    band_y = [b["base"] for b in bands]

    def side_covered(i, g0, g1, direction, sz):
        """True if neighbouring lines on this side leave no free vertical channel inside the gap."""
        j = i + direction
        hits = 0
        ivs = []
        while 0 <= j < len(bands) and abs(band_y[j] - band_y[i]) <= 3.2 * sz and hits < 3:
            hits += 1
            for x in bands[j]["words"]:
                if x.x1 > g0 and x.x0 < g1:
                    ivs.append((max(g0, x.x0), min(g1, x.x1)))
            j += direction
        if not ivs:
            return False
        ivs.sort()
        best, cur = 0.0, g0
        for a, b in ivs:
            if a > cur:
                best = max(best, a - cur)
            cur = max(cur, b)
        best = max(best, g1 - cur)
        return best < max(0.45 * sz, 3.0)

    lines = []
    for i, b in enumerate(bands):
        bw = sorted(b["words"], key=lambda w: w.x0)
        frag = [bw[0]]
        fx1 = bw[0].x1
        for w in bw[1:]:
            gap = w.x0 - fx1
            sz = max(1.0, min(frag[-1].size, w.size) if not (w.script_only() or frag[-1].script_only())
                     else b["size"])
            g = gap / sz
            split = False
            secnum = len(frag) == 1 and (
                re.fullmatch(r"(\d{1,2}(\.\d{1,2}){0,3}\.?|[IVX]{1,5}\.|[A-Z]\.|[A-Z](\.\d{1,2})+\.?)", frag[0].text) is not None
                and w.text[:1].isupper() or re.fullmatch(r"\[\d{1,4}\]", frag[0].text) is not None)
            if secnum and g <= 4.0:
                split = False
            elif g > 3.0:
                split = True
            elif g > 0.75:
                up = side_covered(i, fx1, w.x0, -1, sz)
                dn = side_covered(i, fx1, w.x0, +1, sz)
                free = (not up) + (not dn)
                split = (free == 2 and g > 0.9) or (free == 1 and g >= 1.6)
            if split:
                lines.append(Line(frag))
                frag = [w]
                fx1 = w.x1
            else:
                frag.append(w)
                fx1 = max(fx1, w.x1)
        lines.append(Line(frag))
    lines.sort(key=lambda l: (l.y0, l.x0))
    return lines


def group_bands(lines, tol_frac=0.45):
    """Group lines (fragments) that share a baseline into horizontal bands."""
    out = []
    for l in sorted(lines, key=lambda l: l.base):
        if out and abs(l.base - out[-1]["base"]) <= tol_frac * min(l.size, out[-1]["size"]):
            out[-1]["lines"].append(l)
        else:
            out.append({"base": l.base, "size": l.size, "lines": [l]})
    for b in out:
        b["lines"].sort(key=lambda l: l.x0)
        b["y0"] = min(l.y0 for l in b["lines"])
        b["y1"] = max(l.y1 for l in b["lines"])
        b["x0"] = min(l.x0 for l in b["lines"])
        b["x1"] = max(l.x1 for l in b["lines"])
    return out


# ---------------------------------------------------------------------------
# geometry: reading order (Breuel 2003 rules + topological sort)
# ---------------------------------------------------------------------------
def reading_order(units):
    n = len(units)
    if n <= 1:
        return list(units)

    def xover(a, b):
        o = ov1(a.x0, a.x1, b.x0, b.x1)
        return o > max(2.0, 0.12 * min(a.x1 - a.x0, b.x1 - b.x0))

    idx_by_y0 = sorted(range(n), key=lambda k: units[k].y0)
    y0s = [units[k].y0 for k in idx_by_y0]
    succ = [set() for _ in range(n)]
    for i in range(n):
        a = units[i]
        acy = (a.y0 + a.y1) / 2
        for j in range(n):
            if i == j:
                continue
            b = units[j]
            if xover(a, b):
                bcy = (b.y0 + b.y1) / 2
                if acy < bcy - 0.01 or (abs(acy - bcy) <= 0.01 and a.x0 < b.x0):
                    succ[i].add(j)
            elif a.x1 <= b.x0 + 2.0:
                lo = min(a.y1, b.y1) - 2.0
                hi = max(a.y0, b.y0) + 2.0
                blocked = False
                if hi > lo:
                    s = bisect.bisect_left(y0s, lo)
                    for kk in range(s, n):
                        k = idx_by_y0[kk]
                        c = units[k]
                        if c.y0 > hi:
                            break
                        if k == i or k == j:
                            continue
                        if c.y1 <= hi and xover(c, a) and xover(c, b):
                            blocked = True
                            break
                if not blocked:
                    succ[i].add(j)
    indeg = [0] * n
    for i in range(n):
        for j in succ[i]:
            indeg[j] += 1
    heap = [(units[i].y0, units[i].x0, i) for i in range(n) if indeg[i] == 0]
    heapq.heapify(heap)
    done = [False] * n
    order = []
    while len(order) < n:
        if not heap:
            rem = [i for i in range(n) if not done[i]]
            i = min(rem, key=lambda k: (indeg[k], units[k].y0, units[k].x0))
            heap = [(units[i].y0, units[i].x0, i)]
        _, _, i = heapq.heappop(heap)
        if done[i]:
            continue
        done[i] = True
        order.append(units[i])
        for j in succ[i]:
            indeg[j] -= 1
            if indeg[j] <= 0 and not done[j]:
                heapq.heappush(heap, (units[j].y0, units[j].x0, j))
    return order


# ---------------------------------------------------------------------------
# table grid reconstruction
# ---------------------------------------------------------------------------
def build_grid(words, hrules, vrules, region, size, header_hint=None):
    """Rebuild a table grid from word boxes (+ ruling lines) inside region."""
    words = [w for w in words if w.text.strip()]
    if not words:
        return None
    vm = []
    for vx, vy0, vy1 in sorted(vrules, key=lambda v: (round(v[0]), v[1])):
        if vm and abs(vm[-1][0] - vx) <= 1.0 and vy0 <= vm[-1][2] + 2.5:
            vm[-1][2] = max(vm[-1][2], vy1)
        else:
            vm.append([vx, vy0, vy1])
    vrules = [tuple(v) for v in vm]
    x0r, y0r, x1r, y1r = region
    sizes = sorted(w.size for w in words)
    size = max(3.0, sizes[len(sizes) // 2] if sizes else size)
    # --- rows
    ws = sorted(words, key=lambda w: (w.base, w.x0))
    rows = []
    for w in ws:
        if rows and abs(w.base - rows[-1]["base"]) <= 0.38 * min(w.size, rows[-1]["size"]):
            rows[-1]["words"].append(w)
            rows[-1]["base"] += (w.base - rows[-1]["base"]) / len(rows[-1]["words"])
        else:
            rows.append({"base": w.base, "size": w.size, "words": [w]})
    for r in rows:
        r["words"].sort(key=lambda w: w.x0)
        r["y0"] = min(w.y0 for w in r["words"])
        r["y1"] = max(w.y1 for w in r["words"])
        phrases = []
        for w in r["words"]:
            if phrases and w.x0 - phrases[-1]["x1"] <= 0.45 * min(size, w.size) and not (
                    any(phrases[-1]["x1"] - 1 <= vx <= w.x0 + 1 and vy0 <= r["y1"] and vy1 >= r["y0"]
                        for vx, vy0, vy1 in vrules)):
                phrases[-1]["words"].append(w)
                phrases[-1]["x1"] = max(phrases[-1]["x1"], w.x1)
            else:
                phrases.append({"words": [w], "x0": w.x0, "x1": w.x1})
        r["phrases"] = phrases
    # merge script-only rows into neighbours
    rows = [r for r in rows if r["phrases"]]
    # --- header boundary from internal horizontal rules
    inner = sorted([h for h in hrules if y0r + 1.5 < h[1] < y1r - 1.5 and (h[2] - h[0]) >= 0.5 * (x1r - x0r)],
                   key=lambda h: h[1])
    full = [h for h in inner if (h[2] - h[0]) >= 0.88 * (x1r - x0r)]
    if full and rows and full[0][1] < rows[-1]["y0"]:
        inner = full
    header_rows = 0
    if inner:
        yb = inner[0][1]
        header_rows = sum(1 for r in rows if r["y1"] <= yb + 1.0)
        if header_rows >= len(rows):
            header_rows = 0
    if header_rows == 0 and len(rows) >= 3:
        header_rows = 1 if header_hint is None else header_hint
    body = rows[header_rows:] or rows
    # --- column separators: x-runs not covered by phrases in (almost) all body rows
    step = 0.5
    nbin = int((x1r - x0r) / step) + 2
    cov = [0] * nbin
    for r in body:
        mark = bytearray(nbin)
        for ph in r["phrases"]:
            a = max(0, int((ph["x0"] - x0r) / step))
            b = min(nbin - 1, int((ph["x1"] - x0r) / step) + 1)
            for k in range(a, b):
                mark[k] = 1
        for k in range(nbin):
            cov[k] += mark[k]
    allow = max(1 if len(body) >= 6 else 0, int(0.12 * len(body)))
    xs_ph = [ph["x0"] for r in body for ph in r["phrases"]]
    xe_ph = [ph["x1"] for r in body for ph in r["phrases"]]
    lo = max(0, min(nbin - 1, int((min(xs_ph) - x0r) / step))) if xs_ph else 0
    hi = max(0, min(nbin - 1, int((max(xe_ph) - x0r) / step))) if xe_ph else nbin - 1
    seps = []
    runs = []
    k = lo
    while k <= hi:
        if cov[k] <= allow:
            s = k
            while k <= hi and cov[k] <= allow:
                k += 1
            width = (k - s) * step
            if width >= max(1.2, 0.22 * size) and s > lo and k <= hi:
                seps.append(x0r + (s + k) / 2.0 * step)
                runs.append((x0r + s * step, x0r + k * step))
        else:
            k += 1
    for vx, vy0, vy1 in vrules:
        if x0r + 3 < vx < x1r - 3 and (vy1 - vy0) >= 0.4 * (y1r - y0r):
            hit = [i for i, (a, b) in enumerate(runs) if a - 1.5 <= vx <= b + 1.5]
            if hit:
                seps[hit[0]] = vx
            elif all(abs(vx - s) > 0.6 * size for s in seps):
                seps.append(vx)
    # looser runs (a few spanning body cells) confirmed by a break in a header row
    if header_rows and len(body) >= 4:
        allow2 = max(allow + 1, int(0.25 * len(body)))
        k = lo
        while k <= hi:
            if cov[k] <= allow2:
                s0 = k
                while k <= hi and cov[k] <= allow2:
                    k += 1
                a, b = x0r + s0 * step, x0r + k * step
                mid = (a + b) / 2.0
                if (b - a) >= max(1.5, 0.3 * size) and s0 > lo and k <= hi and all(abs(mid - x) > 0.8 * size for x in seps):
                    for r in rows[:header_rows]:
                        phs = r["phrases"]
                        brk = [(p1["x1"], p2["x0"]) for p1, p2 in zip(phs, phs[1:]) if p1["x1"] <= mid <= p2["x0"]]
                        if brk and not any(brk[0][0] - 0.5 <= x <= brk[0][1] + 0.5 for x in seps):
                            seps.append(mid)
                            runs.append((a, b))
                            break
            else:
                k += 1
    seps.sort()
    bounds = [x0r - 1] + seps + [x1r + 1]
    ncol = len(bounds) - 1
    if ncol < 1:
        return None

    def col_span(x0, x1):
        cols = []
        for c in range(ncol):
            a, b = bounds[c], bounds[c + 1]
            o = ov1(x0, x1, a, b)
            if o > max(1.5, 0.1 * min(b - a, x1 - x0 + 0.01)):
                cols.append(c)
        if not cols:
            cx = (x0 + x1) / 2
            cols = [max(0, min(ncol - 1, bisect.bisect_left(bounds, cx) - 1))]
        return cols[0], cols[-1]

    # --- cells
    grid = [[None] * ncol for _ in rows]
    cells = []
    notes = []
    for ri, r in enumerate(rows):
        pieces = []
        for ph in r["phrases"]:
            c0, c1 = col_span(ph["x0"], ph["x1"])
            if c1 > c0 and len(ph["words"]) > 1:
                # split phrase at word gaps that fall on a separator
                cur = [ph["words"][0]]
                for w in ph["words"][1:]:
                    sep_hit = any(cur[-1].x1 - 0.5 <= s <= w.x0 + 0.5 for s in seps) and \
                        (w.x0 - cur[-1].x1) >= 0.3 * size and \
                        not re.search(r"[·×±+\-/=,(]$", cur[-1].text) and not re.match(r"^[·×±+\-/=)]", w.text)
                    if sep_hit:
                        pieces.append(cur)
                        cur = [w]
                    else:
                        cur.append(w)
                pieces.append(cur)
            else:
                pieces.append(ph["words"])
        for pw in pieces:
            px0 = min(w.x0 for w in pw)
            px1 = max(w.x1 for w in pw)
            c0, c1 = col_span(px0, px1)
            text = join_words(pw)
            box = (px0, min(w.y0 for w in pw), px1, max(w.y1 for w in pw))
            if grid[ri][c0] is not None:
                cell = grid[ri][c0]
                cell["text"] += " " + text
                cell["_box"] = union([cell["_box"], box])
                cell["colspan"] = max(cell["colspan"], c1 - c0 + 1)
                cell["_words"].extend(pw)
                continue
            cell = {"r": ri, "c": c0, "rowspan": 1, "colspan": c1 - c0 + 1, "text": text, "_box": box,
                    "header": ri < header_rows, "_words": list(pw)}
            for cc in range(c0, c1 + 1):
                if grid[ri][cc] is None:
                    grid[ri][cc] = cell
            cells.append(cell)
    # --- drop columns that no cell starts in or spans
    used_cols = set()
    for c in cells:
        for cc in range(c["c"], c["c"] + c["colspan"]):
            used_cols.add(cc)
    if len(used_cols) < ncol:
        keep_cols = sorted(used_cols)
        cmap = {old: new for new, old in enumerate(keep_cols)}
        for c in cells:
            cols = [cmap[cc] for cc in range(c["c"], c["c"] + c["colspan"]) if cc in cmap]
            c["c"] = cols[0]
            c["colspan"] = len(cols)
        nb = [bounds[0]]
        for new_i, old_i in enumerate(keep_cols):
            nb.append(bounds[old_i + 1])
        bounds = nb
        ncol = len(keep_cols)
        grid = [[None] * ncol for _ in rows]
        for c in cells:
            for cc in range(c["c"], c["c"] + c["colspan"]):
                grid[c["r"]][cc] = c
    # --- merge wrapped body lines into previous row (conservative)
    merged_rows = set()
    for ri in range(max(1, header_rows + 1), len(rows)):
        r, p = rows[ri], rows[ri - 1]
        if ri - 1 in merged_rows:
            continue
        mine = [c for c in cells if c["r"] == ri]
        prev = [c for c in cells if c["r"] == ri - 1]
        if not mine or not prev or len(mine) > 2 or len(prev) < 2:
            continue
        gap = r["y0"] - p["y1"]
        if gap > 0.45 * size:
            continue
        ok = True
        for c in mine:
            above = grid[ri - 1][c["c"]]
            if above is None or c["c"] == 0 and above is not None and not starts_lower(c["text"]):
                ok = False
                break
            if not (starts_lower(c["text"]) or above["text"].endswith("-") or
                    not re.search(r"[\d%]", c["text"])):
                ok = False
                break
        if ok and grid[ri][0] is None:
            for c in mine:
                above = grid[ri - 1][c["c"]]
                above["text"] = (above["text"][:-1] if above["text"].endswith("-") else above["text"] + " ") + c["text"]
                above["_box"] = union([above["_box"], c["_box"]])
                cells.remove(c)
            merged_rows.add(ri)
    if merged_rows:
        notes.append("合并了 %d 个折行单元格行" % len(merged_rows))
    keep = [ri for ri in range(len(rows)) if ri not in merged_rows]
    remap = {old: new for new, old in enumerate(keep)}
    for c in cells:
        c["r"] = remap[c["r"]]
    nrows = len(keep)
    header_rows = sum(1 for ri in keep if ri < header_rows)
    # --- vertically centred multirow cells: rows with a single cell lying between dense rows
    final = []
    for c in cells:
        final.append(c)
    grid2 = [[None] * ncol for _ in range(nrows)]
    for c in final:
        for cc in range(c["c"], c["c"] + c["colspan"]):
            for rr in range(c["r"], c["r"] + c["rowspan"]):
                if rr < nrows:
                    grid2[rr][cc] = c
    filled = [sum(1 for cc in range(ncol) if grid2[r][cc] is not None) for r in range(nrows)]
    body_rows = range(header_rows, nrows)
    dense = sum(1 for r in body_rows if filled[r] >= max(2, 0.6 * ncol))
    conf = 0.25
    if hrules or vrules:
        conf += 0.25
    if ncol >= 2:
        conf += 0.15
    if len(body_rows):
        conf += 0.35 * dense / float(len(body_rows))
    for c in final:
        c["bbox"] = rbox(c.pop("_box"))
        ws_ = c.pop("_words", [])
        cs = [w.conf for w in ws_ if w.conf is not None]
        if cs:
            c["ocr_conf"] = round(sum(cs) / len(cs), 1)
        c["text"] = c["text"].strip()
    final.sort(key=lambda c: (c["r"], c["c"]))
    return {"n_rows": nrows, "n_cols": ncol, "header_rows": header_rows, "cells": final,
            "col_bounds": [r1(x) for x in bounds], "confidence": round(min(1.0, conf), 2), "notes": notes}


def grid_to_matrix(tab):
    nr, nc = tab["n_rows"], tab["n_cols"]
    m = [["" for _ in range(nc)] for _ in range(nr)]
    for c in tab["cells"]:
        if c["r"] < nr and c["c"] < nc:
            m[c["r"]][c["c"]] = c["text"]
    return m


def table_markdown(tab):
    nr, nc, hr = tab["n_rows"], tab["n_cols"], tab["header_rows"]
    if nr == 0 or nc == 0:
        return ""
    m = grid_to_matrix(tab)
    span_owner = {}
    for c in tab["cells"]:
        for cc in range(c["c"], c["c"] + c.get("colspan", 1)):
            span_owner[(c["r"], cc)] = c["text"]
    esc = lambda s: (s or "").replace("|", "\\|").replace("\n", " ")
    if hr > 0:
        head = []
        for cc in range(nc):
            parts = []
            for r in range(hr):
                t = span_owner.get((r, cc), "")
                if t and (not parts or parts[-1] != t):
                    parts.append(t)
            head.append(" / ".join(parts))
        body = m[hr:]
    else:
        head = ["col%d" % (i + 1) for i in range(nc)]
        body = m
    out = ["| " + " | ".join(esc(h) for h in head) + " |", "|" + "---|" * nc]
    for row in body:
        out.append("| " + " | ".join(esc(x) for x in row) + " |")
    return "\n".join(out)


def table_html(tab):
    nr, nc, hr = tab["n_rows"], tab["n_cols"], tab["header_rows"]
    by_pos = {(c["r"], c["c"]): c for c in tab["cells"]}
    covered = set()
    for c in tab["cells"]:
        for rr in range(c["r"], c["r"] + c.get("rowspan", 1)):
            for cc in range(c["c"], c["c"] + c.get("colspan", 1)):
                if (rr, cc) != (c["r"], c["c"]):
                    covered.add((rr, cc))
    out = ["<table>"]
    for r in range(nr):
        if r == 0 and hr:
            out.append("<thead>")
        if r == hr:
            out.append("<tbody>")
        cells = []
        for c in range(nc):
            if (r, c) in covered:
                continue
            cell = by_pos.get((r, c))
            tag = "th" if r < hr else "td"
            if cell is None:
                cells.append("<%s></%s>" % (tag, tag))
                continue
            attrs = ""
            if cell.get("colspan", 1) > 1:
                attrs += ' colspan="%d"' % cell["colspan"]
            if cell.get("rowspan", 1) > 1:
                attrs += ' rowspan="%d"' % cell["rowspan"]
            cells.append("<%s%s>%s</%s>" % (tag, attrs, _html.escape(cell["text"]), tag))
        out.append("<tr>" + "".join(cells) + "</tr>")
        if r == hr - 1:
            out.append("</thead>")
    if nr > hr:
        out.append("</tbody>")
    out.append("</table>")
    return "\n".join(out)


# ---------------------------------------------------------------------------
# the parser
# ---------------------------------------------------------------------------
class PDFParser:
    def __init__(self, path, out_dir=None, ocr="auto", lang="auto", pages=None, password=None,
                 dpi=300, crops=True, time_budget=480.0, work_dir=None, quiet=False):
        self.path = os.path.abspath(path)
        self.out_dir = out_dir
        self.ocr_mode = ocr
        self.lang = lang
        self.page_sel = pages
        self.password = password
        self.dpi = int(dpi)
        self.want_crops = crops
        self.time_budget = float(time_budget)
        self.work_dir = work_dir
        self.quiet = quiet
        self.t0 = time.time()
        self.doc = None
        self.backend = None
        self.backend_version = ""
        self.pages = []
        self.warnings = []
        self.status = "success"
        self.status_reasons = []
        self.meta = {}
        self.toc = []
        self.is_image = False
        self.encrypted = False
        self.tess = None
        self.ocr_lang_used = None
        self.body_size = 10.0
        self.body_font = ""

    # -- logging / status ---------------------------------------------------
    def log(self, msg):
        if not self.quiet:
            print("[parse_pdf] " + msg, file=sys.stderr, flush=True)

    def warn(self, page, code, msg):
        self.warnings.append({"page": page, "code": code, "message": msg})

    def downgrade(self, status, reason):
        rank = {"success": 0, "partial": 1, "failed": 2}
        if rank.get(status, 0) > rank.get(self.status, 0):
            self.status = status
        if reason not in self.status_reasons:
            self.status_reasons.append(reason)

    # -- opening --------------------------------------------------------------
    def open(self):
        with open(self.path, "rb") as f:
            head = f.read(2048)
        if not head:
            raise RuntimeError("空文件")
        img_magic = head[:4] in (b"\x89PNG", b"II*\x00", b"MM\x00*") or head[:3] == b"\xff\xd8\xff"
        img_ext = os.path.splitext(self.path)[1].lower() in (".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp")
        self.is_image = b"%PDF" not in head[:1024] and (img_magic or img_ext)
        if self.is_image:
            self.backend = "image"
            return True
        if b"%PDF" not in head[:1024]:
            self.warn(None, "not_pdf_header", "文件头不含 %PDF，仍尝试按 PDF 打开")
        forced = os.environ.get("PDF_SKILL_BACKEND", "").strip().lower()
        fz = get_fitz() if forced in ("", "pymupdf") else None
        if forced in ("pdftotext", "pypdf"):
            if forced == "pdftotext" and shutil.which("pdftotext"):
                self.backend = "pdftotext"
                return True
            if forced == "pypdf" and have_module("pypdf"):
                self.backend = "pypdf"
                return True
        if fz:
            try:
                doc = fz.open(self.path)
                if doc.needs_pass:
                    self.encrypted = True
                    if not doc.authenticate(self.password or ""):
                        raise PermissionError("encrypted")
                    self.warn(None, "encrypted_opened", "PDF 已加密，已用%s打开" % ("提供的密码" if self.password else "空用户密码"))
                elif getattr(doc, "is_encrypted", False):
                    self.encrypted = True
                self.doc = doc
                self.backend = "pymupdf"
                self.backend_version = getattr(fz, "VersionBind", "") or getattr(fz, "version", ("",))[0]
                try:
                    self.meta = {k: v for k, v in (doc.metadata or {}).items() if v}
                except Exception:
                    self.meta = {}
                try:
                    self.toc = doc.get_toc(simple=True)
                except Exception:
                    self.toc = []
                return True
            except PermissionError:
                raise
            except Exception as e:
                self.warn(None, "pymupdf_open_failed", "PyMuPDF 打开失败：%r，尝试其他后端" % (e,))
        if have_module("pdfplumber"):
            try:
                import pdfplumber
                self.doc = pdfplumber.open(self.path, password=self.password or "")
                _ = len(self.doc.pages)
                self.backend = "pdfplumber"
                self.backend_version = getattr(pdfplumber, "__version__", "")
                try:
                    self.meta = {k: str(v) for k, v in (self.doc.metadata or {}).items() if v}
                except Exception:
                    pass
                return True
            except Exception as e:
                msg = repr(e)
                if "password" in msg.lower() or "encrypt" in msg.lower():
                    raise PermissionError("encrypted")
                self.warn(None, "pdfplumber_open_failed", "pdfplumber 打开失败：%s" % msg)
        if shutil.which("pdftotext"):
            self.backend = "pdftotext"
            return True
        if have_module("pypdf"):
            self.backend = "pypdf"
            return True
        raise RuntimeError("没有可用的 PDF 解析后端（需要 PyMuPDF、pdfplumber、pdftotext 或 pypdf 之一）")

    def page_count(self):
        if self.backend == "pymupdf":
            return len(self.doc)
        if self.backend == "pdfplumber":
            return len(self.doc.pages)
        if self.backend == "image":
            return 1
        if self.backend == "pdftotext":
            cmd = ["pdfinfo"]
            if self.password:
                cmd.extend(["-upw", self.password])
            try:
                info = subprocess.run(cmd + [self.path], capture_output=True, encoding="utf-8",
                                      errors="replace", timeout=30)
            except subprocess.TimeoutExpired:
                raise RuntimeError("pdfinfo timed out") from None
            if info.returncode:
                if "password" in info.stderr.casefold():
                    raise PermissionError("PDF password required or incorrect")
                return 0
            if re.search(r"^Encrypted:\s+yes\b", info.stdout, re.M | re.I):
                self.encrypted = True
            pages = re.search(r"^Pages:\s+(\d+)", info.stdout, re.M)
            return int(pages[1]) if pages else 0
        if self.backend == "pypdf":
            import pypdf
            return len(pypdf.PdfReader(self.path).pages)
        return 0

    def selected(self, n):
        if not self.page_sel:
            return list(range(1, n + 1))
        out = set()
        for part in str(self.page_sel).split(","):
            part = part.strip()
            if not part:
                continue
            if "-" in part:
                a, b = part.split("-", 1)
                a = int(a) if a.strip() else 1
                b = int(b) if b.strip() else n
                out.update(range(max(1, a), min(n, b) + 1))
            else:
                k = int(part)
                if 1 <= k <= n:
                    out.add(k)
        return sorted(out)

    # -- rendering ----------------------------------------------------------
    def render(self, pno, dpi, clip=None):
        """Return a PIL image of a page (or region, in PDF points)."""
        from PIL import Image
        if self.backend == "image":
            img = Image.open(self.path)
            img.load()
            img = img.convert("RGB")
            if clip:
                s = self.img_dpi / 72.0
                img = img.crop((int(clip[0] * s), int(clip[1] * s), int(clip[2] * s), int(clip[3] * s)))
                if dpi != self.img_dpi:
                    f = dpi / float(self.img_dpi)
                    img = img.resize((max(1, int(img.width * f)), max(1, int(img.height * f))))
            elif dpi != self.img_dpi:
                f = dpi / float(self.img_dpi)
                img = img.resize((max(1, int(img.width * f)), max(1, int(img.height * f))))
            return img
        fz = get_fitz()
        if fz:
            try:
                doc = self.doc if self.backend == "pymupdf" else self._render_doc()
                page = doc[pno - 1]
                kw = {"matrix": fz.Matrix(dpi / 72.0, dpi / 72.0), "alpha": False}
                if clip:
                    kw["clip"] = fz.Rect(*clip)
                pix = page.get_pixmap(**kw)
                return Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            except Exception:
                pass
        if have_module("pypdfium2"):
            try:
                import pypdfium2 as pdfium
                pdf = pdfium.PdfDocument(self.path, password=self.password)
                img = pdf[pno - 1].render(scale=dpi / 72.0).to_pil().convert("RGB")
                if clip:
                    s = dpi / 72.0
                    img = img.crop((int(clip[0] * s), int(clip[1] * s), int(clip[2] * s), int(clip[3] * s)))
                return img
            except Exception:
                pass
        if shutil.which("pdftoppm"):
            with tempfile.TemporaryDirectory() as td:
                pre = os.path.join(td, "pg")
                cmd = ["pdftoppm", "-r", str(dpi), "-f", str(pno), "-l", str(pno), "-png", "-singlefile"]
                if self.password:
                    cmd += ["-upw", self.password]
                subprocess.run(cmd + [self.path, pre], capture_output=True, timeout=120)
                if os.path.exists(pre + ".png"):
                    img = Image.open(pre + ".png").convert("RGB")
                    if clip:
                        s = dpi / 72.0
                        img = img.crop((int(clip[0] * s), int(clip[1] * s), int(clip[2] * s), int(clip[3] * s)))
                    return img
        raise RuntimeError("无法渲染页面（需要 PyMuPDF、pypdfium2 或 pdftoppm）")

    def _render_doc(self):
        if not hasattr(self, "_rdoc"):
            fz = get_fitz()
            self._rdoc = fz.open(self.path)
            if self._rdoc.needs_pass:
                self._rdoc.authenticate(self.password or "")
        return self._rdoc

    # -- extraction -----------------------------------------------------------
    def extract(self):
        n = self.page_count()
        if n <= 0:
            raise RuntimeError("PDF 没有页面或无法读取页数")
        sel = self.selected(n)
        self.n_total = n
        if self.backend == "pymupdf":
            fz = get_fitz()
            for pno in sel:
                page = self.doc[pno - 1]
                r = page.rect
                pd = PageData(pno, r.width, r.height)
                pd.rotation = int(getattr(page, "rotation", 0) or 0)
                try:
                    pd.label = page.get_label() or ""
                except Exception:
                    pd.label = ""
                try:
                    mupdf_words(page, pd, fz)
                    mupdf_graphics(page, pd)
                    W, H = pd.width, pd.height
                    pd.hrules = [(max(0, a), y, min(W, b)) for a, y, b in pd.hrules if 0 <= y <= H and b > 0 and a < W]
                    pd.vrules = [(x, max(0, a), min(H, b)) for x, a, b in pd.vrules if 0 <= x <= W and b > 0 and a < H]
                except Exception as e:
                    pd.warnings.append({"code": "extract_error", "message": repr(e)})
                self.pages.append(pd)
        elif self.backend == "pdfplumber":
            for pno in sel:
                pp = self.doc.pages[pno - 1]
                pd = PageData(pno, pp.width, pp.height)
                try:
                    plumber_words(pp, pd)
                except Exception as e:
                    pd.warnings.append({"code": "extract_error", "message": repr(e)})
                self.pages.append(pd)
            self._labels_from_pypdf()
        elif self.backend == "pdftotext":
            allp = pdftotext_pages(self.path, self.password)
            self.pages = [p for p in allp if p.pno in set(sel)]
            self._labels_from_pypdf()
        elif self.backend == "pypdf":
            import pypdf
            rd = pypdf.PdfReader(self.path)
            if rd.is_encrypted:
                self.encrypted = True
                if not rd.decrypt(self.password or ""):
                    raise PermissionError("encrypted")
            for pno in sel:
                pg = rd.pages[pno - 1]
                W = float(pg.mediabox.width)
                H = float(pg.mediabox.height)
                pd = PageData(pno, W, H)
                pd.bbox_ok = False
                txt = clean_text(pg.extract_text() or "")
                y = 20.0
                for k, ln in enumerate(txt.splitlines()):
                    if ln.strip():
                        pd.words.append(Word(ln.strip(), 20, y, 20 + 5 * len(ln), y + 10, 10, lid=k))
                        y += 12
                pd.nchars = len(txt)
                self.pages.append(pd)
            self.warn(None, "no_bbox_backend", "只有 pypdf 可用：无坐标信息，只能给出页码级定位")
            self.downgrade("partial", "仅文本后端（pypdf），无 bbox；阅读顺序与结构识别能力受限")
        elif self.backend == "image":
            from PIL import Image
            im = Image.open(self.path)
            dpi = im.info.get("dpi", (300, 300))
            self.img_dpi = int(round(float(dpi[0]))) if dpi and dpi[0] else 300
            if self.img_dpi < 50:
                self.img_dpi = 300
            pd = PageData(1, im.width * 72.0 / self.img_dpi, im.height * 72.0 / self.img_dpi)
            pd.source = "image"
            self.pages.append(pd)

    def _labels_from_pypdf(self):
        if not have_module("pypdf"):
            return
        try:
            import pypdf
            rd = pypdf.PdfReader(self.path)
            labels = list(rd.page_labels)
            for pd in self.pages:
                if pd.pno - 1 < len(labels):
                    lb = labels[pd.pno - 1]
                    pd.label = "" if lb == str(pd.pno) else lb
        except Exception:
            pass

    # -- OCR ---------------------------------------------------------------
    def need_ocr(self, pd):
        if self.ocr_mode == "off":
            return None
        if self.ocr_mode == "force" or pd.source == "image":
            return "forced" if pd.source != "image" else "image_input"
        # Text-only backends cannot use image boxes to detect image-only pages.
        if self.backend in ("pdftotext", "pypdf") and not pd.nchars:
            return "no_text_layer"
        big_img = any(area(b) >= 0.45 * pd.width * pd.height for b in pd.images)
        if pd.nchars < 25 and (big_img or pd.images):
            return "no_text_layer"
        if pd.nchars >= 25 and pd.garbled > 0.25:
            return "garbled_text_layer"
        if big_img and pd.nchars < 200 and sum(area(b) for b in pd.images) > 0.6 * pd.width * pd.height:
            return "mostly_image"
        return None

    def run_ocr(self):
        todo = [(pd, self.need_ocr(pd)) for pd in self.pages]
        todo = [(pd, why) for pd, why in todo if why]
        if not todo:
            return
        self.tess = tesseract_info()
        if not self.tess or not have_module("PIL"):
            for pd, why in todo:
                pd.warnings.append({"code": "ocr_unavailable",
                                    "message": "该页需要 OCR（%s），但未找到 tesseract/Pillow" % why})
                if pd.nchars < 25:
                    pd.source = "none"
            self.downgrade("partial", "有 %d 页需要 OCR 但 OCR 工具不可用（页：%s）" %
                           (len(todo), ",".join(str(p.pno) for p, _ in todo)))
            return
        langs = self.tess.get("langs") or ["eng"]
        tmpdir = self.work_dir or tempfile.gettempdir()
        os.makedirs(tmpdir, exist_ok=True)
        if self.lang and self.lang != "auto":
            lang = self.lang
            parts = [l for l in lang.split("+") if l in langs]
            if not parts:
                self.warn(None, "ocr_lang_missing", "OCR 语言 %s 未安装，改用 eng" % lang)
                lang = "eng" if "eng" in langs else langs[0]
            else:
                lang = "+".join(parts)
        else:
            lang = None
        import concurrent.futures as cf
        deadline = self.t0 + self.time_budget
        workers = max(1, min(3, (os.cpu_count() or 2)))
        jobs = {}
        with cf.ThreadPoolExecutor(max_workers=workers) as ex:
            for pd, why in todo:
                if time.time() > deadline:
                    pd.warnings.append({"code": "ocr_skipped_time", "message": "超出时间预算，未 OCR"})
                    self.downgrade("partial", "时间预算内未完成全部 OCR")
                    continue
                try:
                    img = self.render(pd.pno, self.dpi)
                    g, steps, angle = preprocess_for_ocr(img)
                except Exception as e:
                    pd.warnings.append({"code": "render_failed", "message": repr(e)})
                    self.downgrade("partial", "第 %d 页渲染失败，无法 OCR" % pd.pno)
                    continue
                if lang is None:
                    lang = self._pick_lang(g, langs, tmpdir)
                    self.ocr_lang_used = lang
                pd.ocr = {"reason": why, "lang": lang, "dpi": self.dpi, "preprocess": steps, "angle": angle}
                jobs[ex.submit(run_tesseract, g, lang, self.dpi, tmpdir)] = (pd, angle, g.size)
                while len(jobs) >= workers + 1:
                    self._collect_ocr(jobs, cf, wait_one=True)
            while jobs:
                self._collect_ocr(jobs, cf, wait_one=True)
        if self.ocr_lang_used is None:
            self.ocr_lang_used = lang

    def _pick_lang(self, g, langs, tmpdir):
        base = "eng" if "eng" in langs else langs[0]
        try:
            w, h = g.size
            crop = g.crop((0, int(h * 0.1), w, int(h * 0.45)))
            rows, _, _ = run_tesseract(crop, base, self.dpi, tmpdir, timeout=90)
            confs = [r[5] for r in rows if r[5] >= 0]
            mc = sum(confs) / len(confs) if confs else 0
            if mc >= 62 or "chi_sim" not in langs:
                return base
            rows2, _, _ = run_tesseract(crop, "chi_sim+eng", self.dpi, tmpdir, timeout=120)
            confs2 = [r[5] for r in rows2 if r[5] >= 0]
            mc2 = sum(confs2) / len(confs2) if confs2 else 0
            cjk = sum(1 for r in rows2 for ch in r[6] if is_cjk(ch))
            if mc2 > mc + 5 and cjk >= 10:
                return "chi_sim+eng"
        except Exception:
            pass
        return base

    def _collect_ocr(self, jobs, cf, wait_one=True):
        done, _ = cf.wait(list(jobs.keys()), return_when=cf.FIRST_COMPLETED)
        for fut in done:
            pd, angle, size = jobs.pop(fut)
            try:
                rows, lboxes, err = fut.result()
            except Exception as e:
                pd.warnings.append({"code": "ocr_failed", "message": repr(e)})
                self.downgrade("partial", "第 %d 页 OCR 失败" % pd.pno)
                continue
            words = ocr_words_from_rows(rows, lboxes, self.dpi, angle, size, pd)
            confs = [w.conf for w in words if w.conf is not None and w.conf >= 0]
            pd.words = words
            pd.rot_words = []
            pd.source = "ocr"
            pd.nchars = sum(len(w.text) for w in words)
            mc = round(sum(confs) / len(confs), 1) if confs else None
            low = [w for w in words if w.conf is not None and 0 <= w.conf < 60]
            pd.ocr.update({"mean_conf": mc, "n_words": len(words), "n_low_conf": len(low),
                           "low_conf_words": [{"text": w.text, "conf": w.conf, "bbox": rbox(w.bbox())}
                                              for w in low[:60]]})
            if not words:
                pd.warnings.append({"code": "ocr_empty", "message": "OCR 未识别出文字"})
            elif mc is not None and mc < 70:
                pd.warnings.append({"code": "low_ocr_confidence", "message": "OCR 平均置信度 %.1f，结果需人工核对" % mc})
                self.downgrade("partial", "第 %d 页 OCR 置信度低（%.1f）" % (pd.pno, mc))

    # -- page-level analysis --------------------------------------------------
    def remove_line_numbers(self, pd):
        cands = [w for w in pd.words if w.text.isdigit() and len(w.text) <= 4]
        if len(cands) < 8 or len(pd.words) < 40:
            return
        groups = collections.defaultdict(list)
        for w in cands:
            groups[int(round(((w.x0 + w.x1) / 2) / 6.0))].append(w)
        removed = set()
        keys = sorted(groups)
        for k in keys:
            g = groups[k] + groups.get(k + 1, [])
            if len(g) < 8:
                continue
            g = sorted(set(g), key=lambda w: w.y0)
            spread = (g[-1].y0 - g[0].y0) / pd.height
            if spread < 0.3:
                continue
            nums = [int(w.text) for w in g]
            inc = sum(1 for a, b in zip(nums, nums[1:]) if 0 < b - a <= 5)
            if inc < 0.7 * (len(nums) - 1):
                continue
            iso = 0
            for w in g:
                near = [x for x in pd.words if x is not w and abs(x.base - w.base) < 0.4 * w.size and
                        max(x.x0 - w.x1, w.x0 - x.x1) < 0.55 * w.size]
                if not near:
                    iso += 1
            if iso < 0.8 * len(g):
                continue
            removed.update(id(w) for w in g)
            pd.furniture.append({"kind": "line_numbers", "text": "%s…%s" % (g[0].text, g[-1].text),
                                 "bbox": rbox(union([w.bbox() for w in g]))})
            self.lineno_cols.append(statistics.median((w.x0 + w.x1) / 2 for w in g))
        if removed:
            pd.words = [w for w in pd.words if id(w) not in removed]

    def remove_line_numbers_doc(self):
        """Second pass: strip isolated integers sitting in a confirmed line-number column on any page."""
        cols = getattr(self, "lineno_cols", [])
        if not cols:
            return
        for pd in self.pages:
            rm = []
            for w in pd.words:
                if not (w.text.isdigit() and len(w.text) <= 4):
                    continue
                cx = (w.x0 + w.x1) / 2
                if not any(abs(cx - c) <= 5 for c in cols):
                    continue
                near = [x for x in pd.words if x is not w and abs(x.base - w.base) < 0.4 * w.size and
                        max(x.x0 - w.x1, w.x0 - x.x1) < 0.55 * w.size]
                if not near:
                    rm.append(w)
            if rm:
                ids = set(id(w) for w in rm)
                pd.words = [w for w in pd.words if id(w) not in ids]
                pd.furniture.append({"kind": "line_numbers", "text": "%s…%s" % (rm[0].text, rm[-1].text),
                                     "bbox": rbox(union([w.bbox() for w in rm]))})

    def dedupe_words(self, pd):
        """Drop words printed twice at (almost) the same place (fake bold / overprinting)."""
        seen = collections.defaultdict(list)
        keep = []
        dropped = 0
        for w in pd.words:
            boxes = seen[w.text]
            b = w.bbox()
            if any(inter_area(b, o) > 0.7 * max(1e-6, min(area(b), area(o))) for o in boxes):
                dropped += 1
                continue
            boxes.append(b)
            keep.append(w)
        if dropped:
            pd.words = keep
            if dropped >= 5:
                pd.warnings.append({"code": "overprinted_text", "message": "去除了 %d 个重复绘制的词（伪粗体/叠印）" % dropped})

    def handle_rotated(self, pd):
        W = pd.width
        keep = []
        margin = []
        for w in pd.rot_words:
            if w.x1 < 0.1 * W or w.x0 > 0.9 * W:
                margin.append(w)
            else:
                keep.append(w)
        if margin:
            groups = collections.defaultdict(list)
            for w in margin:
                groups[(int(w.x0 // 20), w.rot)].append(w)
            for g in groups.values():
                g.sort(key=lambda w: (w.y1 if w.rot == 90 else -w.y0), reverse=(g[0].rot == 90))
                pd.furniture.append({"kind": "margin", "text": " ".join(w.text for w in g),
                                     "bbox": rbox(union([w.bbox() for w in g]))})
        pd.rot_words = keep

    def maybe_rotate_page(self, pd):
        """Pages whose text is mostly rotated 90°: analyse in a rotated frame."""
        nrot = sum(len(w.text) for w in pd.rot_words if w.rot in (90, 270))
        nh = sum(len(w.text) for w in pd.words)
        if nrot < 200 or nh > 0.25 * nrot:
            return
        rot = collections.Counter(w.rot for w in pd.rot_words if w.rot in (90, 270)).most_common(1)[0][0]
        W, H = pd.width, pd.height
        if rot == 90:      # text runs bottom->top
            fwd = lambda b: (H - b[3], b[0], H - b[1], b[2])
            inv = lambda b: (b[1], H - b[2], b[3], H - b[0])
        else:              # text runs top->bottom
            fwd = lambda b: (b[1], W - b[2], b[3], W - b[0])
            inv = lambda b: (W - b[3], b[0], W - b[1], b[2])
        new_words = []
        for w in pd.rot_words:
            if w.rot != rot:
                continue
            x0, y0, x1, y1 = fwd(w.bbox())
            nw = Word(w.text, x0, y0, x1, y1, w.size, w.font, w.bold, w.italic, w.mono, w.mathf,
                      base=None, lid=w.lid, segs=w.segs, conf=w.conf)
            nw.base = y1 - 0.22 * (y1 - y0)
            new_words.append(nw)
        pd.xf = {"rot": rot, "inv": inv, "fwd": fwd}
        pd.words = new_words
        pd.rot_words = []
        pd.width, pd.height = H, W
        pd.images = [fwd(b) for b in pd.images]
        pd.gboxes = [fwd(b) for b in pd.gboxes]
        hr, vr = [], []
        for x0, y, x1 in pd.hrules:
            b = fwd((x0, y, x1, y))
            vr.append(((b[0] + b[2]) / 2, b[1], b[3]))
        for x, y0, y1 in pd.vrules:
            b = fwd((x, y0, x, y1))
            hr.append((b[0], (b[1] + b[3]) / 2, b[2]))
        pd.hrules, pd.vrules = hr, vr
        pd.warnings.append({"code": "rotated_content", "message": "页面内容旋转 %d°，已在旋转坐标系中分析，bbox 已换回原页坐标" % rot})

    def rotated_lines(self, pd):
        """Non-margin rotated text (axis titles, rotated table headers) as standalone lines."""
        out = []
        groups = collections.defaultdict(list)
        for w in pd.rot_words:
            groups[(w.lid, w.rot)].append(w)
        for (lid, rot), ws in groups.items():
            if rot in (90,) or 45 <= rot <= 135:
                ws.sort(key=lambda w: -w.y1)
            elif 225 <= rot <= 315:
                ws.sort(key=lambda w: w.y0)
            else:
                ws.sort(key=lambda w: -w.x1)
            ln = Line(ws)
            ln.words = ws
            ln.text = " ".join(w.text for w in ws)
            ln.meta["rotated"] = rot
            out.append(ln)
        return out

    def compute_frames(self, pd):
        body = self.body_size
        prose = [l for l in pd.lines if not l.used and len(l.text) >= 25 and abs(l.size - body) <= 0.18 * body]
        frames = []
        if len(prose) >= 4:
            xs = sorted(prose, key=lambda l: l.x0)
            clusters = [[xs[0]]]
            for l in xs[1:]:
                if l.x0 - clusters[-1][-1].x0 <= 6.0:
                    clusters[-1].append(l)
                else:
                    clusters.append([l])
            for c in clusters:
                if len(c) < max(3, 0.1 * len(prose)):
                    continue
                x0c = min(l.x0 for l in c)
                sub = collections.Counter(int(round(l.x1 / 6.0)) for l in c if l.x1 - x0c > 60)
                for key, cnt in sub.most_common(3):
                    if cnt >= max(2, 0.22 * len(c)):
                        xx = [l.x1 for l in c if int(round(l.x1 / 6.0)) in (key - 1, key, key + 1)]
                        frames.append((x0c, max(xx)))
        frames = sorted(set((round(a, 1), round(b, 1)) for a, b in frames))
        merged = []
        for f in frames:
            if merged and abs(f[0] - merged[-1][0]) < 8 and abs(f[1] - merged[-1][1]) < 12:
                merged[-1] = (min(f[0], merged[-1][0]), max(f[1], merged[-1][1]))
            else:
                merged.append(f)
        pd.frames = merged
        disjoint = []
        for f in sorted(merged, key=lambda f: f[1] - f[0]):
            if all(ov1(f[0], f[1], g[0], g[1]) < 0.1 * (f[1] - f[0]) for g in disjoint):
                disjoint.append(f)
        pd.columns = max(1, len(disjoint))

    def frame_for(self, pd, box, frames=None):
        if frames is None:
            frames = list(pd.frames or []) + [f for f in getattr(self, "doc_frames", []) if f not in (pd.frames or [])]
        cx = (box[0] + box[2]) / 2
        best = None
        for group in ((pd.frames or []), frames):
            for f in group:
                if f[0] - 6 <= box[0] and box[2] <= f[1] + 6:
                    if best is None or (f[1] - f[0]) < (best[1] - best[0]):
                        best = f
            if best is not None:
                return best
        if best is None:
            for f in frames:
                if f[0] - 4 <= cx <= f[1] + 4:
                    if best is None or (f[1] - f[0]) > (best[1] - best[0]):
                        best = f
        return best

    # caption detection on lines ------------------------------------------
    def caption_match(self, text):
        m = RE_CAPTION.match(text or "")
        if not m:
            return None
        kind_raw = m.group("kind")
        rest = m.group("rest") or ""
        k = kind_raw.lower().split()[-1] if not is_cjk(kind_raw[:1]) else kind_raw
        kind = CAPTION_KIND.get(k.rstrip(".") if k.rstrip(".") in CAPTION_KIND else k, None)
        if kind is None:
            kind = CAPTION_KIND.get(k, "Figure" if "fig" in kind_raw.lower() else
                                    ("Table" if "tab" in kind_raw.lower() else kind_raw.title()))
        if kind_raw.lower().startswith(("supplementary", "supp", "extended", "appendix")):
            kind = "Table" if "tab" in kind_raw.lower() else "Figure"
        num = m.group("num")
        r = rest.lstrip()
        if not r:
            delim = "eol"
        elif r[0] in ":.：|—–-":
            delim = r[0]
            if delim == "." and re.match(r"^\.\s*[a-z]", r):
                return None
        elif r[0].isupper() or is_cjk(r[0]) or r[0] in "(（“\"":
            delim = "space"
            after = re.sub(r"^[(（][^)）]{0,40}[)）]\s*", "", r)
            if after[:1].islower() or re.match(r"^(and|or|to|in|of|is|are|was|were|shows?|presents?)\b", after):
                return None
        else:
            return None
        if kind in ("Figure", "Table") and delim == "space" and not is_cjk(r[:1]) and re.match(r"^[A-Z][a-z]+s\b", r) \
                and r.split()[0].lower() in ("shows", "presents", "lists", "summarizes", "reports", "compares",
                                             "illustrates", "depicts", "gives", "provides", "contains"):
            return None
        return {"kind": kind, "num": num, "label": "%s %s" % (kind, num), "delim": delim}

    def detect_captions(self, pd):
        caps = []
        lines = sorted([l for l in pd.lines if not l.used], key=lambda l: (l.y0, l.x0))
        for i, l in enumerate(lines):
            m = self.caption_match(l.text)
            if not m:
                continue
            # previous line directly above, continuing a sentence -> inline reference
            prev = None
            for p in reversed(lines[:i]):
                if p.y1 <= l.y0 + 1 and ov1(p.x0, p.x1, l.x0, l.x1) > 0.3 * min(p.w, l.w) and l.y0 - p.y1 < 0.9 * l.size:
                    prev = p
                    break
            if prev is not None:
                same_row = [x for x in lines if abs(x.base - prev.base) < 0.4 * prev.size and
                            ov1(x.x0, x.x1, prev.x0 - 15, prev.x1 + 15) > 0]
                prose_prev = (len(same_row) == 1 and -3 < prev.x0 - l.x0 < 2.5 * l.size and len(prev.words) >= 5 and
                              abs(prev.size - l.size) < 0.1 * l.size)
                if prose_prev and not ends_sentence(prev.text) and m["delim"] not in (":", "|", "eol") \
                        and not l.words[0].bold:
                    continue
            if m["delim"] == "eol" and len(l.text) > 14:
                continue
            caps.append((l, m))
        groups = []
        used = set()
        for l, m in caps:
            if id(l) in used:
                continue
            grp = [l]
            used.add(id(l))
            last = l
            for c in sorted([x for x in pd.lines if not x.used and x.y0 >= l.y1 - 1 and id(x) not in used],
                            key=lambda x: (x.y0, x.x0)):
                gap = c.y0 - last.y1
                if gap > 0.75 * max(c.size, last.size):
                    if c.y0 - last.y1 > 2.0 * last.size:
                        break
                    continue
                if gap < -0.4 * c.size:
                    continue
                if not (ov1(c.x0, c.x1, l.x0 - 4, max(x.x1 for x in grp) + 4) > 0.5 * min(c.w, l.w) or
                        (abs(c.x0 - l.x0) < 3 * c.size and c.x0 < max(x.x1 for x in grp))):
                    continue
                if abs(c.size - last.size) > 0.18 * last.size:
                    break
                if self.caption_match(c.text) and any(c is x for x, _ in caps):
                    break
                # same band has several fragments in caption range -> table rows start
                band = [x for x in pd.lines if not x.used and abs(x.base - c.base) < 0.4 * c.size and x is not c
                        and ov1(x.x0, x.x1, l.x0 - 4, max(g.x1 for g in grp) + 4) > 0]
                if band and m["kind"] == "Table" and m["delim"] != "eol" and len(grp) >= 1 and not grp[-1].text.endswith("-"):
                    if gap > 0.4 * c.size or (len(grp) == 1 and len(l.text) < 25):
                        break
                if band:
                    break
                grp.append(c)
                used.add(id(c))
                last = c
            for x in grp:
                x.used = True
                x.kind = "caption"
            u = Unit(grp, "caption", meta=dict(m))
            groups.append(u)
        return groups

    # tables -------------------------------------------------------------------
    def line_is_prose(self, l, width_ref, body):
        nw = len(l.words)
        return (nw >= 7 and l.w >= 0.35 * width_ref and abs(l.size - body) <= 0.15 * body and
                sum(1 for w in l.words if re.fullmatch(r"[a-z][a-z\-]{2,}[,.;:]?", w.text)) >= 4)

    def band_is_prose(self, b, xr0, xr1, body):
        ls = b["lines"]
        if len(ls) == 1:
            return self.line_is_prose(ls[0], 0.5 * (xr1 - xr0), body)
        return any(self.line_is_prose(l, 0.5 * (xr1 - xr0), body) and l.w >= 0.3 * (xr1 - xr0) for l in ls)

    def band_is_parallel_prose(self, band, pd, body):
        """Recognize independent short sentences aligned with separate body columns."""
        if pd.columns < 2 or len(band["lines"]) < 2:
            return False
        occupied = set()
        for line in band["lines"]:
            if len(line.words) < 6 or not line.text.rstrip().endswith((".", "?", "!", "。", "？", "！")):
                continue
            if abs(line.size - body) > 0.15 * body:
                continue
            if sum(bool(re.fullmatch(r"[a-z][a-z-]{2,}[,.!?;:]?", word.text, re.I)) for word in line.words) < 4:
                continue
            frame = self.frame_for(pd, line.bbox(), pd.frames)
            if frame and abs(line.x0 - frame[0]) <= 8 and line.w >= 0.65 * (frame[1] - frame[0]):
                occupied.add(frame)
        ordered = sorted(occupied)
        return any(right[0] - left[1] > 6 for left, right in zip(ordered, ordered[1:]))

    def grow_table_region(self, pd, cap, direction, xr0, xr1, avoid):
        body = self.body_size
        H = pd.height
        start = cap.y1 if direction == "below" else cap.y0
        rules = [r for r in pd.hrules if ov1(r[0], r[2], xr0 - 20, xr1 + 20) >= 0.5 * min(r[2] - r[0], xr1 - xr0)
                 and (r[2] - r[0]) >= 0.25 * (xr1 - xr0)]
        if direction == "below":
            rd = sorted([r for r in rules if r[1] >= start - 2 and r[1] <= start + 0.75 * H], key=lambda r: r[1])
        else:
            rd = sorted([r for r in rules if r[1] <= start + 2 and r[1] >= start - 0.75 * H], key=lambda r: -r[1])
        if rd and abs(rd[0][1] - start) <= 3.2 * body:
            xr0 = min(rd[0][0], cap.x0) - 2
            xr1 = max(rd[0][2], cap.x1) + 2
        cand = [l for l in pd.lines if not l.used and id(l) not in avoid and
                ov1(l.x0, l.x1, xr0, xr1) > 0.6 * max(0.5, l.w)]
        bands = group_bands(cand)
        if direction == "below":
            bands = sorted([b for b in bands if b["y0"] >= start - 1.5], key=lambda b: b["y0"])
        else:
            bands = sorted([b for b in bands if b["y1"] <= start + 1.5], key=lambda b: -b["y1"])
        # rule-bounded extent
        bound = None
        if rd and abs(rd[0][1] - start) <= 3.2 * body:
            r0 = rd[0]
            rd = [r0] + [r for r in rd[1:] if ov1(r[0], r[2], r0[0], r0[2]) >= 0.8 * max(r[2] - r[0], r0[2] - r0[0]) or
                         (ov1(r[0], r[2], r0[0], r0[2]) >= 0.8 * (r[2] - r[0]) and (r[2] - r[0]) >= 0.25 * (r0[2] - r0[0]))]
        if rd and abs(rd[0][1] - start) <= 3.2 * body and len(rd) >= 2:
            first = rd[0][1]
            last_ok = None
            for r in rd[1:]:
                lo, hi = sorted((first if last_ok is None else last_ok, r[1]))
                inside = [b for b in bands if b["y0"] >= lo - 1 and b["y1"] <= hi + 1]
                prose_inside = [b for b in inside if self.band_is_prose(b, xr0, xr1, body)]
                if prose_inside and len(prose_inside) >= max(2, 0.6 * len(inside)):
                    break
                if abs(r[1] - (first if last_ok is None else last_ok)) > 0.6 * H:
                    break
                last_ok = r[1]
            if last_ok is not None:
                bound = tuple(sorted((first, last_ok)))
        stops = [c for c in getattr(pd, "captions", []) if c is not cap and ov1(c.x0, c.x1, xr0, xr1) > 0]
        if direction == "below":
            stop_y = min([c.y0 for c in stops if c.y0 >= start - 1] or [1e9])
            bands = [b for b in bands if b["y1"] <= stop_y + 1]
        else:
            stop_y = max([c.y1 for c in stops if c.y1 <= start + 1] or [-1e9])
            bands = [b for b in bands if b["y0"] >= stop_y - 1]
        if bound:
            bound = (max(bound[0], stop_y) if direction == "above" else bound[0],
                     min(bound[1], stop_y) if direction == "below" else bound[1])
            if bound[1] - bound[0] < 4:
                bound = None
        region = []
        last = start
        for b in bands:
            if bound and bound[0] - 1.5 <= b["y0"] and b["y1"] <= bound[1] + 1.5:
                region.append(b)
                last = b["y1"] if direction == "below" else b["y0"]
                continue
            if bound:
                # beyond the bounded table: only accept table notes right after it
                break
            gap = (b["y0"] - last) if direction == "below" else (last - b["y1"])
            if region and gap > 2.6 * body:
                break
            if not region and gap > 4.0 * body:
                break
            if any(self.caption_match(l.text) for l in b["lines"]):
                break
            if self.band_is_parallel_prose(b, pd, body):
                break
            if self.band_is_prose(b, xr0, xr1, body) and (not region or gap > 0.45 * body):
                break
            if len(b["lines"]) == 1 and self.heading_like(b["lines"][0]) and not region:
                break
            region.append(b)
            last = b["y1"] if direction == "below" else b["y0"]
        if not region:
            return None
        multi = sum(1 for b in region if len(b["lines"]) >= 2)
        lines = [l for b in region for l in b["lines"]]
        box = union([l.bbox() for l in lines])
        if bound:
            box = (min(box[0], xr0 if rd else box[0]), min(box[1], bound[0]), max(box[2], xr1 if rd else box[2]),
                   max(box[3], bound[1]))
            rx = [r for r in rd if bound[0] - 1 <= r[1] <= bound[1] + 1]
            if rx:
                box = (min(r[0] for r in rx), box[1], max(r[2] for r in rx), box[3])
        inner_rules = [r for r in pd.hrules if box[1] - 2 <= r[1] <= box[3] + 2 and ov1(r[0], r[2], box[0], box[2]) > 0]
        score = multi * 2 + len(inner_rules) + (3 if bound else 0)
        if multi < 2 and not (bound and len(region) >= 2):
            return None
        gap = (box[1] - cap.y1) if direction == "below" else (cap.y0 - box[3])
        return {"box": box, "lines": lines, "bands": region, "score": score, "rules": inner_rules,
                "direction": direction, "bounded": bool(bound), "gap": gap}

    def table_xrange(self, pd, cap):
        fr = self.frame_for(pd, cap.bbox())
        if cap.x1 - cap.x0 > 0.62 * pd.width or fr is None:
            xr0 = min([f[0] for f in (pd.frames or self.doc_frames)] or [cap.x0])
            xr1 = max([f[1] for f in (pd.frames or self.doc_frames)] or [cap.x1])
            return min(xr0, cap.x0), max(xr1, cap.x1), fr
        return fr[0], fr[1], fr

    def decide_caption_sides(self):
        """Vote, over the whole document, whether table bodies sit below or above their captions."""
        votes = collections.Counter()
        for pd in self.pages:
            for cap in getattr(pd, "captions", []):
                if cap.meta.get("kind") != "Table":
                    continue
                xr0, xr1, fr = self.table_xrange(pd, cap)
                rb = self.grow_table_region(pd, cap, "below", xr0, xr1, set())
                ra = self.grow_table_region(pd, cap, "above", xr0, xr1, set())
                if rb and ra:
                    if rb["gap"] + 2 < ra["gap"]:
                        votes["below"] += 1
                    elif ra["gap"] + 2 < rb["gap"]:
                        votes["above"] += 1
                elif rb:
                    votes["below"] += 0.5
                elif ra:
                    votes["above"] += 0.5
        self.table_dir = "above" if votes["above"] > votes["below"] else "below"
        self.caption_votes = dict(votes)

    def detect_tables(self, pd, captions):
        body = self.body_size
        tables = []
        avoid = set(id(l) for c in captions for l in c.lines)
        pref = getattr(self, "table_dir", "below")
        order = (pref, "above" if pref == "below" else "below")
        for cap in sorted([c for c in captions if c.meta.get("kind") == "Table"], key=lambda c: c.y0):
            xr0, xr1, fr = self.table_xrange(pd, cap)
            cands = []
            for d in order:
                reg = self.grow_table_region(pd, cap, d, xr0, xr1, avoid)
                if reg:
                    cands.append(reg)
            if not cands and pd.frames and fr is not None and (xr1 - xr0) < 0.6 * pd.width:
                xr0 = min(f[0] for f in pd.frames)
                xr1 = max(f[1] for f in pd.frames)
                for d in order:
                    reg = self.grow_table_region(pd, cap, d, xr0, xr1, avoid)
                    if reg:
                        cands.append(reg)
            if not cands:
                # image table?
                img = None
                for b in pd.images + pd.gboxes:
                    if ov1(b[0], b[2], cap.x0, cap.x1) > 0.3 * min(b[2] - b[0], cap.x1 - cap.x0):
                        d = min(abs(b[1] - cap.y1), abs(cap.y0 - b[3]))
                        if d < 4 * body and area(b) > 3000:
                            img = b
                            break
                t = {"caption_unit": cap, "box": img, "lines": [], "grid": None, "image_table": bool(img),
                     "method": "image" if img else "none", "notes": []}
                if img:
                    t["notes"].append("表格为图片，未在文字层找到单元格文本")
                    self._ocr_image_table(pd, t)
                else:
                    t["notes"].append("找到表题注，但未能定位表格区域（可能在其他页或为非常规版式）")
                tables.append(t)
                continue
            reg = cands[0] if cands[0]["direction"] == pref else max(cands, key=lambda r: r["score"])
            words = [w for l in reg["lines"] for w in l.words]
            grid = build_grid(words, reg["rules"], [v for v in pd.vrules if reg["box"][1] - 2 <= (v[1] + v[2]) / 2 <= reg["box"][3] + 2],
                              reg["box"], body)
            for l in reg["lines"]:
                l.used = True
                l.kind = "table"
            # table notes directly after the table
            notes_lines = []
            last_y = reg["box"][3]
            for l in sorted([l for l in pd.lines if not l.used and l.y0 >= last_y - 1], key=lambda l: l.y0):
                if l.y0 - last_y > 1.3 * body or l.size > 0.95 * body:
                    break
                if ov1(l.x0, l.x1, reg["box"][0], reg["box"][2]) <= 0:
                    continue
                if not notes_lines and not re.match(r"^\s*(note|notes|source|\*|†|‡|§|[a-z]\s|注)", l.text, re.I):
                    break
                notes_lines.append(l)
                last_y = l.y1
            for l in notes_lines:
                l.used = True
                l.kind = "table_note"
            tables.append({"caption_unit": cap, "box": reg["box"], "lines": reg["lines"], "grid": grid,
                           "image_table": False, "method": ("rules+" if reg["rules"] else "") + "text-gaps",
                           "notes": (grid or {}).get("notes", []), "note_lines": notes_lines,
                           "direction": reg["direction"]})
        # captionless ruled tables (e.g. continuation pages)
        tables.extend(self._captionless_tables(pd))
        return tables

    def _captionless_tables(self, pd):
        body = self.body_size
        out = []
        rules = sorted([r for r in pd.hrules if (r[2] - r[0]) >= 0.25 * pd.width], key=lambda r: r[1])
        if len(rules) < 2:
            return out
        i = 0
        while i < len(rules) - 1:
            a = rules[i]
            j = i + 1
            best = None
            while j < len(rules) and rules[j][1] - a[1] < 0.7 * pd.height:
                b = rules[j]
                if ov1(a[0], a[2], b[0], b[2]) < 0.7 * min(a[2] - a[0], b[2] - b[0]):
                    j += 1
                    continue
                inside = [l for l in pd.lines if not l.used and a[1] - 1 <= l.y0 and l.y1 <= b[1] + 1 and
                          ov1(l.x0, l.x1, a[0], a[2]) > 0.6 * l.w]
                bands = group_bands(inside)
                multi = [bd for bd in bands if len(bd["lines"]) >= 3]
                prose = [bd for bd in bands if self.band_is_prose(bd, a[0], a[2], body)]
                if len(multi) >= 2 and len(prose) <= 0.2 * len(bands):
                    best = (j, inside, bands)
                elif prose and len(prose) > 0.3 * len(bands):
                    break
                j += 1
            if best:
                j, inside, bands = best
                b = rules[j]
                box = (min(a[0], b[0]), a[1], max(a[2], b[2]), b[1])
                words = [w for l in inside for w in l.words]
                rr = [r for r in pd.hrules if box[1] - 2 <= r[1] <= box[3] + 2]
                grid = build_grid(words, rr, [v for v in pd.vrules if box[1] - 2 <= (v[1] + v[2]) / 2 <= box[3] + 2], box, body)
                if grid and grid["n_cols"] >= 2 and grid["n_rows"] >= 2:
                    for l in inside:
                        l.used = True
                        l.kind = "table"
                    out.append({"caption_unit": None, "box": box, "lines": inside, "grid": grid, "image_table": False,
                                "method": "rules+text-gaps (no caption)", "notes": ["未找到表题注（可能是续表或无题表格）"]})
                i = j + 1
            else:
                i += 1
        return out

    def _ocr_image_table(self, pd, t):
        if self.ocr_mode == "off" or not t.get("box"):
            return
        if self.tess is None:
            self.tess = tesseract_info()
        if not self.tess or time.time() > self.t0 + self.time_budget:
            t["notes"].append("OCR 不可用或超时，图片表格未识别")
            return
        try:
            box = t["box"]
            dpi = 400
            img = self.render(pd.pno, dpi, clip=box)
            g, steps, angle = preprocess_for_ocr(img)
            lang = self.ocr_lang_used or ("eng" if "eng" in (self.tess.get("langs") or []) else "eng")
            rows, lboxes, _ = run_tesseract(g, lang, dpi, self.work_dir or tempfile.gettempdir(), psm=6)
            saved_xf = pd.xf
            words = ocr_words_from_rows(rows, lboxes, dpi, 0.0, g.size, pd)
            pd.xf = saved_xf
            for w in words:
                w.x0 += box[0]
                w.x1 += box[0]
                w.y0 += box[1]
                w.y1 += box[1]
                w.base += box[1]
            grid = build_grid(words, [], [], box, statistics.median([w.size for w in words]) if words else 8)
            if grid:
                t["grid"] = grid
                t["method"] = "image+ocr"
                confs = [w.conf for w in words if w.conf is not None and w.conf >= 0]
                t["ocr_conf"] = round(sum(confs) / len(confs), 1) if confs else None
                t["notes"].append("图片表格经 OCR 识别（平均置信度 %s），请按 ocr_conf 复核" % t.get("ocr_conf"))
        except Exception as e:
            t["notes"].append("图片表格 OCR 失败：%r" % (e,))

    # figures ------------------------------------------------------------------
    def detect_figures(self, pd, captions, tables):
        body = self.body_size
        W, H = pd.width, pd.height
        tboxes = [t["box"] for t in tables if t.get("box")]
        boxes = []
        rule_boxes = [(x0, y - 0.5, x1, y + 0.5) for x0, y, x1 in pd.hrules] + \
                     [(x - 0.5, y0, x + 0.5, y1) for x, y0, y1 in pd.vrules]
        for b in pd.gboxes + pd.images + rule_boxes:
            if any(inter_area(expand(b, 1), tb) > 0.5 * area(expand(b, 1)) for tb in tboxes):
                continue
            if area(b) > 0.9 * W * H:
                continue
            boxes.append(b)
        regions = cluster_boxes(boxes, 7.0)
        fr_all = pd.frames or self.doc_frames
        if fr_all:
            lo_x = min(f[0] for f in fr_all) - 24
            hi_x = max(f[1] for f in fr_all) + 24
            regions = [(max(r[0], lo_x), r[1], min(r[2], hi_x), r[3]) for r in regions if min(r[2], hi_x) - max(r[0], lo_x) > 4]
        good = []
        tabular_regs = set()
        for r in regions:
            wd, ht = r[2] - r[0], r[3] - r[1]
            if wd < 12 or ht < 12 or area(r) < 700:
                continue
            inside = [l for l in pd.lines if not l.used and center_in(expand(r, 2), l.bbox())]
            prose = [l for l in inside if len(l.words) >= 7 and abs(l.size - body) <= 0.12 * body]
            tcov = sum(area(l.bbox()) for l in inside) / max(1.0, area(r))
            if len(prose) >= 3 and tcov > 0.2:
                continue
            bands = group_bands(inside)
            tabular = False
            if not any(inter_area(r, im) > 0.3 * area(r) for im in pd.images):
                if sum(1 for b in bands if len(b["lines"]) >= 3) >= 3 and len(prose) == 0 and tcov > 0.15:
                    tabular = True
            good.append(r)
            if tabular:
                tabular_regs.add(r)
        figcaps = sorted([c for c in captions if c.meta.get("kind") in ("Figure", "Scheme", "Chart", "Plate")],
                         key=lambda c: c.y0)
        figures = []
        assigned = set()
        for cap in figcaps:
            fr = self.frame_for(pd, cap.bbox())
            cx0, cx1 = (fr if (fr and cap.x1 - cap.x0 < 0.62 * W) else (0, W))
            cx0, cx1 = min(cx0, cap.x0), max(cx1, cap.x1)
            # regions that run past the caption (invisible clip/background paths) are clipped at it
            for i, r in enumerate(good):
                if i in assigned or ov1(r[0], r[2], cap.x0, cap.x1) <= 0.3 * (cap.x1 - cap.x0):
                    continue
                if r[1] < cap.y0 - 20 and r[3] > cap.y0 + 1 and (cap.y0 - r[1]) > 0.5 * (r[3] - r[1]):
                    good[i] = (r[0], r[1], r[2], cap.y0 - 1.0)
                elif r[3] > cap.y1 + 20 and r[1] < cap.y1 - 1 and (r[3] - cap.y1) > 0.5 * (r[3] - r[1]):
                    good[i] = (r[0], cap.y1 + 1.0, r[2], r[3])
            above = [r for i, r in enumerate(good) if i not in assigned and r[3] <= cap.y0 + 6 and
                     ov1(r[0], r[2], cx0, cx1) > 0.3 * (r[2] - r[0]) and cap.y0 - r[3] < 0.6 * H]
            below = [r for i, r in enumerate(good) if i not in assigned and r[1] >= cap.y1 - 6 and
                     ov1(r[0], r[2], cx0, cx1) > 0.3 * (r[2] - r[0]) and r[1] - cap.y1 < 0.35 * H]
            pick = []
            for cand, d in ((above, "above"), (below, "below")):
                if not cand:
                    continue
                cand = sorted(cand, key=lambda r: (cap.y0 - r[3]) if d == "above" else (r[1] - cap.y1))
                near = cand[0]
                dist = (cap.y0 - near[3]) if d == "above" else (near[1] - cap.y1)
                if dist > 5.5 * body + 0.05 * H:
                    continue
                stack = [near]
                for r in cand[1:]:
                    if ov1(r[1], r[3], near[1], near[3]) > 0.3 * min(r[3] - r[1], near[3] - near[1]):
                        stack.append(r)
                rowbox = union(stack)
                top = rowbox[1] if d == "above" else rowbox[3]
                for r in cand[1:]:
                    if r in stack:
                        continue
                    # no prose lines between r and the current stack
                    lo, hi = (r[3], top) if d == "above" else (top, r[1])
                    between = [l for l in pd.lines if not l.used and lo - 1 <= l.y0 and l.y1 <= hi + 1 and
                               ov1(l.x0, l.x1, cx0, cx1) > 0 and len(l.words) >= 7]
                    if between or abs(lo - hi) > 0.25 * H:
                        continue
                    stack.append(r)
                    top = min(top, r[1]) if d == "above" else max(top, r[3])
                pick = stack
                break
            for r in pick:
                assigned.add(good.index(r))
            region = union(pick) if pick else None
            figures.append({"caption_unit": cap, "box": region, "notes": [] if region else
                            ["找到图题注但未检测到图形区域（可能是纯文字图或位于其他页）"]})
        for i, r in enumerate(good):
            if i in assigned or r in tabular_regs:
                continue
            if area(r) >= 0.02 * W * H:
                figures.append({"caption_unit": None, "box": r, "notes": ["未匹配到题注的图形区域"]})
        # absorb label-like lines around / inside each figure region (no cascading into body text)
        for f in figures:
            r = f["box"]
            if not r:
                continue
            cap = f.get("caption_unit")
            if cap is not None:
                fr = self.frame_for(pd, cap.bbox())
                xs = (min(r[0], cap.x0, fr[0] if fr and cap.x1 - cap.x0 < 0.62 * W else r[0]) - 3,
                      max(r[2], cap.x1, fr[1] if fr and cap.x1 - cap.x0 < 0.62 * W else r[2]) + 3)
            else:
                xs = (r[0] - 3, r[2] + 3)
            inside = []
            box = r
            for it in range(6):
                changed = False
                for l in pd.lines:
                    if l.used or l in inside:
                        continue
                    if not (xs[0] <= l.x0 and l.x1 <= xs[1]):
                        continue
                    prose = (len(l.words) >= 6 and abs(l.size - body) < 0.15 * body and len(l.text) > 30 and
                             sum(1 for w in l.words if re.fullmatch(r"[a-z]{3,}[,.;:]?", w.text)) >= 3)
                    if prose:
                        continue
                    if center_in(expand(r, 2.0), l.bbox()):
                        inside.append(l)
                        changed = True
                        continue
                    if cap is not None and ov1(l.x0, l.x1, box[0], box[2]) > 0.5 * l.w and len(l.words) <= 8 and (
                            (box[3] - 1 <= l.y0 and l.y1 <= cap.y0 + 1) or (cap.y1 - 1 <= l.y0 and l.y1 <= box[1] + 1)):
                        inside.append(l)
                        box = union([box, l.bbox()])
                        changed = True
                        continue
                    gapx = max(box[0] - l.x1, l.x0 - box[2], 0.0)
                    gapy = max(box[1] - l.y1, l.y0 - box[3], 0.0)
                    gap = max(gapx, gapy)
                    small = l.size <= 0.9 * body
                    if len(l.words) <= 6 and len(l.text) <= 40 and (
                            (small and gap <= 1.6 * max(l.size, 0.8 * body)) or gap <= 0.5 * l.size) \
                            and not (self.heading_like(l) and len(l.words) > 3):
                        inside.append(l)
                        box = union([box, l.bbox()])
                        changed = True
                if not changed:
                    break
            for l in inside:
                l.used = True
                l.kind = "figure_text"
            f["box"] = union([r] + [l.bbox() for l in inside])
            f["text_lines"] = sorted(inside, key=lambda l: (l.y0, l.x0))
        return figures

    # equations ----------------------------------------------------------------
    def detect_equations(self, pd):
        body = self.body_size
        frames = pd.frames or self.doc_frames
        extra = []
        for l in pd.lines:
            if l.used or len(l.words) < 2:
                continue
            last, prev = l.words[-1], l.words[-2]
            if RE_EQNUM.match(last.text.strip()) and last.x0 - prev.x1 >= 0.5 * l.size and \
                    self.math_score(Line(l.words[:-1])) >= 0.45:
                l.words = l.words[:-1]
                l.recompute()
                extra.append(Line([last]))
        pd.lines.extend(extra)
        cand = [l for l in pd.lines if not l.used]
        nums = [l for l in cand if RE_EQNUM.match(l.text.strip())]
        eq_lines = set()
        attach = {}
        for n in nums:
            same = [l for l in cand if l is not n and abs(l.base - n.base) < 0.6 * max(l.size, n.size) and l.x1 < n.x0]
            if same:
                body_l = max(same, key=lambda l: l.x1)
                if n.x0 - body_l.x1 < 0.5 * pd.width:
                    eq_lines.add(id(body_l))
                    attach.setdefault(id(body_l), []).append(n)
                    n.used = True
                    n.kind = "eqnum"
                    continue
            # number on its own line (multi-line equations): attach to the closest math line above
            above = [l for l in cand if l is not n and l.y1 <= n.y0 + 2 and n.y0 - l.y1 < 1.6 * n.size and
                     l.x1 < n.x0 + 2 and self.math_score(l) >= 0.3]
            if above:
                body_l = max(above, key=lambda l: l.y1)
                eq_lines.add(id(body_l))
                attach.setdefault(id(body_l), []).append(n)
                n.used = True
                n.kind = "eqnum"
        for l in cand:
            if l.used or id(l) in eq_lines:
                continue
            ms = self.math_score(l)
            if ms < 0.45:
                continue
            if re.search(r"https?:|www\.|doi|\.(com|org|edu|html?)\b", l.text, re.I):
                continue
            if self.doc_has_math_fonts and l.mathr < 0.1 and not any(
                    is_mathish(c) and c not in "=+-<>|^_" for c in l.text) and not any(w.segs for w in l.words):
                continue
            core = re.sub(r"[\s•·∙◦▪●○■□\-–—*]", "", l.text)
            if len(core) < 2:
                continue
            fr = self.frame_for(pd, l.bbox(), frames)
            if fr:
                lm = l.x0 - fr[0]
                if lm < 1.2 * max(l.size, 0.8 * body) or l.w > 0.9 * (fr[1] - fr[0]):
                    continue
            elif ms < 0.7:
                continue
            eq_lines.add(id(l))
        eqs = [l for l in cand if id(l) in eq_lines]
        eqs.sort(key=lambda l: (l.y0, l.x0))
        groups = []
        for l in eqs:
            if groups:
                g = groups[-1]
                last = g["lines"][-1]
                gb = union([x.bbox() for x in g["lines"]])
                fl = self.frame_for(pd, l.bbox(), frames)
                fg = self.frame_for(pd, gb, frames)
                if (l.y0 - gb[3] < 0.9 * max(l.size, last.size) and ov1(l.x0, l.x1, gb[0] - 6, gb[2] + 6) > 0
                        and (fl == fg or fl is None or fg is None) and not g["closed"]):
                    g["lines"].append(l)
                    g["nums"].extend(attach.get(id(l), []))
                    if attach.get(id(l)):
                        g["closed"] = True
                    continue
            groups.append({"lines": [l], "nums": list(attach.get(id(l), [])), "closed": bool(attach.get(id(l)))})
        units = []
        for g in groups:
            ls = g["lines"]
            # stacked lines within a fraction etc: pull in small unused lines overlapping the bbox
            gb = union([x.bbox() for x in ls] + [n.bbox() for n in g["nums"]])
            for l in cand:
                if l.used or id(l) in eq_lines:
                    continue
                zone = (gb[0] - 0.3 * body, gb[1] - 0.9 * body, gb[2] + 0.3 * body, gb[3] + 0.9 * body)
                if center_in(zone, l.bbox()) and len(l.words) <= 8 and len(l.text) <= 40 and \
                        not (len(l.words) >= 4 and self.math_score(l) < 0.1):
                    ls.append(l)
                    eq_lines.add(id(l))
            ls.sort(key=lambda l: (l.y0, l.x0))
            for l in ls:
                l.used = True
                l.kind = "equation"
            numtxt = [n.text.strip()[1:-1].strip() for n in g["nums"]]
            text = " ".join(l.text for l in ls)
            marked = " ".join(l.marked() for l in ls)
            box = union([l.bbox() for l in ls] + [n.bbox() for n in g["nums"]])
            layout2d = any(ov1(a.x0, a.x1, b.x0, b.x1) > 0 and b.y0 >= a.y1 - 1 for a in ls for b in ls if a is not b)
            fonts = sorted(set(w.font for l in ls for w in l.words if w.font))[:8]
            bad = sum(1 for ch in text if bad_char(ch))
            meta = {"numbers": numtxt, "text": text, "text_marked": marked, "layout_2d": layout2d, "fonts": fonts,
                    "num_lines": [n for n in g["nums"]]}
            if bad:
                meta["notes"] = ["公式中有 %d 个无法映射的字形（字体无 Unicode 映射），见 crop 图片核对" % bad]
            u = Unit(ls, "equation", box=box, meta=meta)
            units.append(u)
        return units

    def math_score(self, l):
        txt = "".join(w.text for w in l.words)
        if not txt:
            return 0.0
        n = len(txt)
        sym = sum(1 for c in txt if is_mathish(c)) / n
        mathf = l.mathr if not any(self.body_font and w.font == self.body_font for w in l.words if w.mathf) else 0.0
        scripts = sum(1 for w in l.words if w.segs) / max(1, len(l.words))
        prose = sum(1 for w in l.words if re.fullmatch(r"[A-Za-z][a-z]{2,}[,.;:]?", w.text) and not w.mathf)
        pr = prose / max(1, len(l.words))
        score = 0.55 * min(1.0, mathf * 1.4) + 0.9 * min(1.0, sym * 3.0) + 0.35 * min(1.0, scripts * 2)
        if "=" in txt or "≤" in txt or "≥" in txt or "∈" in txt:
            score += 0.15
        if pr > 0.5 and prose >= 4:
            score -= 0.6
        elif pr > 0.35 and prose >= 3:
            score -= 0.3
        if re.match(r"^(where|with|and|for|here|which|then|thus|s\.t\.)\b", l.text.strip(), re.I) and prose >= 2:
            score -= 0.3
        return score

    def heading_like(self, l):
        t = l.text.strip()
        if not t or len(t) > 120 or len(l.words) > 16:
            return False
        if t[-1] in ",;" or starts_lower(t):
            return False
        m = RE_SEC.match(t)
        styled = l.size >= 1.08 * self.body_size or l.bold >= 0.6 or (t.isupper() and len(t) > 3)
        if m and styled:
            return not re.fullmatch(r"[\d.\s]+", t)
        name = re.sub(r"^[\dIVX.\s]+", "", t).strip(" :.").lower()
        if name in KNOWN_HEADINGS and (styled or len(l.words) <= 3):
            return True
        return styled and l.bold >= 0.85 and len(l.words) <= 10 and not t.endswith(".")

    # blocks ------------------------------------------------------------------
    def build_blocks(self, pd):
        body = self.body_size
        lines = sorted([l for l in pd.lines if not l.used], key=lambda l: (l.y0, l.x0))
        front_y = -1.0
        if pd is self.pages[0]:
            for l in lines:
                t = l.text.strip()
                if (len(l.words) >= 9 and abs(l.size - body) < 0.15 * body) or RE_ABSTRACT.match(t) and len(t) < 40 \
                        or re.match(r"^(1\.?|I\.)?\s*introduction$", t, re.I):
                    front_y = l.y0 - 0.5
                    break
        nfrag = {}
        if front_y > 0:
            for b in group_bands([l for l in lines if l.y1 <= front_y + 1]):
                for l in b["lines"]:
                    nfrag[id(l)] = len(b["lines"])
        blocks = []
        for ln in lines:
            best = None
            if ln.meta.get("rotated") is not None:
                blocks.append(Unit([ln], "text", meta={"rotated": ln.meta["rotated"]}))
                continue
            for b in reversed(blocks[-60:]):
                if b.meta.get("rotated") is not None:
                    continue
                last = b.lines[-1]
                s = max(ln.size, last.size)
                gap = ln.y0 - last.y1
                if gap < -0.45 * s:
                    continue
                gaps = [y.y0 - x.y1 for x, y in zip(b.lines, b.lines[1:])]
                typical = statistics.median(gaps) if gaps else None
                maxgap = 0.62 * s if typical is None else max(0.5 * s, min(1.0 * s, typical * 1.7 + 1.0))
                if gap > maxgap:
                    continue
                if not (0.84 <= ln.size / max(0.1, last.size) <= 1.19):
                    continue
                o = ov1(ln.x0, ln.x1, b.x0, b.x1)
                if not (o >= 0.5 * min(ln.w, b.x1 - b.x0) or (abs(ln.x0 - b.x0) <= 2 * s and ln.x0 < b.x1 and
                                                               (o > 0 or ln.w > 3 * s))):
                    continue
                if len(b.lines) >= 2 and (ln.x1 > b.x1 + 3 * s or ln.x0 < b.x0 - 3 * s):
                    continue
                if self.heading_like(last) or self.heading_like(ln):
                    cont_head = (self.heading_like(last) and not RE_SEC.match(ln.text.strip() or "x") and
                                 abs(ln.size - last.size) <= 0.06 * last.size and (ln.bold >= 0.6) == (last.bold >= 0.6) and
                                 gap <= 0.5 * s and len(ln.words) <= 10 and len(b.lines) <= 2 and
                                 (last.text.rstrip().endswith("-") or not ends_sentence(last.text)) and
                                 abs(ln.x0 - b.x0) <= 2.5 * s)
                    if not cont_head:
                        continue
                if ln.y1 <= front_y + 1 and (nfrag.get(id(ln), 1) != nfrag.get(id(last), 1) or nfrag.get(id(ln), 1) > 1):
                    continue
                if (last.mono > 0.7) != (ln.mono > 0.7):
                    continue
                if RE_BULLET.match(ln.text) and not RE_BULLET.match(b.lines[0].text):
                    continue
                score = (gap, -o)
                if best is None or score < best[0]:
                    best = (score, b)
            if best is None:
                blocks.append(Unit([ln], "text"))
            else:
                b = best[1]
                b.lines.append(ln)
                b.refresh()
        return blocks

    def split_paragraphs(self, u):
        ls = sorted(u.lines, key=lambda l: (l.base, l.x0))
        # merge same-baseline fragments into rows (keeps order left->right)
        rows = []
        for l in ls:
            if rows and abs(l.base - rows[-1][-1].base) < 0.3 * l.size:
                rows[-1].append(l)
            else:
                rows.append([l])
        if len(rows) <= 1:
            return [ls]
        if len(rows) <= 3 and self.heading_like(Line([w for l in rows[0] for w in l.words])):
            return [ls]
        size = u.size or self.body_size
        lefts = [r[0].x0 for r in rows]
        left = min(lefts)
        right = max(r[-1].x1 for r in rows)
        centers = [(r[0].x0 + r[-1].x1) / 2 for r in rows]
        centered = (statistics.pstdev(centers) < 0.6 * size and statistics.pstdev(lefts) > 1.5 * size)
        if centered:
            return [ls]
        ind = [x - left for x in lefts]
        n_ind = sum(1 for d in ind[1:] if d > 0.6 * size)
        n_flush = len(rows) - 1 - n_ind
        hanging = len(rows) >= 3 and n_ind > n_flush and ind[0] <= 0.3 * size
        paras = [list(rows[0])]
        for i in range(1, len(rows)):
            r, p = rows[i], rows[i - 1]
            d = ind[i]
            new = False
            if hanging:
                new = d <= 0.3 * size
            else:
                nxt_flush = (i + 1 >= len(rows)) or ind[i + 1] <= 0.6 * size
                if 0.6 * size < d < 5.0 * size and nxt_flush and ind[i - 1] <= 0.6 * size + 0.01:
                    new = True
                elif (p[-1].x1 < right - 2.5 * size and ends_sentence(p[-1].text) and d <= 0.3 * size
                      and r[0].text[:1].isupper() and i > 0):
                    new = True
                elif RE_BULLET.match(r[0].text) and d <= 2.5 * size:
                    new = True
            if new:
                paras.append(list(r))
            else:
                paras[-1].extend(r)
        return paras

    def detect_footnotes(self, pd, blocks):
        body = self.body_size
        H = pd.height
        rules = [r for r in pd.hrules if r[1] > 0.45 * H and 20 <= (r[2] - r[0]) <= 0.55 * pd.width]
        foot = []
        for b in blocks:
            if b.type != "text" or b.y0 < 0.5 * H:
                continue
            if b.size > 0.93 * body:
                continue
            below = [o for o in blocks if o is not b and o.type == "text" and o.y0 > b.y1 and
                     ov1(o.x0, o.x1, b.x0, b.x1) > 0 and o.size > 0.93 * body]
            if below:
                continue
            first = sorted(b.lines, key=lambda l: (l.y0, l.x0))[0]
            t = first.text.strip()
            fw = first.words[0]
            if re.match(r"^\[\d{1,4}\]", t) or (len(b.lines) >= 3 and RE_YEAR.search(b.lines[-1].text or "")
                                                 and not re.match(r"^(\d{1,2}|[*†‡§¶])\s", t)):
                continue
            marker = bool(fw.segs and fw.segs[0][1] == "^") or t[:1] in "*†‡§¶‖#" or \
                re.match(r"^\d{1,2}\s*[A-Za-z\u4e00-\u9fff]", t) is not None
            rule_above = any(0 <= b.y0 - r[1] <= 14 and ov1(r[0], r[2], b.x0 - 4, b.x1) > 0 for r in rules)
            if marker or rule_above or b.y0 > 0.86 * H:
                b.type = "footnote"
                b.meta["subtype"] = "footnote" if (marker or rule_above) else "page_note"
                foot.append(b)
        return foot

    def gutters(self, pd):
        fr = sorted(pd.frames or [], key=lambda f: f[0])
        disjoint = []
        for f in sorted(fr, key=lambda f: f[1] - f[0]):
            if all(ov1(f[0], f[1], g[0], g[1]) < 0.1 * (f[1] - f[0]) for g in disjoint):
                disjoint.append(f)
        disjoint.sort()
        return [(a[1] + b[0]) / 2.0 for a, b in zip(disjoint, disjoint[1:]) if b[0] > a[1]]

    def order_units(self, pd, units):
        """Cut the page into horizontal bands where a gutter-spanning element starts/ends,
        then order each band with the Breuel rules."""
        if len(units) <= 1:
            return list(units)
        gut = self.gutters(pd)
        if not gut:
            return reading_order(units)
        body = self.body_size

        def spanning(u):
            return any(u.x0 < g - 4 and u.x1 > g + 4 for g in gut)

        ys = sorted(units, key=lambda u: u.y0)
        gaps = []
        bottom = ys[0].y1
        for u in ys[1:]:
            if u.y0 > bottom + 0.3:
                gaps.append((bottom, u.y0))
            bottom = max(bottom, u.y1)
        cuts = []
        for g0, g1 in gaps:
            A = [u for u in units if g0 - 3.5 * body <= u.y1 <= g0 + 0.5]
            B = [u for u in units if g1 - 0.5 <= u.y0 <= g1 + 3.5 * body]
            if any(spanning(u) for u in A + B):
                cuts.append((g0 + g1) / 2.0)
        if not cuts:
            return reading_order(units)
        bands = [[] for _ in range(len(cuts) + 1)]
        for u in units:
            k = bisect.bisect_left(cuts, (u.y0 + u.y1) / 2.0)
            bands[k].append(u)
        out = []
        for b in bands:
            out.extend(reading_order(b))
        return out

    # page driver -----------------------------------------------------------
    def _stage(self, pd, name, fn, default):
        try:
            return fn()
        except Exception as e:
            import traceback
            pd.warnings.append({"code": "stage_error_" + name, "message": "%s 阶段出错：%r（本页该类元素可能缺失）" % (name, e),
                                "trace": traceback.format_exc()[-900:]})
            self.downgrade("partial", "第 %d 页 %s 识别出错" % (pd.pno, name))
            return default

    def analyse_page(self, pd):
        captions = getattr(pd, "captions", None)
        if captions is None:
            captions = pd.captions = self._stage(pd, "captions", lambda: self.detect_captions(pd), [])
        tables = self._stage(pd, "tables", lambda: self.detect_tables(pd, captions), [])
        figures = self._stage(pd, "figures", lambda: self.detect_figures(pd, captions, tables), [])
        equations = self._stage(pd, "equations", lambda: self.detect_equations(pd), [])
        blocks = self.build_blocks(pd)
        foot = self.detect_footnotes(pd, blocks)
        units = [b for b in blocks if b.type == "text"] + captions + equations
        for t in tables:
            if t.get("box"):
                u = Unit(t["lines"], "table", box=t["box"], meta={"table": t})
                t["unit"] = u
                units.append(u)
        for f in figures:
            if f.get("box"):
                u = Unit(f.get("text_lines", []), "figure", box=f["box"], meta={"figure": f})
                f["unit"] = u
                units.append(u)
        ordered = self.order_units(pd, units)
        foot.sort(key=lambda b: (b.x0 > pd.width / 2, b.y0))
        pd.units = ordered + foot
        pd.tables = tables
        pd.figures = figures
        # table notes become their own small units after the table
        for t in tables:
            if t.get("note_lines"):
                nu = Unit(t["note_lines"], "table_note", meta={})
                idx = pd.units.index(t["unit"]) + 1 if t.get("unit") in pd.units else len(pd.units)
                pd.units.insert(idx, nu)
                t["note_unit"] = nu

    # doc-level steps ------------------------------------------------------------
    def compute_body_font(self, use_lines=False):
        """Body text size = most common size (by characters) among prose-like lines of readable size."""
        cnt = collections.Counter()
        fonts = collections.Counter()
        if use_lines:
            for pd in self.pages:
                for l in pd.lines:
                    if len(l.words) >= 6 and l.size >= 4.5 and l.meta.get("rotated") is None:
                        n = len(l.text)
                        cnt[round(l.size * 2) / 2] += n
                        for w in l.words:
                            fonts[w.font] += len(w.text)
        if not cnt:
            for pd in self.pages:
                for w in pd.words:
                    if len(w.text) >= 2 and not w.script_only() and w.size >= 4.5:
                        cnt[round(w.size * 2) / 2] += len(w.text)
                        fonts[w.font] += len(w.text)
        if cnt:
            self.body_size = cnt.most_common(1)[0][0]
        if fonts:
            self.body_font = fonts.most_common(1)[0][0]

    def detect_furniture(self):
        pages = [p for p in self.pages if p.lines]
        n = len(pages)
        sigs = collections.defaultdict(set)
        cands = []
        for pd in pages:
            H = pd.height
            for ln in pd.lines:
                t = ln.text.strip()
                if not t:
                    continue
                if ln.y1 <= 0.105 * H:
                    zone = "top"
                elif ln.y0 >= 0.9 * H:
                    zone = "bottom"
                else:
                    continue
                sig = zone + "|" + re.sub(r"\s+", " ", re.sub(r"\d+", "#", t.lower()))[:90]
                sigs[sig].add(pd.pno)
                cands.append((pd, ln, zone, sig))
        min_rep = max(2, int(math.ceil(0.3 * n)))
        for pd, ln, zone, sig in cands:
            t = ln.text.strip()
            kind = None
            if RE_PAGENUM.match(t):
                kind = "page_number"
            elif n >= 2 and len(sigs[sig]) >= min_rep:
                kind = "header" if zone == "top" else "footer"
            elif (ln.y1 <= 0.07 * pd.height or ln.y0 >= 0.935 * pd.height) and len(t) < 160:
                others = [o for o in pd.lines if o is not ln and not o.used]
                if zone == "top":
                    nxt = [o.y0 - ln.y1 for o in others if o.y0 > ln.y1]
                else:
                    nxt = [ln.y0 - o.y1 for o in others if o.y1 < ln.y0]
                if not nxt or min(nxt) > 1.2 * ln.size:
                    kind = "header" if zone == "top" else "footer"
            if kind:
                ln.used = True
                ln.kind = "furniture"
                pd.furniture.append({"kind": kind, "text": t, "bbox": rbox(ln.bbox())})
                if kind == "page_number" and re.fullmatch(r"\d{1,4}", re.sub(r"[^\dA-Za-z]", "", t) or "x"):
                    pd.printed = re.sub(r"\D", "", t)
        # printed page numbers vs physical order
        seq = [(pd.pno, int(pd.printed)) for pd in self.pages if pd.printed and pd.printed.isdigit()]
        if len(seq) >= 3:
            offs = collections.Counter(b - a for a, b in seq)
            off, cnt = offs.most_common(1)[0]
            bad = [a for a, b in seq if b - a != off]
            if bad:
                self.warn(None, "page_number_disorder",
                          "印刷页码与物理页序不一致（物理页 %s），引用证据时以物理页 page 为准，page_label/printed_page 仅供参考" %
                          ",".join(map(str, bad[:12])))

    def run(self):
        try:
            self.open()
        except PermissionError:
            self.status = "failed"
            self.status_reasons.append("PDF 已加密且需要密码（未提供或密码错误）；可用 --password 提供")
            self.encrypted = True
            return self.finish()
        except Exception as e:
            self.status = "failed"
            self.status_reasons.append("无法打开文件：%r" % (e,))
            return self.finish()
        try:
            self.extract()
        except PermissionError:
            self.status = "failed"
            self.encrypted = True
            self.status_reasons.append("PDF 已加密且需要密码（未提供或密码错误）；可用 --password 提供")
            return self.finish()
        except Exception as e:
            self.status = "failed"
            self.status_reasons.append("文本提取失败：%r" % (e,))
            return self.finish()
        self.log("backend=%s, pages=%d" % (self.backend, self.n_total))
        self.run_ocr()
        self.lineno_cols = []
        for pd in self.pages:
            try:
                self.dedupe_words(pd)
                self.handle_rotated(pd)
                self.maybe_rotate_page(pd)
                self.remove_line_numbers(pd)
            except Exception as e:
                pd.warnings.append({"code": "preprocess_error", "message": repr(e)})
        try:
            self.remove_line_numbers_doc()
        except Exception as e:
            self.warn(None, "lineno_error", repr(e))
        self.compute_body_font()
        self.doc_has_math_fonts = sum(len(w.text) for pd in self.pages for w in pd.words if w.mathf and w.font != self.body_font) > 30
        for pd in self.pages:
            pd.lines = build_lines(pd.words, use_lid=True)
            pd.lines.extend(self.rotated_lines(pd))
        self.compute_body_font(use_lines=True)
        self.doc_has_math_fonts = sum(len(w.text) for pd in self.pages for w in pd.words if w.mathf and w.font != self.body_font) > 30
        self.detect_furniture()
        for pd in self.pages:
            self.compute_frames(pd)
        fr = collections.Counter()
        for pd in self.pages:
            for f in pd.frames:
                fr[(round(f[0] / 4) * 4, round(f[1] / 4) * 4)] += 1
        self.doc_frames = [f for f, c in fr.most_common(4)] or [(0.0, 612.0)]
        for pd in self.pages:
            pd.captions = self._stage(pd, "captions", lambda: self.detect_captions(pd), [])
        try:
            self.decide_caption_sides()
        except Exception as e:
            self.table_dir = "below"
            self.warn(None, "caption_side_vote_failed", repr(e))
        for pd in self.pages:
            try:
                self.analyse_page(pd)
            except Exception as e:
                import traceback
                pd.warnings.append({"code": "analysis_error", "message": repr(e),
                                    "trace": traceback.format_exc()[-800:]})
                self.downgrade("partial", "第 %d 页版面分析出错，已退化为按行输出" % pd.pno)
                rest = [l for l in pd.lines if not l.used]
                pd.units = [Unit([l], "text") for l in sorted(rest, key=lambda l: (l.y0, l.x0))]
                pd.tables, pd.figures = [], []
            if pd.source in ("none",) or (not pd.words and not pd.images):
                if not pd.words:
                    pd.warnings.append({"code": "empty_page", "message": "本页无可提取文字" +
                                        ("（有图像但未 OCR）" if pd.images else "")})
        return self.finish()

    # -- assemble result ---------------------------------------------------------
    def finish(self):
        res = Assembler(self).build()
        if self.out_dir:
            write_outputs(self, res)
        return res


def cluster_boxes(boxes, gap):
    boxes = [tuple(b) for b in boxes if b and area(b) > 0 or (b and (b[2] - b[0]) > 0 and (b[3] - b[1]) > 0)]
    n = len(boxes)
    if n == 0:
        return []
    parent = list(range(n))

    def find(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    cell = 40.0
    grid = collections.defaultdict(list)
    for i, b in enumerate(boxes):
        for gx in range(int((b[0] - gap) // cell), int((b[2] + gap) // cell) + 1):
            for gy in range(int((b[1] - gap) // cell), int((b[3] + gap) // cell) + 1):
                grid[(gx, gy)].append(i)
    for idxs in grid.values():
        if len(idxs) > 400:
            idxs = idxs[:400]
        for a in range(len(idxs)):
            ia = idxs[a]
            ba = expand(boxes[ia], gap)
            for b in range(a + 1, len(idxs)):
                ib = idxs[b]
                if find(ia) == find(ib):
                    continue
                if inter_area(ba, boxes[ib]) > 0 or (ov1(ba[0], ba[2], boxes[ib][0], boxes[ib][2]) > 0 and
                                                       ov1(ba[1], ba[3], boxes[ib][1], boxes[ib][3]) > 0):
                    parent[find(ia)] = find(ib)
    groups = collections.defaultdict(list)
    for i in range(n):
        groups[find(i)].append(boxes[i])
    regs = [union(g) for g in groups.values()]
    # merge overlapping regions repeatedly
    changed = True
    while changed:
        changed = False
        out = []
        for r in regs:
            for k, o in enumerate(out):
                if inter_area(expand(r, gap), o) > 0:
                    out[k] = union([r, o])
                    changed = True
                    break
            else:
                out.append(r)
        regs = out
    return regs


# ---------------------------------------------------------------------------
# assembling the document model
# ---------------------------------------------------------------------------
class Assembler:
    def __init__(self, p):
        self.p = p
        self.vocab = None

    def unbox(self, pd, b):
        if b is None:
            return None
        if pd is not None and pd.xf:
            b = pd.xf["inv"](tuple(b))
        if pd is not None and not pd.bbox_ok:
            return None
        return rbox(b)

    def build_vocab(self):
        v = set()
        for pd in self.p.pages:
            for w in pd.words:
                t = re.sub(r"[^\w\-]", "", w.text.lower())
                if t:
                    v.add(t)
        self.vocab = v

    def join_lines(self, lines, marked=False):
        """Join lines of a paragraph; repair end-of-line hyphenation (also for the ^{}/_{} marked text)."""
        out = ""
        for l in lines:
            t = (l.marked() if marked else l.text).strip()
            if not out:
                out = t
                continue
            if out.endswith(("-", "\u00ad")) and t[:1].islower():
                prev_word = re.findall(r"([A-Za-z]+)[-\u00ad]$", out)
                nxt = re.findall(r"^([a-z]+)", t)
                if prev_word and nxt:
                    joined = (prev_word[0] + nxt[0]).lower()
                    hyph = (prev_word[0] + "-" + nxt[0]).lower()
                    pa, pb = prev_word[0].lower(), nxt[0]
                    both = (len(pa) >= 3 and len(pb) >= 3 and pa in self.vocab and pb in self.vocab)
                    last_tok = out.split()[-1] if out.split() else ""
                    if pa in COMPOUND_PREFIX or last_tok[:-1].count("-") >= 1:
                        both = True
                    if (hyph in self.vocab or both) and joined not in self.vocab:
                        out = out[:-1] + "-" + t if out.endswith("\u00ad") else out + t
                    else:
                        out = out[:-1] + t
                    continue
            if out.endswith("\u00ad"):
                out = out[:-1] + t
                continue
            if is_cjk(out[-1:]) and is_cjk(t[:1]):
                out += t
            else:
                out += " " + t
        return out

    def build(self):
        p = self.p
        self.build_vocab()
        blocks = []
        tables = []
        figures = []
        equations = []
        pages_out = []
        for pd in p.pages:
            k = 0
            for u in pd.units:
                if u.type == "text":
                    paras = p.split_paragraphs(u) if u.lines else [[]]
                elif u.type in ("caption", "footnote", "table_note"):
                    paras = [sorted(u.lines, key=lambda l: (l.base, l.x0))]
                else:
                    paras = [None]
                for para in paras:
                    k += 1
                    bid = "p%d:b%d" % (pd.pno, k)
                    b = {"id": bid, "page": pd.pno, "type": u.type if u.type != "text" else "paragraph"}
                    if para:
                        rows = []
                        for l in para:
                            if rows and abs(l.base - rows[-1][-1].base) < 0.3 * l.size:
                                rows[-1].append(l)
                            else:
                                rows.append([l])
                        line_objs = []
                        for r in rows:
                            r.sort(key=lambda l: l.x0)
                            words = [w for l in r for w in l.words]
                            fake = Line(words)
                            line_objs.append(fake)
                        b["_lines"] = line_objs
                        b["text"] = self.join_lines(line_objs)
                        b["bbox"] = self.unbox(pd, union([l.bbox() for l in line_objs]))
                        b["_box"] = union([l.bbox() for l in line_objs])
                        b["font_size"] = r1(wmedian([(l.size, len(l.text)) for l in line_objs]))
                        nchar = sum(len(l.text) for l in line_objs) or 1
                        b["bold"] = round(sum(l.bold * len(l.text) for l in line_objs) / nchar, 2)
                        b["lines"] = [{"text": l.text, "bbox": self.unbox(pd, l.bbox())} for l in line_objs]
                        confs = [w.conf for l in line_objs for w in l.words if w.conf is not None and w.conf >= 0]
                        if confs:
                            b["ocr_conf"] = round(sum(confs) / len(confs), 1)
                            low = [w.text for l in line_objs for w in l.words if w.conf is not None and 0 <= w.conf < 60]
                            if low:
                                b["low_conf_words"] = low[:30]
                        if any(w.segs for l in line_objs for w in l.words):
                            b["text_marked"] = self.join_lines(line_objs, marked=True)
                    else:
                        b["text"] = ""
                        b["bbox"] = self.unbox(pd, u.bbox())
                        b["_box"] = u.bbox()
                        b["_lines"] = []
                    b["_unit"] = u
                    b["_pd"] = pd
                    if u.type == "caption":
                        b.update({"caption_kind": u.meta.get("kind"), "label": u.meta.get("label"),
                                  "number": u.meta.get("num")})
                    if u.type == "footnote":
                        b["subtype"] = u.meta.get("subtype", "footnote")
                    blocks.append(b)
                    u.meta.setdefault("_block_ids", []).append(bid)
            pages_out.append(pd)
        self.blocks = blocks
        self.classify(blocks)
        front = self.front_matter(blocks)
        self.join_continuations(blocks)
        sections = self.sections(blocks)
        refs = self.references(blocks)
        tables = self.collect_tables(blocks)
        figures = self.collect_figures(blocks)
        equations = self.collect_equations(blocks)
        res = self.serialize(blocks, sections, refs, tables, figures, equations, front)
        return res

    # -- classification ----------------------------------------------------------
    def classify(self, blocks):
        p = self.p
        body = p.body_size
        # headings
        toc = [(lvl, re.sub(r"\s+", " ", t).strip(), pg) for lvl, t, pg in (p.toc or []) if t]
        for b in blocks:
            if b["type"] != "paragraph" or not b.get("_lines"):
                continue
            t = b["text"].strip()
            ls = b["_lines"]
            if len(ls) > 3 or len(t) > 160 or len(t.split()) > 18 or not t:
                continue
            if starts_lower(t) or t[-1] in ",;" or RE_BULLET.match(t) or t[:1] in "•◦▪●○■□►▸‣⁃→":
                continue
            size = b["font_size"]
            bold = b["bold"]
            caps = t.upper() == t and sum(c.isalpha() for c in t) >= 4
            styled = size >= 1.08 * body or bold >= 0.6 or caps
            m = RE_SEC.match(t)
            name = re.sub(r"^([\dIVXA-Z]+(\.\d+)*\.?)\s+", "", t).strip(" :.").lower() if m else t.strip(" :.").lower()
            level = None
            number = None
            title = t
            ok = False
            if m and not re.fullmatch(r"[\d.\s]+", t):
                num = m.group("num").strip()
                ttl = m.group("title").strip()
                plausible = True
                if re.match(r"^\d", num):
                    top = int(re.match(r"\d+", num).group(0))
                    plausible = top <= 30 and not re.match(r"^\d", ttl) or re.match(r"^\d+[A-Za-z]", ttl) is not None
                    if re.fullmatch(r"\d{1,2}", num.rstrip(".")) and not (styled or len(ls) == 1):
                        plausible = False
                if ttl.endswith(".") and len(ttl.split()) > 6:
                    plausible = False
                if not (ttl[:1].isupper() or is_cjk(ttl[:1]) or ttl[:1].isdigit()):
                    plausible = False
                letter_num = re.fullmatch(r"[A-Z]\.?", num) is not None
                if letter_num and (not styled or size < 0.98 * body or "," in ttl[:40]):
                    plausible = False
                if plausible and (styled or (len(ls) == 1 and len(t.split()) <= 10)):
                    ok = True
                    number = num.rstrip(".:")
                    title = ttl
                    level = self.num_level(number)
            if not ok and name in KNOWN_HEADINGS and len(t.split()) <= 6 and (styled or len(ls) == 1):
                ok = True
                level = 1
            if not ok and styled and bold >= 0.85 and (len(t.split()) <= 12 or (size >= 1.1 * body and len(t.split()) <= 20)) \
                    and not t.endswith(".") and len(ls) <= 2 and b["page"] > 0 and not RE_CAPTION.match(t):
                ok = True
                level = None
            if not ok and p.backend != "pymupdf" and RE_APPX_LETTER.match(t) and styled:
                ok = True
            if ok:
                b["type"] = "heading"
                b["level"] = level
                b["number"] = number
                b["title"] = title
        # level for unnumbered headings: by style signature of numbered ones
        sig_level = {}
        for b in blocks:
            if b["type"] == "heading" and b.get("level"):
                sig = (round(b["font_size"]), b["bold"] >= 0.6)
                sig_level.setdefault(sig, collections.Counter())[b["level"]] += 1
        for b in blocks:
            if b["type"] == "heading" and not b.get("level"):
                sig = (round(b["font_size"]), b["bold"] >= 0.6)
                if sig in sig_level:
                    b["level"] = sig_level[sig].most_common(1)[0][0]
                else:
                    b["level"] = 1 if b["font_size"] >= 1.15 * body else 2
        # TOC correction
        if toc:
            for b in blocks:
                if b["type"] not in ("heading", "paragraph") or len(b.get("text", "")) > 200:
                    continue
                tt = re.sub(r"^([\dIVX]+(\.\d+)*\.?|[A-Z](\.\d+)*\.?)\s+", "", b["text"]).strip().lower()
                for lvl, title, pg in toc:
                    if pg != b["page"]:
                        continue
                    tl = re.sub(r"^([\dIVX]+(\.\d+)*\.?|[A-Z](\.\d+)*\.?)\s+", "", title).strip().lower()
                    if tl and (tl == tt or (len(tl) > 8 and difflib.SequenceMatcher(None, tl, tt).ratio() > 0.9)):
                        if b["type"] == "paragraph" and len(b.get("_lines", [])) <= 3:
                            b["type"] = "heading"
                            b["title"] = b["text"]
                            mm = RE_SEC.match(b["text"])
                            b["number"] = mm.group("num").rstrip(".:") if mm else None
                        if b["type"] == "heading":
                            b["level"] = lvl
                            b["toc_confirmed"] = True
                        break
        # IEEE-style letter subsections under roman sections
        romans = any(b["type"] == "heading" and b.get("number") and re.fullmatch(r"[IVXLC]+", b["number"]) for b in blocks)
        if romans:
            for b in blocks:
                if b["type"] == "heading" and b.get("number") and re.fullmatch(r"[A-Z]", b["number"]) and not b.get("toc_confirmed"):
                    b["level"] = 2
        # lists, code, run-in headings, captions already typed
        for b in blocks:
            if b["type"] != "paragraph":
                continue
            t = b["text"]
            ls = b.get("_lines") or []
            if RE_BULLET.match(t):
                b["type"] = "list_item"
            elif ls and sum(l.mono * len(l.text) for l in ls) / max(1, sum(len(l.text) for l in ls)) > 0.7:
                b["type"] = "code"
            elif ls:
                ws = ls[0].words
                k = 0
                while k < len(ws) and ws[k].bold:
                    k += 1
                if 0 < k < len(ws) and k <= 12:
                    lead = join_words(ws[:k])
                    if re.search(r"[.:：]$", lead) or ws[k].text[:1] in ".:":
                        b["run_in_heading"] = lead.rstrip(" .:：")
        # abstract / keywords / references
        in_refs = False
        in_abs = False
        ref_sizes = []
        for b in blocks:
            t = b.get("text", "")
            if in_refs and b["type"] in ("paragraph", "list_item") and len(ref_sizes) >= 3:
                rs = statistics.median(ref_sizes)
                if b.get("font_size", 0) > 1.08 * rs and not RE_YEAR.search(t) and not RE_REF_NUM.match(t):
                    in_refs = False
            if b["type"] == "heading" and in_refs and not RE_REFS.match(t.strip()):
                styled_h = b.get("font_size", 0) >= 1.02 * body and (b.get("bold", 0) >= 0.5 or t.isupper()) \
                    or re.match(r"^(appendix|supplementary|[A-Z]\s+[A-Z][a-z]+)", t, re.I)
                if not styled_h:
                    b["type"] = "paragraph"
                    b.pop("level", None)
                    b["role"] = "reference_text"
                    continue
            if b["type"] == "heading":
                name = re.sub(r"^([\dIVX]+(\.\d+)*\.?)\s*", "", t).strip(" :.").lower()
                in_refs = bool(RE_REFS.match(t.strip()))
                in_abs = name in ("abstract", "summary", "摘要", "摘 要")
                if in_refs:
                    b["role"] = "references_heading"
                if in_abs:
                    b["role"] = "abstract_heading"
                continue
            if b["type"] == "paragraph" and RE_REFS.match(t.strip()) and len(t) < 40:
                b["type"] = "heading"
                b["level"] = 1
                b["title"] = t.strip()
                b["role"] = "references_heading"
                in_refs = True
                continue
            if in_refs and b["type"] in ("paragraph", "list_item"):
                b["role"] = "reference_text"
                if b.get("font_size"):
                    ref_sizes.append(b["font_size"])
            if in_abs and b["type"] == "paragraph":
                b["role"] = "abstract"
            if b["type"] == "paragraph" and RE_ABSTRACT.match(t) and b["page"] <= 2 and \
                    re.match(r"^\s*(abstract|摘\s*要)", t, re.I):
                b["role"] = "abstract"
                in_abs = True
            if b["type"] == "paragraph" and RE_KEYWORDS.match(t) and b["page"] <= 2:
                b["role"] = "keywords"
                in_abs = False
        self.infer_reference_run(blocks)

    def infer_reference_run(self, blocks):
        """Reference lists without a heading (e.g. PRL): a dense run of '[n] ...' / 'n. ...' entries near the end."""
        if any(b.get("role") == "references_heading" for b in blocks):
            return
        n = len(blocks)
        start = None
        k = int(n * 0.4)
        while k < n:
            b = blocks[k]
            if b["type"] in ("paragraph", "list_item") and b.get("_lines"):
                run = []
                j = k
                while j < n and len(run) < 6:
                    x = blocks[j]
                    if x["type"] in ("paragraph", "list_item", "equation") and x.get("_lines"):
                        hits = sum(1 for l in x["_lines"] if RE_REF_NUM.match(l.text) or re.search(r"\[\d{1,3}\]\s+[A-Z]", l.text))
                        run.append(hits)
                    elif x["type"] in ("heading", "title"):
                        break
                    j += 1
                if len(run) >= 3 and run[0] > 0 and sum(1 for h in run if h) >= 3 and sum(run) >= 5:
                    start = k
                    break
            k += 1
        if start is None:
            return
        for b in blocks[start:]:
            if b["type"] in ("heading", "title"):
                break
            if b["type"] in ("paragraph", "list_item"):
                b["role"] = "reference_text"
            elif b["type"] == "equation":
                b["type"] = "paragraph"
                b["role"] = "reference_text"
                b["text"] = b["_unit"].meta.get("text", "")
                b["_lines"] = sorted(b["_unit"].lines, key=lambda l: (l.y0, l.x0))
        self.p.warn(None, "references_without_heading", "参考文献无标题，按“[n] 作者…”条目密度从 %s 起推断" % blocks[start]["id"])

    def num_level(self, num):
        if re.fullmatch(r"\d+(\.\d+)*", num):
            return min(6, num.count(".") + 1)
        if re.fullmatch(r"[IVXLC]+", num):
            return 1
        if re.fullmatch(r"[A-Z](\.\d+)+", num):
            return min(6, num.count(".") + 1)
        if re.fullmatch(r"[A-Z]", num):
            return 1
        if num.lower().startswith(("appendix", "annex")):
            return 1
        if num.startswith("第"):
            return 1 if num.endswith(("章", "部", "篇")) else 2
        if re.match(r"^[一二三四五六七八九十]+", num):
            return 1
        if num.startswith(("(", "（")):
            return 2
        return 2

    def join_continuations(self, blocks):
        body_types = ("paragraph", "list_item")
        seq = [b for b in blocks if b["type"] in body_types + ("heading", "equation", "title")]
        for a, b in zip(seq, seq[1:]):
            if a["type"] not in body_types or b["type"] not in body_types:
                continue
            if a.get("role") != b.get("role") or a.get("role") in ("authors", "affiliation", "front_matter", "title"):
                continue
            if len(a.get("_lines") or []) < 2 and len(a.get("text", "")) < 80:
                continue
            ua, ub = a["_unit"], b["_unit"]
            pa, pb = a["_pd"], b["_pd"]
            if ua is ub:
                continue
            new_col = pa is not pb or ub.x0 > ua.x1 - 2 or ub.y0 < ua.y0
            if not new_col:
                continue
            ta, tb = a["text"].rstrip(), b["text"].lstrip()
            if not ta or not tb:
                continue
            la = a["_lines"][-1] if a.get("_lines") else None
            lb = b["_lines"][0] if b.get("_lines") else None
            if la is None or lb is None:
                continue
            indented = lb.x0 - ub.x0 > 0.6 * (lb.size or 10)
            full_last = la.x1 >= ua.x1 - 2.5 * (la.size or 10)
            hyph = ta.endswith("-")
            if indented and not hyph:
                continue
            if hyph or (not ends_sentence(ta) and (starts_lower(tb) or full_last)):
                a["continues_to"] = b["id"]
                b["continued_from"] = a["id"]

    def sections(self, blocks):
        secs = []
        stack = []
        cur = None
        k = 0
        for b in blocks:
            if b["type"] == "heading":
                k += 1
                lvl = b.get("level") or 1
                while stack and stack[-1]["level"] >= lvl:
                    stack.pop()
                s = {"id": "S%d" % k, "number": b.get("number"), "title": b.get("title") or b["text"],
                     "level": lvl, "page": b["page"], "block_id": b["id"], "bbox": b.get("bbox"),
                     "parent": stack[-1]["id"] if stack else None}
                if b.get("toc_confirmed"):
                    s["toc_confirmed"] = True
                secs.append(s)
                stack.append(s)
                cur = s
                b["section"] = s["id"]
            else:
                b["section"] = cur["id"] if cur else None
        self.sec_by_id = {s["id"]: s for s in secs}
        return secs

    def references(self, blocks):
        refs = []
        rb = [b for b in blocks if b.get("role") == "reference_text"]
        if not rb:
            return refs
        lines = []
        for b in rb:
            for l in b.get("_lines") or []:
                lines.append((b, l))
        if not lines:
            return refs
        numbered = sum(1 for _, l in lines if RE_REF_NUM.match(l.text)) >= max(2, 0.15 * len(lines))
        style = None
        if numbered:
            st = collections.Counter()
            for _, l in lines:
                m = RE_REF_NUM.match(l.text)
                if m:
                    tok = m.group(1)
                    st["[" if tok.startswith("[") else ("(" if tok.startswith("(") else ".")] += 1
            style = st.most_common(1)[0][0]
        entries = []
        for b, l in lines:
            start = False
            if numbered:
                m = RE_REF_NUM.match(l.text)
                tok = m.group(1) if m else ""
                start = bool(m) and (("[" if tok.startswith("[") else ("(" if tok.startswith("(") else ".")) == style)
            else:
                bl = b.get("_lines") or []
                left = min(x.x0 for x in bl) if bl else l.x0
                hanging = sum(1 for x in bl if x.x0 - left > 0.6 * x.size) >= 0.4 * max(1, len(bl) - 1) and len(bl) > 1
                if hanging:
                    start = l.x0 - left <= 0.6 * l.size
                else:
                    start = l is bl[0]
                if entries and entries[-1]["_lines"] and entries[-1]["_lines"][-1][0] is not b and l is bl[0] and hanging:
                    start = l.x0 - left <= 0.6 * l.size
            if start or not entries:
                entries.append({"_lines": [(b, l)]})
            else:
                entries[-1]["_lines"].append((b, l))
        for i, e in enumerate(entries, 1):
            ls = [l for _, l in e["_lines"]]
            text = self.join_lines(ls)
            m = RE_REF_NUM.match(text)
            label = m.group(1) if m else None
            pages = sorted(set(b["page"] for b, _ in e["_lines"]))
            b0 = e["_lines"][0][0]
            pd = b0["_pd"]
            boxes = [l.bbox() for b, l in e["_lines"] if b["_pd"] is pd]
            r = {"id": "R%d" % i, "label": label, "text": text, "page": pages[0], "pages": pages,
                 "bbox": self.unbox(pd, union(boxes)), "block_ids": sorted(set(b["id"] for b, _ in e["_lines"]))}
            d = RE_DOI.search(text)
            if d:
                r["doi"] = d.group(1).rstrip(".,;")
            a = RE_ARXIV.search(text)
            if a:
                r["arxiv"] = a.group(1)
            y = RE_YEAR.findall(text)
            if y:
                r["year"] = y[-1] if len(y) == 1 else y[0]
            refs.append(r)
        for b in rb:
            b["type"] = "reference"
        return refs

    def collect_tables(self, blocks):
        out = []
        by_unit = {}
        for b in blocks:
            by_unit.setdefault(id(b["_unit"]), []).append(b)
        k = 0
        for pd in self.p.pages:
            for t in pd.tables:
                k += 1
                cap = t.get("caption_unit")
                capb = by_unit.get(id(cap), [None])[0] if cap else None
                tb = by_unit.get(id(t.get("unit")), [None])[0] if t.get("unit") else None
                g = t.get("grid")
                entry = {"id": "T%d" % k, "label": cap.meta.get("label") if cap else None,
                         "number": cap.meta.get("num") if cap else None, "page": pd.pno,
                         "block_id": tb["id"] if tb else None, "bbox": self.unbox(pd, t.get("box")),
                         "caption": {"block_id": capb["id"], "text": capb["text"], "bbox": capb.get("bbox")} if capb else None,
                         "method": t.get("method"), "image_table": t.get("image_table", False),
                         "notes": list(t.get("notes") or [])}
                if g:
                    cells = []
                    for c in g["cells"]:
                        cc = dict(c)
                        if pd.xf and c.get("bbox"):
                            cc["bbox"] = self.unbox(pd, c["bbox"])
                        cells.append(cc)
                    entry.update({"n_rows": g["n_rows"], "n_cols": g["n_cols"], "header_rows": g["header_rows"],
                                  "confidence": g["confidence"], "cells": cells})
                    entry["markdown"] = table_markdown(g)
                    entry["html"] = table_html(g)
                    if t.get("ocr_conf") is not None:
                        entry["ocr_conf"] = t["ocr_conf"]
                else:
                    entry.update({"n_rows": 0, "n_cols": 0, "header_rows": 0, "confidence": 0.0, "cells": [],
                                  "markdown": "", "html": ""})
                if t.get("note_unit") is not None:
                    nb = by_unit.get(id(t["note_unit"]), [])
                    entry["table_notes"] = [{"block_id": x["id"], "text": x["text"]} for x in nb]
                if tb:
                    tb["table_id"] = entry["id"]
                    tb["text"] = "\n".join(" | ".join(r) for r in grid_to_matrix(g)) if g else ""
                    tb["label"] = entry["label"]
                if capb:
                    capb["table_id"] = entry["id"]
                entry["_box"] = t.get("box")
                entry["_pd"] = pd
                out.append(entry)
        # cross-page continuation: same label, or captionless table at top of next page
        for a, b in zip(out, out[1:]):
            if b["page"] != a["page"] + 1 or not a.get("_box") or not b.get("_box"):
                continue
            pa = a["_pd"]
            same_label = a.get("label") and a.get("label") == b.get("label")
            cont_caption = b.get("caption") and re.search(r"continu|cont\.|续", b["caption"]["text"] or "", re.I)
            bottom = a["_box"][3] > 0.7 * pa.height
            top = b["_box"][1] < 0.35 * b["_pd"].height
            if same_label or cont_caption or (b.get("label") is None and bottom and top and a["n_cols"] == b["n_cols"]):
                a["continues_to"] = b["id"]
                b["continued_from"] = a["id"]
                if b.get("label") is None:
                    b["label"] = a.get("label")
                    b["notes"].append("判定为 %s 的跨页续表" % (a.get("label") or a["id"]))
        return out

    def collect_figures(self, blocks):
        out = []
        by_unit = {}
        for b in blocks:
            by_unit.setdefault(id(b["_unit"]), []).append(b)
        k = 0
        for pd in self.p.pages:
            for f in pd.figures:
                k += 1
                cap = f.get("caption_unit")
                capb = by_unit.get(id(cap), [None])[0] if cap else None
                fb = by_unit.get(id(f.get("unit")), [None])[0] if f.get("unit") else None
                txt = " ".join(l.text for l in f.get("text_lines", []))
                e = {"id": "F%d" % k, "label": cap.meta.get("label") if cap else None,
                     "number": cap.meta.get("num") if cap else None, "page": pd.pno,
                     "block_id": fb["id"] if fb else None, "bbox": self.unbox(pd, f.get("box")),
                     "caption": {"block_id": capb["id"], "text": capb["text"], "bbox": capb.get("bbox")} if capb else None,
                     "internal_text": clip_text(txt, 600), "notes": f.get("notes", [])}
                if fb:
                    fb["figure_id"] = e["id"]
                    fb["text"] = txt
                    fb["label"] = e["label"]
                if capb:
                    capb["figure_id"] = e["id"]
                e["_box"] = f.get("box")
                e["_pd"] = pd
                out.append(e)
        return out

    def collect_equations(self, blocks):
        out = []
        k = 0
        for b in blocks:
            if b["type"] != "equation":
                continue
            k += 1
            u = b["_unit"]
            m = u.meta
            b["text"] = m.get("text", "")
            b["text_marked"] = m.get("text_marked", "")
            nums = m.get("numbers") or []
            e = {"id": "E%d" % k, "number": nums[0] if nums else None, "numbers": nums, "page": b["page"],
                 "block_id": b["id"], "bbox": b.get("bbox"), "text": m.get("text", ""),
                 "text_marked": m.get("text_marked", ""), "layout_2d": m.get("layout_2d", False),
                 "fonts": m.get("fonts", [])}
            if m.get("notes"):
                e["notes"] = m["notes"]
            b["equation_id"] = e["id"]
            b["label"] = "Eq. (%s)" % nums[0] if nums else None
            e["_box"] = u.bbox()
            e["_pd"] = b["_pd"]
            out.append(e)
        return out

    def front_matter(self, blocks):
        p = self.p
        body = p.body_size
        fm = {"title": None, "authors": [], "affiliations": [], "abstract": None, "keywords": None, "other": []}
        first = [b for b in blocks if b["page"] == min([pd.pno for pd in p.pages] or [1])]
        if not first:
            return fm
        pd = first[0]["_pd"]
        cand = [b for b in first if b["type"] in ("paragraph", "heading") and b.get("_box") and
                b["_box"][1] < 0.5 * pd.height and len(b["text"]) >= 6 and 2 <= len(b["text"].split()) <= 40 and
                not re.search(r"@|https?:|www\.|arxiv|doi\b|\bvol\.|journal|proceedings|preprint", b["text"], re.I) and
                (b.get("font_size", 0) >= 1.12 * body or (b.get("bold", 0) >= 0.8 and b.get("font_size", 0) >= body and
                                                         abs((b["_box"][0] + b["_box"][2]) / 2 - pd.width / 2) < 0.08 * pd.width))]
        title = None
        if cand:
            mx = max(b["font_size"] for b in cand)
            tb = [b for b in cand if b["font_size"] >= mx - 0.6]
            tb.sort(key=lambda b: b["_box"][1])
            title = [tb[0]]
            for b in tb[1:]:
                if b["_box"][1] - title[-1]["_box"][3] < 1.2 * b["font_size"]:
                    title.append(b)
        if title:
            for b in title:
                b["type"] = "title"
                b["role"] = "title"
                b.pop("level", None)
            fm["title"] = {"text": " ".join(b["text"] for b in title), "block_ids": [b["id"] for b in title],
                           "page": title[0]["page"], "bbox": rbox(union([self.unbox(pd, b["_box"]) for b in title]))}
        elif p.meta.get("title") and not re.match(r"^(microsoft word|untitled|\s*$)", p.meta.get("title", ""), re.I):
            fm["title"] = {"text": p.meta["title"], "source": "pdf_metadata", "page": None, "bbox": None,
                           "note": "未在版面中识别到标题，取自 PDF 元数据"}
        # blocks between title and abstract / first heading
        stop = None
        for i, b in enumerate(blocks):
            if b.get("role") in ("abstract", "abstract_heading", "keywords") or (b["type"] == "heading" and b["page"] == first[0]["page"]
                                                                                and not (title and b in title)):
                stop = i
                break
        start = blocks.index(title[-1]) + 1 if title else 0
        region = blocks[start:stop] if stop is not None else [b for b in blocks[start:] if b["page"] == first[0]["page"]][:8]
        for b in region:
            if b["type"] not in ("paragraph", "heading", "footnote"):
                continue
            t = b["text"]
            entry = {"text": t, "block_id": b["id"], "page": b["page"], "bbox": b.get("bbox")}
            if len(t.split()) >= 40 and not any(x.get("role") == "abstract" for x in blocks) and b["type"] == "paragraph":
                b["role"] = "abstract"
                b["abstract_inferred"] = True
                continue
            if re.search(r"\b(doi|arxiv|received|accepted|published|copyright|©|preprint|submitted)\b", t, re.I) and len(t) < 300:
                fm["other"].append(entry)
                b["role"] = "front_matter"
                continue
            if RE_INSTITUTION.search(t):
                fm["affiliations"].append(entry)
                b["role"] = "affiliation"
            elif b["type"] != "footnote" and len(t) < 400 and (re.search(r",| and |，|、", t) or len(t.split()) <= 6):
                fm["authors"].append(entry)
                b["role"] = "authors"
            else:
                fm["other"].append(entry)
                b["role"] = b.get("role") or "front_matter"
            if b["type"] == "heading":
                b["type"] = "paragraph"
        abs_blocks = [b for b in blocks if b.get("role") == "abstract"]
        if abs_blocks:
            fm["abstract"] = {"text": " ".join(b["text"] for b in abs_blocks), "block_ids": [b["id"] for b in abs_blocks],
                              "page": abs_blocks[0]["page"]}
            if any(b.get("abstract_inferred") for b in abs_blocks):
                fm["abstract"]["note"] = "无“Abstract”标题，按版式推断（标题后、第一节前的长段落）"
        kw = [b for b in blocks if b.get("role") == "keywords"]
        if kw:
            fm["keywords"] = {"text": kw[0]["text"], "block_id": kw[0]["id"], "page": kw[0]["page"]}
        return fm

    # -- serialization -------------------------------------------------------------
    def serialize(self, blocks, sections, refs, tables, figures, equations, front):
        p = self.p
        pages = []
        for pd in p.pages:
            swapped = bool(pd.xf) and not pd.xf.get("deskew")
            e = {"page": pd.pno, "label": pd.label or None, "printed_page": pd.printed, "width": r1(pd.width if not swapped else pd.height),
                 "height": r1(pd.height if not swapped else pd.width), "rotation": pd.rotation, "text_source": pd.source,
                 "columns": pd.columns, "n_blocks": sum(1 for b in blocks if b["page"] == pd.pno),
                 "garbled_ratio": round(pd.garbled, 3)}
            if pd.ocr:
                e["ocr"] = pd.ocr
            if pd.warnings:
                e["warnings"] = pd.warnings
            if pd.xf:
                e["content_rotation"] = pd.xf["rot"]
            pages.append(e)
        furn = []
        for pd in p.pages:
            for f in pd.furniture:
                ff = dict(f)
                ff["page"] = pd.pno
                if pd.xf and ff.get("bbox"):
                    ff["bbox"] = self.unbox(pd, ff["bbox"])
                furn.append(ff)
        footnotes = [{"id": b["id"], "page": b["page"], "text": b["text"], "bbox": b.get("bbox"),
                      "subtype": b.get("subtype", "footnote")} for b in blocks if b["type"] == "footnote"]
        out_blocks = []
        for b in blocks:
            ob = {k: v for k, v in b.items() if not k.startswith("_")}
            pd = b["_pd"]
            if pd.label:
                ob["page_label"] = pd.label
            out_blocks.append(ob)
        warnings_ = list(p.warnings)
        for pd in p.pages:
            for w in pd.warnings:
                ww = dict(w)
                ww["page"] = pd.pno
                ww.pop("trace", None)
                warnings_.append(ww)
        captions_unmatched = [b["id"] for b in blocks if b["type"] == "caption" and not b.get("table_id") and not b.get("figure_id")
                              and b.get("caption_kind") in ("Figure", "Table")]
        if captions_unmatched:
            warnings_.append({"page": None, "code": "caption_without_region",
                              "message": "以下题注未匹配到图/表区域：%s" % ", ".join(captions_unmatched[:20])})
        status = p.status
        if status == "success" and not any(b["text"] for b in blocks):
            status = "failed"
            p.status_reasons.append("未提取到任何文字（可能是扫描件且 OCR 不可用）")
        ocr_pages = [pd.pno for pd in p.pages if pd.source == "ocr"]
        if ocr_pages:
            warnings_.append({"page": None, "code": "ocr_structure_approximate",
                              "message": "第 %s 页为 OCR 结果：文字按置信度标注（ocr_conf / low_conf_words），公式与表格结构仅为近似，"
                                         "关键数值请对照 crops/ 或原页图像核对" % ",".join(map(str, ocr_pages[:20]))})
        res = {
            "schema": SCHEMA,
            "parser": {"name": "parse_pdf.py", "version": VERSION, "backend": p.backend,
                       "backend_version": str(p.backend_version), "ocr_engine": (p.tess or {}).get("version") if ocr_pages else None,
                       "ocr_lang": p.ocr_lang_used if ocr_pages else None,
                       "options": {"ocr": p.ocr_mode, "lang": p.lang, "pages": p.page_sel, "dpi": p.dpi},
                       "elapsed_s": round(time.time() - p.t0, 2), "created": now_iso()},
            "source": {"path": p.path, "file_name": os.path.basename(p.path),
                       "sha256": sha256_file(p.path) if os.path.exists(p.path) else None,
                       "bytes": os.path.getsize(p.path) if os.path.exists(p.path) else None,
                       "pages_total": getattr(p, "n_total", len(p.pages)), "pages_parsed": [pd.pno for pd in p.pages],
                       "encrypted": p.encrypted, "metadata": p.meta},
            "coordinate_system": COORDS,
            "status": status,
            "status_reasons": p.status_reasons,
            "stats": {"body_font_size": p.body_size, "body_font": p.body_font, "n_blocks": len(blocks),
                      "n_sections": len(sections), "n_tables": len(tables), "n_figures": len(figures),
                      "n_equations": len(equations), "n_references": len(refs), "n_footnotes": len(footnotes),
                      "ocr_pages": ocr_pages},
            "warnings": warnings_,
            "pages": pages,
            "front_matter": front,
            "outline_pdf": [{"level": l, "title": t, "page": pg} for l, t, pg in (p.toc or [])],
            "sections": sections,
            "blocks": out_blocks,
            "tables": [{k: v for k, v in t.items() if not k.startswith("_")} for t in tables],
            "figures": [{k: v for k, v in f.items() if not k.startswith("_")} for f in figures],
            "equations": [{k: v for k, v in e.items() if not k.startswith("_")} for e in equations],
            "footnotes": footnotes,
            "references": refs,
            "furniture": furn,
        }
        self.res = res
        self.tables_int, self.figures_int, self.eq_int = tables, figures, equations
        return res


# ---------------------------------------------------------------------------
# writing outputs
# ---------------------------------------------------------------------------
def render_markdown(res):
    out = []
    src = res["source"]
    out.append("<!-- source: %s | pages: %s | parser: parse_pdf.py %s (%s) | status: %s -->" %
               (src.get("file_name"), src.get("pages_total"), VERSION, res["parser"]["backend"], res["status"]))
    out.append("<!-- anchors like [p3:b12] = block id in document.json (page 3, block 12); "
               "'python3 parse_pdf.py show --block p3:b12' prints its bbox and lines -->")
    tables = {t["id"]: t for t in res["tables"]}
    eqs = {e["id"]: e for e in res["equations"]}
    figs = {f["id"]: f for f in res["figures"]}
    by_id = {b["id"]: b for b in res["blocks"]}
    cur_page = None
    skip = set()
    for b in res["blocks"]:
        if b["id"] in skip:
            continue
        if b["page"] != cur_page:
            cur_page = b["page"]
            lab = next((p.get("label") for p in res["pages"] if p["page"] == cur_page), None)
            out.append("\n<!-- page %d%s -->" % (cur_page, (' (label "%s")' % lab) if lab else ""))
        t = b["type"]
        a = "[%s]" % b["id"]
        text = b.get("text", "")
        if t == "title":
            out.append("\n# %s %s\n" % (text, a))
        elif t == "heading":
            lvl = min(6, (b.get("level") or 1) + 1)
            out.append("\n%s %s %s\n" % ("#" * lvl, text, a))
        elif t == "paragraph" or t == "list_item" or t == "code":
            chain = [b]
            nb = b
            while nb.get("continues_to") and nb["continues_to"] in by_id:
                nb = by_id[nb["continues_to"]]
                chain.append(nb)
                skip.add(nb["id"])
            if len(chain) > 1:
                aa = "[%s]" % "+".join(x["id"] for x in chain)
                txt = chain[0]["text"]
                for x in chain[1:]:
                    if txt.endswith("-") and x["text"][:1].islower():
                        txt = txt[:-1] + x["text"]
                    else:
                        txt = txt + " " + x["text"]
                out.append("%s %s\n" % (aa, txt))
            else:
                role = b.get("role")
                pre = {"authors": "(authors) ", "affiliation": "(affiliation) ", "abstract": "", "keywords": "",
                       "front_matter": "(front matter) "}.get(role, "")
                if t == "list_item":
                    out.append("- %s %s" % (a, text))
                elif t == "code":
                    out.append("%s\n```\n%s\n```\n" % (a, "\n".join(l["text"] for l in b.get("lines", []))))
                else:
                    out.append("%s %s%s\n" % (a, pre, text))
        elif t == "caption":
            out.append("%s (caption) %s\n" % (a, text))
        elif t == "table":
            tt = tables.get(b.get("table_id"))
            if tt:
                out.append("%s (table %s%s, %d×%d, conf %.2f)\n" % (a, tt["id"], (": " + tt["label"]) if tt.get("label") else "",
                                                               tt.get("n_rows", 0), tt.get("n_cols", 0), tt.get("confidence", 0)))
                if tt.get("markdown"):
                    out.append(tt["markdown"] + "\n")
            else:
                out.append("%s (table)\n" % a)
        elif t == "table_note":
            out.append("%s (table note) %s\n" % (a, text))
        elif t == "figure":
            ff = figs.get(b.get("figure_id"))
            lab = ff.get("label") if ff else None
            out.append("%s (figure%s; bbox %s; internal text: %s)\n" % (a, (" " + lab) if lab else "",
                                                                       b.get("bbox"), clip_text(text, 200) or "—"))
        elif t == "equation":
            e = eqs.get(b.get("equation_id"))
            num = (" (%s)" % ", ".join(e["numbers"])) if e and e.get("numbers") else ""
            out.append("%s (equation%s) $$ %s $$\n" % (a, num, b.get("text_marked") or text))
        elif t == "footnote":
            out.append("%s (%s) %s\n" % (a, b.get("subtype", "footnote"), text))
        elif t == "reference":
            out.append("%s (reference block) %s\n" % (a, text))
        else:
            out.append("%s %s\n" % (a, text))
    if res.get("references"):
        out.append("\n<!-- parsed reference entries -->")
        for r in res["references"]:
            out.append("- [%s] (p%d) %s" % (r["id"], r["page"], r["text"]))
    return "\n".join(out) + "\n"


def render_summary(res, max_items=40):
    L = []
    src = res["source"]
    st = res["stats"]
    L.append("FILE: %s  (%s pages, sha256 %s…)" % (src["file_name"], src["pages_total"], (src.get("sha256") or "")[:12]))
    L.append("STATUS: %s%s" % (res["status"], ("  — " + "; ".join(res["status_reasons"])) if res["status_reasons"] else ""))
    L.append("BACKEND: %s %s | OCR pages: %s | body font %.1fpt" % (res["parser"]["backend"], res["parser"]["backend_version"],
                                                                  st["ocr_pages"] or "none", st["body_font_size"]))
    cols = collections.Counter(p["columns"] for p in res["pages"])
    L.append("LAYOUT: " + ", ".join("%d page(s) with %d column(s)" % (n, c) for c, n in sorted(cols.items())))
    L.append("COUNTS: %d blocks, %d sections, %d tables, %d figures, %d equations, %d references, %d footnotes, %d furniture items removed" %
             (st["n_blocks"], st["n_sections"], st["n_tables"], st["n_figures"], st["n_equations"], st["n_references"],
              st["n_footnotes"], len(res["furniture"])))
    fm = res["front_matter"]
    if fm.get("title"):
        L.append("TITLE: %s  [%s]" % (clip_text(fm["title"]["text"], 200), ",".join(fm["title"].get("block_ids", [])) or fm["title"].get("source")))
    for a in fm.get("authors", [])[:4]:
        L.append("AUTHORS: %s [%s]" % (clip_text(a["text"], 200), a["block_id"]))
    for a in fm.get("affiliations", [])[:4]:
        L.append("AFFIL: %s [%s]" % (clip_text(a["text"], 200), a["block_id"]))
    if fm.get("abstract"):
        L.append("ABSTRACT: %s [%s]" % (clip_text(fm["abstract"]["text"], 300), ",".join(fm["abstract"]["block_ids"][:4])))
    if fm.get("keywords"):
        L.append("KEYWORDS: %s [%s]" % (clip_text(fm["keywords"]["text"], 200), fm["keywords"]["block_id"]))
    L.append("OUTLINE:")
    for s in res["sections"][:80]:
        L.append("  %s%s %s  (p%d, %s, %s)" % ("  " * (s["level"] - 1), s.get("number") or "", clip_text(s["title"], 90),
                                             s["page"], s["block_id"], s["id"]))
    if len(res["sections"]) > 80:
        L.append("  … %d more" % (len(res["sections"]) - 80))
    L.append("TABLES:")
    for t in res["tables"][:max_items]:
        L.append("  %s %s p%d %dx%d conf=%.2f %s caption=%s" % (t["id"], t.get("label") or "(no caption)", t["page"], t.get("n_rows", 0),
                                                              t.get("n_cols", 0), t.get("confidence", 0), t.get("block_id"),
                                                              clip_text((t.get("caption") or {}).get("text", ""), 90)))
    L.append("FIGURES:")
    for f in res["figures"][:max_items]:
        L.append("  %s %s p%d bbox=%s caption=%s" % (f["id"], f.get("label") or "(no caption)", f["page"], f.get("bbox"),
                                                   clip_text((f.get("caption") or {}).get("text", ""), 90)))
    L.append("EQUATIONS: " + ", ".join("%s%s@p%d" % (e["id"], ("(" + e["number"] + ")") if e.get("number") else "", e["page"])
                                       for e in res["equations"][:60]))
    if res["references"]:
        L.append("REFERENCES: %d entries, first: %s" % (len(res["references"]), clip_text(res["references"][0]["text"], 120)))
    if res["warnings"]:
        L.append("WARNINGS:")
        for w in res["warnings"][:25]:
            L.append("  [p%s] %s: %s" % (w.get("page") if w.get("page") is not None else "-", w["code"], clip_text(w["message"], 200)))
    return "\n".join(L) + "\n"


def structure_view(res):
    fm = res["front_matter"]
    return {
        "schema": SCHEMA + "/structure",
        "source": {k: res["source"][k] for k in ("file_name", "sha256", "pages_total")},
        "status": res["status"], "status_reasons": res["status_reasons"],
        "title": fm.get("title"), "authors": fm.get("authors"), "affiliations": fm.get("affiliations"),
        "abstract": fm.get("abstract"), "keywords": fm.get("keywords"),
        "sections": res["sections"],
        "figures": [{k: f.get(k) for k in ("id", "label", "page", "bbox", "caption", "block_id")} for f in res["figures"]],
        "tables": [{k: t.get(k) for k in ("id", "label", "page", "bbox", "caption", "n_rows", "n_cols", "header_rows",
                                          "confidence", "block_id", "markdown", "continued_from", "continues_to")}
                   for t in res["tables"]],
        "equations": [{k: e.get(k) for k in ("id", "number", "page", "bbox", "text_marked", "block_id")} for e in res["equations"]],
        "footnotes": res["footnotes"],
        "references": [{k: r.get(k) for k in ("id", "label", "text", "page", "doi", "arxiv", "year")} for r in res["references"]],
        "furniture_removed": res["furniture"],
        "warnings": res["warnings"],
    }


def write_outputs(parser, res):
    out = parser.out_dir
    os.makedirs(out, exist_ok=True)
    tdir = os.path.join(out, "tables")
    cdir = os.path.join(out, "crops")
    if os.path.isdir(tdir):
        shutil.rmtree(tdir, ignore_errors=True)
    if res["tables"]:
        os.makedirs(tdir, exist_ok=True)
        import csv
        for t in res["tables"]:
            base = os.path.join(tdir, t["id"])
            with open(base + ".md", "w", encoding="utf-8") as f:
                f.write("%s %s (page %d, bbox %s)\n\n" % (t["id"], t.get("label") or "", t["page"], t.get("bbox")))
                if t.get("caption"):
                    f.write("Caption [%s]: %s\n\n" % (t["caption"]["block_id"], t["caption"]["text"]))
                f.write((t.get("markdown") or "(no cells recovered)") + "\n")
                for n in t.get("notes", []):
                    f.write("\n> note: %s" % n)
            with open(base + ".html", "w", encoding="utf-8") as f:
                f.write(t.get("html") or "<table></table>")
            if t.get("n_rows"):
                m = grid_to_matrix(t)
                with open(base + ".csv", "w", encoding="utf-8", newline="") as f:
                    csv.writer(f).writerows(m)
    # crops for tables / figures / equations
    if parser.want_crops and parser.backend in ("pymupdf", "image") or (parser.want_crops and have_module("pypdfium2")):
        try:
            if os.path.isdir(cdir):
                shutil.rmtree(cdir, ignore_errors=True)
            os.makedirs(cdir, exist_ok=True)
            items = []
            for t in res["tables"]:
                if t.get("bbox"):
                    items.append(("table", t))
            for f in res["figures"]:
                if f.get("bbox"):
                    items.append(("figure", f))
            for e in res["equations"]:
                if e.get("bbox"):
                    items.append(("equation", e))
            for kind, it in items[:120]:
                bb = it["bbox"]
                pad = 3
                clip = (max(0, bb[0] - pad), max(0, bb[1] - pad), bb[2] + pad, bb[3] + pad)
                dpi = 150 if kind != "equation" else 200
                img = parser.render(it["page"], dpi, clip=clip)
                name = "%s_p%d_%s.png" % (kind, it["page"], it["id"])
                img.save(os.path.join(cdir, name))
                it["crop"] = "crops/" + name
        except Exception as e:
            res["warnings"].append({"page": None, "code": "crop_failed", "message": "裁剪预览图失败：%r" % (e,)})
    with open(os.path.join(out, "document.json"), "w", encoding="utf-8") as f:
        json.dump(res, f, ensure_ascii=False, indent=1)
    with open(os.path.join(out, "document.md"), "w", encoding="utf-8") as f:
        f.write(render_markdown(res))
    with open(os.path.join(out, "summary.txt"), "w", encoding="utf-8") as f:
        f.write(render_summary(res))
    with open(os.path.join(out, "structure.json"), "w", encoding="utf-8") as f:
        json.dump(structure_view(res), f, ensure_ascii=False, indent=1)


def parse_file(path, out_dir=None, **kw):
    p = PDFParser(path, out_dir=out_dir, **kw)
    return p.run()


# ---------------------------------------------------------------------------
# helpers shared with parse_pdf.py
# ---------------------------------------------------------------------------
def find_key(obj, keys):
    if isinstance(obj, dict):
        for k in keys:
            if k in obj:
                return obj[k]
        for v in obj.values():
            r = find_key(v, keys)
            if r is not None:
                return r
    elif isinstance(obj, list):
        for v in obj:
            r = find_key(v, keys)
            if r is not None:
                return r
    return None


def contract_fields(contract):
    if contract is None:
        return []
    if isinstance(contract, str):
        s = contract.strip()
        try:
            return contract_fields(json.loads(s))
        except Exception:
            names = re.findall(r"`([A-Za-z_][\w\-]*)`", s) or re.findall(r"^\s*[-*]\s*([A-Za-z_][\w\-]*)\s*[:：]", s, re.M)
            if not names:
                names = [x.strip() for x in re.split(r"[,，;\n]", s) if re.fullmatch(r"[A-Za-z_][\w\-]*", x.strip())]
            return list(dict.fromkeys(names))
    if isinstance(contract, list):
        names = []
        for it in contract:
            if isinstance(it, str):
                names.append(it)
            elif isinstance(it, dict):
                n = it.get("name") or it.get("field") or it.get("key") or it.get("id")
                if isinstance(n, str):
                    names.append(n)
        return list(dict.fromkeys(names))
    if isinstance(contract, dict):
        if isinstance(contract.get("properties"), dict):
            return list(contract["properties"].keys())
        for k in ("fields", "required_fields", "output_fields", "keys"):
            if k in contract:
                return contract_fields(contract[k])
        if isinstance(contract.get("required"), list) and all(isinstance(x, str) for x in contract["required"]):
            return list(contract["required"])
        return [k for k in contract.keys() if k not in ("type", "description", "additionalProperties", "$schema", "title")]
    return []


def safe_stem(path, used):
    s = re.sub(r"[^\w.\-]+", "_", os.path.splitext(os.path.basename(path))[0])[:60] or "doc"
    base = s
    k = 2
    while s in used:
        s = "%s_%d" % (base, k)
        k += 1
    used.add(s)
    return s


def _wrap(text, width, font, size, fz):
    words = text.split()
    lines, cur = [], ""
    for w in words:
        t = (cur + " " + w).strip()
        if fz.get_text_length(t, fontname=font, fontsize=size) <= width:
            cur = t
        else:
            lines.append(cur)
            cur = w
    if cur:
        lines.append(cur)
    return lines


# =============================================================================
#  TRANSLATION LAYER  —  段落清点 · 术语表执行 · 保护项核对 · 双语对照 · 结果合同
# =============================================================================
TP_VERSION = "1.0.1"
TP_SCHEMA = "sci-translate/1.0"

# ---------------------------------------------------------------------------
# super/subscripts, canonical text
# ---------------------------------------------------------------------------
SUP_SRC, SUP_DST = "0123456789+-=()ni", "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ⁿⁱ"
SUB_SRC, SUB_DST = "0123456789+-=()aehijklmnoprstuvx", "₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎ₐₑₕᵢⱼₖₗₘₙₒₚᵣₛₜᵤᵥₓ"
SUP_MAP = dict(zip(SUP_SRC, SUP_DST))
SUP_MAP["−"] = "⁻"
SUB_MAP = dict(zip(SUB_SRC, SUB_DST))
SUB_MAP["−"] = "₋"
SUP_INV = {v: k for k, v in SUP_MAP.items() if k != "−"}
SUB_INV = {v: k for k, v in SUB_MAP.items() if k != "−"}
RE_SUP_RUN = re.compile("[%s]+" % re.escape("".join(SUP_INV)))
RE_SUB_RUN = re.compile("[%s]+" % re.escape("".join(SUB_INV)))


def scripts_to_unicode(s):
    """'10^{19}' -> '10¹⁹', 'x_{i}' -> 'xᵢ'; keeps ^{...} when a glyph has no Unicode form."""
    def rep(m):
        table = SUP_MAP if m.group(1) == "^" else SUB_MAP
        body = m.group(2)
        if body and all(c in table for c in body):
            return "".join(table[c] for c in body)
        return m.group(0)
    return re.sub(r"([\^_])\{([^{}]{1,16})\}", rep, s or "")


def canon(s):
    """Canonical text for deterministic comparison (scripts, width, dashes, quotes, spaces)."""
    s = s or ""
    s = RE_SUP_RUN.sub(lambda m: "^" + "".join(SUP_INV[c] for c in m.group(0)), s)
    s = RE_SUB_RUN.sub(lambda m: "_" + "".join(SUB_INV[c] for c in m.group(0)), s)
    s = re.sub(r"([\^_])\{([^{}]{1,16})\}", r"\1\2", s)
    s = unicodedata.normalize("NFKC", clean_text(s))
    for a, b in (("−", "-"), ("–", "-"), ("—", " "), ("――", " "), ("‐", "-"), ("‑", "-"), ("‒", "-"), ("【", "["), ("】", "]"),
                 ("〔", "["), ("〕", "]"), ("“", '"'), ("”", '"'), ("‘", "'"), ("’", "'"), ("·", "·")):
        s = s.replace(a, b)
    s = re.sub(r"\s+", " ", s)
    return s.strip()


def nospace(s):
    return re.sub(r"\s+", "", s or "")


def cjk_ratio(text):
    t = re.sub(r"\s+", "", text or "")
    if not t:
        return 0.0
    return sum(1 for c in t if is_cjk(c)) / float(len(t))


def latin_letters(text):
    return sum(1 for c in (text or "") if ("A" <= c <= "Z") or ("a" <= c <= "z"))


def word_count(text, lang=None):
    """English-word equivalents (CJK characters / 1.6)."""
    t = text or ""
    cj = sum(1 for c in t if is_cjk(c))
    en = len(re.findall(r"[A-Za-z]+(?:['’\-][A-Za-z]+)*|\d+(?:\.\d+)?", t))
    return int(round(en + cj / 1.6))


# ---------------------------------------------------------------------------
# languages
# ---------------------------------------------------------------------------
LANG_ALIASES = {
    "en": ("en", "eng", "english", "英文", "英语", "en-us", "en-gb", "en_us"),
    "zh": ("zh", "zh-cn", "zh_cn", "zh-hans", "chinese", "中文", "汉语", "简体中文", "简体", "chs", "cn", "simplified chinese",
           "mandarin", "zh-tw", "繁体中文"),
    "ja": ("ja", "jp", "japanese", "日文", "日语"),
    "de": ("de", "german", "deutsch", "德文", "德语"),
    "fr": ("fr", "french", "français", "法文", "法语"),
    "ko": ("ko", "korean", "韩文", "韩语"),
    "es": ("es", "spanish", "español", "西班牙语"),
    "ru": ("ru", "russian", "俄文", "俄语"),
}
LANG_LABEL = {"en": "English", "zh": "简体中文", "ja": "日本語", "de": "Deutsch", "fr": "Français", "ko": "한국어",
              "es": "Español", "ru": "Русский"}


def norm_lang(v):
    if not isinstance(v, str):
        return None
    s = v.strip().lower()
    for code, names in LANG_ALIASES.items():
        if s in names or s.split("-")[0] in names or s.split("_")[0] in names:
            return code
    for code, names in LANG_ALIASES.items():
        if any(n in s for n in names if len(n) >= 4 or is_cjk(n[:1])):
            return code
    return None


def text_lang(text):
    t = text or ""
    if re.search(r"[぀-ヿ]", t) and cjk_ratio(t) > 0.15:
        return "ja"
    if re.search(r"[가-힯]", t):
        return "ko"
    if cjk_ratio(t) > 0.2:
        return "zh"
    if re.search(r"[а-яА-Я]{3,}", t):
        return "ru"
    return "en"


# ---------------------------------------------------------------------------
# sentence splitting
# ---------------------------------------------------------------------------
EN_ABBR = set("e.g i.e et al fig figs eq eqs sec secs ref refs vs cf approx no nos dr mr mrs ms prof inc ltd jr st etc "
              "resp tab tabs ch chap vol pp ed eds univ dept est min max avg std var viz ca resp approx incl corr "
              "suppl fn".split())


def split_sentences(text, lang):
    t = (text or "").strip()
    if not t:
        return []
    if lang in ("zh", "ja") or cjk_ratio(t) > 0.3:
        parts = re.split(r"(?<=[。！？!?])(?![”’」』）)\]])", t)
        return [p.strip() for p in parts if p.strip()]
    out, start = [], 0
    for m in re.finditer(r"[.!?][\"”’)\]]*[¹²³⁴⁵⁶⁷⁸⁹⁰*†‡§]*\s+(?=[A-Z0-9“\"(\[¹²³⁴⁵⁶⁷⁸⁹⁰†‡*§])|(?<=[.!?])[¹²³⁴⁵⁶⁷⁸⁹⁰†‡]+\s*(?=[A-Z])", t):
        head = t[start:m.start() + 1]
        w = re.search(r"([A-Za-z]+)\.$", head)
        if w and (w.group(1).lower() in EN_ABBR or (len(w.group(1)) == 1 and w.group(1).isupper())):
            continue
        if re.search(r"(?:^|\s)(?:Fig(?:ure)?s?|Tab(?:le)?s?|Eqs?|Equation|Sec(?:tion)?|Alg(?:orithm)?|Appendix|Chapter)\.?\s*"
                     r"[A-Z]?\d+(?:\.\d+)*[a-z]?\.$", head) or re.fullmatch(r"\s*\d+(?:\.\d+)*\.", head):
            continue
        out.append(t[start:m.end()].strip())
        start = m.end()
    out.append(t[start:].strip())
    return [s for s in out if s]


# ---------------------------------------------------------------------------
# relation markers (negation / modality / quantity / causal / contrast / condition)
# ---------------------------------------------------------------------------
REL_NAMES = {"negation": "否定", "neg_lexical": "否定（词汇性）", "modality": "情态/推测", "quantity": "数量限定",
             "causal": "因果", "contrast": "转折/让步", "condition": "条件"}
NEG_PREFIX_EN = re.compile(r"\b(?:un|in|im|ir|il|non|dis|mis)-?[a-z]{3,}|\b[a-z]{3,}-?(?:less|free)\b", re.I)
REL_LEX = {
    "en": {
        "negation": r"\b(?:not(?!\s+(?:only|just|merely|simply)\b)|no|never|none|nor|neither|cannot|can't|don't|doesn't|didn't|isn't|aren't|wasn't|"
                    r"weren't|won't|wouldn't|shouldn't|couldn't|without|fail(?:s|ed)? to|unable|"
                    r"impossible|nothing|nobody|no longer)\b",
        "neg_lexical": r"\b(?:lack(?:s|ed|ing)?|hardly|barely|rarely|seldom|absence of|absent)\b",
        "modality": r"\b(?:may|might|could|possibly|likely|unlikely|probably|perhaps|presumably|suggest(?:s|ed)?|"
                    r"appear(?:s|ed)? to|seem(?:s|ed)? to|potentially|tend(?:s|ed)? to|putative(?:ly)?|speculate)\b",
        "quantity": r"\b(?:(?:about|around|over|under|nearly|almost|roughly|approximately|up to|at least|at most|more than|"
                    r"less than|fewer than|below|above|exceed(?:s|ed|ing)?)\s*~?\s*\d|only|merely|solely|exactly|slightly|"
                    r"significantly|substantially|considerably|marginally|mainly|mostly|largely|primarily)\b",
        "causal": r"\b(?:because|due to|owing to|(?<!have )(?<!has )(?<!had )(?<!ever )since(?!\s+(?:then|\d))|thus|therefore|hence|consequently|as a result|so that|thereby|"
                  r"lead(?:s|ing)? to|led to|result(?:s|ed|ing)? in|caus(?:e|es|ed|ing)|attributed to|account(?:s|ed)? for)\b",
        "contrast": r"\b(?:although|though|however|but|whereas|despite|in spite of|nevertheless|nonetheless|"
                    r"in contrast|on the other hand|instead|rather than|unlike|even if|even though)\b|"
                    r"\bwhile\b(?!\s+(?:\w+ing|also|at|in|on|during|under|with)\b)",
        "condition": r"\b(?:if|unless|provided that|as long as|only if|whenever|in case(?! of))\b",
    },
    "zh": {
        "negation": r"不|没|未|非|否|勿|莫|无(?!论)|并非|绝非",
        "neg_lexical": r"难以|缺乏|缺少|很少|鲜有|罕有",
        "modality": r"可能|或许|也许|大概|似乎|看来|表明|提示|推测|倾向于|潜在|有望|或可",
        "quantity": r"约|大约|左右|将近|接近|几乎|最多|至多|至少|超过|多于|少于|低于|高于|不足|仅|只有|只|仅仅|恰好|略|稍|"
                    r"显著|明显|大幅|主要|大多|大部分|高达|多达|可达|很大程度|基本上|大致|大体|单凭|完全|充分|得多|远远|大大|极大|以上|以下|以内|不到|逾",
        "causal": r"因为|由于|因此|所以|从而|故而|导致|使得|致使|因而|于是|以便|归因于|源于|引起|造成|引发|所致|凭借|得益于|带来|促成|促使|因",
        "contrast": r"虽然|尽管|然而|但是|但|却|不过|相反|反而|即使|而非|而不是|与之不同|相比之下|(?<![从因进然])而(?![且后言已])",
        "condition": r"如果|若|假如|除非|只要|只有|一旦|倘若",
    },
}
ZH_NONNEG = ("而不是", "而非", "不但", "是否", "能否", "可否", "与否", "否则", "不同", "不断", "不仅", "不只", "不少", "不久", "不过", "非常", "无论", "非线性", "非负", "非零", "无监督", "无偏",
             "无穷", "无限", "不变", "非对称", "非参数", "未来", "无损", "并非仅", "不论", "无序", "非平稳", "无数")
REL_RX = {lang: {k: re.compile(v, re.I) for k, v in d.items()} for lang, d in REL_LEX.items()}
# extra words that count as evidence on the TARGET side only (loose equivalents; they never trigger a check)
REL_EVIDENCE = {
    "en": {"quantity": r"\b(?:most|majority|minority|few|little|many|much|numerous|several|almost|nearly|approximately|about|"
                       r"around|roughly|up to|at most|at least|over|under|more than|less than|fewer|far|greatly|largely|considerably)\b",
           "modality": r"\b(?:would|could|might|may|possible|possibly|potential(?:ly)?|suggest\w*|indicat\w*|hypothes\w*|"
                       r"expect\w*|seem\w*|appear\w*|likely|presumabl\w*|perhaps)\b",
           "causal": r"\b(?:so|since|given|lead\w*|led|result\w*|owing|thanks to|because of|therefore|thus|hence|cause\w*|"
                     r"enabl\w*|allow\w*|driv\w*)\b",
           "contrast": r"\b(?:while|yet|still|whereas|but|however|although|though|instead|despite|rather|except|unlike|albeit)\b",
           "condition": r"\b(?:when|whenever|once|provided|assuming|given that|in case|only if|if)\b",
           "negation": r"\b(?:non-?\w+|un\w+|in\w+able|lack\w*|absen\w+|fail\w*|neither|nor|without|free of|\w+-free)\b"},
    "zh": {"quantity": r"最|多数|少数|一些|许多|很多|大量|绝大|约|近乎|接近|超出|有余|左右|上下",
           "modality": r"可能|或许|也许|大概|恐怕|似乎|看来|估计|预计|预期|假设|推测|有望|应该|应当|可以|能够|或可|未必|不一定",
           "causal": r"因|故|致使|使得|让|令|为了|结果|源于|基于|鉴于|所以|于是|以致|以便",
           "contrast": r"而|但|却|然而|虽然|虽|尽管|不过|只是|反之|相比|除了|除|不同于|与[^，。；]{1,90}?不同|有别于|区别于",
           "condition": r"当|则|一旦|只要|若|如果|假如|假定|假设|只有|时[，,]",
           "negation": r"无|非|未|难|缺|免|勿|否|别|毋"},
}
REL_EV_RX = {lang: {k: re.compile(v, re.I) for k, v in d.items()} for lang, d in REL_EVIDENCE.items()}


def rel_hits(text, lang, evidence=False):
    if lang not in REL_RX:
        return {}
    raw = text or ""
    t = raw
    if lang == "zh":
        for w in ZH_NONNEG:
            t = t.replace(w, " " * len(w))
    out = {}
    for k, rx in REL_RX[lang].items():
        ms = [m.group(0) for m in rx.finditer(t if k in ("negation", "neg_lexical") else raw)]
        if ms:
            out[k] = ms
    if evidence:
        for k, rx in REL_EV_RX.get(lang, {}).items():
            ms = [m.group(0) for m in rx.finditer(text or "")]
            if ms:
                out.setdefault(k, []).extend(ms)
    return out


def rel_compare(src, tgt, sl, tl):
    """Relation markers compared sentence by sentence when the sentence counts match, else per paragraph.
    Returns ([(category, sentence_index or None, hits, 'lost'|'added')], aligned)."""
    ss, ts = split_sentences(src, sl), split_sentences(tgt, tl)
    aligned = len(ss) == len(ts) and len(ss) > 1
    pairs = list(zip(ss, ts)) if aligned else [(src, tgt)]
    out = []
    for k, (a, b) in enumerate(pairs):
        ra, rb = rel_hits(a, sl), rel_hits(b, tl, evidence=True)
        rb_strict = rel_hits(b, tl)
        idx = k if aligned else None
        for cat in REL_NAMES:
            if cat not in ra:
                continue
            if cat == "neg_lexical":
                if "negation" in ra or "negation" in rb or "neg_lexical" in rb:
                    continue
            elif cat == "negation":
                if "negation" in rb_strict:
                    continue
            elif cat in rb:
                continue
            out.append((cat, idx, ra[cat], "lost"))
        if aligned and "negation" in rb_strict and "negation" not in ra and "neg_lexical" not in ra:
            if not (sl == "en" and NEG_PREFIX_EN.search(a)):
                out.append(("negation", idx, rb_strict["negation"], "added"))
    return out, aligned


ANAPHORA_EN = re.compile(r"^(?:It|Its|This|These|Those|That|They|Their|Them|Such|The former|The latter|Both)\b")
EXPLETIVE_IT = re.compile(r"^It\s+(?:is|was|has\s+been|seems|appears|remains|becomes|would\s+be|will\s+be|can\s+be|may\s+be)\s+"
                          r"(?:\w+\s+){0,3}?(?:to|that|whether|how|if)\b")
ANAPHORA_ZH = re.compile(r"^(?:其|该|此|这|这些|那些|它|它们|前者|后者|二者|两者)")


# ---------------------------------------------------------------------------
# protected items (numbers, units, citations, references, identifiers, math, urls)
# ---------------------------------------------------------------------------
UNIT_EQ = {
    "%": ["%", "％", "百分"], "‰": ["‰"], "ms": ["ms", "毫秒"], "μs": ["μs", "us", "微秒"], "ns": ["ns", "纳秒"],
    "s": ["s", "秒"], "sec": ["sec", "s", "秒"], "min": ["min", "分钟"], "h": ["h", "小时"], "hr": ["hr", "h", "小时"],
    "hrs": ["hrs", "h", "小时"], "d": ["d", "天"], "Hz": ["Hz", "赫兹"], "kHz": ["kHz", "千赫"], "MHz": ["MHz", "兆赫"],
    "GHz": ["GHz", "吉赫"], "KB": ["KB", "kB"], "kB": ["kB", "KB"], "MB": ["MB"], "GB": ["GB"], "TB": ["TB"],
    "px": ["px", "像素"], "dpi": ["dpi"], "K": ["K", "开尔文"], "°C": ["°C", "℃", "摄氏度"], "°": ["°", "度"],
    "nm": ["nm", "纳米"], "μm": ["μm", "um", "微米"], "mm": ["mm", "毫米"], "cm": ["cm", "厘米"], "m": ["m", "米"],
    "km": ["km", "千米", "公里"], "μg": ["μg", "微克"], "mg": ["mg", "毫克"], "g": ["g", "克"], "kg": ["kg", "千克", "公斤"],
    "mol": ["mol", "摩尔"], "mmol": ["mmol", "毫摩尔"], "M": ["M", "mol/L"], "mM": ["mM", "毫摩尔"], "μM": ["μM", "微摩尔"],
    "nM": ["nM", "纳摩尔"], "L": ["L", "升"], "mL": ["mL", "毫升"], "μL": ["μL", "微升"], "V": ["V", "伏"],
    "mV": ["mV", "毫伏"], "kV": ["kV", "千伏"], "A": ["A", "安"], "mA": ["mA", "毫安"], "W": ["W", "瓦"],
    "mW": ["mW", "毫瓦"], "kW": ["kW", "千瓦"], "J": ["J", "焦"], "kJ": ["kJ", "千焦"], "eV": ["eV", "电子伏"],
    "keV": ["keV"], "MeV": ["MeV"], "GeV": ["GeV"], "Pa": ["Pa", "帕"], "kPa": ["kPa", "千帕"], "MPa": ["MPa", "兆帕"],
    "GPa": ["GPa", "吉帕"], "dB": ["dB", "分贝"], "Ω": ["Ω", "欧"], "N": ["N", "牛"], "FLOPs": ["FLOPs", "FLOPS"],
    "GFLOPs": ["GFLOPs", "GFLOPS"], "TFLOPs": ["TFLOPs", "TFLOPS"], "bit": ["bit", "位", "比特"], "bits": ["bits", "bit", "位"],
}
UNIT_ALT = "|".join(sorted((re.escape(u) for u in UNIT_EQ), key=len, reverse=True))
RE_P_URL = re.compile(r"(?:https?://|www\.)[^\s<>\"'，。；、）)\]]+", re.I)
RE_P_DOI = re.compile(r"\b10\.\d{4,9}/[^\s\"<>，。；、]+")
RE_P_EMAIL = re.compile(r"[\w.+\-]+@[\w\-]+(?:\.[\w\-]+)+")
RE_P_CIT = re.compile(r"\[\s*\d{1,4}(?:\s*[-,;]\s*\d{1,4})*\s*\]")
RE_P_AY_PAREN = re.compile(r"\(([^()]{2,160}?(?:19|20)\d{2}[a-z]?)\)")
RE_P_AY_NARR = re.compile(r"\b([A-Z][A-Za-z'\-]+)\s+(?:et\s+al\.?|and\s+[A-Z][A-Za-z'\-]+|&\s+[A-Z][A-Za-z'\-]+)\s*\(((?:19|20)\d{2})[a-z]?\)")
RE_P_REF_EN = re.compile(
    r"\b(Supplementary\s+(?:Fig(?:ure)?|Table)s?|Fig(?:ure)?s?|Tab(?:le)?s?|Eqs?|Equations?|Sec(?:tion)?s?|"
    r"Alg(?:orithm)?s?|Appendix|Appendices|Theorems?|Lemmas?|Corollary|Definitions?|Prop(?:osition)?s?|Chapters?)"
    r"\.?\s*~?\s*\(?\s*((?:S|[A-Z]\.)?\d+(?:\.\d+)*[a-z]?)\s*\)?"
    r"(?:\s*(?:and|,|-|to)\s*\(?((?:S)?\d+(?:\.\d+)*[a-z]?)\)?)?", re.I)
RE_P_SECT = re.compile(r"§\s*(\d+(?:\.\d+)*)")
RE_P_REF_ZH = re.compile(r"(补充图|补充表|图|表|式|公式|方程|算法|附录|定理|引理|推论|定义|命题)\s*[（(]?\s*((?:S)?[A-Z]?\d+(?:[.\-]\d+)*[a-z]?)\s*[)）]?")
RE_P_SECT_ZH = re.compile(r"第\s*(\d+(?:\.\d+)*)\s*(?:节|章|部分)|(\d+(?:\.\d+)+)\s*节")
RE_P_NUM = re.compile(r"(?<![A-Za-z0-9_.^/])(-?\d+(?:,\d{3})+(?:\.\d+)?|-?\d+(?:\.\d+)?(?:[eE]-?\d+)?)"
                      r"(?:(\s?(?:%s))(?![A-Za-z]))?" % UNIT_ALT)
RE_P_MULT = re.compile(r"(?<![A-Za-z0-9_.,])((?:\d{1,3}(?:,\d{3})+|\d+(?:\.\d+)?)[kKMBG])(?![A-Za-z0-9])")
RE_P_EXP = re.compile(r"\^-?\d+")
RE_P_IDNUM = re.compile(r"(?<![\w\-.])(?:[A-Za-z][A-Za-z]*[-_]?\d+(?:\.\d+)?[A-Za-z]*(?:[-_][A-Za-z0-9]+)*)(?![\w\-])")
RE_P_FUNC = re.compile(r"(?<![\w])[A-Za-z]{1,4}(?:_\w+)?\([A-Za-z0-9_,\s]{1,12}\)(?:\s?[-+*/=:]{1,2}\s?[A-Za-z0-9_()]+)*")
RE_P_ID = re.compile(
    r"(?<![\w\-])(?:[A-Z][a-z]+[A-Z][A-Za-z]*(?:[-_.]?[A-Za-z0-9]+)*"
    r"|[A-Z]{2,}[A-Za-z0-9]*(?:[-_/][A-Za-z0-9]+)*"
    r"|[A-Za-z]+[-_]?\d+[A-Za-z0-9]*(?:[-_.][A-Za-z0-9]+)*"
    r"|[a-z]+_[A-Za-z0-9_]+)(?![\w])")
GREEK = "αβγδεζηθικλμνξοπρστυφχψωϵϑϕϖςΓΔΘΛΞΠΣΥΦΨΩ"
MATH_OPS = "=≤≥≠≈≡±∓×÷∑∏∫√∞∂∇∈∉⊂⊆⊃⊇∪∩→←↔⇒⇔↦‖∥⊕⊗∝∼≃≅"
ID_STOP = {"AND", "OR", "THE", "OF", "IN", "FOR", "TO", "WITH", "ON", "AT", "BY", "AN", "AS", "IS", "WE", "OUR", "II",
           "III", "IV", "VI", "VII", "VIII", "IX", "XI", "XII", "OK"}
REF_LABEL_TARGETS = {
    "fig": ["图", "fig", "figure", "figs", "figures"], "table": ["表", "table", "tab", "tables"],
    "eq": ["式", "公式", "方程", "等式", "eq", "eqs", "equation", "equations"],
    "sec": ["节", "章", "部分", "section", "sec", "sections", "§", "第"], "alg": ["算法", "algorithm", "alg"],
    "app": ["附录", "appendix", "appendices"], "thm": ["定理", "theorem"], "lemma": ["引理", "lemma"],
    "cor": ["推论", "corollary"], "def": ["定义", "definition"], "prop": ["命题", "proposition", "prop"],
    "chap": ["章", "chapter"],
}
ZH_NUMERALS = {"0": "零〇", "1": "一壹", "2": "二两贰", "3": "三", "4": "四", "5": "五", "6": "六", "7": "七", "8": "八",
               "9": "九", "10": "十"}
EN_NUMWORDS = {"0": "zero|none", "1": "one|first|single|once", "2": "two|second|double|twice|both|pair", "3": "three|third",
               "4": "four|fourth", "5": "five|fifth", "6": "six|sixth", "7": "seven|seventh", "8": "eight|eighth",
               "9": "nine|ninth", "10": "ten|tenth"}


def ref_label_key(tok):
    t = tok.lower().replace(".", "").strip()
    if t.startswith("supplementary"):
        t = t.split()[-1]
    zh = {"图": "fig", "补充图": "fig", "表": "table", "补充表": "table", "式": "eq", "公式": "eq", "方程": "eq",
          "算法": "alg", "附录": "app", "定理": "thm", "引理": "lemma", "推论": "cor", "定义": "def", "命题": "prop"}
    if tok in zh:
        return zh[tok]
    for key, pref in (("fig", "fig"), ("table", "tab"), ("eq", "eq"), ("sec", "sec"), ("alg", "alg"), ("app", "append"),
                      ("thm", "theorem"), ("lemma", "lemma"), ("cor", "corollar"), ("def", "definition"),
                      ("prop", "prop"), ("chap", "chapter")):
        if t.startswith(pref):
            return key
    return "ref"


def cite_numbers(s):
    nums = set()
    for part in re.split(r"[,;]", s.strip("[] ")):
        part = part.strip()
        m = re.match(r"^(\d+)\s*-\s*(\d+)$", part)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            if 0 <= b - a <= 60:
                nums.update(range(a, b + 1))
                continue
        if part.isdigit():
            nums.add(int(part))
    return tuple(sorted(nums))


def protected_items(text, lang="en", unit_type=None):
    """Deterministically extract items that must survive translation unchanged."""
    s = canon(text)
    items = []
    masked = s

    def mask(span_text):
        nonlocal masked
        masked = masked.replace(span_text, " " * len(span_text), 1)

    for rx, kind in ((RE_P_URL, "url"), (RE_P_DOI, "doi"), (RE_P_EMAIL, "email")):
        for m in rx.finditer(masked):
            v = m.group(0).rstrip(".,;:)")
            items.append({"kind": kind, "value": v, "severity": "error"})
            mask(m.group(0))
    for m in RE_P_CIT.finditer(masked):
        items.append({"kind": "cite", "value": re.sub(r"\s+", "", m.group(0)), "nums": cite_numbers(m.group(0)),
                      "severity": "error"})
        mask(m.group(0))
    for m in RE_P_AY_NARR.finditer(masked):
        items.append({"kind": "cite_ay", "value": m.group(0), "surname": m.group(1), "year": m.group(2),
                      "severity": "error"})
        mask(m.group(0))
    for m in RE_P_AY_PAREN.finditer(masked):
        inner = m.group(1)
        ok = False
        for part in re.split(r";", inner):
            mm = re.search(r"([A-Z][A-Za-z'\-]{1,30})(?:[^;]*?)(?:et\s+al\.?|and|&|,)\s*[^;]*?((?:19|20)\d{2})", part)
            if mm and mm.group(1) not in ("In", "On", "At", "See", "For", "Fig", "Table", "Eq", "Section", "Sec"):
                items.append({"kind": "cite_ay", "value": part.strip(), "surname": mm.group(1), "year": mm.group(2),
                              "severity": "error"})
                ok = True
        if ok:
            mask(m.group(0))
    rx_ref = RE_P_REF_ZH if lang == "zh" else RE_P_REF_EN
    for m in rx_ref.finditer(masked):
        key = ref_label_key(m.group(1))
        nums = [m.group(2)] + ([m.group(3)] if (lang != "zh" and m.lastindex and m.lastindex >= 3 and m.group(3)) else [])
        nums = [re.sub(r"^[A-Z]\.", "", n) for n in nums if n]
        rv = m.group(0).strip()
        if rv.endswith(")") and rv.count("(") < rv.count(")"):
            rv = rv[:-1].rstrip()
        items.append({"kind": "ref", "label": key, "nums": nums, "value": rv, "severity": "error"})
        mask(m.group(0))
    for rx in ((RE_P_SECT_ZH,) if lang == "zh" else (RE_P_SECT,)):
        for m in rx.finditer(masked):
            n = next(g for g in m.groups() if g)
            items.append({"kind": "ref", "label": "sec", "nums": [n], "value": m.group(0).strip(), "severity": "error"})
            mask(m.group(0))
    for m in RE_P_IDNUM.finditer(masked):
        v = m.group(0)
        items.append({"kind": "id", "value": v, "severity": "error"})
        mask(v)
    for m in RE_P_FUNC.finditer(masked):
        v = m.group(0).rstrip(".,;:")
        if v.count("(") != v.count(")"):
            continue
        items.append({"kind": "math", "value": v, "severity": "error"})
        mask(m.group(0))
    for m in RE_P_EXP.finditer(masked):
        items.append({"kind": "num", "value": m.group(0), "severity": "error"})
        mask(m.group(0))
    for m in RE_P_MULT.finditer(masked):
        items.append({"kind": "num", "value": m.group(1), "severity": "error"})
        mask(m.group(0))
    for m in RE_P_NUM.finditer(masked):
        v = m.group(1).replace(",", "") if re.match(r"^-?\d{1,3}(,\d{3})+", m.group(1)) else m.group(1)
        unit = (m.group(2) or "").strip()
        it = {"kind": "num", "value": v, "severity": "error"}
        if unit:
            it["unit"] = unit
        items.append(it)
        mask(m.group(0))
    heading_caps = unit_type in ("heading", "title") and s.upper() == s
    if not heading_caps:
        seen = set()
        for m in RE_P_ID.finditer(masked):
            v = m.group(0)
            if v.upper() in ID_STOP or v in seen or re.fullmatch(r"[IVXLC]+", v):
                continue
            if re.fullmatch(r"[A-Z][a-z]+", v):
                continue
            seen.add(v)
            sev = "error" if re.search(r"\d", v) else "warn"
            items.append({"kind": "id", "value": v, "severity": sev})
    for tok in re.findall(r"\S+", masked):
        t2 = tok.strip(",.;:()[]{}，。；：、\"'")
        if len(t2) < 1:
            continue
        has_g = any(c in GREEK for c in t2)
        has_op = any(c in MATH_OPS for c in t2) and re.search(r"[A-Za-z0-9]", t2)
        scr = re.search(r"[A-Za-z0-9)]\^[-\w(]|[A-Za-z)]_[\w(]", t2)
        if has_g or has_op or scr:
            items.append({"kind": "math", "value": t2, "severity": "error"})
    # de-duplicate (keep multiplicity for numbers)
    out, seen = [], collections.Counter()
    for it in items:
        key = (it["kind"], it.get("value"), it.get("unit"))
        seen[key] += 1
        if it["kind"] in ("num", "cite", "ref") or seen[key] == 1:
            out.append(it)
    return out


def _num_present(v, tcanon, tgt_lang):
    if v.startswith("-") and len(v) > 1 and _num_present_core(v[1:], tcanon, tgt_lang):
        return True
    if "," in v and _num_present_core(v.replace(",", ""), tcanon.replace(",", ""), tgt_lang):
        return True
    return _num_present_core(v, tcanon, tgt_lang)


def _num_present_core(v, tcanon, tgt_lang):
    pat = r"(?<![0-9.])" + re.escape(v) + r"(?![0-9])" if not v.startswith("^") else re.escape(v) + r"(?![0-9])"
    if re.search(pat, tcanon):
        return True
    if "," not in v and re.fullmatch(r"\d{4,}", v):
        with_commas = "{:,}".format(int(v))
        if with_commas in tcanon:
            return True
    if v in ZH_NUMERALS and tgt_lang == "zh" and re.search("[%s]" % ZH_NUMERALS[v], tcanon):
        return True
    if v in EN_NUMWORDS and tgt_lang == "en" and re.search(r"\b(?:%s)\b" % EN_NUMWORDS[v], tcanon, re.I):
        return True
    if v.startswith("^") and re.search(re.escape(v[1:]) + r"\s*次方", tcanon):
        return False
    return False


def check_protected(items, target, tgt_lang):
    """Return (missing, soft_warnings) for protected items against a translation."""
    tc = canon(target)
    tcl = tc.lower()
    tns = nospace(tc)
    missing, warns = [], []
    tgt_cites = [cite_numbers(m.group(0)) for m in RE_P_CIT.finditer(tc)]
    tgt_cite_nums = set(n for c in tgt_cites for n in c)
    for it in items:
        k, v = it["kind"], it.get("value", "")
        ok = True
        if k in ("url", "doi", "email"):
            ok = v in tc or v.rstrip("/") in tc
        elif k == "cite":
            ok = it["nums"] in tgt_cites or (it["nums"] and set(it["nums"]) <= tgt_cite_nums)
        elif k == "cite_ay":
            ok = it["surname"] in tc and it["year"] in tc
        elif k == "ref":
            labels = REF_LABEL_TARGETS.get(it["label"], [])
            if labels:
                ok = all(ref_adjacent(labels, n, tcl) for n in it["nums"])
                if not ok and all(re.search(r"(?<![0-9])" + re.escape(n.lower()) + r"(?![0-9])", tcl) for n in it["nums"]):
                    it = dict(it, mismatch=True)
            else:
                ok = all(_num_present(n, tc, tgt_lang) for n in it["nums"])
        elif k == "num":
            ok = _num_present(v, tc, tgt_lang)
            if ok and it.get("unit"):
                eq = UNIT_EQ.get(it["unit"], [it["unit"]])
                near = any(re.search(re.escape(vv) + r"\s{0,2}" + re.escape(u), tc) for u in eq for vv in {v, v.lstrip("-")}) or \
                    any(u in tc for u in eq if len(u) >= 2 or is_cjk(u[:1]))
                if not near:
                    warns.append({"kind": "unit", "value": "%s %s" % (v, it["unit"]),
                                  "message": "数值在，但单位“%s”未见（允许：%s）" % (it["unit"], "/".join(eq))})
        elif k == "id":
            if re.search(r"[A-Z]{2,}|[a-z][A-Z]", v):
                ok = v in tc or (re.fullmatch(r"[A-Z0-9\-]{2,}s", v) is not None and v[:-1] in tc)
            else:
                ok = v.lower() in tcl
        elif k == "math":
            ok = nospace(v) in tns
        if not ok:
            missing.append(it)
    return missing, warns


def ref_adjacent(labels, n, tcl):
    """A figure/table/equation/section number must sit next to one of its labels (either order)."""
    num = re.escape(n.lower())
    for lab in labels:
        la = re.escape(lab.lower())
        if re.search(la + r"[\s.~(（]{0,3}(?:[a-z]\.?)?(?:s?[a-z]?\.?\d+(?:\.\d+)*[a-z]?\s*(?:,|、|和|与|及|and|to|-|–|~)\s*)*"
                     + num + r"(?![0-9])", tcl):
            return True
        if re.search(r"(?<![0-9.])" + num + r"[\s)）]{0,3}" + la, tcl):
            return True
    return False


def extra_numbers(src_items, target, tgt_lang):
    src_vals = set(it["value"] for it in src_items if it["kind"] == "num")
    for it in src_items:
        if it["kind"] in ("cite", "ref"):
            for n in it.get("nums", ()):
                src_vals.add(str(n))
    for it in src_items:
        for d in re.findall(r"\d+(?:\.\d+)?", (it.get("value") or "").replace(",", "")):
            src_vals.add(d)
        if it.get("year"):
            src_vals.add(it["year"])
    tc = canon(target)
    tc = RE_P_CIT.sub(" ", tc)
    tc = RE_P_IDNUM.sub(" ", tc)
    tc = RE_P_FUNC.sub(" ", tc)
    found = []
    for m in RE_P_NUM.finditer(tc):
        v = m.group(1).replace(",", "") if re.match(r"^-?\d{1,3}(,\d{3})+", m.group(1)) else m.group(1)
        if v not in src_vals and v.lstrip("-") not in src_vals:
            found.append(v)
    return found


def fingerprint(text, lang="en"):
    fp = set()
    for it in protected_items(text, lang):
        if it["kind"] in ("num", "cite", "ref", "id", "url", "doi", "cite_ay", "math"):
            fp.add((it["kind"], str(it.get("nums") or it.get("value"))))
    return fp


# ---------------------------------------------------------------------------
# glossary
# ---------------------------------------------------------------------------
GLOSS_COLS = ["term", "translation", "status", "context", "exceptions", "forbidden", "note"]
GLOSS_STATUS = ("locked", "keep", "candidate", "ignore")


def read_glossary(path):
    entries = []
    if not path or not os.path.isfile(path):
        return entries
    with open(path, encoding="utf-8-sig") as f:
        rows = [ln.rstrip("\n").rstrip("\r") for ln in f]
    if not rows:
        return entries
    head = [h.strip().lower() for h in rows[0].split("\t")]
    has_head = "term" in head and "translation" in head
    cols = head if has_head else GLOSS_COLS
    for ln in rows[1 if has_head else 0:]:
        if not ln.strip() or ln.lstrip().startswith("#"):
            continue
        parts = ln.split("\t")
        e = {c: (parts[i].strip() if i < len(parts) else "") for i, c in enumerate(cols)}
        e = {c: e.get(c, "") for c in GLOSS_COLS}
        if not e["term"]:
            continue
        e["status"] = (e["status"] or ("locked" if e["translation"] else "candidate")).lower()
        if e["status"] not in GLOSS_STATUS:
            e["status"] = "locked" if e["translation"] else "candidate"
        entries.append(e)
    return entries


def write_glossary(path, entries, extra=None):
    with open(path, "w", encoding="utf-8") as f:
        f.write("\t".join(GLOSS_COLS) + ("\t" + "\t".join(extra) if extra else "") + "\n")
        for e in entries:
            vals = [str(e.get(c, "") or "").replace("\t", " ").replace("\n", " ") for c in GLOSS_COLS]
            if extra:
                vals += [str(e.get(c, "") or "") for c in extra]
            f.write("\t".join(vals) + "\n")


def parse_gloss_line(line, default_status="locked"):
    """'term => 译名 | context=regex | except=p5:b3=译名2;§4=译名3 | forbid=v1,v2 | note=...'  (KEEP / IGNORE / -)"""
    s = line.strip()
    if not s or s.startswith("#"):
        return None
    opts = {}
    if " | " in s:
        head, rest = s.split(" | ", 1)
        for kv in rest.split(" | "):
            if "=" in kv:
                k, v = kv.split("=", 1)
                opts[k.strip().lower()] = v.strip()
        s = head
    m = re.match(r"^(.+?)\s*(?:=>|->|→|\t|=)\s*(.*)$", s)
    if not m:
        return None
    term, tr = m.group(1).strip(), m.group(2).strip()
    status = default_status
    if tr.upper() == "KEEP" or tr in ("保留", "保留原文"):
        status, tr = "keep", term
    elif tr.upper() in ("IGNORE", "-", "NONE") or tr == "":
        status = "ignore"
    e = {"term": term, "translation": tr, "status": status, "context": opts.get("context", ""),
         "exceptions": opts.get("except", opts.get("exceptions", "")), "forbidden": opts.get("forbid", opts.get("forbidden", "")),
         "note": opts.get("note", "")}
    return e


def glossary_from_obj(obj, note):
    out = []
    if isinstance(obj, dict):
        if all(isinstance(v, str) for v in obj.values()):
            for k, v in obj.items():
                e = parse_gloss_line("%s => %s" % (k, v))
                if e:
                    e["note"] = note
                    out.append(e)
        else:
            for k in ("entries", "terms", "items", "glossary"):
                if k in obj:
                    return glossary_from_obj(obj[k], note)
    elif isinstance(obj, list):
        for it in obj:
            if isinstance(it, str):
                e = parse_gloss_line(it)
            elif isinstance(it, dict):
                term = next((it[k] for k in ("term", "source", "src", "en", "english", "original", "原文", "术语", "源术语")
                             if isinstance(it.get(k), str)), None)
                tr = next((it[k] for k in ("translation", "target", "tgt", "zh", "chinese", "译名", "译文", "目标")
                           if isinstance(it.get(k), str)), None)
                e = None
                if term:
                    e = parse_gloss_line("%s => %s" % (term, tr if tr is not None else ""))
                    if e:
                        for k in ("context", "exceptions", "forbidden", "note"):
                            if isinstance(it.get(k), str):
                                e[k] = it[k]
            else:
                e = None
            if e:
                e["note"] = (e.get("note") + "；" if e.get("note") else "") + note
                out.append(e)
    return out


def glossary_from_markdown(text, note):
    out = []
    lines = (text or "").splitlines()
    i = 0
    while i < len(lines):
        if lines[i].strip().startswith("|") and i + 1 < len(lines) and re.match(r"^\s*\|?\s*:?-{2,}", lines[i + 1]):
            head = [c.strip().lower() for c in lines[i].strip().strip("|").split("|")]
            ti = next((k for k, h in enumerate(head) if re.search(r"term|术语|英文|source|原文|源", h)), None)
            ri = next((k for k, h in enumerate(head) if re.search(r"translation|译名|中文|target|译文|目标", h)), None)
            j = i + 2
            while j < len(lines) and lines[j].strip().startswith("|"):
                cells = [c.strip() for c in lines[j].strip().strip("|").split("|")]
                if ti is not None and ri is not None and max(ti, ri) < len(cells) and cells[ti]:
                    e = parse_gloss_line("%s => %s" % (cells[ti], cells[ri]))
                    if e:
                        e["note"] = note
                        out.append(e)
                j += 1
            i = j
            continue
        i += 1
    sect = re.search(r"(?:^|\n)#+\s*(?:术语|glossary|terminology)[^\n]*\n((?:.*\n?){1,80})", text or "", re.I)
    if sect:
        for ln in sect.group(1).splitlines():
            if ln.startswith("#"):
                break
            m = re.match(r"^\s*[-*•]\s*(.+?)\s*(?:=>|->|→|：|:)\s*(.+)$", ln)
            if m:
                e = parse_gloss_line("%s => %s" % (m.group(1), m.group(2)))
                if e:
                    e["note"] = note
                    out.append(e)
    return out


def is_acronym(term):
    return bool(re.fullmatch(r"[A-Z0-9][A-Z0-9\-/]+s?", term)) and sum(c.isupper() for c in term) >= 2


def term_regex(term, lang):
    t = term.strip()
    if not t:
        return None
    if lang in ("zh", "ja", "ko") or is_cjk(t[:1]):
        return re.compile(re.escape(t))
    words = [w for w in re.split(r"[\s\-‐‑]+", t) if w]
    parts = [re.escape(w) for w in words]
    last = parts[-1]
    if words[-1][-1:].isalpha() and not is_acronym(words[-1]):
        if words[-1].endswith("y") and len(words[-1]) > 3:
            last = re.escape(words[-1][:-1]) + r"(?:y|ies)"
        else:
            last = last + r"(?:s|es)?"
    last += r"(?:'s|’s)?"
    pat = r"(?<![A-Za-z0-9])" + r"[\s\-‐‑]?".join(parts[:-1] + [last]) + r"(?![A-Za-z0-9])"
    return re.compile(pat, 0 if is_acronym(t) else re.I)


def target_has(expected, target, tgt_lang):
    if not expected:
        return False
    if tgt_lang == "en" and not is_cjk(expected[:1]):
        rx = term_regex(expected, "en")
        return bool(rx and rx.search(target or ""))
    return canon(expected).lower() in canon(target).lower() or nospace(canon(expected)) in nospace(canon(target))


def parse_exceptions(s):
    out = []
    for part in re.split(r"[;；]", s or ""):
        part = part.strip()
        if not part:
            continue
        if "=" in part:
            a, b = part.split("=", 1)
            if a.strip() and b.strip():
                out.append((a.strip(), b.strip()))
    return out


def unit_matches_scope_token(u, tok):
    tok = tok.strip()
    if not tok:
        return False
    if tok.startswith("§"):
        sec = (u.get("section_label") or "").strip()
        want = tok[1:].strip()
        num = u.get("section_num") or (sec.split(" ")[0] if sec else "")
        return bool(sec) and (num == want or num.startswith(want + ".") or (not re.match(r"^[\dA-Z.]+$", want) and want.lower() in sec.lower()))
    m = re.fullmatch(r"p(\d+)", tok)
    if m:
        return int(m.group(1)) in (u.get("pages") or ([u["page"]] if u.get("page") else []))
    if tok in CATEGORY_OF or tok in DEFAULT_ACTION:
        return tok == u["type"] or tok == u.get("category")
    return tok == u["id"] or tok in u.get("aliases", [])


def applicable_terms(u, entries, src_lang):
    """Glossary entries that apply to a unit (longest match first, context and exceptions resolved)."""
    text = u.get("source") or ""
    if not text:
        return []
    groups = collections.OrderedDict()
    for e in entries:
        if e.get("status") not in ("locked", "keep"):
            continue
        groups.setdefault(e["term"].lower(), []).append(e)
    masked = text
    hits = []
    for key in sorted(groups, key=lambda k: -len(k)):
        cands = groups[key]
        rx = term_regex(cands[0]["term"], src_lang)
        if rx is None:
            continue
        ms = list(rx.finditer(masked))
        if not ms:
            continue
        chosen = None
        for e in cands:
            ctx = (e.get("context") or "").strip()
            if not ctx:
                continue
            try:
                if ctx.startswith("§") and unit_matches_scope_token(u, ctx):
                    chosen = e
                    break
                if not ctx.startswith("§") and re.search(ctx, text, re.I):
                    chosen = e
                    break
            except re.error:
                continue
        if chosen is None:
            plain = [e for e in cands if not (e.get("context") or "").strip()]
            chosen = plain[0] if plain else None
        if chosen is None:
            continue
        expected = chosen["translation"] if chosen["status"] == "locked" else chosen["term"]
        exception = None
        for scope_tok, alt in parse_exceptions(chosen.get("exceptions")):
            if unit_matches_scope_token(u, scope_tok):
                expected, exception = alt, scope_tok
                break
        hits.append({"term": chosen["term"], "expected": expected, "status": chosen["status"], "count": len(ms),
                     "exception": exception, "forbidden": [x.strip() for x in re.split(r"[|,，]", chosen.get("forbidden") or "")
                                                          if x.strip()], "note": chosen.get("note", "")})
        masked = rx.sub(lambda m: "\x00" * len(m.group(0)), masked)
    return hits


EN_STOP = set("""a an the of in on for to and or with by from as at is are was were be been being this that these those it
its we our us they their them which who whom whose what when where how why can could may might will would shall should
has have had do does did not no nor than then such also both each more most less least very into onto over under between
among via per using used use based show shows shown showed table figure fig section sections et al eg ie if so but
however while although because since there here thus hence therefore only all any some other another one two three
first second third new same different various several many much few well further i ii iii iv see also e g""".split())
VERB_END = set("""fit fits have has had show shows use uses make makes get gets take takes give gives find finds see sees need
needs lead leads become becomes remain remains allow allows enable enables require requires provide provides perform performs
achieve achieves obtain obtains yield yields suffer suffers exist exists occur occurs""".split())
FIRST_BAD = set("""still having being using based proposed novel previous existing recent different various several many each other same such given main
simple general specific standard typical original final overall total good better best worse last following above below
entire whole respective corresponding significant important key major minor additional further possible current present
our their its this these those""".split())


def extract_candidates(units, src_lang, limit=40):
    """Deterministic term candidates: abbreviation definitions, repeated noun-like n-grams, names/identifiers."""
    texts = [(u["id"], u.get("source") or "", u["type"]) for u in units if u.get("action") == "translate" and u.get("in_scope", True)]
    cands = {}

    def add(term, kind, uid, weight=1.0, suggestion=None, abbr=None):
        key = term.lower()
        c = cands.setdefault(key, {"term": term, "kind": kind, "count": 0, "first": uid, "score": 0.0,
                                   "suggestion": suggestion, "abbr": abbr})
        c["count"] += 1
        c["score"] += weight
        if abbr and not c.get("abbr"):
            c["abbr"] = abbr
    if src_lang in ("zh", "ja"):
        for uid, t, typ in texts:
            for m in re.finditer(r"([一-鿿]{2,10})[（(]\s*([A-Za-z][A-Za-z0-9 \-]{1,60}?)\s*[)）]", t):
                zh = re.split(r"[的了是在和与及或等对为以将被从由其该这那中]", m.group(1))[-1]
                if len(zh) >= 2:
                    add(zh, "pair", uid, 3.0, suggestion=m.group(2).strip())
        grams = collections.Counter()
        first = {}
        for uid, t, typ in texts:
            for run in re.findall(r"[一-鿿]{2,}", t):
                for n in range(2, 7):
                    for i in range(len(run) - n + 1):
                        g = run[i:i + n]
                        if re.search(r"[的了是在和与及或等对为以将被从由其该这那一个也都而并且就]", g):
                            continue
                        grams[g] += 1
                        first.setdefault(g, uid)
        keep = {g: c for g, c in grams.items() if c >= 3}
        for g, c in keep.items():
            if any(g in h and h != g and keep[h] >= c for h in keep if len(h) > len(g)):
                continue
            cands.setdefault(g.lower(), {"term": g, "kind": "ngram", "count": c, "first": first[g], "score": c * (len(g) ** 0.5),
                                         "suggestion": None, "abbr": None})
    else:
        for uid, t, typ in texts:
            for m in re.finditer(r"((?:[A-Za-z][\w\-]*\s+){0,6}[A-Za-z][\w\-]*)\s*\(\s*([A-Z][A-Za-z0-9\-]*[A-Z0-9][A-Za-z0-9\-]*?)(s?)\s*\)", t):
                phrase_words = m.group(1).split()
                abbr = m.group(2)
                letters = [c.lower() for c in abbr if c.isalpha() and c.isupper()] or [abbr[0].lower()]
                best = None
                for k in range(1, min(len(phrase_words), 7) + 1):
                    cand = phrase_words[-k:]
                    initials = "".join(p[0].lower() for w in cand for p in re.split(r"-", w) if p)
                    it = iter(initials)
                    if all(ch in it for ch in letters) and initials[0] == letters[0]:
                        best = cand
                        break
                if best and best[0].lower() not in EN_STOP:
                    add(" ".join(best), "abbrev", uid, 4.0, abbr=abbr)
                    add(abbr, "acronym", uid, 2.0, suggestion="KEEP")
        grams = collections.Counter()
        first = {}
        boost = collections.Counter()
        for uid, t, typ in texts:
            for chunk in re.split(r"[.,;:!?()\[\]{}\"“”|\n]|\s[-–—]\s", t):
                toks = re.findall(r"[A-Za-z][A-Za-z\-']*[A-Za-z]|[A-Za-z]", chunk)
                low = [x.lower() for x in toks]
                for n in (2, 3, 4):
                    for i in range(len(low) - n + 1):
                        g = low[i:i + n]
                        if g[0] in EN_STOP or g[-1] in EN_STOP or g[0] in FIRST_BAD:
                            continue
                        if any(w in ("et", "al") or len(w) < 2 for w in g):
                            continue
                        if any(w in EN_STOP and w != "of" for w in g[1:-1]):
                            continue
                        if g[-1] in VERB_END or g[-1].endswith("ly") or g[0] in VERB_END or g[0].endswith("ly"):
                            continue
                        if g[0].endswith("s") and not g[0].endswith(("ss", "us", "is", "ics")) and n == 2:
                            continue
                        orig_toks = toks[i:i + n]
                        if any(sum(1 for c in t_ if c.isupper()) >= 2 for t_ in orig_toks):
                            continue
                        key = " ".join(g)
                        grams[key] += 1
                        first.setdefault(key, (uid, " ".join(toks[i:i + n])))
                        if typ in ("title", "heading", "caption", "table_header"):
                            boost[key] += 1
                for tok in toks:
                    if "-" in tok and tok.count("-") <= 3 and len(tok) >= 6 and not re.search(r"\d", tok):
                        grams[tok.lower()] += 1
                        first.setdefault(tok.lower(), (uid, tok))
        keep = {g: c for g, c in grams.items() if c >= 2 or (boost[g] and c >= 1 and " " in g)}
        for g, c in keep.items():
            longer = [h for h in keep if len(h) > len(g) and (" " + g + " ") in (" " + h + " ")]
            if any(keep[h] >= c for h in longer):
                continue
            if any(h.startswith(g + " ") and keep[h] >= 0.75 * c for h in longer):
                continue
            uid, orig = first[g]
            n = g.count(" ") + 1
            sc = c * (n ** 0.5) + 1.5 * boost[g]
            if g not in cands:
                cands[g] = {"term": orig if orig.isupper() else g, "kind": "phrase", "count": c, "first": uid, "score": sc,
                            "suggestion": None, "abbr": None}
            else:
                cands[g]["score"] += sc
        idc = collections.Counter()
        idfirst = {}
        for uid, t, typ in texts:
            for m in RE_P_ID.finditer(t):
                v = m.group(0)
                if v.upper() in ID_STOP or re.fullmatch(r"[IVXLC]+|[A-Z][a-z]+", v):
                    continue
                idc[v] += 1
                idfirst.setdefault(v, uid)
        for v, c in idc.items():
            if v.lower() in cands:
                continue
            cands[v.lower()] = {"term": v, "kind": "name", "count": c, "first": idfirst[v], "score": 0.8 * c,
                                "suggestion": "KEEP", "abbr": None}
    out = sorted(cands.values(), key=lambda c: (-c["score"], -c["count"], c["term"]))
    return out[:limit]


# ---------------------------------------------------------------------------
# materials -> translation units
# ---------------------------------------------------------------------------
CATEGORY_OF = {"title": "title", "heading": "heading", "paragraph": "paragraph", "list_item": "paragraph",
               "caption": "caption", "footnote": "footnote", "table_note": "table_note", "table_header": "table_header",
               "table_body": "table_body", "equation": "equation", "reference": "references", "code": "code",
               "figure": "figure_text"}
DEFAULT_ACTION = {"title": "translate", "heading": "translate", "paragraph": "translate", "caption": "translate",
                  "footnote": "translate", "table_note": "translate", "table_header": "translate",
                  "table_body": "keep", "equation": "keep", "references": "keep", "code": "keep",
                  "figure_text": "exclude", "front_matter": "keep", "abstract": "translate", "keywords": "translate"}
ACTION_REASON = {
    "table_body": "表体单元格（数值/方法名）默认保留原文；需要时 init --include table_body",
    "equation": "行间公式，原样保留（编号与符号由保护项核对）",
    "references": "参考文献条目，默认保留原文；正文中的引用标记逐段核对",
    "code": "代码/伪代码，原样保留",
    "figure_text": "图内文字（坐标轴/图例/标签），默认不译；需要时 --include figure_text",
    "front_matter": "作者/单位/期刊信息，默认保留原文；需要时 --include front_matter",
}


def unit_category(u):
    if u.get("role") in ("authors", "affiliation", "front_matter"):
        return "front_matter"
    if u.get("role") == "abstract":
        return "abstract"
    if u.get("role") == "keywords":
        return "keywords"
    if u.get("role") == "reference_text":
        return "references"
    return CATEGORY_OF.get(u["type"], "paragraph")


def new_unit(uid, doc, utype, source, **kw):
    u = {"id": uid, "doc": doc, "type": utype, "role": kw.get("role"), "source": source,
         "page": kw.get("page"), "pages": kw.get("pages") or ([kw["page"]] if kw.get("page") else []),
         "parts": kw.get("parts") or [], "loc": kw.get("loc"), "section": kw.get("section"),
         "section_label": kw.get("section_label"), "label": kw.get("label"), "issues": list(kw.get("issues") or []),
         "aliases": list(kw.get("aliases") or []), "cells": kw.get("cells")}
    u["category"] = unit_category(u)
    u["action"] = DEFAULT_ACTION.get(u["category"], "translate")
    u["reason"] = ACTION_REASON.get(u["category"], "")
    u["words"] = word_count(source)
    return u


def display_text(b):
    t = b.get("text_marked") or b.get("text") or ""
    return clean_text(scripts_to_unicode(t))


def join_parts(texts):
    out = ""
    for t in texts:
        t = (t or "").strip()
        if not out:
            out = t
        elif out.endswith("-") and t[:1].islower():
            out = out[:-1] + t
        elif is_cjk(out[-1:]) and is_cjk(t[:1]):
            out += t
        else:
            out += " " + t
    return out


def units_from_parse(res, doc, prefix=""):
    blocks = res.get("blocks", [])
    by_id = {b["id"]: b for b in blocks}
    secs = {s["id"]: s for s in res.get("sections", [])}
    sec_num = {}
    last = None
    for s_ in res.get("sections", []):
        title = (s_.get("title") or "").strip().lower()
        if s_.get("number"):
            last = s_["number"]
            sec_num[s_["id"]] = last
        elif re.match(r"^(abstract|摘要|references|bibliography|参考文献|acknowledg|致谢|appendix|appendices|附录)", title):
            last = None
            sec_num[s_["id"]] = None
        else:
            sec_num[s_["id"]] = last
    tabs = {t["id"]: t for t in res.get("tables", [])}
    eqs = {e["block_id"]: e for e in res.get("equations", []) if e.get("block_id")}
    units, used = [], set()

    def sec_info(b):
        s = secs.get(b.get("section"))
        if not s:
            return None, None
        return s["id"], ((s.get("number") or "") + " " + (s.get("title") or "")).strip()

    def sec_scope_num(b):
        return sec_num.get(b.get("section"))

    for b in blocks:
        if b["id"] in used:
            continue
        used.add(b["id"])
        t = b["type"]
        sid, slab = sec_info(b)
        if t == "table":
            tab = tabs.get(b.get("table_id"))
            if not tab:
                continue
            for tu in table_units(tab, doc, prefix, sid, slab):
                tu["section_num"] = sec_scope_num(b)
                units.append(tu)
            continue
        chain = [b]
        if t in ("paragraph", "list_item"):
            nb = b
            while nb.get("continues_to") in by_id and nb["continues_to"] not in used:
                nb = by_id[nb["continues_to"]]
                chain.append(nb)
                used.add(nb["id"])
        if t == "equation":
            e = eqs.get(b["id"], {})
            src = clean_text(scripts_to_unicode(e.get("text_marked") or b.get("text_marked") or b.get("text") or ""))
            if e.get("number"):
                src = src + "    (%s)" % e["number"]
        else:
            src = join_parts([display_text(x) for x in chain])
        if not src.strip():
            continue
        parts = [{"block_id": x["id"], "page": x["page"], "bbox": x.get("bbox")} for x in chain]
        pages = sorted(set(x["page"] for x in chain))
        issues = []
        nbad = sum(1 for ch in src if ch == "�")
        if nbad:
            issues.append("原文含 %d 个无法映射的字形（�），对应内容需对照原页/裁剪图" % nbad)
        low = [w for x in chain for w in (x.get("low_conf_words") or [])]
        if low:
            issues.append("OCR 低置信词：%s" % "、".join(low[:12]))
        for x in chain:
            if x.get("ocr_conf") is not None and x["ocr_conf"] < 70:
                issues.append("本段 OCR 平均置信度 %.0f" % x["ocr_conf"])
                break
        if t in ("paragraph", "footnote", "list_item") and src[:1].islower() and not b.get("continued_from"):
            issues.append("段首为小写字母，可能是上一栏/上一页的续文而前文未能合并（见 p.%d 原页），译文按片段处理并说明" % b["page"])
        if t == "equation" and eqs.get(b["id"], {}).get("layout_2d"):
            issues.append("公式为二维版式（分式/上下限），线性文本仅为近似，见 crops")
        loc = "p.%s" % ("–".join(str(p) for p in (pages if len(pages) == 1 else [pages[0], pages[-1]])))
        u = new_unit(prefix + b["id"], doc, t, src, role=b.get("role"), page=b["page"], pages=pages, parts=parts,
                     loc=loc, section=sid, section_label=slab, label=b.get("label"), issues=issues,
                     aliases=[prefix + x["id"] for x in chain[1:]])
        u["section_num"] = sec_scope_num(b)
        if len(chain) > 1:
            u["merged_from"] = [x["id"] for x in chain]
        units.append(u)
    return units


def table_units(tab, doc, prefix, sid, slab):
    out = []
    cells = tab.get("cells") or []
    rows = collections.defaultdict(list)
    for c in cells:
        rows[c["r"]].append(c)
    hr = tab.get("header_rows") or 0
    lab = tab.get("label") or tab["id"]
    header_idx = list(range(hr))
    if not header_idx and rows:
        r0 = sorted(rows)[0]
        if sum(1 for c in rows[r0] if re.search(r"[A-Za-z一-鿿]{2,}", c["text"])) >= max(1, len(rows[r0]) // 2):
            header_idx = [r0]
    for r in header_idx:
        cs = sorted(rows.get(r, []), key=lambda c: c["c"])
        if not cs or not any(re.search(r"[A-Za-z一-鿿]{2,}", c["text"]) for c in cs):
            continue
        bb = rbox(union([c.get("bbox") for c in cs])) if any(c.get("bbox") for c in cs) else tab.get("bbox")
        u = new_unit("%s%s:h%d" % (prefix, tab["id"], r), doc, "table_header", " | ".join(c["text"] for c in cs),
                     page=tab["page"], parts=[{"block_id": tab.get("block_id"), "page": tab["page"], "bbox": bb}],
                     loc="p.%d" % tab["page"], section=sid, section_label=slab, label=lab, cells=len(cs))
        if not hr:
            u["issues"].append("未检测到明确表头，按首行处理")
        out.append(u)
    body_rows = [r for r in sorted(rows) if r not in header_idx]
    if body_rows:
        txt = "\n".join(" | ".join(c["text"] for c in sorted(rows[r], key=lambda c: c["c"])) for r in body_rows)
        out.append(new_unit("%s%s:body" % (prefix, tab["id"]), doc, "table_body", txt, page=tab["page"],
                            parts=[{"block_id": tab.get("block_id"), "page": tab["page"], "bbox": tab.get("bbox")}],
                            loc="p.%d" % tab["page"], section=sid, section_label=slab, label=lab))
    if not cells:
        u = new_unit("%s%s:img" % (prefix, tab["id"]), doc, "table_body", "（表格内容为图片或未能解析）", page=tab["page"],
                     parts=[{"block_id": tab.get("block_id"), "page": tab["page"], "bbox": tab.get("bbox")}],
                     loc="p.%d" % tab["page"], section=sid, section_label=slab, label=lab,
                     issues=["%s 的表格内容为图片或未能解析，表头无法提取，需人工处理（见 crops）" % lab])
        u["action"] = "exclude"
        u["reason"] = "表格为图片/未解析"
        out.append(u)
    return out


RE_MD_HEAD = re.compile(r"^(#{1,6})\s+(.*)$")
RE_TXT_CAPTION = re.compile(r"^\s*(?:Figure|Fig\.|Table|TABLE|图|表)\s*[A-Z]?\d+", re.I)
RE_TXT_CAPTION_SEP = re.compile(r"^\s*(?:Figure|Fig\.|Table|TABLE|图|表)\s*[A-Z]?\d+(?:\.\d+)*[a-z]?\s*(?:[:：.．|]|\s{2,}|\u3000)", re.I)


def looks_like_caption(text):
    t = (text or "").strip()
    if RE_TXT_CAPTION_SEP.match(t):
        return True
    if RE_TXT_CAPTION.match(t) and len(t) <= 120 and len(re.findall(r"[。！？!?]|\.(?=\s|$)", t)) <= 1:
        return True
    return False


def units_from_text(text, doc, prefix="", fname=""):
    lines = (text or "").replace("\r\n", "\n").replace("\r", "\n").split("\n")
    n = len(lines)
    blank = sum(1 for l in lines if not l.strip())
    one_per_line = n > 3 and blank / float(n) < 0.03
    units = []
    buf, start = [], None
    in_code, code_buf, code_start = False, [], None

    def emit(kind, txt, a, b, extra=None):
        uid = "%sL%d" % (prefix, a + 1)
        u = new_unit(uid, doc, kind, txt, loc="lines %d–%d" % (a + 1, b + 1) if b > a else "line %d" % (a + 1),
                     parts=[{"line_start": a + 1, "line_end": b + 1}])
        if extra:
            u.update(extra)
        units.append(u)

    def flush(end):
        nonlocal buf, start
        if buf:
            joined = ""
            for x in buf:
                x = x.strip()
                if joined.endswith("-") and x[:1].islower():
                    joined = joined[:-1] + x
                elif joined and not (is_cjk(joined[-1:]) and is_cjk(x[:1])):
                    joined += " " + x
                else:
                    joined += x
            kind = "caption" if looks_like_caption(joined) else "paragraph"
            if joined.startswith("$$") and joined.endswith("$$"):
                kind = "equation"
            emit(kind, joined, start, end)
        buf, start = [], None

    i = 0
    while i < n:
        line = lines[i]
        s = line.strip()
        if s.startswith("```"):
            if not in_code:
                flush(i - 1)
                in_code, code_buf, code_start = True, [], i
            else:
                emit("code", "\n".join(code_buf), code_start, i)
                in_code = False
            i += 1
            continue
        if in_code:
            code_buf.append(line)
            i += 1
            continue
        if s.startswith("|") and i + 1 < n and re.match(r"^\s*\|?\s*:?-{2,}", lines[i + 1]):
            flush(i - 1)
            head = [c.strip() for c in s.strip("|").split("|")]
            emit("table_header", " | ".join(head), i, i, {"cells": len(head)})
            j = i + 2
            body = []
            while j < n and lines[j].strip().startswith("|"):
                body.append(" | ".join(c.strip() for c in lines[j].strip().strip("|").split("|")))
                j += 1
            if body:
                emit("table_body", "\n".join(body), i + 2, j - 1)
            i = j
            continue
        m = RE_MD_HEAD.match(s)
        if m:
            flush(i - 1)
            emit("title" if (len(m.group(1)) == 1 and not units) else "heading", m.group(2).strip(), i, i)
            i += 1
            continue
        if not s:
            flush(i - 1)
        elif one_per_line:
            flush(i - 1)
            start = i
            buf = [s]
            flush(i)
        else:
            if start is None:
                start = i
            buf.append(s)
        i += 1
    flush(n - 1)
    if in_code and code_buf:
        emit("code", "\n".join(code_buf), code_start, n - 1)
    return mark_references(units)


def mark_references(units):
    """Text-like inputs: paragraphs under a References/Bibliography/参考文献 heading, or a trailing run of
    [n]-numbered entries, are reference entries (kept verbatim by default, like the PDF path)."""
    in_refs = False
    for u in units:
        if u["type"] in ("heading", "title"):
            in_refs = bool(RE_REFS.match(u["source"].strip()))
            continue
        if in_refs and u["type"] in ("paragraph", "list_item"):
            u["type"], u["role"] = "reference", "reference_text"
    k = len(units)
    while k > 0 and units[k - 1]["type"] in ("paragraph", "list_item") and RE_REF_NUM.match(units[k - 1]["source"]):
        k -= 1
    if len(units) - k >= 3:
        for u in units[k:]:
            u["type"], u["role"] = "reference", "reference_text"
    for u in units:
        if u.get("role") == "reference_text":
            u["category"] = "references"
            u["action"] = DEFAULT_ACTION["references"]
            u["reason"] = ACTION_REASON["references"]
    return units


def units_from_docx(path, doc, prefix=""):
    import zipfile
    import xml.etree.ElementTree as ET
    W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    root = ET.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
    body = root.find(W + "body")
    units = []
    pi = 0
    ti = 0

    def ptext(p):
        out = []
        for node in p.iter():
            if node.tag == W + "t":
                out.append(node.text or "")
            elif node.tag == W + "tab":
                out.append("\t")
            elif node.tag in (W + "br", W + "cr"):
                out.append("\n")
        return "".join(out).strip()

    for child in list(body) if body is not None else []:
        if child.tag == W + "p":
            pi += 1
            txt = ptext(child)
            if not txt:
                continue
            st = child.find("%spPr/%spStyle" % (W, W))
            style = (st.get(W + "val") if st is not None else "") or ""
            sl = style.lower()
            kind = "title" if sl == "title" else ("heading" if sl.startswith("heading") or sl.startswith("标题") else
                                                    ("caption" if sl == "caption" or looks_like_caption(txt) else
                                                     ("list_item" if "list" in sl else "paragraph")))
            units.append(new_unit("%sP%d" % (prefix, pi), doc, kind, txt, loc="docx 段落 %d" % pi,
                                  parts=[{"docx_paragraph": pi}]))
        elif child.tag == W + "tbl":
            ti += 1
            rows = []
            for tr in child.iter(W + "tr"):
                rows.append([" ".join(ptext(p) for p in tc.iter(W + "p")).strip() for tc in tr.iter(W + "tc")])
            if rows:
                units.append(new_unit("%sT%d:h0" % (prefix, ti), doc, "table_header", " | ".join(rows[0]),
                                      loc="docx 表格 %d" % ti, cells=len(rows[0]), parts=[{"docx_table": ti, "row": 0}]))
                if len(rows) > 1:
                    units.append(new_unit("%sT%d:body" % (prefix, ti), doc, "table_body",
                                          "\n".join(" | ".join(r) for r in rows[1:]), loc="docx 表格 %d" % ti,
                                          parts=[{"docx_table": ti}]))
    return mark_references(units)


def units_from_html(path, doc, prefix=""):
    from html.parser import HTMLParser
    raw = open(path, encoding="utf-8", errors="replace").read()

    class P(HTMLParser):
        def __init__(self):
            super().__init__()
            self.items, self.cur, self.tag, self.skip = [], [], None, 0

        def handle_starttag(self, tag, attrs):
            if tag in ("script", "style"):
                self.skip += 1
            if tag in ("p", "h1", "h2", "h3", "h4", "h5", "h6", "li", "figcaption", "caption", "th", "td", "title"):
                self.flush()
                self.tag = tag

        def handle_endtag(self, tag):
            if tag in ("script", "style"):
                self.skip = max(0, self.skip - 1)
            if tag == self.tag:
                self.flush()

        def handle_data(self, data):
            if not self.skip and self.tag:
                self.cur.append(data)

        def flush(self):
            t = re.sub(r"\s+", " ", "".join(self.cur)).strip()
            if t and self.tag:
                self.items.append((self.tag, t))
            self.cur, self.tag = [], None

    p = P()
    p.feed(raw)
    p.flush()
    units = []
    for k, (tag, t) in enumerate(p.items, 1):
        kind = {"title": "title", "h1": "heading", "h2": "heading", "h3": "heading", "h4": "heading", "h5": "heading",
                "h6": "heading", "li": "list_item", "figcaption": "caption", "caption": "caption", "th": "table_header",
                "td": "table_body"}.get(tag, "paragraph")
        units.append(new_unit("%sH%d" % (prefix, k), doc, kind, t, loc="html 元素 %d <%s>" % (k, tag),
                              parts=[{"html_element": k, "tag": tag}]))
    return mark_references(units)


SEG_TEXT_KEYS = ("text", "source", "source_text", "content", "original", "src", "原文", "paragraph", "passage", "sentence")
SEG_ID_KEYS = ("id", "segment_id", "seg_id", "para_id", "paragraph_id", "pid", "sid", "段号", "编号", "uid")


def find_case_segments(case):
    """Platform-provided segments inside case.json: a list of dicts with a text key (ids kept)."""
    cands = []

    def walk(o, path):
        if isinstance(o, dict):
            for k, v in o.items():
                walk(v, path + [str(k)])
        elif isinstance(o, list) and o and all(isinstance(x, dict) for x in o):
            joined = "/".join(path).lower()
            if re.search(r"gloss|term|术语|question|qa|answer|output|contract", joined):
                return
            for tk in SEG_TEXT_KEYS:
                if all(isinstance(x.get(tk), str) and x.get(tk).strip() for x in o):
                    if all(any(isinstance(x.get(k), str) and len(x.get(k)) < 80 for k in ("target", "translation", "译名"))
                           for x in o):
                        break
                    total = sum(len(x[tk]) for x in o)
                    cands.append((total, path, o, tk))
                    break
    walk(case, [])
    if not cands:
        return None
    total, path, lst, tk = max(cands, key=lambda c: c[0])
    if total < 40:
        return None
    units = []
    for i, x in enumerate(lst, 1):
        uid = next((str(x[k]) for k in SEG_ID_KEYS if x.get(k) not in (None, "")), "S%d" % i)
        kind = x.get("type") if isinstance(x.get("type"), str) else "paragraph"
        kind = kind if kind in CATEGORY_OF else "paragraph"
        page = x.get("page") if isinstance(x.get("page"), int) else None
        loc = "case.json %s[%d]" % (".".join(path), i - 1) + (" p.%d" % page if page else "")
        units.append(new_unit(uid, "case", kind, clean_text(x[tk]), page=page, loc=loc,
                              parts=[{"case_path": ".".join(path), "index": i - 1, "page": page}]))
    return units


def find_case_long_text(case):
    best = None

    def walk(o, path):
        nonlocal best
        if isinstance(o, dict):
            for k, v in o.items():
                if isinstance(v, str) and len(v) >= 400 and re.search(r"text|source|content|original|passage|原文|正文|材料",
                                                                     str(k), re.I):
                    if best is None or len(v) > len(best[1]):
                        best = (path + [k], v)
                else:
                    walk(v, path + [str(k)])
        elif isinstance(o, list):
            for i, v in enumerate(o):
                walk(v, path + [str(i)])
    walk(case, [])
    return best


TEXT_EXT = (".txt", ".md", ".markdown", ".rst", ".tex")
DOC_EXT = (".pdf", ".png", ".jpg", ".jpeg", ".tif", ".tiff", ".docx", ".html", ".htm") + TEXT_EXT
GLOSS_EXT = (".tsv", ".csv", ".json", ".txt", ".md")


def discover_materials(case, case_path, input_dir):
    found, seen = [], set()
    bases = [os.path.dirname(os.path.abspath(case_path)) if case_path else None, input_dir, os.getcwd(), "/input"]
    bases = [b for b in bases if b]

    def add(p):
        rp = os.path.realpath(p)
        if rp not in seen and os.path.isfile(rp):
            seen.add(rp)
            found.append(p)

    def walk(o):
        if isinstance(o, dict):
            for v in o.values():
                walk(v)
        elif isinstance(o, list):
            for v in o:
                walk(v)
        elif isinstance(o, str) and len(o) < 600 and re.search(r"\.(pdf|png|jpe?g|tiff?|docx|html?|txt|md|markdown|rst|tex|tsv|csv|json)$",
                                                               o.strip(), re.I):
            s = o.strip()
            for c in ([s] if os.path.isabs(s) else [os.path.join(b, s) for b in bases]):
                if os.path.isfile(c):
                    add(c)
                    break
    walk(case)
    for root in [input_dir] + ([os.path.dirname(os.path.abspath(case_path))] if case_path else []):
        if root and os.path.isdir(root):
            for dp, dn, fn in os.walk(root):
                for f in sorted(fn):
                    p = os.path.join(dp, f)
                    if f.lower().endswith(DOC_EXT + GLOSS_EXT):
                        add(p)
                    elif not os.path.splitext(f)[1]:
                        try:
                            with open(p, "rb") as fh:
                                if fh.read(5) == b"%PDF-":
                                    add(p)
                        except Exception:
                            pass
    docs, glossaries = [], []
    case_rp = os.path.realpath(case_path) if case_path else None
    for p in found:
        name = os.path.basename(p).lower()
        if os.path.realpath(p) == case_rp or name in ("task.md", "case.json"):
            continue
        if re.search(r"gloss|termin|term_|terms|术语|词表", name) and name.endswith(GLOSS_EXT):
            glossaries.append(p)
        elif name.endswith(DOC_EXT):
            docs.append(p)
    pdfs = [p for p in docs if p.lower().endswith(".pdf") or not os.path.splitext(p)[1]]
    others = [p for p in docs if p not in pdfs]
    return pdfs + others, glossaries


def glossary_from_file(path):
    note = "case 术语表文件 %s" % os.path.basename(path)
    low = path.lower()
    try:
        if low.endswith(".json"):
            return glossary_from_obj(json.load(open(path, encoding="utf-8")), note)
        txt = open(path, encoding="utf-8-sig", errors="replace").read()
        if low.endswith(".tsv"):
            ents = read_glossary(path)
            if ents:
                for e in ents:
                    e["note"] = (e.get("note") + "；" if e.get("note") else "") + note
                    if e["status"] == "candidate" and e["translation"]:
                        e["status"] = "locked"
                return ents
        if low.endswith(".csv"):
            import csv
            rows = list(csv.reader(io.StringIO(txt)))
            if rows and any(re.search(r"term|术语|source|原文", c, re.I) for c in rows[0]):
                rows = rows[1:]
            return [e for e in (parse_gloss_line("%s => %s" % (r[0], r[1])) for r in rows if len(r) >= 2 and r[0].strip()) if e]
        ents = glossary_from_markdown(txt, note)
        if ents:
            return ents
        out = []
        for ln in txt.splitlines():
            e = parse_gloss_line(ln)
            if e:
                e["note"] = note
                out.append(e)
        return out
    except Exception:
        return []


# ---------------------------------------------------------------------------
# scope
# ---------------------------------------------------------------------------
def parse_pages(spec):
    out = set()
    for part in str(spec or "").split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            out.update(range(int(a or 1), int(b or 9999) + 1))
        elif part.isdigit():
            out.add(int(part))
    return out


def apply_scope(units, scope):
    """scope: {pages, sections, ids, include, exclude} -> sets in_scope/action per unit."""
    pages = parse_pages(scope.get("pages")) if scope.get("pages") else None
    secs = [s.strip() for s in (scope.get("sections") or "").split(",") if s.strip()]
    ids = scope.get("ids") or ""
    include = set(x.strip() for x in (scope.get("include") or "").split(",") if x.strip())
    exclude = set(x.strip() for x in (scope.get("exclude") or "").split(",") if x.strip())
    order = {u["id"]: i for i, u in enumerate(units)}
    id_ok = None
    if ids:
        id_ok = set()
        for part in ids.split(","):
            part = part.strip()
            if "~" in part or ".." in part:
                a, b = re.split(r"~|\.\.", part, 1)
                ia, ib = order.get(a.strip()), order.get(b.strip())
                if ia is not None and ib is not None:
                    id_ok.update(u["id"] for u in units[min(ia, ib):max(ia, ib) + 1])
            elif part:
                id_ok.add(part)
    for u in units:
        cat = u["category"]
        base = DEFAULT_ACTION.get(cat, "translate")
        act = base
        if cat in include or ("all" in include and base != "translate"):
            act = "translate"
        if cat in exclude:
            act = "exclude"
        u["action"] = act
        u["reason"] = "" if act == "translate" else (ACTION_REASON.get(cat, "") if act == base else
                                                     ("按任务范围排除（--exclude %s）" % cat if act == "exclude" else u.get("reason", "")))
        ok = True
        if pages is not None:
            ok = ok and any(p in pages for p in (u.get("pages") or ([u["page"]] if u.get("page") else [])))
        if secs:
            lab = (u.get("section_label") or "").lower()
            num = u.get("section_num") or (lab.split(" ")[0] if lab and re.match(r"^[\dA-Z]+(?:\.\d+)*$", lab.split(" ")[0], re.I) else "")
            num = (num or "").lower()
            hit = any((num == s.lower() or num.startswith(s.lower() + ".") or (not re.match(r"^[\dA-Z.]+$", s) and s.lower() in lab))
                      for s in secs)
            if u["type"] == "title" and any(s.lower() in ("title", "标题") for s in secs):
                hit = True
            if u.get("role") == "abstract" and any(s.lower() in ("abstract", "摘要") for s in secs):
                hit = True
            ok = ok and hit
        if id_ok is not None:
            ok = ok and (u["id"] in id_ok or any(a in id_ok for a in u.get("aliases", [])))
        u["in_scope"] = bool(ok)
    add = set(x.strip() for x in (scope.get("add") or "").split(",") if x.strip())
    if add:
        for u in units:
            if u["id"] in add or any(a in add for a in u.get("aliases", [])):
                u["in_scope"] = True
    return units


def float_hints(units, src_lang):
    """Figures/tables referenced by in-scope text whose caption/header units are outside the scope."""
    wanted = set()
    for u in units:
        if u.get("in_scope") and u["action"] == "translate" and u["type"] not in ("caption", "table_header"):
            for it in protected_items(u["source"], src_lang, u["type"]):
                if it["kind"] == "ref" and it["label"] in ("fig", "table"):
                    for n in it.get("nums", []):
                        wanted.add((it["label"], n.lstrip("S")))
    out = []
    for u in units:
        if u["type"] not in ("caption", "table_header") or u.get("in_scope") or not u.get("label"):
            continue
        lab = u["label"].split()
        key = ("fig" if lab[0].lower().startswith(("fig", "图")) else "table" if lab[0].lower().startswith(("tab", "表")) else None,
               lab[-1].lstrip("S"))
        if key in wanted:
            out.append((u["label"], u["id"]))
    return out


# ---------------------------------------------------------------------------
# workspace
# ---------------------------------------------------------------------------
def tp_out_dir(arg=None):
    if arg:
        return os.path.abspath(arg)
    env = os.environ.get("TP_OUT")
    if env:
        return os.path.abspath(env)
    if os.path.isdir("/app/output") and os.access("/app/output", os.W_OK):
        return "/app/output"
    return os.path.abspath("tp_output")


def tp_work_dir(arg=None):
    if arg:
        return os.path.abspath(arg)
    env = os.environ.get("TP_WORK")
    if env:
        return os.path.abspath(env)
    if os.path.isdir("/app/work") and os.access("/app/work", os.W_OK):
        return "/app/work"
    return os.path.abspath("tp_work")


SELF_PATH = os.path.abspath(sys.argv[0]) if sys.argv and sys.argv[0].endswith(".py") else "translate_paper.py"


def cmdline(sub, out=None):
    """A copy-pasteable command for hints (absolute script path; --out only when non-default)."""
    try:
        self_path = os.path.abspath(__file__)
    except NameError:
        self_path = SELF_PATH
    extra = ""
    if out and os.path.abspath(out) != tp_out_dir(None):
        extra = " --out %s" % shlex_quote(out)
    head, _, tail = sub.partition(" <<")
    return "python3 %s %s%s%s" % (shlex_quote(self_path), head, extra, (" <<" + tail) if tail else "")


def shlex_quote(s):
    import shlex
    return shlex.quote(s)


class WS:
    def __init__(self, out=None):
        self.out = tp_out_dir(out)
        self.dir = os.path.join(self.out, "tp")
        self.p_state = os.path.join(self.dir, "state.json")
        self.p_units = os.path.join(self.dir, "segments.jsonl")
        self.p_tr = os.path.join(self.dir, "translations.json")
        self.p_rev = os.path.join(self.dir, "revisions.jsonl")
        self.p_gloss = os.path.join(self.out, "glossary.tsv")
        self.state, self.units, self.tr, self.gloss = {}, [], {}, []

    def exists(self):
        return os.path.isfile(self.p_state)

    def load(self):
        if not self.exists():
            raise SystemExit("未找到工作区（%s）。请先运行：translate_paper.py init" % self.p_state)
        self.state = json.load(open(self.p_state, encoding="utf-8"))
        self.units = [json.loads(l) for l in open(self.p_units, encoding="utf-8") if l.strip()]
        self.tr = json.load(open(self.p_tr, encoding="utf-8")) if os.path.isfile(self.p_tr) else {}
        self.gloss = read_glossary(self.p_gloss)
        self.index()
        return self

    def index(self):
        self.by_id = {u["id"]: u for u in self.units}
        self.alias = {}
        for u in self.units:
            for a in u.get("aliases", []):
                self.alias[a] = u["id"]
            for p in u.get("parts", []):
                if p.get("block_id"):
                    self.alias.setdefault(p["block_id"], u["id"])

    def resolve(self, uid):
        uid = (uid or "").strip().strip("[]")
        if uid in self.by_id:
            return uid
        if uid in self.alias:
            return self.alias[uid]
        if "+" in uid and uid.split("+")[0] in self.by_id:
            return uid.split("+")[0]
        hits = [k for k in self.by_id if k.endswith("/" + uid)]
        return hits[0] if len(hits) == 1 else None

    def save(self):
        os.makedirs(self.dir, exist_ok=True)
        self.state["updated"] = now_iso()
        tmp = self.p_state + ".tmp"
        json.dump(self.state, open(tmp, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        os.replace(tmp, self.p_state)
        with open(self.p_units, "w", encoding="utf-8") as f:
            for u in self.units:
                f.write(json.dumps(u, ensure_ascii=False) + "\n")
        tmp = self.p_tr + ".tmp"
        json.dump(self.tr, open(tmp, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        os.replace(tmp, self.p_tr)
        write_glossary(self.p_gloss, self.gloss)

    def log_rev(self, rec):
        os.makedirs(self.dir, exist_ok=True)
        with open(self.p_rev, "a", encoding="utf-8") as f:
            f.write(json.dumps(rec, ensure_ascii=False) + "\n")

    @property
    def src(self):
        return self.state.get("src", "en")

    @property
    def tgt(self):
        return self.state.get("tgt", "zh")

    def todo(self):
        return [u for u in self.units if u.get("in_scope") and u["action"] == "translate"]

    def done_status(self, u):
        t = self.tr.get(u["id"])
        return t["status"] if t else None


# ---------------------------------------------------------------------------
# checks
# ---------------------------------------------------------------------------
FINAL = ("translated", "keep", "skip", "unreadable")


def check_unit(ws, u, rec, ratio_med=None):
    """Script checks for one unit -> {'errors','warns','reviews','terms','protected'}."""
    res = {"errors": [], "warns": [], "reviews": [], "terms": [], "protected_total": 0, "protected_missing": 0}
    if not rec:
        return res
    st = rec.get("status")
    if st in ("skip", "unreadable"):
        return res
    tgt = rec.get("target") or ""
    src = u.get("source") or ""
    if st == "keep":
        tgt = src if not tgt else tgt
    if not tgt.strip():
        res["errors"].append({"code": "empty", "message": "译文为空"})
        return res
    sl, tl = ws.src, ws.tgt
    # untranslated?
    if st == "translated" and u["words"] >= 6:
        stripped = tgt
        for it in protected_items(src, sl, u["type"]):
            stripped = stripped.replace(it.get("value", ""), " ")
        for h in applicable_terms(u, ws.gloss, sl):
            if h["status"] == "keep":
                stripped = stripped.replace(h["expected"], " ")
        if tl == "zh" and sl != "zh":
            lat, cj = latin_letters(stripped), sum(1 for c in stripped if is_cjk(c))
            if lat > 3 * max(1, cj) and lat > 40:
                res["errors"].append({"code": "untranslated", "message": "译文主要仍是原文字母，疑似未翻译"})
        elif tl == "en" and sl == "zh":
            if sum(1 for c in stripped if is_cjk(c)) > 8:
                res["errors"].append({"code": "untranslated", "message": "译文仍含较多中文字符，疑似未完整翻译"})
    # glossary
    for h in applicable_terms(u, ws.gloss, sl):
        ok = target_has(h["expected"], tgt, tl)
        bad = [v for v in h["forbidden"] if target_has(v, tgt, tl) and not target_has(h["expected"], v, tl)]
        rec_t = {"term": h["term"], "expected": h["expected"], "count": h["count"], "ok": ok and not bad,
                 "exception": h["exception"]}
        res["terms"].append(rec_t)
        if not ok:
            res["errors"].append({"code": "term", "term": h["term"], "expected": h["expected"],
                                  "message": "术语“%s”应译为“%s”%s" % (h["term"], h["expected"],
                                                                 "（例外：%s）" % h["exception"] if h["exception"] else "")})
        if bad:
            res["errors"].append({"code": "term_forbidden", "term": h["term"], "found": bad,
                                  "message": "术语“%s”出现禁用译法：%s" % (h["term"], "、".join(bad))})
    # protected items
    items = protected_items(src, sl, u["type"])
    res["protected_total"] = len(items)
    missing, pwarn = check_protected(items, tgt, tl)
    gl_keep = {h["term"] for h in applicable_terms(u, ws.gloss, sl)}
    for it in missing:
        if it["kind"] == "id" and any(it["value"].lower() == g.lower() for g in gl_keep):
            continue
        sev = it.get("severity", "error")
        if it.get("mismatch"):
            res["errors"].append({"code": "protected_ref", "value": it.get("value"),
                                  "message": "图表/公式/章节编号不对应：原文「%s」，译文中该编号未与对应标签相邻（是否改了编号？）" % it.get("value")})
            res["protected_missing"] += 1
            continue
        entry = {"code": "protected_" + it["kind"], "value": it.get("value"),
                 "message": "保护项缺失：%s「%s」" % ({"num": "数字", "cite": "引用", "cite_ay": "作者-年份引用", "ref": "图表/公式/章节编号",
                                                  "id": "名称/标识符", "math": "公式符号", "url": "URL", "doi": "DOI", "email": "邮箱"}
                                                 .get(it["kind"], it["kind"]), it.get("value"))}
        if sev == "error":
            res["errors"].append(entry)
            res["protected_missing"] += 1
        else:
            res["warns"].append(entry)
    for w in pwarn:
        res["warns"].append({"code": w["kind"], "value": w["value"], "message": w["message"]})
    if st == "translated":
        ex = extra_numbers(items, tgt, tl)
        if ex:
            res["warns"].append({"code": "extra_number", "value": ex[:6], "message": "译文出现原文没有的数字：%s" % "、".join(ex[:6])})
    # structure: table header cells, heading numbering
    if u["type"] == "table_header" and u.get("cells"):
        n_t = len([c for c in re.split(r"\s*\|\s*", tgt.strip().strip("|"))])
        if n_t != u["cells"]:
            res["errors"].append({"code": "table_cells", "message": "表头单元格数不一致：原文 %d，译文 %d（用 ' | ' 分隔）" % (u["cells"], n_t)})
    if st != "translated":
        return res
    # relations (agent confirms)
    flags, aligned = rel_compare(src, tgt, sl, tl)
    for cat, idx, hits, kind in flags:
        where = ("第 %d 句" % (idx + 1)) if idx is not None else "本段"
        words = "、".join(sorted(set(x.lower() for x in hits))[:4])
        code = "rel_" + ("negation" if cat == "neg_lexical" else cat)
        if kind == "added":
            res["reviews"].append({"code": "rel_negation_added", "sentence": idx,
                                   "message": "%s译文含否定（%s），原文对应句未检出否定，请核对是否误加" % (where, words)})
        else:
            res["reviews"].append({"code": code, "sentence": idx,
                                   "message": "%s原文含%s（%s），译文%s未检出对应表达，请回原文逐项核对" %
                                   (where, REL_NAMES[cat], words, "对应句" if idx is not None else "")})
    # anaphora
    rx = ANAPHORA_EN if sl == "en" else (ANAPHORA_ZH if sl == "zh" else None)
    if rx is not None:
        heads = [s for s in split_sentences(src, sl) if rx.match(s) and not EXPLETIVE_IT.match(s)]
        for s in heads[:2]:
            res["reviews"].append({"code": "anaphora", "message": "核对指代：“%s…” 的所指在译文中是否明确、正确" % clip_text(s, 48)})
    # repeated sentences inside one translation (pasted twice / merged duplicate paragraphs)
    seen_s, dups = set(), []
    for sent in split_sentences(tgt, tl):
        key = nospace(canon(sent)).lower()
        if len(key) >= 8:
            if key in seen_s and key not in [nospace(canon(x)).lower() for x in dups]:
                dups.append(sent)
            seen_s.add(key)
    src_keys = [nospace(canon(x)).lower() for x in split_sentences(src, sl)]
    if dups and len(src_keys) == len(set(src_keys)):
        res["warns"].append({"code": "dup_sentence", "message": "译文中有重复句子：“%s”（原文无此重复）" % clip_text(dups[0], 40)})
    # sentence counts / length ratio
    ns, nt = len(split_sentences(src, sl)), len(split_sentences(tgt, tl))
    if u["type"] in ("paragraph", "list_item", "footnote", "caption", "table_note") and ns >= 2 and (abs(ns - nt) >= 2 or nt == 1):
        res["warns"].append({"code": "sentences", "message": "句数差异较大：原文 %d 句，译文 %d 句（可能漏句或合并）" % (ns, nt)})
    if ratio_med and u["words"] >= 15:
        r = len(nospace(tgt)) / float(max(1, len(nospace(src))))
        if r < 0.45 * ratio_med:
            res["warns"].append({"code": "short", "message": "译文明显偏短（长度比 %.2f，全篇中位 %.2f），可能漏译" % (r, ratio_med)})
        elif r > 2.4 * ratio_med:
            res["warns"].append({"code": "long", "message": "译文明显偏长（长度比 %.2f，全篇中位 %.2f），可能增译" % (r, ratio_med)})
    if rec.get("basis"):
        for rv in res["reviews"]:
            rv["confirmed"] = True
            rv["note"] = "；".join(rec["basis"])[:200]
    return res


def global_checks(ws, per):
    """Coverage, duplicates and misalignment over all in-scope units."""
    issues = {"missing": [], "duplicates": [], "misaligned": [], "orphans": []}
    todo = ws.todo()
    for u in todo:
        rec = ws.tr.get(u["id"])
        if not rec or rec.get("status") not in FINAL:
            issues["missing"].append(u["id"])
    seen = {}
    for u in todo:
        rec = ws.tr.get(u["id"])
        if not rec or rec.get("status") != "translated":
            continue
        key = nospace(canon(rec.get("target", ""))).lower()
        if len(key) < 12:
            continue
        if key in seen and nospace(canon(ws.by_id[seen[key]]["source"])).lower() != nospace(canon(u["source"])).lower():
            issues["duplicates"].append([seen[key], u["id"]])
        else:
            seen.setdefault(key, u["id"])
    seq = [u for u in todo if (ws.tr.get(u["id"]) or {}).get("status") == "translated"]
    fps = [fingerprint(u["source"], ws.src) for u in seq]
    for i, u in enumerate(seq):
        tfp = fingerprint(ws.tr[u["id"]]["target"], ws.tgt)
        if not tfp:
            continue

        def score(j):
            a = fps[j]
            if not a:
                return 0.0
            return len(a & tfp) / float(len(a | tfp))
        own = score(i)
        for j in sorted((k for k in range(i - 3, i + 4) if k != i), key=lambda k: abs(k - i)):
            if 0 <= j < len(seq) and len(fps[j]) >= 2 and score(j) > own + 0.34 and score(j) >= 0.5:
                issues["misaligned"].append({"id": u["id"], "looks_like": seq[j]["id"], "own": round(own, 2),
                                             "neighbor": round(score(j), 2)})
                break
    for k in ws.tr:
        if k not in ws.by_id:
            issues["orphans"].append(k)
    return issues


def run_checks(ws):
    rows = ws.todo()
    ratios = []
    for u in rows:
        rec = ws.tr.get(u["id"])
        if rec and rec.get("status") == "translated" and u["words"] >= 15:
            ratios.append(len(nospace(rec.get("target", ""))) / float(max(1, len(nospace(u["source"])))))
    med = statistics.median(ratios) if len(ratios) >= 3 else None
    per = {}
    for u in ws.units:
        rec = ws.tr.get(u["id"])
        if rec:
            per[u["id"]] = check_unit(ws, u, rec, med)
    g = global_checks(ws, per)
    return per, g


def compute_metrics(ws, per, g):
    todo = ws.todo()
    st = collections.Counter((ws.tr.get(u["id"]) or {}).get("status", "missing") for u in todo)
    term_occ = sum(t["count"] for p in per.values() for t in p["terms"])
    term_units = sum(1 for p in per.values() for t in p["terms"])
    term_bad = sum(1 for p in per.values() for t in p["terms"] if not t["ok"])
    prot_total = sum(p["protected_total"] for p in per.values())
    prot_miss = sum(p["protected_missing"] for p in per.values())
    reviews = [r for p in per.values() for r in p["reviews"]]
    issues_src = sum(len(u.get("issues") or []) for u in ws.units if u.get("in_scope"))
    unc = sum(len((ws.tr.get(u["id"]) or {}).get("notes") or []) for u in ws.units)
    m = {
        "segments_inventory": len(ws.units),
        "in_scope_translate": len(todo),
        "translated": st.get("translated", 0),
        "kept_original_by_agent": st.get("keep", 0),
        "skipped": st.get("skip", 0),
        "unreadable": st.get("unreadable", 0),
        "kept_verbatim_auto": sum(1 for u in ws.units if u.get("in_scope") and u["action"] == "keep"),
        "excluded": sum(1 for u in ws.units if u.get("in_scope") and u["action"] == "exclude"),
        "out_of_scope": sum(1 for u in ws.units if not u.get("in_scope")),
        "missing_segments": len(g["missing"]),
        "duplicate_segments": len(g["duplicates"]),
        "misalignment_suspects": len(g["misaligned"]),
        "term_checks": term_units,
        "term_occurrences": term_occ,
        "term_violations": term_bad,
        "term_consistency": round(1 - term_bad / float(term_units), 4) if term_units else None,
        "protected_items": prot_total,
        "protected_missing": prot_miss,
        "protected_retention": round(1 - prot_miss / float(prot_total), 4) if prot_total else None,
        "table_header_mismatch": sum(1 for p in per.values() for e in p["errors"] if e["code"] == "table_cells"),
        "untranslated_suspects": sum(1 for p in per.values() for e in p["errors"] if e["code"] == "untranslated"),
        "errors_open": sum(len(p["errors"]) for p in per.values()),
        "warnings": sum(len(p["warns"]) for p in per.values()),
        "review_flags": len(reviews),
        "review_flags_confirmed": sum(1 for r in reviews if r.get("confirmed")),
        "source_issues": issues_src,
        "uncertainty_notes": unc,
        "revisions": sum(max(0, (rec.get("rev") or 1) - 1) for rec in ws.tr.values()),
    }
    m["progress"] = "%d/%d" % (m["translated"] + m["kept_original_by_agent"] + m["skipped"] + m["unreadable"], m["in_scope_translate"])
    return m


def decide_status(ws, m):
    if not ws.units:
        return "failed", "未从材料中得到任何可翻译段落"
    reasons = []
    if m["missing_segments"]:
        reasons.append("%d 段尚未翻译" % m["missing_segments"])
    if m["errors_open"]:
        reasons.append("%d 项脚本核验错误未解决（术语 %d、保护项 %d）" % (m["errors_open"], m["term_violations"], m["protected_missing"]))
    if m["skipped"] or m["unreadable"]:
        reasons.append("%d 段跳过/无法辨认" % (m["skipped"] + m["unreadable"]))
    if m["duplicate_segments"] or m["misalignment_suspects"]:
        reasons.append("重复 %d、疑似错位 %d" % (m["duplicate_segments"], m["misalignment_suspects"]))
    if reasons:
        return "partial", "；".join(reasons)
    open_rev = m["review_flags"] - m["review_flags_confirmed"]
    tail = ("；另有 %d 处语义关系提示未逐条标注确认（见 qa_report）" % open_rev) if open_rev else ""
    return "success", "范围内 %d 段全部完成，脚本核验 0 错误%s" % (m["in_scope_translate"], tail)


# ---------------------------------------------------------------------------
# batching
# ---------------------------------------------------------------------------
def pending_units(ws, redo=False, per=None):
    out = []
    for u in ws.todo():
        rec = ws.tr.get(u["id"])
        if not rec or rec.get("status") not in FINAL:
            out.append(u)
        elif redo and per and per.get(u["id"], {}).get("errors"):
            out.append(u)
    return out


def render_batch(ws, words=None, redo=False, per=None):
    words = words or ws.state.get("batch_words", 1000)
    pend = pending_units(ws, redo=redo, per=per)
    if not pend:
        return None
    batch, tot = [], 0
    for u in pend:
        if batch and tot + u["words"] > words:
            break
        batch.append(u)
        tot += u["words"]
    remaining = len(pend) - len(batch)
    L = []
    L.append("=== 待译批次：%d 段，约 %d 词（%s … %s）；之后还剩 %d 段 ===" %
             (len(batch), tot, batch[0]["id"], batch[-1]["id"], remaining))
    L.append("方向：%s → %s。逐段完整翻译，不增删、不改写科学事实；数字/单位/公式/引用编号/图表编号/URL/名称原样保留；"
             "术语必须按下表；拿不准处用 ?? 说明。" % (LANG_LABEL.get(ws.src, ws.src), LANG_LABEL.get(ws.tgt, ws.tgt)))
    hits = collections.OrderedDict()
    for u in batch:
        for h in applicable_terms(u, ws.gloss, ws.src):
            key = (h["term"].lower(), h["expected"])
            if key not in hits:
                hits[key] = h
    if hits:
        L.append("术语表（必须使用）：")
        for h in hits.values():
            tag = "（保留原文）" if h["status"] == "keep" else ""
            exc = "（%s 处例外）" % h["exception"] if h["exception"] else ""
            forb = "（禁用：%s）" % "、".join(h["forbidden"]) if h["forbidden"] else ""
            L.append("  %s → %s%s%s%s" % (h["term"], h["expected"], tag, exc, forb))
    order = [u["id"] for u in ws.todo()]
    i0 = order.index(batch[0]["id"]) if batch[0]["id"] in order else 0
    prev = next((ws.by_id[order[j]] for j in range(i0 - 1, -1, -1) if (ws.tr.get(order[j]) or {}).get("status") == "translated"), None)
    if prev is not None:
        L.append("上文（%s 的译文结尾，供衔接）：…%s" % (prev["id"], clip_text(ws.tr[prev["id"]]["target"][-140:], 140)))
    L.append("")
    for u in batch:
        meta = [u["type"] + ("/" + u["role"] if u.get("role") else ""), u.get("loc") or ""]
        if u.get("section_label"):
            meta.append("§" + clip_text(u["section_label"], 40))
        if u.get("label"):
            meta.append(u["label"])
        if u.get("merged_from"):
            meta.append("跨栏/跨页合并：" + "+".join(u["merged_from"]))
        L.append("@@ %s    [%s]" % (u["id"], " | ".join(m for m in meta if m)))
        L.append(u["source"])
        items = protected_items(u["source"], ws.src, u["type"])
        if items:
            vals = []
            for it in items:
                v = it.get("value")
                if it["kind"] == "num" and it.get("unit"):
                    v = "%s %s" % (v, it["unit"])
                if v not in vals:
                    vals.append(v)
            L.append("  [保护项] " + " · ".join(vals[:18]) + (" …" if len(vals) > 18 else ""))
        if u["type"] == "table_header":
            L.append("  [表头] 共 %d 个单元格，译文用 ' | ' 分隔并保持相同个数" % (u.get("cells") or 0))
        if u.get("issues"):
            L.append("  [原文问题] " + "；".join(u["issues"]))
        if redo and per and per.get(u["id"], {}).get("errors"):
            L.append("  [上次未通过] " + "；".join(e["message"] for e in per[u["id"]]["errors"][:6]))
            L.append("  [上次译文] " + ws.tr[u["id"]].get("target", ""))
        L.append("")
    L.append("--- 回写：" + cmdline("put <<'EOF'", ws.out) + "   （每段以“@@ 段号”开头，其后是译文；可选“?? 不确定说明”、“== 译法依据/已核对”；"
             "保留原文用“@@ 段号 [keep]”，无法辨认用“@@ 段号 [unreadable: 原因]”）")
    return "\n".join(L)


# ---------------------------------------------------------------------------
# put / import
# ---------------------------------------------------------------------------
RE_PUT_HEAD = re.compile(r"^\s*@@\s*(\S+?)\s*(?:\[\s*([A-Za-z_]+)\s*(?::\s*([^\]]*))?\])?\s*$")


def parse_put(text):
    blocks, cur = [], None
    for raw in (text or "").replace("\r\n", "\n").split("\n"):
        line = raw.rstrip()
        if line.strip().startswith("```"):
            continue
        m = RE_PUT_HEAD.match(line)
        if m:
            cur = {"id": m.group(1), "status": (m.group(2) or "translated").lower(), "reason": (m.group(3) or "").strip(),
                   "lines": [], "notes": [], "basis": []}
            blocks.append(cur)
            continue
        if cur is None:
            continue
        s = line.strip()
        if s.startswith("??"):
            cur["notes"].append(s[2:].strip())
        elif s.startswith("=="):
            cur["basis"].append(s[2:].strip())
        else:
            cur["lines"].append(line)
    for b in blocks:
        while b["lines"] and not b["lines"][-1].strip():
            b["lines"].pop()
        while b["lines"] and not b["lines"][0].strip():
            b["lines"].pop(0)
        b["target"] = "\n".join(l.strip() for l in b["lines"]).strip()
        if b["status"] in ("translate", "done", "ok"):
            b["status"] = "translated"
        if b["status"] not in ("translated", "keep", "skip", "unreadable"):
            b["notes"].append("未知状态 [%s]，按 translated 处理" % b["status"])
            b["status"] = "translated"
    return blocks


def store_record(ws, uid, target, status, notes=None, basis=None, origin="put", reason=""):
    old = ws.tr.get(uid)
    rev = (old.get("rev", 0) if old else 0) + 1
    u = ws.by_id[uid]
    if status == "keep" and not target:
        target = u["source"]
    rec = {"target": target, "status": status, "notes": list(notes or []), "basis": list(basis or []), "rev": rev,
           "time": now_iso(), "origin": origin}
    if status in ("skip", "unreadable"):
        rec["reason"] = reason or (notes[0] if notes else "")
        if not rec["notes"]:
            rec["notes"] = [("无法辨认：" if status == "unreadable" else "跳过：") + (rec["reason"] or "未说明原因")]
    ws.tr[uid] = rec
    ws.log_rev({"time": rec["time"], "id": uid, "rev": rev, "status": status, "origin": origin,
                "previous": (old or {}).get("target"), "target": target, "reason": reason or "；".join(basis or [])})
    return rec


def cmd_put(args):
    ws = WS(args.out).load()
    text = open(args.file, encoding="utf-8").read() if args.file else read_stdin_if_any(10.0)
    blocks = parse_put(text)
    if not blocks:
        print("没有读到任何“@@ 段号”块。格式：\n@@ p1:b3\n译文……\n?? 可选不确定说明\n== 可选译法依据")
        return 2
    stored, unknown = [], []
    for b in blocks:
        uid = ws.resolve(b["id"])
        if not uid:
            unknown.append(b["id"])
            continue
        if b["status"] == "translated" and not b["target"]:
            unknown.append(b["id"] + "（译文为空，未保存）")
            continue
        tgt_text = b["target"]
        if ws.by_id[uid]["type"] not in ("table_body", "code", "equation") and "\n" in tgt_text:
            parts = [x for x in tgt_text.split("\n") if x.strip()]
            tgt_text = join_parts(parts) if ws.tgt not in ("zh", "ja") else "".join(
                (x if not out_i or is_cjk(x[:1]) or is_cjk(parts[out_i - 1][-1:]) else " " + x) for out_i, x in enumerate(parts))
        store_record(ws, uid, tgt_text, b["status"], b["notes"], b["basis"], "put", b["reason"] or args.reason or "")
        stored.append(uid)
    ws.state.setdefault("change_log", []).append({"time": now_iso(), "action": "put", "segments": stored[:200],
                                                  "count": len(stored), "reason": args.reason or ""})
    ws.save()
    per, g = run_checks(ws)
    m = compute_metrics(ws, per, g)
    export_all(ws, per, g, m)
    print("已保存 %d 段%s。进度 %s；本批核验：" % (len(stored), ("；无法识别的段号：%s" % "、".join(unknown)) if unknown else "",
                                       m["progress"]))
    bad = 0
    for uid in stored:
        p = per.get(uid, {"errors": [], "warns": [], "reviews": []})
        if p["errors"]:
            bad += 1
            print("  ✗ %s：%s" % (uid, "；".join(e["message"] for e in p["errors"][:6])))
            more = [w["message"] for w in p["warns"][:3]] + [r["message"] for r in p["reviews"] if not r.get("confirmed")][:3]
            if more:
                print("    △ " + "；".join(more))
        else:
            msgs = [w["message"] for w in p["warns"][:3]] + [r["message"] for r in p["reviews"] if not r.get("confirmed")][:3]
            conf = sum(1 for r in p["reviews"] if r.get("confirmed"))
            if msgs:
                print("  △ %s：%s" % (uid, "；".join(msgs)))
            else:
                print("  ✓ %s%s" % (uid, ("（%d 处语义提示已标注核对）" % conf) if conf else ""))
    if bad:
        print("→ 先修正 ✗ 项：用同样格式重新 put 这些段（会覆盖并记入修订记录）。")
    if any(r for uid in stored for r in per.get(uid, {}).get("reviews", []) if not r.get("confirmed")):
        print("→ △ 中的语义提示需回原文逐项确认；确认无误可在该段加一行“== 已核对：……”后重新 put。")
    if not args.no_next:
        b = render_batch(ws, args.words)
        if b:
            print("\n" + b)
        else:
            print("\n范围内段落已全部有译文。下一步：" + cmdline("finalize", ws.out))
    return 0


def split_paragraphs_text(text):
    t = (text or "").replace("\r\n", "\n")
    if re.search(r"^\s*@@\s*\S+", t, re.M):
        return None
    paras = [re.sub(r"\s*\n\s*", " " if not cjk_ratio(p) > 0.3 else "", p).strip() for p in re.split(r"\n\s*\n", t)]
    paras = [re.sub(r"^\s*(?:#{1,6}\s+|>\s*|[-*]\s+)", "", p) for p in paras if p.strip()]
    return paras


def align_import(ws, paras):
    """DP alignment (1-1, 1-0, 0-1, 2-1, 1-2) of translated paragraphs to in-scope units."""
    src = ws.todo()
    n, m = len(src), len(paras)
    Ls = [max(1, len(nospace(u["source"]))) for u in src]
    Lt = [max(1, len(nospace(p))) for p in paras]
    ratio = (sum(Lt) / float(sum(Ls))) if Ls and Lt else 1.0
    fs = [fingerprint(u["source"], ws.src) for u in src]
    ft = [fingerprint(p, ws.tgt) for p in paras]
    INF = float("inf")
    D = [[INF] * (m + 1) for _ in range(n + 1)]
    B = [[None] * (m + 1) for _ in range(n + 1)]
    D[0][0] = 0.0

    def cost(i0, i1, j0, j1):
        ls = sum(Ls[i0:i1]) * ratio
        lt = sum(Lt[j0:j1])
        c = abs(math.log((lt + 5.0) / (ls + 5.0))) * 2.2
        a = set().union(*fs[i0:i1]) if i1 > i0 else set()
        b = set().union(*ft[j0:j1]) if j1 > j0 else set()
        if a or b:
            c -= 2.0 * len(a & b) / float(max(1, len(a | b)))
        return c
    moves = ((1, 1, 0.0), (1, 0, 3.0), (0, 1, 3.0), (2, 1, 1.2), (1, 2, 1.2))
    for i in range(n + 1):
        for j in range(m + 1):
            if D[i][j] == INF:
                continue
            for di, dj, pen in moves:
                ii, jj = i + di, j + dj
                if ii > n or jj > m:
                    continue
                c = D[i][j] + pen + (cost(i, ii, j, jj) if di and dj else 0.0)
                if c < D[ii][jj]:
                    D[ii][jj] = c
                    B[ii][jj] = (i, j)
    path = []
    i, j = n, m
    while (i, j) != (0, 0):
        pi, pj = B[i][j]
        path.append((pi, i, pj, j))
        i, j = pi, pj
    path.reverse()
    return src, path


def cmd_import(args):
    ws = WS(args.out).load()
    text = open(args.file, encoding="utf-8").read()
    if args.format == "put" or (args.format == "auto" and re.search(r"^\s*@@\s*\S+", text, re.M)):
        args2 = argparse.Namespace(out=args.out, file=args.file, no_next=True, reason="import", words=None)
        return cmd_put(args2)
    if args.format == "json" or (args.format == "auto" and text.lstrip().startswith(("[", "{"))):
        data = json.loads(text)
        if isinstance(data, dict):
            data = data.get("segments") or data.get("translations") or list(data.items())
        n = 0
        for it in data:
            if isinstance(it, (list, tuple)) and len(it) == 2:
                uid, tgt = it
            else:
                uid = next((it.get(k) for k in SEG_ID_KEYS if it.get(k)), None)
                tgt = next((it.get(k) for k in ("target", "translation", "译文", "text") if isinstance(it.get(k), str)), "")
            r = ws.resolve(str(uid)) if uid is not None else None
            if r and tgt:
                store_record(ws, r, tgt, "translated", origin="import-json")
                n += 1
        ws.save()
        print("导入 %d 段（按 id）" % n)
    else:
        paras = split_paragraphs_text(text)
        src, path = align_import(ws, paras)
        stats = collections.Counter()
        report = []
        for i0, i1, j0, j1 in path:
            di, dj = i1 - i0, j1 - j0
            if di == 1 and dj == 1:
                store_record(ws, src[i0]["id"], paras[j0], "translated", origin="import-aligned")
                stats["1-1"] += 1
            elif di == 1 and dj == 0:
                stats["missing"] += 1
                report.append("缺失：%s 没有对应译文段" % src[i0]["id"])
            elif di == 0 and dj == 1:
                stats["extra"] += 1
                report.append("多出：译文第 %d 段没有对应原文（%s）" % (j0 + 1, clip_text(paras[j0], 40)))
            elif di == 2 and dj == 1:
                store_record(ws, src[i0]["id"], paras[j0], "translated", origin="import-aligned",
                             notes=["导入时与 %s 合并为一段译文" % src[i0 + 1]["id"]])
                stats["merged"] += 1
                report.append("合并：%s+%s 对应译文第 %d 段（%s 记为缺失）" % (src[i0]["id"], src[i0 + 1]["id"], j0 + 1, src[i0 + 1]["id"]))
            elif di == 1 and dj == 2:
                store_record(ws, src[i0]["id"], paras[j0] + "\n" + paras[j0 + 1], "translated", origin="import-aligned",
                             notes=["导入时由译文第 %d、%d 两段合并" % (j0 + 1, j0 + 2)])
                stats["split"] += 1
        ws.state.setdefault("change_log", []).append({"time": now_iso(), "action": "import", "file": args.file,
                                                      "alignment": dict(stats)})
        ws.save()
        print("导入对齐：%s" % dict(stats))
        for r in report[:30]:
            print("  " + r)
    per, g = run_checks(ws)
    m = compute_metrics(ws, per, g)
    export_all(ws, per, g, m)
    print_metrics(m)
    return 0


# ---------------------------------------------------------------------------
# exports
# ---------------------------------------------------------------------------
def unit_view(ws, u, per):
    rec = ws.tr.get(u["id"])
    if not u.get("in_scope"):
        status = "out_of_scope"
    elif u["action"] == "keep":
        status = "kept_verbatim"
    elif u["action"] == "exclude":
        status = "excluded"
    elif rec:
        status = {"translated": "translated", "keep": "kept_by_agent", "skip": "skipped", "unreadable": "unreadable"}.get(rec["status"], rec["status"])
    else:
        status = "missing"
    target = rec.get("target") if rec else (u["source"] if u["action"] == "keep" and u.get("in_scope") else None)
    p = per.get(u["id"], {"errors": [], "warns": [], "reviews": [], "terms": []})
    v = {"id": u["id"], "doc": u.get("doc"), "type": u["type"], "role": u.get("role"), "category": u["category"],
         "status": status, "location": {"loc": u.get("loc"), "page": u.get("page"), "pages": u.get("pages"),
                                        "parts": u.get("parts")},
         "section": u.get("section_label"), "label": u.get("label"), "source": u["source"], "target": target,
         "notes": (rec or {}).get("notes", []), "basis": (rec or {}).get("basis", []),
         "source_issues": u.get("issues", []), "reason": u.get("reason") if status in ("kept_verbatim", "excluded", "out_of_scope") else (rec or {}).get("reason"),
         "checks": {"errors": p["errors"], "warnings": p["warns"], "reviews": p["reviews"], "terms": p["terms"]},
         "revision": (rec or {}).get("rev")}
    if rec and rec.get("status") == "translated":
        ss, ts = split_sentences(u["source"], ws.src), split_sentences(rec["target"], ws.tgt)
        v["sentences"] = {"source": len(ss), "target": len(ts), "paired": len(ss) == len(ts)}
        if len(ss) == len(ts) and len(ss) > 1:
            v["sentence_pairs"] = [[a, b] for a, b in zip(ss, ts)]
    if u.get("merged_from"):
        v["merged_from"] = u["merged_from"]
    if u.get("cells"):
        v["cells"] = u["cells"]
    return v


def esc_md(s):
    return (s or "").replace("\r", "")


def render_bilingual_md(ws, rows, m, status, reason):
    L = []
    title = next((r["source"] for r in rows if r["type"] == "title"), None) or ws.state.get("title") or "文献"
    L.append("# 双语对照：%s" % clip_text(title, 120))
    L.append("")
    L.append("> %s → %s · 范围内 %s 段已完成 · 漏段 %d · 重复 %d · 疑似错位 %d · 术语违规 %d · 保护项遗漏 %d · 状态 **%s**" %
             (LANG_LABEL.get(ws.src, ws.src), LANG_LABEL.get(ws.tgt, ws.tgt), m["progress"], m["missing_segments"],
              m["duplicate_segments"], m["misalignment_suspects"], m["term_violations"], m["protected_missing"], status))
    L.append("> 段号 = 原文定位（PDF：p页:b块；跨栏/跨页段落合并为一个段号并列出各部分）。✗ 脚本核验错误，△ 需人工确认，✓ 通过。")
    L.append("> 生成：translate_paper.py %s · %s" % (TP_VERSION, now_iso()))
    L.append("")
    cur_sec = None
    for r in rows:
        if r["status"] == "out_of_scope":
            continue
        sec = r.get("section")
        if sec and sec != cur_sec and r["type"] != "heading":
            cur_sec = sec
        if r["type"] == "heading":
            cur_sec = sec
        flag = "✗" if r["checks"]["errors"] else ("△" if (r["checks"]["warnings"] or any(not x.get("confirmed") for x in r["checks"]["reviews"])) else "✓")
        if r["status"] in ("kept_verbatim", "excluded"):
            flag = "·"
        loc = r["location"]
        parts = loc.get("parts") or []
        bb = ""
        if parts and parts[0].get("bbox"):
            bb = " · bbox %s" % parts[0]["bbox"]
        head = "### %s [%s] %s · %s%s%s" % (flag, r["id"], r["type"] + ("/" + r["role"] if r.get("role") else ""),
                                           loc.get("loc") or "", bb, (" · " + r["label"]) if r.get("label") else "")
        if r.get("merged_from"):
            head += " · 合并 " + "+".join(r["merged_from"])
        L.append(head)
        if r["status"] in ("kept_verbatim", "excluded"):
            L.append("*%s：%s*" % ("保留原文" if r["status"] == "kept_verbatim" else "未译", r.get("reason") or ""))
            L.append("")
            if r["type"] in ("equation", "code", "table_body"):
                L += ["```text", clip_text(r["source"], 1500), "```"]
            else:
                L.append("> " + clip_text(r["source"], 600).replace("\n", " "))
            for s_ in r.get("source_issues") or []:
                L.append("- 原文问题：" + s_)
            L.append("")
            continue
        L.append("**原文**")
        L.append("")
        L.append(esc_md(r["source"]))
        L.append("")
        L.append("**译文**%s" % ({"missing": "（缺）", "skipped": "（跳过）", "unreadable": "（无法辨认）",
                                  "kept_by_agent": "（保留原文）"}.get(r["status"], "")))
        L.append("")
        L.append(esc_md(r["target"] or "—"))
        L.append("")
        info = []
        if r["checks"]["terms"]:
            info.append("术语：" + "；".join("%s→%s%s" % (t["term"], t["expected"], "" if t["ok"] else "✗") for t in r["checks"]["terms"]))
        for e in r["checks"]["errors"]:
            info.append("✗ " + e["message"])
        for w in r["checks"]["warnings"]:
            info.append("△ " + w["message"])
        for rv in r["checks"]["reviews"]:
            info.append(("☑ " if rv.get("confirmed") else "△ ") + rv["message"] + (("（%s）" % rv["note"]) if rv.get("note") else ""))
        for n in r.get("notes") or []:
            info.append("?? " + n)
        for b in r.get("basis") or []:
            info.append("依据：" + b)
        for s in r.get("source_issues") or []:
            info.append("原文问题：" + s)
        if r.get("sentence_pairs") and len(r["sentence_pairs"]) <= 12:
            info.append("句对照：" + " ‖ ".join("S%d %s ⇄ %s" % (k + 1, clip_text(a, 60), clip_text(b, 40))
                                              for k, (a, b) in enumerate(r["sentence_pairs"][:4])) + (" …" if len(r["sentence_pairs"]) > 4 else ""))
        if info:
            for x in info:
                L.append("- " + x)
            L.append("")
    return "\n".join(L) + "\n"


def render_bilingual_html(ws, rows, m, status):
    h = []
    h.append("<!DOCTYPE html><html><head><meta charset='utf-8'><title>双语对照</title><style>")
    h.append("body{font-family:system-ui,'Noto Sans CJK SC','PingFang SC',sans-serif;margin:24px;color:#222}"
             "table{border-collapse:collapse;width:100%;table-layout:fixed}td,th{border:1px solid #ddd;padding:8px;"
             "vertical-align:top;font-size:14px;line-height:1.55}th{background:#f4f4f4}td.id{width:13%;font-size:12px;color:#555}"
             "td.qa{width:18%;font-size:12px}tr.err td{background:#fff1f0}tr.warn td{background:#fffbe6}tr.kept td{color:#888;"
             "background:#fafafa}.meta{color:#666;font-size:13px}@media print{tr{page-break-inside:avoid}}")
    h.append("</style></head><body>")
    h.append("<h2>双语对照（%s → %s）</h2>" % (LANG_LABEL.get(ws.src, ws.src), LANG_LABEL.get(ws.tgt, ws.tgt)))
    h.append("<p class='meta'>进度 %s · 漏段 %d · 重复 %d · 疑似错位 %d · 术语违规 %d · 保护项遗漏 %d · 状态 %s</p>" %
             (m["progress"], m["missing_segments"], m["duplicate_segments"], m["misalignment_suspects"], m["term_violations"],
              m["protected_missing"], _html.escape(status)))
    h.append("<table><tr><th>段号 / 定位</th><th>原文</th><th>译文</th><th>核验</th></tr>")
    for r in rows:
        if r["status"] == "out_of_scope":
            continue
        cls = "err" if r["checks"]["errors"] else ("warn" if r["checks"]["warnings"] or any(not x.get("confirmed") for x in r["checks"]["reviews"]) else "")
        if r["status"] in ("kept_verbatim", "excluded"):
            cls = "kept"
        qa = [_html.escape(e["message"]) for e in r["checks"]["errors"]] + \
             [_html.escape(w["message"]) for w in r["checks"]["warnings"]] + \
             [("☑ " if x.get("confirmed") else "△ ") + _html.escape(x["message"]) for x in r["checks"]["reviews"]] + \
             ["?? " + _html.escape(n) for n in r.get("notes") or []]
        if r["status"] in ("kept_verbatim", "excluded"):
            qa = [_html.escape(r.get("reason") or "")]
        tgt = r["target"] if r["status"] not in ("kept_verbatim", "excluded") else "（%s）" % ("保留原文" if r["status"] == "kept_verbatim" else "未译")
        h.append("<tr class='%s'><td class='id'><b>%s</b><br>%s<br>%s%s</td><td>%s</td><td>%s</td><td class='qa'>%s</td></tr>" % (
            cls, _html.escape(r["id"]), _html.escape(r["type"]), _html.escape(r["location"].get("loc") or ""),
            ("<br>" + _html.escape(r["label"])) if r.get("label") else "",
            _html.escape(r["source"]).replace("\n", "<br>"), _html.escape(tgt or "（缺）").replace("\n", "<br>"),
            "<br>".join(qa) or "✓"))
    h.append("</table></body></html>")
    return "\n".join(h)


def render_translation_md(ws, rows):
    L = []
    for r in rows:
        if r["status"] in ("out_of_scope", "excluded"):
            continue
        t = r["target"] if r["target"] else "【缺：%s 未翻译】" % r["id"]
        if r["type"] == "title":
            L.append("# " + t)
        elif r["type"] == "heading":
            L.append("## " + t)
        elif r["type"] == "table_header":
            L.append("%s 表头：%s" % (r.get("label") or "", t))
        elif r["type"] in ("equation", "code", "table_body"):
            L.append("```text\n%s\n```" % t)
        else:
            L.append(t)
        L.append("")
    return "\n".join(L)


def render_qa_md(ws, rows, m, g, status, reason):
    L = ["# 译文核验报告", "", "- 状态：**%s**（%s）" % (status, reason), "- 方向：%s → %s" % (ws.src, ws.tgt), ""]
    L.append("## 指标")
    L.append("")
    L.append("| 指标 | 值 | 由谁判定 |")
    L.append("|---|---|---|")
    names = [("in_scope_translate", "范围内待译段", "脚本"), ("translated", "已译段", "脚本"), ("missing_segments", "漏段数", "脚本"),
             ("duplicate_segments", "重复段", "脚本"), ("misalignment_suspects", "疑似错位", "脚本"),
             ("term_checks", "术语检查次数（段×术语）", "脚本"), ("term_violations", "误译术语数", "脚本"),
             ("term_consistency", "术语一致率", "脚本"), ("protected_items", "保护项总数", "脚本"),
             ("protected_missing", "保护项遗漏数", "脚本"), ("protected_retention", "保护项保留率", "脚本"),
             ("table_header_mismatch", "表头单元格不一致", "脚本"), ("untranslated_suspects", "疑似未翻译", "脚本"),
             ("warnings", "警告（单位/句数/长度/额外数字）", "脚本→Agent 复核"), ("review_flags", "语义关系与指代提示", "Agent 确认"),
             ("review_flags_confirmed", "其中已确认", "Agent 确认"), ("source_issues", "原文问题（字形/OCR/图片表格）", "脚本→人工"),
             ("uncertainty_notes", "Agent 标注的不确定项", "Agent"), ("revisions", "修订次数", "记录")]
    for k, n, who in names:
        L.append("| %s | %s | %s |" % (n, m.get(k), who))
    L.append("")
    L.append("## 段落级问题")
    L.append("")
    for k, lab in (("missing", "漏段"), ("duplicates", "重复"), ("misaligned", "疑似错位"), ("orphans", "未知段号")):
        if g.get(k):
            L.append("- %s：%s" % (lab, "、".join(json.dumps(x, ensure_ascii=False) if not isinstance(x, str) else x for x in g[k][:50])))
    if not any(g.get(k) for k in ("missing", "duplicates", "misaligned", "orphans")):
        L.append("- 无")
    L.append("")
    L.append("## 逐段问题")
    L.append("")
    n = 0
    for r in rows:
        if r["status"] == "out_of_scope":
            continue
        c = r["checks"]
        items = [("✗", e["message"]) for e in c["errors"]] + [("△", w["message"]) for w in c["warnings"]] + \
                [("☑" if x.get("confirmed") else "△", x["message"]) for x in c["reviews"]] + \
                [("??", x) for x in r.get("notes") or []] + [("◇", x) for x in r.get("source_issues") or []]
        if not items:
            continue
        n += 1
        L.append("- **%s**（%s）" % (r["id"], r["location"].get("loc") or ""))
        for sym, msg in items[:12]:
            L.append("  - %s %s" % (sym, msg))
    if not n:
        L.append("- 无")
    L.append("")
    L.append("## 检查分工")
    L.append("")
    L.append("- 脚本（确定性）：段落清点与覆盖、重复、错位（保护项指纹）、术语表执行（含语境/例外/禁用译法）、数字/单位/引用/图表与公式编号/名称/URL/公式符号保留、"
             "表头单元格数、疑似未译、句数与长度比异常。")
    L.append("- Agent（语义）：翻译本身；否定、情态、数量限定、因果、转折、条件与指代是否忠实（脚本只提示，需回原文逐项确认并用“== 已核对”记录）；"
             "术语例外是否成立；原文无法辨认/歧义处的处理。")
    return "\n".join(L) + "\n"


def map_status_value(value, desc):
    if isinstance(desc, dict):
        if isinstance(desc.get("enum"), list):
            desc = " ".join(str(x) for x in desc["enum"])
        else:
            desc = str(desc.get("description") or desc.get("pattern") or "")
    elif isinstance(desc, list):
        desc = " ".join(str(x) for x in desc)
    if not isinstance(desc, str):
        return value
    opts = re.findall(r"[A-Za-z_]+", desc)
    low = [o.lower() for o in opts]
    groups = {"success": ("success", "succeeded", "completed", "complete", "done", "ok", "finished"),
              "partial": ("partial", "partially_completed", "incomplete", "partial_success"),
              "failed": ("failed", "failure", "error", "fail")}
    for o, lo in zip(opts, low):
        if lo in groups.get(value, ()):
            return o
    return value


AUTOFILL = [
    (r"^case_?id$", "case_id"),
    (r"source_?lang|src_?lang|源语言", "src"), (r"target_?lang|tgt_?lang|目标语言", "tgt"),
    (r"gloss|termin|terms?$|术语", "glossary"),
    (r"uncertain|ambigu|unresolved|疑|不确定|存疑", "uncertainty"),
    (r"qa|quality|check|verif|valid|issue|核验|校验|质检|检查", "qa"),
    (r"metric|stat|统计|指标", "metrics"),
    (r"bilingual|align|parallel|segment|paragraph|对照|段落|逐段", "rows"),
    (r"translation|translated|译文|翻译", "rows_or_text"),
    (r"evidence|location|locator|定位|证据", "locations"),
    (r"^status$|状态", "status"), (r"status_?reason|reason|原因", "status_reason"),
    (r"summary|notes?$|remark|备注|说明|概述", "summary"),
    (r"path|file|文件|路径|artifact", "artifact"),
]


def expected_type(desc):
    if isinstance(desc, dict):
        t = desc.get("type")
        if isinstance(t, list):
            t = next((x for x in t if x != "null"), None)
        if isinstance(t, str):
            return t
        if "items" in desc:
            return "array"
        if "properties" in desc:
            return "object"
    return None


def autofill_value(kind, field, desc, ctx):
    et = expected_type(desc)
    v = _autofill_raw(kind, field, desc, ctx)
    if et == "array" and isinstance(v, dict):
        if kind == "qa":
            return ctx["uncertainty"]
        if kind == "metrics":
            return [{"metric": k, "value": x} for k, x in v.items()]
        return [v]
    if et == "string" and isinstance(v, (list, dict)):
        if kind in ("rows", "rows_or_text"):
            return ctx["text"]
        if kind == "qa":
            return "%s：%s" % (ctx["status"], ctx["status_reason"])
        return json.dumps(v, ensure_ascii=False)
    if et == "object" and isinstance(v, list):
        return {"items": v}
    if et in ("number", "integer") and kind == "metrics":
        return None
    return v


def _autofill_raw(kind, field, desc, ctx):
    d = (desc if isinstance(desc, str) else json.dumps(desc, ensure_ascii=False) if desc is not None else "").lower()
    if kind == "rows_or_text":
        if re.search(r"\bstring\b|\btext\b|markdown|全文|字符串", d) and not re.search(r"list|array|\[|每段|segment|paragraph", d):
            return ctx["text"]
        kind = "rows"
    if kind == "rows":
        return ctx["rows_compact"]
    if kind == "artifact":
        if re.search(r"gloss|term|术语", field.lower() + d):
            return ctx["paths"]["glossary_tsv"]
        if re.search(r"qa|check|核验|report", field.lower() + d):
            return ctx["paths"]["qa_report_md"]
        if re.search(r"html", field.lower() + d):
            return ctx["paths"]["bilingual_html"]
        return ctx["paths"]["bilingual_md"]
    return ctx.get(kind)


def update_result(ws, rows, m, g, status, reason, per):
    p = os.path.join(ws.out, "result.json")
    try:
        r = json.load(open(p, encoding="utf-8")) if os.path.isfile(p) else {}
        if not isinstance(r, dict):
            r = {}
    except Exception:
        shutil.copyfile(p, p + ".bak")
        r = {}
    st = ws.state
    contract = st.get("contract")
    fields = st.get("contract_fields") or []
    desc = {}
    if isinstance(contract, dict):
        props = contract.get("properties") if isinstance(contract.get("properties"), dict) else contract
        for f in fields:
            desc[f] = props.get(f) if isinstance(props, dict) else None
    paths = {"bilingual_md": os.path.join(ws.out, "bilingual.md"), "bilingual_html": os.path.join(ws.out, "bilingual.html"),
             "translation_md": os.path.join(ws.out, "translation.md"), "alignment_json": os.path.join(ws.out, "alignment.json"),
             "glossary_tsv": ws.p_gloss, "glossary_json": os.path.join(ws.out, "glossary.json"),
             "qa_report_json": os.path.join(ws.out, "qa_report.json"), "qa_report_md": os.path.join(ws.out, "qa_report.md")}
    rows_compact = [{"id": x["id"], "type": x["type"], "location": x["location"]["loc"], "page": x["location"].get("page"),
                     "parts": x["location"].get("parts"), "source": x["source"], "translation": x["target"],
                     "status": x["status"], "notes": x["notes"] + x["source_issues"]} for x in rows
                    if x["status"] not in ("out_of_scope",)]
    unc = uncertainty_list(ws, rows)
    gl = glossary_report(ws, per, applied_only=True)
    ctx = {"case_id": st.get("case_id"), "src": ws.src, "tgt": ws.tgt, "glossary": gl, "uncertainty": unc,
           "qa": {"metrics": m, "segment_issues": g, "report": paths["qa_report_md"]}, "metrics": m,
           "rows_compact": rows_compact, "text": render_translation_md(ws, rows),
           "locations": [{"id": x["id"], "location": x["location"]} for x in rows if x["status"] != "out_of_scope"],
           "status": status, "status_reason": reason, "paths": paths,
           "summary": "%s→%s 翻译：%s；漏段 %d，术语违规 %d，保护项遗漏 %d。双语对照见 %s" % (
               ws.src, ws.tgt, m["progress"], m["missing_segments"], m["term_violations"], m["protected_missing"], paths["bilingual_md"])}
    auto = set(st.get("autofilled") or [])
    previous_hashes = st.get("autofill_hashes") or {}

    def value_hash(value):
        payload = json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
        return hashlib.sha256(payload.encode("utf-8")).hexdigest()

    # A value explicitly edited since the last export is now owned by the Agent.
    auto.difference_update(f for f in previous_hashes if f in auto and r.get(f) is not None
                           and value_hash(r[f]) != previous_hashes[f])
    filled = []
    kinds_filled = set()
    for f in fields:
        if f in ("case_id",):
            continue
        if r.get(f) is not None and f not in auto:
            continue
        kind = None
        for rx, k in AUTOFILL:
            if re.search(rx, f, re.I):
                kind = k
                break
        if kind is None:
            dd = desc.get(f)
            dtext = dd if isinstance(dd, str) else json.dumps(dd, ensure_ascii=False) if dd else ""
            for rx, k in AUTOFILL:
                if k not in ("status", "status_reason", "case_id") and re.search(rx, dtext, re.I):
                    kind = k
                    break
        if kind is None:
            continue
        val = autofill_value(kind, f, desc.get(f), ctx)
        if kind == "status":
            val = map_status_value(status, desc.get(f))
        if val is not None:
            r[f] = val
            auto.add(f)
            filled.append(f)
            kinds_filled.add(kind)
    st["autofilled"] = sorted(auto)
    r["case_id"] = st.get("case_id")
    ov = st.get("status_override")
    if "status" not in fields or "status" in auto or r.get("status") in (None, "partial", "success", "failed"):
        r["status"] = map_status_value(ov["status"] if ov else status, desc.get("status"))
        if "status" in fields:
            auto.add("status")
            st["autofilled"] = sorted(auto)
    if ov or "status_reason" not in fields or "status_reason" in auto or r.get("status_reason") is None:
        r["status_reason"] = (ov["reason"] if ov else reason)
    r["sources"] = st.get("sources", [])
    if "uncertainty" in kinds_filled and "uncertainty" not in fields:
        r.pop("uncertainty", None)
    elif "uncertainty" not in fields or "uncertainty" in auto:
        r["uncertainty"] = unc
    r["change_log"] = st.get("change_log", [])[-200:]
    r["translation_qa"] = m
    r["artifacts"] = paths
    for f in fields:
        r.setdefault(f, None)
    st["autofill_hashes"] = {f: value_hash(r[f]) for f in auto if f in r}
    tmp = p + ".tmp"
    json.dump(r, open(tmp, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
    os.replace(tmp, p)
    return filled, [f for f in fields if r.get(f) is None]


def uncertainty_list(ws, rows):
    out = []
    for r in rows:
        if r["status"] == "out_of_scope":
            continue
        for n in r.get("notes") or []:
            out.append({"id": r["id"], "location": r["location"]["loc"], "type": "agent_note", "detail": n})
        for s in r.get("source_issues") or []:
            out.append({"id": r["id"], "location": r["location"]["loc"], "type": "source_issue", "detail": s})
        if r["status"] in ("missing", "skipped", "unreadable"):
            out.append({"id": r["id"], "location": r["location"]["loc"], "type": r["status"],
                        "detail": r.get("reason") or ("尚未翻译" if r["status"] == "missing" else "")})
        for e in r["checks"]["errors"]:
            out.append({"id": r["id"], "location": r["location"]["loc"], "type": "check_error", "detail": e["message"]})
        for x in r["checks"]["reviews"]:
            if not x.get("confirmed"):
                out.append({"id": r["id"], "location": r["location"]["loc"], "type": "needs_review", "detail": x["message"]})
    return out


def glossary_report(ws, per, applied_only=False):
    use = collections.defaultdict(lambda: {"occurrences": 0, "segments": [], "violations": []})
    for uid, p in per.items():
        for t in p["terms"]:
            k = t["term"].lower()
            use[k]["occurrences"] += t["count"]
            use[k]["segments"].append(uid)
            if not t["ok"]:
                use[k]["violations"].append(uid)
    out = []
    for e in ws.gloss:
        if e["status"] in ("ignore",) or (applied_only and e["status"] not in ("locked", "keep")):
            continue
        u = use.get(e["term"].lower(), {"occurrences": 0, "segments": [], "violations": []})
        out.append({"term": e["term"], "translation": e["translation"], "status": e["status"], "context": e.get("context") or None,
                    "exceptions": e.get("exceptions") or None, "forbidden": e.get("forbidden") or None, "note": e.get("note") or None,
                    "occurrences": u["occurrences"], "segments": u["segments"][:60], "violations": u["violations"]})
    return out


def export_all(ws, per=None, g=None, m=None, quiet=True):
    if per is None:
        per, g = run_checks(ws)
        m = compute_metrics(ws, per, g)
    status, reason = decide_status(ws, m)
    rows = [unit_view(ws, u, per) for u in ws.units]
    os.makedirs(ws.out, exist_ok=True)
    with open(os.path.join(ws.out, "alignment.json"), "w", encoding="utf-8") as f:
        json.dump({"schema": TP_SCHEMA, "src": ws.src, "tgt": ws.tgt, "case_id": ws.state.get("case_id"),
                   "coordinate_system": COORDS, "segments": rows}, f, ensure_ascii=False, indent=1)
    with open(os.path.join(ws.out, "bilingual.md"), "w", encoding="utf-8") as f:
        f.write(render_bilingual_md(ws, rows, m, status, reason))
    with open(os.path.join(ws.out, "bilingual.html"), "w", encoding="utf-8") as f:
        f.write(render_bilingual_html(ws, rows, m, status))
    with open(os.path.join(ws.out, "translation.md"), "w", encoding="utf-8") as f:
        f.write(render_translation_md(ws, rows))
    gl = glossary_report(ws, per)
    with open(os.path.join(ws.out, "glossary.json"), "w", encoding="utf-8") as f:
        json.dump(gl, f, ensure_ascii=False, indent=1)
    with open(os.path.join(ws.out, "qa_report.json"), "w", encoding="utf-8") as f:
        json.dump({"status": status, "status_reason": reason, "metrics": m, "segment_issues": g,
                   "per_segment": {k: v for k, v in per.items() if v["errors"] or v["warns"] or v["reviews"]}}, f,
                  ensure_ascii=False, indent=1)
    with open(os.path.join(ws.out, "qa_report.md"), "w", encoding="utf-8") as f:
        f.write(render_qa_md(ws, rows, m, g, status, reason))
    filled, unfilled = update_result(ws, rows, m, g, status, reason, per)
    ws.save()
    return status, reason, filled, unfilled


def print_metrics(m):
    print("指标：进度 %s｜漏段 %d｜重复 %d｜疑似错位 %d｜误译术语 %d（术语检查 %d，一致率 %s）｜保护项遗漏 %d/%d｜表头不一致 %d｜"
          "疑似未译 %d｜警告 %d｜语义提示 %d（已确认 %d）｜原文问题 %d" % (
              m["progress"], m["missing_segments"], m["duplicate_segments"], m["misalignment_suspects"], m["term_violations"],
              m["term_checks"], m["term_consistency"], m["protected_missing"], m["protected_items"], m["table_header_mismatch"],
              m["untranslated_suspects"], m["warnings"], m["review_flags"], m["review_flags_confirmed"], m["source_issues"]))


# ---------------------------------------------------------------------------
# commands
# ---------------------------------------------------------------------------
def scope_hints(text):
    """Scope clues in the task text -> suggested flags (printed for the Agent, never applied automatically)."""
    t = text or ""
    hints, secs, pages = [], [], []
    for m in re.finditer(r"(?:Sections?|Sec\.|§)\s*(\d+(?:\.\d+)*)(?:\s*(?:and|,|&|-|–|to)\s*(\d+(?:\.\d+)*))?", t, re.I):
        secs += [g for g in m.groups() if g]
    for m in re.finditer(r"第\s*(\d+(?:\.\d+)*)\s*(?:[-–至到~、和]\s*(\d+(?:\.\d+)*))?\s*[节章]", t):
        secs += [g for g in m.groups() if g]
    for w, key in (("abstract", "abstract"), ("摘要", "abstract"), ("introduction", "introduction"), ("引言", "introduction"),
                   ("conclusion", "conclusion"), ("结论", "conclusion"), ("related work", "related work"), ("相关工作", "related work")):
        if re.search(r"\b%s\b" % w if w.isascii() else w, t, re.I):
            secs.append(key)
    for m in re.finditer(r"(?:pages?|pp?\.)\s*(\d+)(?:\s*(?:-|–|to)\s*(\d+))?", t, re.I):
        pages.append(m.group(1) + ("-" + m.group(2) if m.group(2) else ""))
    for m in re.finditer(r"第\s*(\d+)\s*(?:[-–至到~]\s*(\d+))?\s*页", t):
        pages.append(m.group(1) + ("-" + m.group(2) if m.group(2) else ""))
    if secs:
        hints.append("--sections " + ",".join(dict.fromkeys(secs)))
    if pages:
        hints.append("--pages " + ",".join(dict.fromkeys(pages)))
    if re.search(r"table (?:body|content|cell)|表格内容|表体|单元格|all tables", t, re.I):
        hints.append("--include table_body")
    if re.search(r"(?:translate|翻译|译出)[^。\n]{0,30}(?:references|参考文献)|(?:references|参考文献)[^。\n]{0,20}(?:translate|翻译|译出)", t, re.I) and \
            not re.search(r"(?:references|参考文献)[^。\n]{0,12}(?:保留|不译|keep|untranslated|do not translate)", t, re.I):
        hints.append("--include references")
    if re.search(r"(?:figure|图中|图内)[^。\n]{0,12}(?:labels?|text|文字|标注)", t, re.I):
        hints.append("--include figure_text")
    if re.search(r"(?:author|affiliation|作者|单位)", t, re.I) and re.search(r"translate|翻译", t, re.I):
        hints.append("（如需翻译作者/单位：--include front_matter）")
    return hints


def load_case(case_path, input_dir):
    case = {}
    if not case_path and input_dir:
        if os.path.isfile(os.path.join(input_dir, "case.json")):
            case_path = os.path.join(input_dir, "case.json")
        else:
            js = sorted(glob.glob(os.path.join(input_dir, "*.json")))
            js = [j for j in js if not re.search(r"gloss|term|术语|result", os.path.basename(j), re.I)]
            case_path = js[0] if js else None
    if case_path and os.path.isfile(case_path):
        try:
            case = json.load(open(case_path, encoding="utf-8-sig"))
        except Exception as e:
            print("[init] case.json 无法解析（%r），按无案例信息继续，请人工核对" % (e,))
            case = {}
    elif case_path:
        print("[init] 未找到 case 文件：%s" % case_path)
        case_path = None
    if not isinstance(case, (dict, list)):
        case = {}
    return case, case_path


def detect_languages(case, task_text, units, args):
    ev = []
    src = norm_lang(args.src) if args.src and args.src != "auto" else None
    tgt = norm_lang(args.tgt) if args.tgt and args.tgt != "auto" else None
    if src:
        ev.append("源语言来自参数 --src")
    if tgt:
        ev.append("目标语言来自参数 --tgt")
    if not src:
        v = find_key(case, ("source_language", "source_lang", "src_lang", "src_language", "from_language", "original_language",
                            "源语言", "原文语言"))
        if norm_lang(v):
            src = norm_lang(v)
            ev.append("源语言来自 case.json：%s" % v)
    if not tgt:
        v = find_key(case, ("target_language", "target_lang", "tgt_lang", "tgt_language", "to_language", "目标语言", "译文语言"))
        if norm_lang(v):
            tgt = norm_lang(v)
            ev.append("目标语言来自 case.json：%s" % v)
    sample = " ".join(u["source"] for u in units[:200] if u.get("action") == "translate")[:20000]
    if not src:
        src = text_lang(sample) if sample else "en"
        ev.append("源语言按材料文字检测：%s" % src)
    blob = (task_text or "") + " " + json.dumps(case, ensure_ascii=False)[:20000]
    if not tgt:
        if re.search(r"(?:译为|翻译为|翻译成|译成|翻成)\s*(?:简体)?中文|中文译文|into\s+(?:simplified\s+)?chinese|to\s+chinese|英译中|英→中|en\s*[-→>]+\s*zh", blob, re.I):
            tgt = "zh"
            ev.append("目标语言按任务说明：中文")
        elif re.search(r"(?:译为|翻译为|翻译成|译成)\s*英文|英文译文|into\s+english|to\s+english|中译英|zh\s*[-→>]+\s*en", blob, re.I):
            tgt = "en"
            ev.append("目标语言按任务说明：英文")
    if not tgt:
        tgt = "zh" if src != "zh" else "en"
        ev.append("目标语言默认：%s" % tgt)
    if tgt == src:
        ev.append("警告：源语言与目标语言相同（%s），请用 --src/--tgt 指定" % src)
    return src, tgt, ev


def cmd_init(args):
    out = tp_out_dir(args.out)
    work = tp_work_dir(args.work)
    os.makedirs(out, exist_ok=True)
    os.makedirs(work, exist_ok=True)
    ws = WS(out)
    if ws.exists() and not args.force:
        print("[init] 工作区已存在（%s）。如需重建请加 --force；继续翻译请用 next/put/status。" % ws.p_state)
        return 1
    if args.input_dir is None:
        if args.case:
            args.input_dir = os.path.dirname(os.path.abspath(args.case))
        elif not args.material and os.path.isdir("/input"):
            args.input_dir = "/input"
    case, case_path = load_case(args.case, args.input_dir)
    case_id = find_key(case, ("case_id", "caseId", "case-id"))
    if case_id is None and isinstance(case, dict):
        case_id = case.get("id")
    task_md = find_task(case_path, args.input_dir)
    task_text = open(task_md, encoding="utf-8", errors="replace").read() if task_md else ""
    contract = find_key(case, ("output_contract", "outputContract", "output_schema", "result_schema"))
    if contract is None and task_text:
        mm = re.search(r"output_contract[\s\S]{0,40}?```(?:json)?\s*([\s\S]+?)```", task_text)
        if mm:
            try:
                contract = json.loads(mm.group(1))
            except Exception:
                contract = mm.group(1)
    fields = contract_fields(contract)
    docs, gl_files = [], []
    if case_path or args.input_dir:
        docs, gl_files = discover_materials(case, case_path, args.input_dir)
    if args.material:
        mats = [m.strip() for m in args.material.split(",") if m.strip()]
        for m in mats:
            if not os.path.isfile(m):
                print("[init] 指定的材料不存在：%s" % m)
        mats = [m for m in mats if os.path.isfile(m)]
        docs = mats + [d for d in docs if os.path.realpath(d) not in {os.path.realpath(x) for x in mats}]
    units, sources, used = [], [], set()
    seg = find_case_segments(case)
    multi = len(docs) > 1
    parse_dir = os.path.join(out, "parsed")
    if seg:
        units = seg
        sources.append({"file": case_path, "kind": "case_segments", "segments": len(seg)})
        print("[init] case.json 自带 %d 个分段，按其段号翻译" % len(seg))
    else:
        long_txt = find_case_long_text(case)
        if long_txt and not docs:
            units = units_from_text(long_txt[1], "case", "")
            sources.append({"file": case_path, "kind": "case_text", "path": ".".join(long_txt[0])})
        for d in docs:
            stem = safe_stem(d, used)
            prefix = (stem + "/") if multi else ""
            low = d.lower()
            t0 = time.time()
            try:
                if low.endswith((".pdf", ".png", ".jpg", ".jpeg", ".tif", ".tiff")) or not os.path.splitext(d)[1]:
                    res = parse_file(d, out_dir=os.path.join(parse_dir, stem), ocr=args.ocr, lang=args.lang,
                                     password=args.password, dpi=300, time_budget=args.time_budget,
                                     work_dir=os.path.join(work, "ocr_tmp"), quiet=True)
                    du = units_from_parse(res, stem, prefix)
                    info = {"file": d, "kind": "pdf", "sha256": res["source"].get("sha256"), "pages": res["source"].get("pages_total"),
                            "parse_status": res["status"], "parse_reasons": res["status_reasons"], "parsed_dir": os.path.join(parse_dir, stem),
                            "parser": "layout engine %s (%s)" % (VERSION, res["parser"]["backend"]),
                            "ocr_pages": res["stats"].get("ocr_pages")}
                    if not ws.state.get("title") and res.get("front_matter", {}).get("title"):
                        ws.state["title"] = res["front_matter"]["title"]["text"]
                    for w in res.get("warnings", [])[:10]:
                        if w["code"] in ("page_number_disorder", "ocr_structure_approximate", "low_ocr_confidence", "encrypted_opened",
                                         "caption_without_region", "references_without_heading"):
                            info.setdefault("warnings", []).append(w["message"])
                elif low.endswith(".docx"):
                    du = units_from_docx(d, stem, prefix)
                    info = {"file": d, "kind": "docx", "sha256": sha256_file(d)}
                elif low.endswith((".html", ".htm")):
                    du = units_from_html(d, stem, prefix)
                    info = {"file": d, "kind": "html", "sha256": sha256_file(d)}
                else:
                    du = units_from_text(open(d, encoding="utf-8", errors="replace").read(), stem, prefix, d)
                    info = {"file": d, "kind": "text", "sha256": sha256_file(d)}
            except Exception as e:
                import traceback
                traceback.print_exc()
                sources.append({"file": d, "kind": "error", "error": repr(e)})
                print("[init] 材料解析失败：%s：%r" % (d, e))
                continue
            info["segments"] = len(du)
            info["elapsed_s"] = round(time.time() - t0, 2)
            sources.append(info)
            units.extend(du)
    for i, u in enumerate(units):
        u["order"] = i
    if not units:
        print("[init] ! 没有得到任何可翻译段落：未找到材料文件，或材料无法解析/无文字层。result.json 将记为 failed 并写明原因；"
              "如材料在别处，用 --material 指定，或用 --ocr on 重试扫描件。")
    src, tgt, ev = detect_languages(case, task_text, units, args)
    gloss = []
    for key in ("glossary", "terminology", "term_list", "terms", "termbase", "术语表", "术语"):
        v = find_key(case, (key,))
        if v:
            gloss += glossary_from_obj(v, "case.json:%s" % key)
            break
    gloss += glossary_from_markdown(task_text, "task.md 术语表")
    for gf in gl_files:
        gloss += glossary_from_file(gf)
        sources.append({"file": gf, "kind": "glossary"})
    if args.glossary:
        gloss += glossary_from_file(args.glossary)
    dedup = collections.OrderedDict()
    for e in gloss:
        dedup.setdefault((e["term"].lower(), e.get("context") or ""), e)
    gloss = list(dedup.values())
    scope = {"pages": args.pages, "sections": args.sections, "ids": args.ids, "include": args.include, "exclude": args.exclude,
             "add": args.add}
    apply_scope(units, scope)
    if any([args.pages, args.sections, args.ids]):
        fh = float_hints(units, "en" if not units else text_lang(" ".join(u["source"] for u in units[:50])))
        if fh:
            print("[init] 范围内正文引用了范围外的图表题注/表头：%s；如需一并翻译：scope --add %s" %
                  ("、".join("%s（%s）" % x for x in fh), ",".join(x[1] for x in fh)))
    cands = extract_candidates(units, src, limit=args.candidates)
    have = {e["term"].lower() for e in gloss}
    for c in cands:
        if c["term"].lower() in have:
            continue
        gloss.append({"term": c["term"], "translation": c["term"] if c.get("suggestion") == "KEEP" else (c.get("suggestion") or ""),
                      "status": "candidate", "context": "", "exceptions": "", "forbidden": "",
                      "note": "候选（%s，%d 次，首见 %s）%s" % (c["kind"], c["count"], c["first"],
                                                          "；缩写 %s" % c["abbr"] if c.get("abbr") else "")})
    old_res = os.path.join(out, "result.json")
    if os.path.isfile(old_res):
        os.replace(old_res, os.path.join(out, "result.prev.json"))
        print("[init] 已有的 result.json 已移为 result.prev.json，本次从空白结果开始")
    ws.state = {"version": TP_VERSION, "created": now_iso(), "case_id": case_id, "case_path": case_path, "task_md": task_md,
                "src": src, "tgt": tgt, "lang_evidence": ev, "scope": scope, "batch_words": args.batch_words,
                "contract": contract, "contract_fields": fields, "sources": sources, "title": ws.state.get("title"),
                "change_log": [{"time": now_iso(), "action": "init", "detail": "材料 %d 个，分段 %d，方向 %s→%s" %
                                (len(sources), len(units), src, tgt)}]}
    ws.units, ws.tr, ws.gloss = units, {}, gloss
    ws.index()
    ws.save()
    status, reason, filled, unfilled = export_all(ws)
    todo = ws.todo()
    print("[init] case_id = %r" % (case_id,))
    print("[init] task.md = %s (%d chars)；output_contract 字段 = %s" % (task_md, len(task_text), fields or "（未找到）"))
    if contract is not None:
        print("[init] output_contract（节选）：" + clip_text(json.dumps(contract, ensure_ascii=False) if not isinstance(contract, str) else contract, 1500))
    if task_text and not args.no_task_print:
        print("------ task.md ------\n" + clip_text(task_text, 5000) + "\n---------------------")
    hints = scope_hints(task_text + "\n" + " ".join(str(v) for v in (find_key(case, ("task", "instruction", "instructions", "scope",
                                                                                      "requirements", "description")) or "",)))
    if hints and not any([args.pages, args.sections, args.ids, args.include, args.exclude]):
        print("[init] 任务说明中的范围线索（未自动应用，请核对后执行）：" + cmdline("scope " + " ".join(h for h in hints if h.startswith("--")), out) +
              ("  " + " ".join(h for h in hints if not h.startswith("--")) if any(not h.startswith("--") for h in hints) else ""))
    print("[init] 材料：" + "；".join("%s（%s，%s 段）" % (os.path.basename(s["file"] or ""), s["kind"], s.get("segments", "-")) for s in sources))
    for s in sources:
        for w in s.get("warnings", []) or []:
            print("  ! " + w)
        if s.get("parse_status") and s["parse_status"] != "success":
            print("  ! 解析状态 %s：%s" % (s["parse_status"], "；".join(s.get("parse_reasons") or [])))
    print("[init] 语言：%s → %s（%s）" % (src, tgt, "；".join(ev)))
    cat = collections.Counter(u["category"] for u in todo)
    print("[init] 分段清单：共 %d 段；范围内待译 %d 段（%s），约 %d 词；自动保留原文 %d 段；排除 %d 段；范围外 %d 段" % (
        len(units), len(todo), ", ".join("%s %d" % kv for kv in cat.most_common()), sum(u["words"] for u in todo),
        sum(1 for u in units if u.get("in_scope") and u["action"] == "keep"),
        sum(1 for u in units if u.get("in_scope") and u["action"] == "exclude"), sum(1 for u in units if not u.get("in_scope"))))
    merged = [u for u in todo if u.get("merged_from")]
    if merged:
        print("[init] 跨栏/跨页续段已合并 %d 处：%s" % (len(merged), "、".join("+".join(u["merged_from"]) for u in merged[:8])))
    iss = [u for u in units if u.get("issues") and u.get("in_scope")]
    if iss:
        print("[init] 原文问题 %d 段：%s" % (len(iss), "；".join("%s %s" % (u["id"], u["issues"][0]) for u in iss[:6])))
    nb = max(1, int(math.ceil(sum(u["words"] for u in todo) / float(max(1, args.batch_words)))))
    print("[init] 预计 %d 批（每批约 %d 词，可用 next --words 调整）。结果骨架已写入 %s/result.json（status=%s）" % (nb, args.batch_words, out, status))
    locked = [e for e in gloss if e["status"] in ("locked", "keep")]
    print("[init] 术语表：已锁定 %d 条（来自案例/任务）%s" % (len(locked), ("：" + "；".join("%s→%s" % (e["term"], e["translation"]) for e in locked[:15])) if locked else ""))
    cand = [e for e in gloss if e["status"] == "candidate"]
    if cand:
        print("[init] 术语候选 %d 条（脚本抽取，尚未生效）——请确定译名后执行 glossary：" % len(cand))
        for e in cand:
            print("  %-36s %s" % (e["term"], e["note"] + ("；建议 KEEP" if e["translation"] == e["term"] else "")))
    print("\n下一步：" + cmdline("glossary <<'EOF'", out) + "\n术语 => 译名\n名称 => KEEP\nEOF\n（随后会打印第一批待译段；无需改术语时直接 " +
          cmdline("next", out) + "）")
    return 0


def cmd_glossary(args):
    ws = WS(args.out).load()
    lines = []
    if args.stdin or not any([args.lock, args.keep, args.ignore, args.import_file, args.show]):
        lines = read_stdin_if_any(10.0 if args.stdin else 2.0).splitlines()
    for x in args.lock or []:
        lines.append(x if re.search(r"=>|->|→|=", x) else x + " => ")
    for x in args.keep or []:
        lines.append("%s => KEEP" % x)
    for x in args.ignore or []:
        lines.append("%s => IGNORE" % x)
    new = []
    for ln in lines:
        e = parse_gloss_line(ln)
        if e:
            new.append(e)
    if args.import_file:
        new += [dict(e, status=e["status"] if e["status"] != "candidate" else "locked") for e in glossary_from_file(args.import_file)]
    changed, backfilled = [], []
    for e in new:
        same = [x for x in ws.gloss if x["term"].lower() == e["term"].lower() and (x.get("context") or "") == (e.get("context") or "")]
        old = same[0] if same else None
        if old is not None:
            prev_tr, prev_status = old.get("translation"), old.get("status")
            for k in ("translation", "status", "exceptions", "forbidden", "note"):
                if e.get(k) or k in ("translation", "status"):
                    old[k] = e.get(k) if e.get(k) is not None else old.get(k)
            if not e.get("note"):
                old["note"] = (prev_status == "candidate" and "Agent 确定") or old.get("note") or "Agent 确定"
            changed.append(old)
            if args.backfill and prev_status in ("locked",) and prev_tr and e.get("translation") and prev_tr != e["translation"]:
                backfilled += backfill(ws, old, prev_tr)
        else:
            if not e.get("note"):
                e["note"] = "Agent 确定"
            ws.gloss.append(e)
            changed.append(e)
        if args.backfill and e.get("forbidden"):
            for v in re.split(r"[|,，]", e["forbidden"]):
                if v.strip():
                    backfilled += backfill(ws, old or e, v.strip())
    if changed:
        ws.state.setdefault("change_log", []).append({"time": now_iso(), "action": "glossary", "count": len(changed),
                                                      "terms": ["%s→%s(%s)" % (e["term"], e["translation"], e["status"]) for e in changed][:80],
                                                      "backfilled": backfilled[:100]})
    if args.drop_candidates:
        ws.gloss = [e for e in ws.gloss if e["status"] != "candidate"]
    ws.save()
    per, g = run_checks(ws)
    m = compute_metrics(ws, per, g)
    export_all(ws, per, g, m)
    if changed:
        print("术语表已更新 %d 条%s。" % (len(changed), ("；回填修改 %d 段：%s" % (len(set(backfilled)), "、".join(sorted(set(backfilled))[:20]))) if backfilled else ""))
    if args.show or not changed:
        act = [e for e in ws.gloss if e["status"] in ("locked", "keep")]
        print("生效术语 %d 条：" % len(act))
        for e in act:
            print("  %s → %s [%s]%s%s" % (e["term"], e["translation"], e["status"], (" 语境=" + e["context"]) if e.get("context") else "",
                                         (" 例外=" + e["exceptions"]) if e.get("exceptions") else ""))
        cnd = [e for e in ws.gloss if e["status"] == "candidate"]
        if cnd:
            print("未处理候选 %d 条（不生效）：%s" % (len(cnd), "、".join(e["term"] for e in cnd[:30])))
    if m["term_violations"]:
        print("当前已译段中术语违规 %d 处（用 show --issues 查看或 next --redo 重译）" % m["term_violations"])
    if not args.no_next:
        b = render_batch(ws, args.words)
        if b:
            print("\n" + b)
    return 0


def backfill(ws, entry, old_text):
    """Replace an outdated/forbidden rendering with the locked translation in already translated segments."""
    changed = []
    new_text = entry["translation"] if entry["status"] == "locked" else entry["term"]
    if not old_text or old_text == new_text or len(old_text) < 2:
        return changed
    rx_src = term_regex(entry["term"], ws.src)
    for u in ws.todo():
        rec = ws.tr.get(u["id"])
        if not rec or rec.get("status") != "translated" or not rx_src or not rx_src.search(u["source"]):
            continue
        if old_text in rec["target"] and new_text not in rec["target"].replace(old_text, ""):
            nt = rec["target"].replace(old_text, new_text)
            store_record(ws, u["id"], nt, "translated", rec.get("notes"), (rec.get("basis") or []) +
                         ["术语回填：%s→%s" % (old_text, new_text)], "backfill", "glossary backfill")
            changed.append(u["id"])
    return changed


def cmd_next(args):
    ws = WS(args.out).load()
    per = None
    if args.redo:
        per, g = run_checks(ws)
    b = render_batch(ws, args.words, redo=args.redo, per=per)
    print(b or "没有待译段落。下一步：" + cmdline("finalize", ws.out))
    return 0


def cmd_scope(args):
    ws = WS(args.out).load()
    scope = ws.state.get("scope", {})
    for k in ("pages", "sections", "ids", "include", "exclude", "add"):
        v = getattr(args, k)
        if v is not None:
            scope[k] = v if v != "" else None
    apply_scope(ws.units, scope)
    ws.state["scope"] = scope
    ws.state.setdefault("change_log", []).append({"time": now_iso(), "action": "scope", "scope": scope})
    fh = float_hints(ws.units, ws.src)
    if fh:
        print("范围内正文引用了范围外的图表题注/表头：%s；如任务要求一并翻译：%s" %
              ("、".join("%s（%s）" % x for x in fh), cmdline("scope --add " + ",".join(x[1] for x in fh), ws.out)))
    ws.save()
    per, g = run_checks(ws)
    m = compute_metrics(ws, per, g)
    export_all(ws, per, g, m)
    todo = ws.todo()
    print("范围已更新：待译 %d 段，约 %d 词；进度 %s" % (len(todo), sum(u["words"] for u in todo), m["progress"]))
    return 0


def cmd_check(args):
    ws = WS(args.out).load()
    per, g = run_checks(ws)
    m = compute_metrics(ws, per, g)
    status, reason, filled, unfilled = export_all(ws, per, g, m)
    print("状态：%s（%s）" % (status, reason))
    print_metrics(m)
    for k, lab in (("missing", "漏段"), ("duplicates", "重复"), ("misaligned", "疑似错位"), ("orphans", "未知段号")):
        if g[k]:
            print("  %s：%s" % (lab, "、".join(x if isinstance(x, str) else json.dumps(x, ensure_ascii=False) for x in g[k][:30])))
    shown = 0
    for u in ws.units:
        p = per.get(u["id"])
        if not p:
            continue
        msgs = [("✗", e["message"]) for e in p["errors"]] + ([("△", w["message"]) for w in p["warns"]] if args.all else []) + \
               [("△", r["message"]) for r in p["reviews"] if not r.get("confirmed") and args.all]
        if msgs:
            shown += 1
            if shown <= args.max:
                print("  %s %s" % (u["id"], "；".join("%s %s" % x for x in msgs[:6])))
    if shown > args.max:
        print("  …… 另有 %d 段（完整清单见 qa_report.md）" % (shown - args.max))
    return 0 if status == "success" else 1


def cmd_finalize(args):
    ws = WS(args.out).load()
    if args.status:
        ws.state["status_override"] = {"status": args.status, "reason": args.reason or "Agent 指定"}
    if args.note:
        ws.state.setdefault("change_log", []).append({"time": now_iso(), "action": "note", "detail": args.note})
    ws.state.setdefault("change_log", []).append({"time": now_iso(), "action": "finalize"})
    ws.save()
    per, g = run_checks(ws)
    m = compute_metrics(ws, per, g)
    status, reason, filled, unfilled = export_all(ws, per, g, m)
    print("最终状态：%s（%s）" % (ws.state.get("status_override", {}).get("status", status), reason))
    print_metrics(m)
    print("自动填写的合同字段：%s" % (filled or "无"))
    if unfilled:
        print("仍为空的合同字段（请按合同描述手工填写 /app/output/result.json）：%s" % unfilled)
        for f in unfilled:
            c = ws.state.get("contract")
            d = c.get(f) if isinstance(c, dict) else None
            if isinstance(c, dict) and isinstance(c.get("properties"), dict):
                d = c["properties"].get(f)
            print("  - %s：%s" % (f, clip_text(json.dumps(d, ensure_ascii=False) if d is not None else "", 200)))
    print("产物：result.json · bilingual.md · bilingual.html · translation.md · alignment.json · glossary.tsv/json · qa_report.md/json（目录 %s）" % ws.out)
    return 0


def cmd_show(args):
    ws = WS(args.out).load()
    per, g = run_checks(ws)
    if args.id:
        uid = ws.resolve(args.id)
        if not uid:
            print("未找到段号 %s" % args.id)
            return 1
        v = unit_view(ws, ws.by_id[uid], per)
        print(json.dumps(v, ensure_ascii=False, indent=1)[:args.max_chars])
    elif args.glossary:
        for e in glossary_report(ws, per):
            print("%s → %s [%s] 出现 %d 次%s" % (e["term"], e["translation"], e["status"], e["occurrences"],
                                             ("；违规 " + "、".join(e["violations"])) if e["violations"] else ""))
    elif args.issues:
        n = 0
        for u in ws.units:
            p = per.get(u["id"])
            if p and (p["errors"] or p["warns"] or p["reviews"]):
                n += 1
                print("[%s] %s" % (u["id"], "；".join([("✗ " + e["message"]) for e in p["errors"]] + [("△ " + w["message"]) for w in p["warns"]] +
                                                     [(("☑ " if r.get("confirmed") else "△ ") + r["message"]) for r in p["reviews"]])))
        for k in ("missing", "duplicates", "misaligned"):
            if g[k]:
                print("%s：%s" % (k, g[k][:40]))
        if not n:
            print("没有逐段问题。")
    else:
        for u in ws.units:
            rec = ws.tr.get(u["id"])
            st = (rec or {}).get("status") or ("—" if u.get("in_scope") and u["action"] == "translate" else u["action"])
            if not u.get("in_scope"):
                st = "范围外"
            print("%-16s %-13s %-10s %-9s %4d词 %s" % (u["id"], u["type"], u["action"], st, u["words"], clip_text(u["source"], args.width)))
    return 0


def cmd_status(args):
    ws = WS(args.out).load()
    per, g = run_checks(ws)
    m = compute_metrics(ws, per, g)
    status, reason = decide_status(ws, m)
    print("状态：%s（%s）" % (status, reason))
    print_metrics(m)
    pend = pending_units(ws)
    if pend:
        print("待译 %d 段，约 %d 词；下一段：%s" % (len(pend), sum(u["words"] for u in pend), pend[0]["id"]))
    return 0


def cmd_parse(args):
    res = parse_file(args.pdf, out_dir=args.out_dir, ocr=args.ocr, quiet=True)
    print(render_summary(res))
    units = units_from_parse(res, safe_stem(args.pdf, set()))
    print("翻译单元：%d（待译 %d）" % (len(units), sum(1 for u in units if u["action"] == "translate")))
    return 0


# ---------------------------------------------------------------------------
# stdin helper (never blocks forever when the harness leaves stdin open)
# ---------------------------------------------------------------------------
def read_stdin_if_any(timeout=2.0):
    try:
        if sys.stdin is None or sys.stdin.closed:
            return ""
        if sys.stdin.isatty():
            return ""
        import select
        r, _, _ = select.select([sys.stdin], [], [], timeout)
        if not r:
            return ""
        return sys.stdin.read()
    except Exception:
        try:
            return sys.stdin.read()
        except Exception:
            return ""


def find_task(case_path, input_dir):
    cands = []
    if case_path:
        cands.append(os.path.dirname(os.path.abspath(case_path)))
    if input_dir:
        cands.append(input_dir)
    for d in cands:
        for name in ("task.md", "TASK.md", "task.txt", "README.md"):
            p = os.path.join(d, name)
            if os.path.isfile(p) and (name != "README.md" or d.startswith("/input")):
                return p
    return None


# ---------------------------------------------------------------------------
# demo: synthetic two-column paper + glossary + control vs. corrected translation
# ---------------------------------------------------------------------------
DEMO_TITLE = "Adaptive-Depth Message Passing for Graph Neural Networks"
DEMO_ABSTRACT = ("Graph neural networks (GNNs) learn node embeddings by repeated message passing between neighbouring "
                 "nodes. Deeper models enlarge the receptive field but suffer from over-smoothing. We propose a halting "
                 "probability that lets each node stop message passing once its embedding no longer changes. On Cora, our "
                 "model reaches 84.2% accuracy with 30% fewer layers than a fixed-depth GNN.")
DEMO_FLOW = [
    ("h", "1 Introduction"),
    ("p", "Message passing is the core operation of most graph neural networks [1, 2]. Each layer aggregates the "
          "embeddings of neighbouring nodes, so a model with k layers has a receptive field of k hops. However, stacking "
          "many layers does not improve accuracy: node embeddings become indistinguishable, a phenomenon known as "
          "over-smoothing [3]."),
    ("p", "Existing remedies either add residual connections [4] or sample a fixed depth during training [5, 6]. Both "
          "approaches use the same depth for every node, although nodes in dense regions may not need as many rounds of "
          "message passing as nodes in sparse regions. We therefore ask whether the depth can be chosen per node at "
          "inference time."),
    ("h", "2 Method"),
    ("p", "For each node v, a small gating network predicts a halting probability from the current embedding after every "
          "layer. Message passing for node v stops when the cumulative halting probability exceeds 0.99, and the output "
          "is the probability-weighted average of the intermediate embeddings, as defined in Eq. (1)."),
    ("eq", "h(v) = sum_t p(v, t) h(v, t)"),
    ("p", "Because the halting probability is differentiable, the whole model is trained end to end with a ponder cost "
          "of 0.01 per layer. The ponder cost penalises unnecessary layers but does not prevent a node from using all 16 "
          "layers when its neighbourhood is sparse."),
    ("h", "3 Experiments"),
    ("p", "Table 1 compares our model with a fixed-depth GNN on Cora and Citeseer. Our model improves accuracy by 2.1 "
          "points on Cora while using 30% fewer layers on average. Figure 1 shows that nodes with high degree halt after "
          "3 layers, whereas isolated nodes use up to 12 layers. These results suggest that over-smoothing is reduced "
          "because most nodes stop before their embeddings collapse."),
    ("h", "4 Conclusion"),
    ("p", "Adaptive depth lets each node decide how far its messages travel. It cannot replace careful architecture "
          "design, but it removes the need to tune a single global depth."),
]
DEMO_TABLE = [["Method", "Cora", "Citeseer", "Avg. depth"], ["Fixed-depth GNN", "82.1", "71.3", "16.0"],
              ["Ours", "84.2", "72.0", "11.2"]]
DEMO_TCAP = "Table 1: Node classification accuracy (%) and average depth."
DEMO_FCAP = "Figure 1: Halting step per node on Cora; darker nodes halt earlier."
DEMO_REFS = ["[1] J. Gilmer et al. Neural message passing for quantum chemistry. ICML, 2017.",
             "[2] T. Kipf and M. Welling. Semi-supervised classification with graph convolutional networks. ICLR, 2017.",
             "[3] Q. Li, Z. Han and X. Wu. Deeper insights into graph convolutional networks. AAAI, 2018.",
             "[4] G. Li et al. DeepGCNs: Can GCNs go as deep as CNNs? ICCV, 2019.",
             "[5] Y. Rong et al. DropEdge: Towards deep graph convolutional networks. ICLR, 2020.",
             "[6] A. Graves. Adaptive computation time for recurrent neural networks. arXiv:1603.08983, 2016."]
DEMO_GLOSSARY = [
    ("graph neural network", "图神经网络", "locked", "", "", "", "示例术语表"),
    ("GNN", "GNN", "keep", "", "", "", "缩写保留"),
    ("message passing", "消息传递", "locked", "", "", "信息传递", ""),
    ("node embedding", "节点嵌入", "locked", "", "", "", ""),
    ("over-smoothing", "过平滑", "locked", "", "", "过度平滑", ""),
    ("halting probability", "停止概率", "locked", "", "", "", ""),
    ("receptive field", "感受野", "locked", "", "", "", ""),
    ("ponder cost", "思考代价", "locked", "", "", "", ""),
    ("depth", "深度", "locked", "", "table_header=层数", "", "表头中的 depth 指层数（已说明的例外）"),
    ("accuracy", "准确率", "locked", "", "", "", ""),
    ("Cora", "Cora", "keep", "", "", "", "数据集名"),
    ("Citeseer", "Citeseer", "keep", "", "", "", "数据集名"),
]
# corrected translation (what the Agent produces with this Skill); keyed by the first words of the source
DEMO_ZH = {
    "adaptive-depth message passing": "面向图神经网络的自适应深度消息传递",
    "abstract": "摘要",
    "graph neural networks (gnns)": "图神经网络（GNN）通过相邻节点之间反复进行的消息传递来学习节点嵌入。更深的模型能扩大感受野，但会出现过平滑。"
                                   "我们提出一种停止概率，使每个节点在其嵌入不再变化时即可停止消息传递。在 Cora 上，我们的模型以比固定深度 GNN "
                                   "少 30% 的层数达到 84.2% 的准确率。",
    "1 introduction": "1 引言",
    "message passing is the": "消息传递是大多数图神经网络的核心操作 [1, 2]。每一层聚合相邻节点的嵌入，因此具有 k 层的模型的感受野为 k 跳。"
                              "然而，堆叠很多层并不能提高准确率：节点嵌入会变得难以区分，这种现象称为过平滑 [3]。",
    "existing remedies either add": "现有的补救方法要么添加残差连接 [4]，要么在训练时采样固定深度 [5, 6]。这两种方法对每个节点使用相同的深度，"
                                    "尽管稠密区域中的节点可能不需要像稀疏区域中的节点那样多轮的消息传递。因此，我们探讨能否在推理时为每个节点单独选择深度。",
    "2 method": "2 方法",
    "for each node v,": "对每个节点 v，一个小型门控网络在每一层之后根据当前嵌入预测停止概率。当累积停止概率超过 0.99 时，节点 v 的消息传递停止，"
                        "输出为各中间嵌入按概率加权的平均值，如式 (1) 所定义。",
    "because the halting probability": "由于停止概率可微，整个模型以每层 0.01 的思考代价进行端到端训练。思考代价会惩罚不必要的层，"
                                       "但并不阻止节点在其邻域稀疏时使用全部 16 层。",
    "3 experiments": "3 实验",
    "table 1 compares our": "表 1 在 Cora 和 Citeseer 上将我们的模型与固定深度 GNN 进行了比较。我们的模型在 Cora 上将准确率提高了 2.1 个百分点，"
                            "同时平均少用 30% 的层。图 1 显示，高度数节点在 3 层后停止，而孤立节点最多使用 12 层。这些结果表明，"
                            "由于大多数节点在其嵌入坍缩之前就已停止，过平滑得到了缓解。",
    "table 1: node classification": "表 1：节点分类准确率（%）与平均深度。",
    "method | cora |": "方法 | Cora | Citeseer | 平均层数",
    "figure 1: halting step": "图 1：Cora 上各节点的停止步数；颜色越深的节点停止越早。",
    "4 conclusion": "4 结论",
    "adaptive depth lets each": "自适应深度让每个节点自行决定其消息传播多远。它无法取代精心的架构设计，但免去了调节单一全局深度的需要。",
    "references": "参考文献",
}
DEMO_BASIS = {
    "existing remedies either add": "已核对：“Both approaches”指前句的两种补救方法（残差连接、固定深度采样）",
    "adaptive depth lets each": "已核对：“It”指自适应深度",
    "table 1 compares our": "已核对：“These results”指表 1 与图 1 的结果；“while using”为伴随（同时），非转折",
}
# control translation: same text with deliberately injected errors (E1-E11), imported without segment ids
DEMO_ERRORS = [
    ("E1", "for each node v,", "missing", "删掉整段（漏段）"),
    ("E2", "graph neural networks (gnns)", "term", "message passing 译成禁用译法“信息传递”"),
    ("E3", "graph neural networks (gnns)", "term", "over-smoothing 译成禁用译法“过度平滑”"),
    ("E4", "graph neural networks (gnns)", "protected_num", "84.2% 改成 82.4%"),
    ("E5", "message passing is the", "protected_cite", "删掉引用 [1, 2]"),
    ("E6", "message passing is the", "rel_negation", "“does not improve”译成肯定"),
    ("E7", "existing remedies either add", "rel_modality", "“may not need”丢掉“可能”"),
    ("E8", "existing remedies either add", "protected_cite", "删掉引用 [5, 6]"),
    ("E9", "table 1 compares our", "protected_ref", "Figure 1 译成“图 2”"),
    ("E10", "method | cora |", "table_cells", "表头丢掉一个单元格"),
    ("E11", "method | cora |", "term", "例外未执行：Avg. depth 译成“平均深度”（应为“层数”）"),
]
DEMO_ZH_BAD = dict(DEMO_ZH)
DEMO_ZH_BAD.update({
    "graph neural networks (gnns)": "图神经网络（GNN）通过相邻节点之间反复进行的信息传递来学习节点嵌入。更深的模型能扩大感受野，但会出现过度平滑。"
                                   "我们提出一种停止概率，使每个节点在其嵌入不再变化时即可停止信息传递。在 Cora 上，我们的模型以比固定深度 GNN "
                                   "少 30% 的层数达到 82.4% 的准确率。",
    "message passing is the": "消息传递是大多数图神经网络的核心操作。每一层聚合相邻节点的嵌入，因此具有 k 层的模型的感受野为 k 跳。"
                              "然而，堆叠很多层就能提高准确率：节点嵌入会变得难以区分，这种现象称为过平滑 [3]。",
    "existing remedies either add": "现有的补救方法要么添加残差连接 [4]，要么在训练时采样固定深度。这两种方法对每个节点使用相同的深度，"
                                    "尽管稠密区域中的节点不需要像稀疏区域中的节点那样多轮的消息传递。因此，我们探讨能否在推理时为每个节点单独选择深度。",
    "for each node v,": None,
    "table 1 compares our": "表 1 在 Cora 和 Citeseer 上将我们的模型与固定深度 GNN 进行了比较。我们的模型在 Cora 上将准确率提高了 2.1 个百分点，"
                            "同时平均少用 30% 的层。图 2 显示，高度数节点在 3 层后停止，而孤立节点最多使用 12 层。这些结果表明，"
                            "由于大多数节点在其嵌入坍缩之前就已停止，过平滑得到了缓解。",
    "method | cora |": "方法 | Cora | 平均深度",
})


def demo_key(text):
    t = canon(text).lower()
    for k in sorted(DEMO_ZH, key=len, reverse=True):
        if t.startswith(k):
            return k
    return None


def wrap_indent(text, width, font, size, fz, indent=12):
    """Wrap with a shorter first line (paragraph indent) so no line overflows the column."""
    words = text.split()
    lines, cur, lim = [], "", width - indent
    for w in words:
        t = (cur + " " + w).strip()
        if fz.get_text_length(t, fontname=font, fontsize=size) <= lim:
            cur = t
        else:
            lines.append(cur)
            cur, lim = w, width
    if cur:
        lines.append(cur)
    return lines


def build_demo_pdf(path):
    fz = get_fitz()
    doc = fz.open()
    W, H = 612, 792
    ops, rules, shapes = [], [], []
    header = "Synthetic Workshop on Graph Learning (demo sample, not a real paper)"
    for pno in (0, 1):
        ops.append((pno, 72, 40, header, "helv", 8))
        ops.append((pno, 303, 760, str(pno + 1), "helv", 9))
    ops.append((0, 72, 82, DEMO_TITLE, "hebo", 15))
    ops.append((0, 72, 104, "Lin Chen, Maria Rossi", "helv", 10))
    ops.append((0, 72, 117, "Department of Computer Science, Example University", "helv", 9))
    y = 142
    ops.append((0, 72, y, "Abstract", "hebo", 10))
    y += 13
    for ln in _wrap(DEMO_ABSTRACT, 468, "helv", 9.5, fz):
        ops.append((0, 72, y, ln, "helv", 9.5))
        y += 11.5
    cols = [(72, 297), (315, 540)]
    bottoms = {(0, 0): 520, (0, 1): 412, (1, 0): 700, (1, 1): 700}
    pno, col, yc = 0, 0, y + 20
    tops = {(0, 0): yc, (0, 1): yc, (1, 0): 72, (1, 1): 72}

    def advance():
        nonlocal pno, col, yc
        if col == 0:
            col = 1
        else:
            col, pno = 0, pno + 1
        yc = tops[(pno, col)]

    for kind, text in DEMO_FLOW:
        x0, x1 = cols[col]
        if kind == "h":
            if yc + 34 > bottoms[(pno, col)]:
                advance()
                x0, x1 = cols[col]
            yc += 6
            ops.append((pno, x0, yc, text, "hebo", 11))
            yc += 16
            continue
        if kind == "eq":
            ops.append((pno, x0 + 45, yc + 4, text, "helv", 10))
            ops.append((pno, x1 - 16, yc + 4, "(1)", "helv", 10))
            yc += 24
            continue
        first = True
        for ln in wrap_indent(text, x1 - x0, "helv", 10, fz):
            if yc > bottoms[(pno, col)]:
                advance()
                x0, x1 = cols[col]
            ops.append((pno, x0 + (12 if first else 0), yc, ln, "helv", 10))
            first = False
            yc += 12.5
        yc += 5
        if pno == 1 and col == 0 and text.startswith("Adaptive depth"):
            yc += 8
            ops.append((pno, x0, yc, "References", "hebo", 11))
            yc += 15
            for ref in DEMO_REFS:
                lines = _wrap(ref, x1 - x0 - 10, "helv", 8, fz)
                for k, ln in enumerate(lines):
                    ops.append((pno, x0 + (0 if k == 0 else 10), yc, ln, "helv", 8))
                    yc += 9.5
                yc += 2
    # figure 1 on page 1, right column, below the column break
    fx0, fy0, fx1, fy1 = 330, 440, 525, 600
    shapes.append((0, "rect", (fx0, fy0, fx1, fy1)))
    nodes = [(360, 470, 0.2), (410, 500, 0.5), (470, 470, 0.8), (500, 540, 0.3), (380, 560, 0.9), (440, 575, 0.6)]
    for a, b in ((0, 1), (1, 2), (1, 4), (2, 3), (4, 5), (3, 5), (1, 5)):
        shapes.append((0, "line", (nodes[a][0], nodes[a][1], nodes[b][0], nodes[b][1])))
    for (x, yy, g) in nodes:
        shapes.append((0, "circle", (x, yy, 9, g)))
    ops.append((0, 340, 455, "t = 1", "helv", 6.5))
    ops.append((0, 488, 590, "t = 12", "helv", 6.5))
    for k, ln in enumerate(_wrap(DEMO_FCAP, 225, "helv", 9, fz)):
        ops.append((0, 315, 618 + 11 * k, ln, "helv", 9))
    # table 1 on page 2, right column
    tx0, ty = 315, 90
    for k, ln in enumerate(_wrap(DEMO_TCAP, 225, "helv", 9, fz)):
        ops.append((1, tx0, ty + 11 * k, ln, "helv", 9))
    ty += 11 * k + 8
    rules.append((1, tx0, ty, 540))
    ty += 12
    colx = [tx0 + 2, tx0 + 92, tx0 + 132, tx0 + 180]
    for ri, row in enumerate(DEMO_TABLE):
        for ci, cell in enumerate(row):
            ops.append((1, colx[ci], ty, cell, "hebo" if ri == 0 else "helv", 9))
        if ri == 0:
            rules.append((1, tx0, ty + 4, 540))
        ty += 13
    rules.append((1, tx0, ty - 6, 540))
    for pno in (0, 1):
        page = doc.new_page(width=W, height=H)
        for (pp, x, yy, t, font, size) in ops:
            if pp == pno:
                page.insert_text((x, yy), t, fontname=font, fontsize=size)
        for (pp, x0, yy, x1) in rules:
            if pp == pno:
                page.draw_line((x0, yy), (x1, yy), width=0.6)
        for (pp, kind, geo) in shapes:
            if pp != pno:
                continue
            if kind == "rect":
                page.draw_rect(fz.Rect(*geo), color=(0.6, 0.6, 0.6), width=0.5)
            elif kind == "line":
                page.draw_line((geo[0], geo[1]), (geo[2], geo[3]), color=(0.4, 0.4, 0.4), width=0.6)
            else:
                x, yy, r, g = geo
                page.draw_circle((x, yy), r, color=(0, 0, 0), fill=(1 - g, 1 - g, 1 - g), width=0.5)
    doc.save(path)
    doc.close()


def build_demo_markdown(path):
    L = ["# " + DEMO_TITLE, "", "## Abstract", "", DEMO_ABSTRACT, ""]
    for kind, text in DEMO_FLOW:
        if kind == "h":
            L += ["## " + text, ""]
        elif kind == "eq":
            L += ["$$ %s $$" % text, ""]
        else:
            L += [text, ""]
        if text.startswith("Table 1 compares"):
            L += [DEMO_TCAP, "", "| " + " | ".join(DEMO_TABLE[0]) + " |", "|" + "---|" * len(DEMO_TABLE[0])]
            L += ["| " + " | ".join(r) + " |" for r in DEMO_TABLE[1:]] + ["", DEMO_FCAP, ""]
    L += ["## References", ""] + [r + "\n" for r in DEMO_REFS]
    open(path, "w", encoding="utf-8").write("\n".join(L))


def run_cli(argv, capture=True):
    """Run this tool's CLI in-process (used by demo)."""
    buf = io.StringIO()
    old = sys.stdout
    if capture:
        sys.stdout = buf
    try:
        rc = main(argv)
    except SystemExit as e:
        rc = e.code
    finally:
        sys.stdout = old
    return rc, buf.getvalue()


def demo_metrics(out):
    ws = WS(out).load()
    per, g = run_checks(ws)
    return ws, per, g, compute_metrics(ws, per, g)


def cmd_demo(args):
    root = os.path.abspath(args.out_dir)
    if os.path.isdir(root) and not args.keep:
        shutil.rmtree(root)
    inp = os.path.join(root, "input")
    os.makedirs(inp, exist_ok=True)
    if get_fitz() is not None and not args.markdown:
        paper = os.path.join(inp, "paper.pdf")
        build_demo_pdf(paper)
    else:
        paper = os.path.join(inp, "paper.md")
        build_demo_markdown(paper)
    gl = os.path.join(inp, "glossary.tsv")
    with open(gl, "w", encoding="utf-8") as f:
        f.write("\t".join(GLOSS_COLS) + "\n")
        for row in DEMO_GLOSSARY:
            f.write("\t".join(row) + "\n")
    case = {"case_id": "demo-translate-001", "source_language": "en", "target_language": "zh-CN",
            "materials": [os.path.basename(paper), "glossary.tsv"],
            "output_contract": {"case_id": "string", "status": "success | partial | failed",
                                "translation": "逐段译文：段号、页码/位置、原文、译文、状态",
                                "glossary": "实际执行的术语表及使用次数", "qa": "核验指标与逐段问题",
                                "uncertainties": "无法辨认、缺失、歧义及待确认项"}}
    json.dump(case, open(os.path.join(inp, "case.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    open(os.path.join(inp, "task.md"), "w", encoding="utf-8").write(
        "# 示例任务（合成样例）\n\n将 %s 的标题、摘要、各节正文、图表题注和表头译为简体中文；参考文献、公式保留原文。"
        "术语以 glossary.tsv 为准（表 1 表头中的 depth 译为“层数”）。按 output_contract 输出 result.json。\n" % os.path.basename(paper))
    case_path = os.path.join(inp, "case.json")
    print("[demo] 样例：%s（合成双栏论文，含跨栏/跨页段落、表格、图、公式、引用；非真实论文）" % paper)
    report = {"sample": paper, "glossary": gl, "conditions": {}}
    # ---- condition A: control translation with injected errors, imported without ids
    outA = os.path.join(root, "A_control")
    rc, log = run_cli(["init", "--case", case_path, "--out", outA, "--work", os.path.join(root, "work"), "--no-task-print"])
    wsA = WS(outA).load()
    order = [u for u in wsA.todo()]
    paras = []
    unmatched = []
    for u in order:
        k = demo_key(u["source"])
        if k is None:
            unmatched.append(u["id"])
            continue
        if DEMO_ZH_BAD.get(k):
            paras.append(DEMO_ZH_BAD[k])
    ctrl = os.path.join(root, "control_translation_zh.txt")
    open(ctrl, "w", encoding="utf-8").write("\n\n".join(paras) + "\n")
    rc, log_imp = run_cli(["import", ctrl, "--out", outA])
    wsA, perA, gA, mA = demo_metrics(outA)
    key2id = {demo_key(u["source"]): u["id"] for u in wsA.todo() if demo_key(u["source"])}
    detected = []
    for eid, k, code, desc in DEMO_ERRORS:
        uid = key2id.get(k)
        p = perA.get(uid, {"errors": [], "reviews": [], "warns": []})
        if code == "missing":
            hit = uid in gA["missing"]
        else:
            codes = [e["code"] for e in p["errors"]] + [r["code"] for r in p["reviews"]]
            if code == "term":
                hit = any(t for t in p.get("terms", []) if not t["ok"])
            else:
                hit = code in codes
        detected.append({"id": eid, "segment": uid, "injected": desc, "expected_check": code, "detected": bool(hit)})
    report["conditions"]["A_control"] = {"how": "注入 11 处错误的对照译文，按纯文本导入（无段号），由脚本对齐后核验",
                                         "metrics": mA, "injected_errors": detected}
    # ---- condition B: the Skill loop (draft -> checks -> redo -> confirmed)
    outB = os.path.join(root, "B_skill")
    rc, log = run_cli(["init", "--case", case_path, "--out", outB, "--work", os.path.join(root, "work"), "--no-task-print"])
    wsB = WS(outB).load()
    draft = []
    for u in wsB.todo():
        k = demo_key(u["source"])
        if k and DEMO_ZH_BAD.get(k):
            draft.append("@@ %s\n%s\n" % (u["id"], DEMO_ZH_BAD[k]))
    p1 = os.path.join(root, "B_put_round1.txt")
    open(p1, "w", encoding="utf-8").write("\n".join(draft))
    rc, log_put1 = run_cli(["put", "--file", p1, "--out", outB, "--no-next"])
    _, perB1, gB1, mB1 = demo_metrics(outB)
    rc, log_redo = run_cli(["next", "--redo", "--out", outB])
    fixes = []
    wsB = WS(outB).load()
    for u in wsB.todo():
        k = demo_key(u["source"])
        if not k:
            continue
        bad = perB1.get(u["id"], {}).get("errors") or perB1.get(u["id"], {}).get("reviews") or u["id"] in gB1["missing"]
        if bad or DEMO_BASIS.get(k):
            fixes.append("@@ %s\n%s\n%s" % (u["id"], DEMO_ZH[k], ("== " + DEMO_BASIS[k] + "\n") if DEMO_BASIS.get(k) else ""))
    p2 = os.path.join(root, "B_put_round2.txt")
    open(p2, "w", encoding="utf-8").write("\n".join(fixes))
    rc, log_put2 = run_cli(["put", "--file", p2, "--out", outB, "--no-next", "--reason", "按核验结果修订"])
    rc, log_fin = run_cli(["finalize", "--out", outB])
    wsB, perB, gB, mB = demo_metrics(outB)
    report["conditions"]["B_skill_round1"] = {"how": "同一份含错草稿按段号回写（put）后的脚本核验", "metrics": mB1}
    report["conditions"]["B_skill_final"] = {"how": "按 ✗/△ 提示修订并标注已核对后的最终结果", "metrics": mB}
    # ---- condition C: correct translation, but two paragraphs swapped and one pasted twice (plain-text import)
    outC = os.path.join(root, "C_order")
    run_cli(["init", "--case", case_path, "--out", outC, "--work", os.path.join(root, "work"), "--no-task-print"])
    wsC = WS(outC).load()
    seqC = [(u["id"], demo_key(u["source"])) for u in wsC.todo() if demo_key(u["source"])]
    textsC = [DEMO_ZH[k] for _, k in seqC]
    idsC = [i for i, _ in seqC]
    swap_a, swap_b, dup = "because the halting probability", "table 1 compares our", "existing remedies either add"
    ka = [k for _, k in seqC]
    ia, ib, idup = ka.index(swap_a), ka.index(swap_b), ka.index(dup)
    textsC[ia], textsC[ib] = textsC[ib], textsC[ia]
    textsC = textsC[:idup + 1] + [textsC[idup]] + textsC[idup + 1:]
    ctrlC = os.path.join(root, "order_translation_zh.txt")
    open(ctrlC, "w", encoding="utf-8").write("\n\n".join(textsC) + "\n")
    run_cli(["import", ctrlC, "--out", outC])
    wsC, perC, gC, mC = demo_metrics(outC)
    mis_ids = {x["id"] for x in gC["misaligned"]}
    detC = [{"id": "E12", "segment": "%s↔%s" % (idsC[ia], idsC[ib]), "injected": "两段译文互换位置", "expected_check": "misaligned",
             "detected": idsC[ia] in mis_ids and idsC[ib] in mis_ids},
            {"id": "E13", "segment": idsC[idup], "injected": "同一段译文粘贴两次", "expected_check": "dup_sentence",
             "detected": any(w["code"] == "dup_sentence" for w in perC.get(idsC[idup], {}).get("warns", []))}]
    report["conditions"]["C_order"] = {"how": "正确译文，但两段互换、一段重复，按纯文本导入", "metrics": mC, "injected_errors": detC}
    detected += detC
    res = json.load(open(os.path.join(outB, "result.json"), encoding="utf-8"))
    report["result_json_fields"] = sorted(res.keys())
    report["unmatched_units"] = unmatched
    keys = [("in_scope_translate", "范围内待译段"), ("missing_segments", "漏段数"), ("duplicate_segments", "重复段"),
            ("misalignment_suspects", "疑似错位"), ("term_violations", "误译术语数"), ("term_checks", "术语检查（段×术语）"),
            ("protected_missing", "保护项遗漏数"), ("protected_items", "保护项总数"), ("table_header_mismatch", "表头单元格不一致"),
            ("review_flags", "语义关系/指代提示"), ("review_flags_confirmed", "其中已确认"), ("errors_open", "未解决脚本错误"),
            ("revisions", "修订次数")]
    L = ["# translate_paper.py 示例运行报告（合成样例，可复现；数字由本次运行实际产生）", "",
         "样例：`%s`（双栏 2 页：跨栏段 + 跨页段（中间隔一幅图）+ 表格 + 公式 + 6 条参考文献）；术语表 `%s`（12 条，含 1 条按段落类型的例外：表头中的 depth 译为“层数”）。" %
         (os.path.basename(paper), os.path.basename(gl)), "",
         "| 指标 | A 对照译文（注入 11 处错误，纯文本导入） | B 第 1 轮回写（同一草稿） | B 修订后（最终） |", "|---|---|---|---|"]
    for k, lab in keys:
        L.append("| %s | %s | %s | %s |" % (lab, mA.get(k), mB1.get(k), mB.get(k)))
    L.append("")
    L.append("C 段落顺序对照（正确译文，但 2 段互换、1 段重复，纯文本导入）：疑似错位 %d、重复句警告 %d、误译术语 %d、保护项遗漏 %d。" % (
        mC["misalignment_suspects"], sum(1 for p in perC.values() for w in p["warns"] if w["code"] == "dup_sentence"),
        mC["term_violations"], mC["protected_missing"]))
    L.append("")
    nd = sum(1 for d in detected if d["detected"])
    L.append("注入错误检出：**%d/%d**" % (nd, len(detected)))
    L.append("")
    for d in detected:
        L.append("- %s %s（%s）：%s → %s" % ("✓" if d["detected"] else "✗", d["id"], d["segment"], d["injected"], d["expected_check"]))
    L.append("")
    L.append("最终状态：%s；result.json 字段：%s" % (res.get("status"), ", ".join(report["result_json_fields"])))
    md = "\n".join(L) + "\n"
    open(os.path.join(root, "demo_report.md"), "w", encoding="utf-8").write(md)
    json.dump(report, open(os.path.join(root, "demo_report.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(md)
    print("[demo] 产物：%s/{A_control,B_skill,C_order}/（bilingual.md、qa_report.md、result.json …）、demo_report.md/json" % root)
    if args.verbose:
        print("------ A import log ------\n" + log_imp)
        print("------ B put round 1 ------\n" + log_put1)
        print("------ B next --redo ------\n" + log_redo[:4000])
        print("------ B put round 2 ------\n" + log_put2)
        print("------ B finalize ------\n" + log_fin)
    ok = nd == len(detected) and mB["errors_open"] == 0 and mB["missing_segments"] == 0
    return 0 if ok else 1


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------
HELP_EPILOG = """
典型流程（Agent）：
  T=/skills/weekly-skill/translate_paper.py
  python3 "$T" init                       # 读 /input/case.json + task.md，分段、清点、写 result.json 骨架
  python3 "$T" glossary <<'EOF'           # 锁定术语（候选由 init 列出）
  message passing => 消息传递
  GNN => KEEP
  EOF
  python3 "$T" put <<'EOF'                # 逐批回写译文（每段 @@ 段号），自动核验并打印下一批
  @@ p1:b5
  译文……
  EOF
  python3 "$T" check                      # 漏段/重复/错位/术语/保护项/表头/语义提示
  python3 "$T" finalize                   # 写最终 result.json 与双语对照
"""


def build_parser():
    ap = argparse.ArgumentParser(prog="translate_paper.py", formatter_class=argparse.RawDescriptionHelpFormatter,
                                 description="科研文献段落级翻译工作台：分段清点、术语表执行、保护项核对、双语对照、结果合同（%s）" % TP_VERSION,
                                 epilog=HELP_EPILOG)
    ap.add_argument("--version", action="version", version="translate_paper.py %s (%s; layout engine %s)" % (TP_VERSION, TP_SCHEMA, VERSION))
    sub = ap.add_subparsers(dest="cmd")

    def common(p):
        p.add_argument("--out", default=None, help="输出目录（默认 $TP_OUT → /app/output → ./tp_output）")

    p = sub.add_parser("init", help="读取案例与材料，分段清点，抽取术语候选，写 result.json 骨架")
    common(p)
    p.add_argument("--case", default=None, help="case.json 路径（默认 /input/case.json）")
    p.add_argument("--input-dir", default=None, help="材料目录（默认 case.json 所在目录 / /input）")
    p.add_argument("--material", default=None, help="直接指定材料文件（逗号分隔；PDF/图片/docx/html/md/txt）")
    p.add_argument("--work", default=None, help="工作目录（默认 $TP_WORK → /app/work → ./tp_work）")
    p.add_argument("--src", default="auto", help="源语言（en/zh/...，默认按案例与材料判断）")
    p.add_argument("--tgt", default="auto", help="目标语言（默认按案例与任务说明判断）")
    p.add_argument("--pages", default=None, help="翻译范围：页码，如 1-3,5")
    p.add_argument("--sections", default=None, help="翻译范围：章节号或标题关键词，如 3,4.2 或 abstract,method")
    p.add_argument("--ids", default=None, help="翻译范围：段号或段号区间，如 p2:b3~p3:b7")
    p.add_argument("--include", default=None, help="额外翻译的类别：table_body,figure_text,front_matter,references,equation,code 或 all")
    p.add_argument("--exclude", default=None, help="排除的类别：caption,table_header,footnote,heading ...")
    p.add_argument("--add", default=None, help="在范围之外额外加入的段号（逗号分隔），如被引用的表头 T2:h0")
    p.add_argument("--glossary", default=None, help="额外术语表文件（TSV/CSV/JSON/MD）")
    p.add_argument("--batch-words", type=int, default=1100, help="每批词数（默认 1100）")
    p.add_argument("--candidates", type=int, default=30, help="列出的术语候选数（默认 30）")
    p.add_argument("--ocr", default="auto", choices=("auto", "on", "off"))
    p.add_argument("--lang", default="auto", help="OCR 语言（tesseract 代码，如 eng+chi_sim）")
    p.add_argument("--password", default=None)
    p.add_argument("--time-budget", type=float, default=300.0, help="单个 PDF 解析时间预算（秒）")
    p.add_argument("--force", action="store_true", help="覆盖已有工作区")
    p.add_argument("--no-task-print", action="store_true", help="不打印 task.md 全文")
    p.set_defaults(func=cmd_init)

    p = sub.add_parser("scope", help="调整翻译范围（页码/章节/段号/类别；--add 追加段号；传空字符串清除某项）")
    common(p)
    for k in ("pages", "sections", "ids", "include", "exclude", "add"):
        p.add_argument("--" + k, default=None)
    p.set_defaults(func=cmd_scope)

    p = sub.add_parser("glossary", help="锁定/保留/忽略术语（stdin 每行：term => 译名 | context=正则 | except=段号=译名 | forbid=禁用1,禁用2）")
    common(p)
    p.add_argument("--lock", action="append", help="'term => 译名'（可重复）")
    p.add_argument("--keep", action="append", help="保留原文的术语（可重复）")
    p.add_argument("--ignore", action="append", help="放弃的候选（可重复）")
    p.add_argument("--import", dest="import_file", default=None, help="导入术语表文件")
    p.add_argument("--show", action="store_true", help="显示生效术语")
    p.add_argument("--no-backfill", dest="backfill", action="store_false", help="改译名时不回填已译段落")
    p.add_argument("--drop-candidates", action="store_true", help="删除未处理的候选")
    p.add_argument("--stdin", action="store_true", help="强制读取 stdin")
    p.add_argument("--no-next", action="store_true")
    p.add_argument("--words", type=int, default=None)
    p.set_defaults(func=cmd_glossary, backfill=True)

    p = sub.add_parser("next", help="打印下一批待译段（含术语、保护项、上文衔接）")
    common(p)
    p.add_argument("--words", type=int, default=None, help="本批词数")
    p.add_argument("--redo", action="store_true", help="只列出核验未通过的已译段（附上次译文与问题）")
    p.set_defaults(func=cmd_next)

    p = sub.add_parser("put", help="回写译文（stdin 或 --file；'@@ 段号' 分块，'??' 不确定，'==' 依据/已核对）")
    common(p)
    p.add_argument("--file", default=None)
    p.add_argument("--reason", default=None, help="修订原因（记入修订记录）")
    p.add_argument("--no-next", action="store_true")
    p.add_argument("--words", type=int, default=None)
    p.set_defaults(func=cmd_put)

    p = sub.add_parser("import", help="导入已有译文（纯文本按段对齐 / @@ 格式 / JSON），用于复核或对照")
    common(p)
    p.add_argument("file")
    p.add_argument("--format", default="auto", choices=("auto", "text", "put", "json"))
    p.set_defaults(func=cmd_import)

    p = sub.add_parser("check", help="全量核验并刷新所有产物")
    common(p)
    p.add_argument("--all", action="store_true", help="同时列出警告与待确认提示")
    p.add_argument("--max", type=int, default=40)
    p.set_defaults(func=cmd_check)

    p = sub.add_parser("finalize", help="写最终 result.json / 双语对照 / 核验报告")
    common(p)
    p.add_argument("--status", default=None, choices=("success", "partial", "failed"), help="覆盖自动判定（需 --reason）")
    p.add_argument("--reason", default=None)
    p.add_argument("--note", default=None, help="追加到 change_log 的说明")
    p.set_defaults(func=cmd_finalize)

    p = sub.add_parser("show", help="查看段落清单 / 单段详情 / 术语使用 / 问题清单")
    common(p)
    p.add_argument("--id", default=None)
    p.add_argument("--glossary", action="store_true")
    p.add_argument("--issues", action="store_true")
    p.add_argument("--max-chars", type=int, default=6000)
    p.add_argument("--width", type=int, default=70)
    p.set_defaults(func=cmd_show)

    p = sub.add_parser("status", help="进度与指标")
    common(p)
    p.set_defaults(func=cmd_status)

    p = sub.add_parser("parse", help="只做版面解析（调试用）")
    p.add_argument("pdf")
    p.add_argument("-o", "--out-dir", default=None)
    p.add_argument("--ocr", default="auto", choices=("auto", "on", "off"))
    p.set_defaults(func=cmd_parse)

    p = sub.add_parser("demo", help="合成样例完整演示：对照译文（注入错误）vs. Skill 流程，输出可核对指标")
    p.add_argument("-o", "--out-dir", default="tp_demo")
    p.add_argument("--keep", action="store_true", help="不清空已有 demo 目录")
    p.add_argument("--markdown", action="store_true", help="用 Markdown 样例代替 PDF")
    p.add_argument("-v", "--verbose", action="store_true")
    p.set_defaults(func=cmd_demo)
    return ap


def main(argv=None):
    ap = build_parser()
    args = ap.parse_args(argv)
    if not getattr(args, "cmd", None):
        ap.print_help()
        return 0
    return args.func(args)


if __name__ == "__main__":
    try:
        sys.exit(main())
    except BrokenPipeError:
        pass
