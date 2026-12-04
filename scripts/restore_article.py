#!/usr/bin/env python3
"""Restore a humanized (Phrasly, CleverHumanizer, etc.) article onto its original DOCX skeleton and re-check it
against the knowledge pack the writer used.

  prepare   align original and humanized units, write the worksheet and decisions.json
  build     write the restored DOCX (<name>-还原.docx), its 引用表, check it, write 质量报告.md
  finalize  make the restored version the article's official 10_写作记录 (原文版 archived) and update the ledger
"""

from __future__ import annotations

import argparse
from collections import Counter
import difflib
import json
import os
import re
import shutil
import subprocess
import sys
import zipfile
from datetime import datetime
from html import unescape
from pathlib import Path
from typing import Any
from urllib.parse import unquote
from xml.sax.saxutils import escape

RECORD_FILES = ["引用表.md", "引用追溯.md", "核对提示.md"]
PENDING = "待处理"
DONE = "已核对"

# ---------------------------------------------------------------- DOCX reading

BLOCK_RE = re.compile(r"(?s)<w:tbl(?=[ >])[^>]*>.*?</w:tbl>|<w:p(?=[ >/])[^>]*/>|<w:p(?=[ >])[^>]*>.*?</w:p>")
PARA_RE = re.compile(r"(?s)<w:p(?=[ >/])[^>]*/>|<w:p(?=[ >])[^>]*>.*?</w:p>")
PIECE_RE = re.compile(r"(?s)<w:hyperlink\b[^>]*>.*?</w:hyperlink>|<w:r(?=[ >])[^>]*>.*?</w:r>|<w:r/>")
TEXT_RE = re.compile(r"(?s)<w:t(?:\s[^>]*)?>(.*?)</w:t>|<w:t(?:\s[^>]*)?/>|<w:(tab|br|cr)\b[^>]*/>")
# Text boxes hold their own <w:p> elements; they are masked so paragraph regexes never cut into them.
TXBX_RE = re.compile(r"(?s)<w:txbxContent>.*?</w:txbxContent>")
MEDIA_RE = re.compile(r"<w:(?:drawing|pict|object)\b")
MASK_RE = re.compile("\x00TXBX(\\d+)\x00")
COMMENT_START_RE = re.compile(r"(?s)<w:commentRangeStart\b[^>]*/>|<w:commentRangeStart\b[^>]*></w:commentRangeStart>")
COMMENT_END_RE = re.compile(r"(?s)<w:commentRangeEnd\b[^>]*/>|<w:commentRangeEnd\b[^>]*></w:commentRangeEnd>")
COMMENT_REF_RE = re.compile(r"<w:commentReference\b[^>]*/>|<w:commentReference\b[^>]*></w:commentReference>")
META_KEY_RE = re.compile(
    r"^(?:meta\s*(?:title|description)|seo\s*(?:title|description|metadata|keywords?)|"
    r"(?:url\s*)?slug|permalink|canonical(?:\s*url)?|(?:focus|primary|secondary|target|main)\s*keywords?|"
    r"title\s*tag|og[:\s]?\w+|schema(?:\s*type)?|excerpt|tags?|categor(?:y|ies)|"
    r"seo\s*标题|元标题|元描述|核心关键词|主关键词|次关键词|长尾关键词|url\s*别名|网址别名|文章摘要)$",
    re.I,
)
RESTORED_SUFFIX_RE = re.compile(r"(?:-还原-(?:最小改动|整句回原文)|-格式还原)$")


def mask_textboxes(xml: str) -> tuple[str, list[str]]:
    store: list[str] = []

    def rep(m: re.Match) -> str:
        store.append(m.group(0))
        return f"\x00TXBX{len(store) - 1}\x00"
    return TXBX_RE.sub(rep, xml), store


def unmask_textboxes(xml: str, store: list[str]) -> str:
    return MASK_RE.sub(lambda m: store[int(m.group(1))], xml)


def run_text(xml: str) -> str:
    out = []
    for m in TEXT_RE.finditer(xml):
        if m.group(2):
            out.append(" ")
        elif m.group(1) is not None:
            out.append(unescape(m.group(1)))
    return "".join(out)


def para_style(p: str) -> str:
    m = re.search(r'<w:pStyle w:val="([^"]+)"', p)
    return m.group(1) if m else ""


def kind_of(style_name: str, p: str) -> str:
    """Heading/list detection by the style's display name (styleIds differ by Word language, e.g. "1" for 标题 1)."""
    s = style_name.lower().replace(" ", "")
    m = re.match(r"(?:heading|标题|überschrift|titre|título|titolo|kop)(\d)", s)
    if m:
        return f"h{m.group(1)}"
    if s in {"title", "标题"}:
        return "h1"
    lvl = re.search(r'<w:outlineLvl w:val="(\d)"', p)
    if lvl and int(lvl.group(1)) < 6:
        return f"h{int(lvl.group(1)) + 1}"
    if "list" in s or "列表" in s or "<w:numPr>" in p:
        return "list"
    return "para"


def parse_paragraph(p: str, rels: dict[str, str]) -> dict[str, Any]:
    """Text, links, and the non-text pieces (images, text boxes, bookmarks, comments) that must survive the rewrite."""
    text, links, rprs, link_rpr, before, after, comment_refs = [], [], [], {}, [], [], []
    rpr_weights: dict[str, int] = {}
    for m in PIECE_RE.finditer(p):
        piece = m.group(0)
        if piece.startswith("<w:hyperlink"):
            attrs = re.match(r"<w:hyperlink\b([^>]*)>", piece).group(1).strip()
            rid = re.search(r'r:id="([^"]+)"', attrs)
            bookmark = re.search(r'w:anchor="([^"]+)"', attrs)
            anchor = run_text(piece)
            if anchor.strip() and (rid or bookmark):
                rp = re.search(r"(?s)<w:rPr>.*?</w:rPr>", piece)
                target = rels.get(rid.group(1), "") if rid else "#" + bookmark.group(1)
                links.append({"attrs": attrs, "anchor": anchor, "target": target})
                link_rpr[attrs] = rp.group(0) if rp else ""
            text.append(anchor)
            continue
        if MEDIA_RE.search(piece) or MASK_RE.search(piece):
            # Image / text-box runs are kept whole, before or after the text as they were.
            (after if "".join(text).strip() else before).append(piece)
            continue
        t = run_text(piece)
        if COMMENT_REF_RE.search(piece):
            if not t:
                comment_refs.append(piece)
                continue
            comment_refs.extend(f"<w:r>{ref}</w:r>" for ref in COMMENT_REF_RE.findall(piece))
        if t:
            rp = re.search(r"(?s)<w:rPr>.*?</w:rPr>", piece)
            rpr_val = rp.group(0) if rp else ""
            rprs.append(rpr_val)
            w = len(t.strip())
            if w:
                rpr_weights[rpr_val] = rpr_weights.get(rpr_val, 0) + w
            text.append(t)
    dominant_rpr = max(rpr_weights, key=rpr_weights.get) if rpr_weights else (rprs[0] if rprs else "")
    return {"text": "".join(text), "links": links, "rpr": dominant_rpr,
            "link_rpr": link_rpr, "mixed_format": len(rpr_weights) > 1,
            "keep_before": re.findall(r"<w:bookmarkStart\b[^>]*/>", p) + COMMENT_START_RE.findall(p) + before,
            "keep_after": after + COMMENT_END_RE.findall(p) + comment_refs + re.findall(r"<w:bookmarkEnd\b[^>]*/>", p),
            "media": len(MEDIA_RE.findall(p)), "comments": len(comment_refs)}


def read_docx(path: Path) -> tuple[str, dict[str, str], dict[str, str]]:
    """document.xml, relationship targets, and styleId -> style display name."""
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        xml = z.read("word/document.xml").decode("utf-8")
        rels_xml = z.read("word/_rels/document.xml.rels").decode("utf-8") if "word/_rels/document.xml.rels" in names else ""
        styles_xml = z.read("word/styles.xml").decode("utf-8") if "word/styles.xml" in names else ""
    rels = {}
    for tag in re.findall(r"<Relationship\b[^>]*>", rels_xml):
        rid, target = re.search(r'Id="([^"]+)"', tag), re.search(r'Target="([^"]+)"', tag)
        if rid and target:
            rels[rid.group(1)] = unescape(target.group(1))
    styles = {}
    for sid, body in re.findall(r'(?s)<w:style\b[^>]*w:styleId="([^"]+)"[^>]*>(.*?)</w:style>', styles_xml):
        name = re.search(r'<w:name w:val="([^"]+)"', body)
        styles[sid] = name.group(1) if name else sid
    return xml, rels, styles


def docx_inventory(path: Path) -> dict[str, int]:
    """Images, text boxes, tables, comments and links of a DOCX, to prove nothing was lost in the rewrite."""
    xml, _, _ = read_docx(path)
    with zipfile.ZipFile(path) as z:
        media = sum(1 for n in z.namelist() if n.startswith("word/media/"))
    return {"图片": len(re.findall(r"<w:drawing\b|<w:pict\b", xml)), "媒体文件": media,
            "文本框": len(TXBX_RE.findall(xml)), "表格": len(re.findall(r"<w:tbl(?=[ >])", xml)),
            "批注": len(COMMENT_REF_RE.findall(xml)), "链接": xml.count("<w:hyperlink")}


def is_metadata_table(tbl_xml: str) -> bool:
    """Detect trailing 2-column SEO/CMS metadata tables so they stay untouched and don't distort alignment."""
    rows = []
    for row in re.findall(r"(?s)<w:tr\b.*?</w:tr>", tbl_xml):
        cells = [re.sub(r"\s+", " ", run_text(c)).strip() for c in re.findall(r"(?s)<w:tc(?=[ >])[^>]*>.*?</w:tc>", row)]
        if any(cells):
            rows.append(cells)
    if len(rows) < 3 or any(len(r) > 2 for r in rows):
        return False
    if sum(1 for r in rows if len(r) == 2) / len(rows) < 0.8:
        return False
    hits = sum(1 for r in rows if len(r) == 2 and META_KEY_RE.match(r[0].strip().rstrip(":：")))
    return hits >= 3


def original_units(path: Path) -> list[dict[str, Any]]:
    """Text-bearing units of the original, in reading order, with their XML spans (text boxes masked) for rewriting.
    Paragraphs without text (pure images, spacing) and trailing SEO metadata tables are not units and stay untouched."""
    raw, rels, styles = read_docx(path)
    xml, _ = mask_textboxes(raw)
    blocks = [b.group(0) for b in BLOCK_RE.finditer(xml)]
    skip_tbls: set[int] = set()
    for idx in range(len(blocks) - 1, -1, -1):
        blk = blocks[idx]
        if blk.startswith("<w:tbl"):
            if is_metadata_table(blk):
                skip_tbls.add(idx)
                continue
            break
        if not run_text(blk).strip():
            continue
        break
    units: list[dict[str, Any]] = []
    heading = ""
    tcount = 0
    for idx, block in enumerate(blocks):
        if block.startswith("<w:tbl"):
            if idx in skip_tbls:
                continue
            tcount += 1
            for r, row in enumerate(re.findall(r"(?s)<w:tr\b.*?</w:tr>", block), 1):
                for c, cell in enumerate(re.findall(r"(?s)<w:tc(?=[ >])[^>]*>.*?</w:tc>", row), 1):
                    for p in PARA_RE.finditer(cell):
                        info = parse_paragraph(p.group(0), rels)
                        if info["text"].strip():
                            units.append({**info, "kind": "cell", "style": "", "where": f"表{tcount} 第{r}行第{c}列",
                                          "section": heading, "xml": p.group(0)})
            continue
        info = parse_paragraph(block, rels)
        if not info["text"].strip():
            continue
        style = para_style(block)
        kind = kind_of(styles.get(style, style), block)
        if kind.startswith("h"):
            heading = info["text"].strip()
        units.append({**info, "kind": kind, "style": style, "where": "", "section": heading, "xml": block})
    for i, u in enumerate(units, 1):
        u["id"] = f"U{i:02d}"
    return units


def clean_humanized_line(line: str) -> str:
    """Strip Markdown markers (headings, bullets, bold/italic, links) without breaking technical '*' like M3*18T."""
    line = line.strip()
    line = re.sub(r"^#{1,6}\s+", "", line)
    line = re.sub(r"^(?:[-*+•▪]\s+|\d{1,2}[.)]\s+)", "", line)
    line = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", line)
    line = re.sub(r"\*\*(?=\S)(.+?)(?<=\S)\*\*|__(?=\S)(.+?)(?<=\S)__", lambda m: m.group(1) or m.group(2), line)
    line = re.sub(r"(?:^\*\*|\*\*$)", "", line)
    line = re.sub(r"(?<![A-Za-z0-9*])\*(?=\S)([^*]+?)(?<=\S)\*(?![A-Za-z0-9*])", r"\1", line)
    return line.strip()


def humanized_units(path: Path) -> list[str]:
    """Humanized paragraphs from a DOCX, or from .txt/.md pasted out of a web humanizer (one paragraph per line)."""
    if path.suffix.lower() in {".txt", ".md", ".markdown"}:
        out = []
        for line in path.read_text(encoding="utf-8", errors="replace").splitlines():
            line = line.strip()
            if not line or re.fullmatch(r"\|?[\s:|-]+\|?", line):
                continue
            if line.startswith("|"):
                out += [c for c in (clean_humanized_line(x) for x in line.strip("|").split("|")) if c]
                continue
            line = clean_humanized_line(line)
            if line:
                out.append(line)
        return out
    xml, _, _ = read_docx(path)
    xml, _ = mask_textboxes(xml)
    out = []
    for p in PARA_RE.finditer(xml):
        t = re.sub(r"\s+", " ", run_text(p.group(0))).strip()
        if not t or re.fullmatch(r"\|?[\s:|-]+\|?", t):
            continue
        t = clean_humanized_line(t)
        if t:
            out.append(t)
    return out


# ---------------------------------------------------------------- alignment

STOP = set("""a an the and or of to in on for with by at as is are be been being it its this that these those
from into than then so such can may must should would will not no yes all any each more most other some""".split())


def _feats(s: str) -> tuple[set[str], set[str]]:
    words = re.findall(r"\w+", s.lower())
    content = {w[:5] for w in words if w not in STOP and len(w) > 2}
    return content, {t.lower() for t in hard_terms(s)}


HARD_RE = re.compile(r"(?<![\w.])(?=[\w.+/-]*\d)[\w.+/-]*\w|\b[A-Z]{2,}[A-Za-z0-9]*\b|\b[A-Z][a-z]+[A-Z]\w*\b|\b\w+\.(?:exe|app|apk|dll)\b")


def hard_terms(s: str) -> list[str]:
    """Industry-neutral 'hard' tokens: anything with a digit (DN50, IP65, 3840, 1509, M12), acronyms (PTFE, HID, OPS),
    CamelCase names (ProMax, TranScreen) and program files."""
    return list(dict.fromkeys(t for t in HARD_RE.findall(s) if len(t) >= 2 or t.isdigit()))


def _jac(a: set[str], b: set[str]) -> float:
    return len(a & b) / len(a | b) if a and b else 0.0


def similarity(a: str, b: str) -> float:
    ca, ha = _feats(a)
    cb, hb = _feats(b)
    base = 0.6 * _jac(ca, cb) + 0.4 * _jac(ha, hb) if (ha or hb) else _jac(ca, cb)
    la, lb = len(a), len(b)
    return base * (0.7 + 0.3 * min(la, lb) / max(la, lb, 1))


GAP = -0.3


def pair_score(o: str, h: str, i: int, j: int, n: int, m: int) -> float:
    """Humanizers rewrite wording but mostly keep paragraph order and rough length: reward all three."""
    lo, lh = len(o), len(h)
    lenratio = min(lo, lh) / max(lo, lh, 1)
    pos = abs(i / max(n - 1, 1) - j / max(m - 1, 1))
    return 0.2 + 1.5 * similarity(o, h) + 0.3 * lenratio - 2.0 * pos


def align(orig: list[str], hum: list[str]) -> list[list[int]]:
    """Monotonic (Needleman-Wunsch) alignment; returns, per original unit, the humanized unit indexes assigned to it.
    A humanized paragraph left over (split paragraph) is attached to the neighbouring matched unit it resembles more."""
    n, m = len(orig), len(hum)
    best = [[0.0] * (m + 1) for _ in range(n + 1)]
    move = [[0] * (m + 1) for _ in range(n + 1)]
    for i in range(n, -1, -1):
        for j in range(m, -1, -1):
            if i == n and j == m:
                continue
            opts = []
            if i < n:
                opts.append((best[i + 1][j] + GAP, 1))
            if j < m:
                opts.append((best[i][j + 1] + GAP, 2))
            if i < n and j < m:
                opts.append((best[i + 1][j + 1] + pair_score(orig[i], hum[j], i, j, n, m), 3))
            best[i][j], move[i][j] = max(opts)
    match: list[int | None] = [None] * m
    i = j = 0
    while i < n or j < m:
        mv = move[i][j]
        if mv == 3:
            match[j] = i
            i, j = i + 1, j + 1
        elif mv == 1:
            i += 1
        else:
            j += 1
    pairs: list[list[int]] = [[] for _ in orig]
    for j, oi in enumerate(match):
        if oi is not None:
            pairs[oi].append(j)
    for j, oi in enumerate(match):
        if oi is not None or not orig:
            continue
        prev = next((match[k] for k in range(j - 1, -1, -1) if match[k] is not None), None)
        nxt = next((match[k] for k in range(j + 1, m) if match[k] is not None), None)
        cands = [c for c in (prev, nxt) if c is not None] or [0]
        pairs[max(cands, key=lambda c: similarity(orig[c], hum[j]))].append(j)
    return [sorted(p) for p in pairs]


# ---------------------------------------------------------------- style reminders (absolute wording)

# Industry-neutral nouns a scope claim usually ranges over; each article adds the head nouns of its own keywords
# (e.g. "panel", "valve", "kiosk", "fabric") so the check follows the product without hard-coding any industry.
GENERIC_NOUNS = ["model", "product", "item", "unit", "variant", "version", "size", "series", "type", "grade", "material",
                 "part", "component", "device", "machine", "system", "option", "configuration", "application", "solution",
                 "accessory", "range", "line", "customer", "order", "project", "market", "industry", "platform", "user"]


def keyword_nouns(keywords: list[str]) -> list[str]:
    out = []
    for k in keywords:
        words = re.findall(r"[A-Za-z]+", k)
        if words:
            out.append(re.sub(r"(?<=[^s])s$", "", words[-1].lower()))
    return out


def absolute_re(extra_nouns: list[str] | None = None) -> re.Pattern:
    nouns = "|".join(sorted({re.escape(n) for n in GENERIC_NOUNS + list(extra_nouns or [])}, key=len, reverse=True))
    return re.compile(
        rf"\b(?:all|every|each and every)\s+(?:(?:of\s+)?(?:our|the|these)\s+)?(?:[A-Za-z0-9-]+\s+){{0,2}}(?:{nouns})(?:e?s)?\b"
        r"|\b(?:always|never|guarantee[sd]?|without exception|fully compatible|completely|100\s?%|no matter (?:what|how)|in every case)\b"
        rf"|\bany\s+(?:[A-Za-z0-9-]+\s+)?(?:{nouns})(?:e?s)?\b", re.I)


ABSOLUTE_RE = absolute_re()
NEGATION_PREFIX_RE = re.compile(
    r"\b(?:not|never|no|neither|nor|without|hardly|rarely|seldom|cannot|can't|won't|don't|doesn't|isn't|aren't)\b(?:\s+\w+){0,4}\s*$",
    re.I,
)


def spelling_convention(text: str) -> str:
    return "US"


def style_flags(text: str, reference: str, convention: str = "US", absolute: re.Pattern | None = None, language: str = "en") -> list[str]:
    """Absolute wording not present in the reference text (English only; negated phrases are ignored)."""
    if not language.lower().startswith("en"):
        return []
    ref = re.sub(r"\s+", " ", reference.lower())
    flags = []
    for m in (absolute or ABSOLUTE_RE).finditer(text):
        if re.sub(r"\s+", " ", m.group(0).lower()) in ref:
            continue
        if NEGATION_PREFIX_RE.search(text[max(0, m.start() - 40):m.start()]):
            continue
        flags.append(f"绝对范围词「{m.group(0)}」")
    return list(dict.fromkeys(flags))


def term_flags(text: str, reference: str, keywords: list[str]) -> list[str]:
    """Terms of the original unit that the new text dropped: model numbers, specs, acronyms, product names, keywords.
    Humanizers often swap technical terms for synonyms (PTFE -> Teflon, DN50 -> 2-inch); this catches it in any industry."""
    loose = lambda s: norm(s).replace("-", "")
    low = loose(text)
    terms = hard_terms(reference) + [k for k in keywords if norm(k) in norm(reference)]
    lost = [t for t in dict.fromkeys(terms) if loose(t) not in low]
    return [f"丢了术语/数字「{'、'.join(lost)}」"] if lost else []


HEADING_KINDS = {"h1", "h2", "h3"}


def heading_lost_keywords(text: str, reference: str, keywords: list[str]) -> list[str]:
    """Outline keywords the original heading carried but the (humanized) heading dropped."""
    loose = lambda s: norm(s).replace("-", "")
    return [k for k in dict.fromkeys(keywords) if loose(k) in loose(reference) and loose(k) not in loose(text)]


def heading_flags(text: str, reference: str, keywords: list[str]) -> list[str]:
    lost = heading_lost_keywords(text, reference, keywords)
    return [f"标题丢了大纲关键词「{'、'.join(lost)}」：只在降AI标题里补回关键词，其余保留降AI措辞"] if lost else []


# Explicit knowledge-pack mentions only ("within our knowledge pack", "no information in the pack").
# Named KUNGU documents (transport and discharge guidance, FAQ section, overseas project checklist) are left alone.
SOURCE_RE = re.compile(
    r"\b(?:(?:available\s+)?(?:knowledge|material)\s+pack|knowledge\s+base|(?:the|this|our)\s+pack)\b", re.I)
# First-person replacements for knowledge-pack mentions; each wording should appear at most once.
ON_FILE_RE = re.compile(
    r"\b(?:we\s+have\s+nothing\s+on\s+file(?:\s+as\s+yet)?|(?:what|that)\s+we\s+(?:currently\s+)?have\s+on\s+file"
    r"|we\s+currently\s+have\s+on\s+file|we\s+have\s+on\s+file|on\s+our\s+files|our\s+files|in\s+our\s+records|on\s+file)\b", re.I)


def source_flags(text: str) -> list[str]:
    hits = list(dict.fromkeys(m.group(0) for m in SOURCE_RE.finditer(text)))
    return ([f"提到资料包「{'、'.join(hits)}」：只把资料包短语换成第一人称 on file 说法，且每处用不同说法（on our files / that we have on file / "
             "we currently have on file / We have nothing on file as yet），其余原样保留；transport and discharge guidance、FAQ section、"
             "overseas project checklist 等具名文件原样保留；不要改成 KUNGU states/notes 或 the agreement，不要删句"]
            if hits else [])


def repeated_on_file(humanized: list[str], restored: list[str]) -> list[str]:
    """First-person replacement phrases used more than once in the restored text (and more often than in the humanized)."""
    count = lambda texts: Counter(re.sub(r"\s+", " ", m.group(0).lower()) for t in texts for m in ON_FILE_RE.finditer(t))
    before, after = count(humanized), count(restored)
    return [f"「{k}」×{n}" for k, n in after.items() if n > 1 and n > before.get(k, 0)]


def split_sentences(text: str) -> list[str]:
    return [s.strip() for s in re.split(r"(?<=[.!?;])\s+", text) if s.strip()]


def _sent_sim(a: str, b: str) -> float:
    return difflib.SequenceMatcher(None, a.lower().split(), b.lower().split(), autojunk=False).ratio()


def sentence_changes(humanized: str, restored: str, short: int = 10) -> tuple[list[str], list[str]]:
    """(humanized sentences dropped outright, new short standalone sentences not built on a humanized sentence)."""
    hs, rs = split_sentences(humanized), split_sentences(restored)
    dropped = [h for h in hs if len(h.split()) >= 4 and not any(_sent_sim(h, r) >= 0.5 for r in rs)]
    added = [r for r in rs if len(r.split()) <= short and not any(_sent_sim(r, h) >= 0.5 for h in hs)
             and not any(norm(r) in norm(h) for h in hs)]
    return dropped, added


# ---------------------------------------------------------------- record (10_写作记录)

def norm(s: str) -> str:
    s = s.replace("×", "x").replace("−", "-").replace("–", "-").replace("—", "-").replace("’", "'").replace("“", '"').replace("”", '"')
    return re.sub(r"\s+", "", s).casefold()


def parse_front(text: str) -> dict[str, str]:
    m = re.match(r"(?s)\A---\s*\n(.*?)\n---", text)
    fields = {}
    for line in (m.group(1).splitlines() if m else []):
        if ":" in line:
            k, v = line.split(":", 1)
            fields[k.strip()] = v.strip().strip('"')
    return fields


def parse_list(value: str) -> list[str]:
    """Front-matter list: '[a, b]' or 'a, b' (quotes optional)."""
    return [x.strip().strip("'\"") for x in re.split(r"[,，、]", value.strip().strip("[]")) if x.strip().strip("'\"")]


def parse_citations(path: Path) -> list[tuple[str, list[str]]]:
    rows = []
    if not path.is_file():
        return rows
    for line in path.read_text(encoding="utf-8").splitlines():
        if not line.lstrip().startswith("|"):
            continue
        cells = [c.strip() for c in re.split(r"(?<!\\)\|", line.strip().strip("|"))]
        if len(cells) < 2 or cells[0] in {"文章原文", "原文", "文章原话", "句子"} or set(cells[0]) <= set("-: "):
            continue
        quote = cells[0].strip("` ")
        if quote:
            rows.append((quote, list(dict.fromkeys(re.findall(r"\b[A-Za-z]+\d+\b", cells[1])))))
    return rows


def citation_table(rows: list[tuple[str, list[str]]]) -> str:
    lines = ["| 文章原文 | 引用 |", "| --- | --- |"]
    lines += [f"| {q.replace('|', '｜')} | {', '.join(ids)} |" for q, ids in rows]
    return "\n".join(lines) + "\n"


def load_facts(record: Path) -> dict[str, dict[str, Any]]:
    facts: dict[str, dict[str, Any]] = {}
    for js in sorted(record.glob("资料包*.json")):
        for f in json.loads(js.read_text(encoding="utf-8")).get("facts") or []:
            if f.get("id"):
                facts[str(f["id"])] = f
    return facts


def outline_headings(outline_md: str) -> set[str]:
    """Headings listed under 大纲.md ## 大纲 (locked outline): '- H1 Title', '- Section', '  - Subsection'."""
    m = re.search(r"(?ms)^##\s*大纲\s*$(.*?)(?=^##\s|\Z)", outline_md)
    out = set()
    for line in (m.group(1).splitlines() if m else []):
        item = re.match(r"\s*[-*]\s+(?:H\d\s+)?(.+?)\s*$", line)
        if item:
            out.add(norm(item.group(1)))
    return out


def original_records(record: Path) -> Path:
    """Where the 原文版 citation records live: the archive once finalize has run, else the record itself."""
    arch = record / "_原文版"
    return arch if (arch / "引用表.md").is_file() else record


def find_record(vault: Path, title: str, original: Path) -> Path:
    base = vault / "04_文章任务" / "10_写作记录"
    hits = []
    for outline in base.glob("*/大纲.md"):
        text = outline.read_text(encoding="utf-8", errors="replace")
        f = parse_front(text)
        if norm(f.get("title_or_topic", "")) == norm(title) or str(original.parent) in text:
            hits.append(outline.parent)
    if len(hits) != 1:
        raise SystemExit(f"在 {base} 下按标题「{title}」找到 {len(hits)} 个写作记录，请用 --record 指定。" + (f" 候选：{hits}" if hits else ""))
    return hits[0]


# ---------------------------------------------------------------- tolerant input paths

def clean_raw_path(raw: str) -> Path:
    """Strip accidental template angle brackets/quotes and decode Windows Explorer search-ms: location URIs."""
    s = raw.strip()
    pairs = {"<": ">", '"': '"', "'": "'", "“": "”", "‘": "’"}
    while len(s) >= 2 and s[0] in pairs and s[-1] == pairs[s[0]]:
        s = s[1:-1].strip()
    if s.lower().startswith("search-ms:"):
        m = re.search(r"location:([^&]+)", s, re.I)
        if not m:
            raise SystemExit(f"无法从 Windows 搜索地址解析出本地路径，请提供文件或文件夹路径：{raw}")
        s = unquote(m.group(1)).strip().strip('"\'“”')
    return Path(s).expanduser().resolve()


def _list_candidates(folder: Path, exts: set[str]) -> list[Path]:
    return sorted(p for p in folder.iterdir()
                  if p.is_file() and p.suffix.lower() in exts and not p.name.startswith("~$")
                  and not RESTORED_SUFFIX_RE.search(p.stem))


def _text_lang(sample: str) -> str:
    cjk = len(re.findall(r"[\u4e00-\u9fff]", sample))
    latin = len(re.findall(r"[A-Za-z]", sample))
    return "zh" if cjk > latin else "en"


def _file_lang(path: Path) -> str:
    if path.suffix.lower() == ".docx":
        xml, _, _ = read_docx(path)
        sample = run_text(xml)[:2000]
    else:
        sample = path.read_text(encoding="utf-8", errors="replace")[:2000]
    return _text_lang(sample)


def _pick_by_other(cands: list[Path], other: Path) -> Path | None:
    same_lang = [c for c in cands if _file_lang(c) == _file_lang(other)]
    if len(same_lang) == 1:
        return same_lang[0]
    pool = same_lang or cands
    scored = sorted(((difflib.SequenceMatcher(None, norm(c.stem), norm(other.stem)).ratio(), c) for c in pool),
                    key=lambda x: x[0], reverse=True)
    if len(scored) >= 2 and scored[0][0] >= 0.6 and scored[0][0] - scored[1][0] >= 0.2:
        return scored[0][1]
    return None


def resolve_input_pair(orig_raw: str, hum_raw: str) -> tuple[Path, Path]:
    """Resolve --original and --humanized, supporting <...>, search-ms: URIs, and folder auto-selection."""
    orig_p, hum_p = clean_raw_path(orig_raw), clean_raw_path(hum_raw)
    if orig_p.is_dir():
        orig_cands = _list_candidates(orig_p, {".docx"})
        if not orig_cands:
            raise SystemExit(f"原文文件夹里没有找到 .docx 文件：{orig_p}")
    elif orig_p.is_file():
        if orig_p.suffix.lower() != ".docx":
            raise SystemExit(f"原文必须是 .docx 文件：{orig_p}")
        orig_cands = [orig_p]
    else:
        raise SystemExit(f"找不到原文文件或文件夹：{orig_p}")

    if hum_p.is_dir():
        hum_cands = _list_candidates(hum_p, {".docx", ".txt", ".md", ".markdown"})
        if not hum_cands:
            raise SystemExit(f"降AI稿文件夹里没有找到 .docx/.txt/.md 文件：{hum_p}")
    elif hum_p.is_file():
        if hum_p.suffix.lower() not in {".docx", ".txt", ".md", ".markdown"}:
            raise SystemExit(f"降AI稿必须是 .docx/.txt/.md 文件：{hum_p}")
        hum_cands = [hum_p]
    else:
        raise SystemExit(f"找不到降AI稿文件或文件夹：{hum_p}")

    orig = orig_cands[0] if len(orig_cands) == 1 else None
    hum = hum_cands[0] if len(hum_cands) == 1 else None
    if orig is None and hum is not None:
        orig = _pick_by_other(orig_cands, hum)
    elif hum is None and orig is not None:
        hum = _pick_by_other(hum_cands, orig)
    elif orig is None and hum is None:
        pairs = [(o, h) for o in orig_cands for h in hum_cands
                 if _file_lang(o) == _file_lang(h) and difflib.SequenceMatcher(None, norm(o.stem), norm(h.stem)).ratio() >= 0.7]
        if len(pairs) == 1:
            orig, hum = pairs[0]

    if orig is None:
        raise SystemExit(f"原文文件夹 {orig_p} 里有多个候选 .docx，请指定具体文件：" + "、".join(c.name for c in orig_cands))
    if hum is None:
        raise SystemExit(f"降AI稿文件夹 {hum_p} 里有多个候选文件，请指定具体文件：" + "、".join(c.name for c in hum_cands))

    if orig_p.is_dir() or orig_raw.strip().lower().startswith("search-ms:"):
        print(f"[自动识别原文] {orig}", file=sys.stderr)
    if hum_p.is_dir() or hum_raw.strip().lower().startswith("search-ms:"):
        print(f"[自动识别降AI稿] {hum}", file=sys.stderr)
    return orig, hum


# ---------------------------------------------------------------- prepare

def cmd_prepare(a: argparse.Namespace) -> int:
    original, humanized = resolve_input_pair(a.original, a.humanized)
    units = original_units(original)
    h1 = next((u["text"].strip() for u in units if u["kind"] == "h1"), "")
    format_only = bool(getattr(a, "format_only", False))
    if format_only:
        record = None
        fields: dict[str, str] = {}
        title = h1
        outline_set: set[str] = set()
        old_rows: list[tuple[str, list[str]]] = []
        facts: dict[str, dict[str, Any]] = {}
        keywords: list[str] = []
        language = _text_lang(" ".join(u["text"] for u in units))
        work = clean_raw_path(a.work) if a.work else humanized.parent / "_降AI格式还原" / humanized.stem
    else:
        rec_raw = clean_raw_path(a.record) if a.record else None
        vault_raw = clean_raw_path(a.vault) if a.vault else None
        record = rec_raw if rec_raw else find_record(vault_raw, h1, original) if vault_raw else None
        if not record or not (record / "大纲.md").is_file():
            raise SystemExit("找不到写作记录目录（需要含 大纲.md），请用 --record 或 --vault 指定；若仅需套用原文格式请加 --format-only。")
        outline_text = (record / "大纲.md").read_text(encoding="utf-8")
        fields = parse_front(outline_text)
        title = fields.get("title_or_topic") or h1
        outline_set = outline_headings(outline_text)
        old_rows = parse_citations(original_records(record) / "引用表.md")
        facts = load_facts(record)
        keywords = parse_list(fields.get("keywords", ""))
        language = fields.get("target_language") or "en"
        work = clean_raw_path(a.work) if a.work else record / "降AI还原" / humanized.stem
    hum = humanized_units(humanized)
    pairs = align([u["text"] for u in units], hum)
    unplaced = []
    by_unit: dict[str, list[tuple[str, list[str]]]] = {}
    for q, ids in old_rows:
        u = next((u for u in units if norm(q) in norm(u["text"])), None)
        if u:
            by_unit.setdefault(u["id"], []).append((q, ids))
        else:
            unplaced.append((q, ids))

    if (work / "decisions.json").is_file() and not a.force:
        raise SystemExit(f"{work} 已有 decisions.json；要重新开始请加 --force（会覆盖已填写的决定）。")
    work.mkdir(parents=True, exist_ok=True)

    lock_mode = getattr(a, "lock_headings", None) or "none"
    convention = spelling_convention(" ".join(u["text"] for u in units))
    absolute = absolute_re(keyword_nouns(keywords))
    plan_units, decisions, sheet = [], {}, []
    sheet += [f"# 降AI还原工作单：{title or original.stem}", "",
              f"- 原文：`{original}`", f"- 降AI版：`{humanized}`",
              ("- 模式：纯格式还原（`--format-only`，不做知识库核对与写作记录写回；若严格保留原句且锚文本被改写，可在 `decisions.json` 对应单元填 `\"anchor_overrides\": {\"原锚文本\": \"降AI现词组\"}`）"
               if format_only else f"- 写作记录：`{record}`"),
              (f"- 标题：默认保留降AI标题文字（H1 与大纲 H2/H3 都不回滚原文），只在降AI标题丢了大纲关键词时补回关键词；大纲标题：**{title or '（未检测到 H1）'}**"
               if lock_mode == "none" else
               f"- 标题锁定（`--lock-headings {lock_mode}`）：H1 = **{title}**" + ("；大纲 H2/H3 沿用原文" if lock_mode == "outline" else "")), "",
              "每个单元给出：原文、对齐到的降AI文字、原文引用的知识点（K/R 原文）。按 SKILL.md 第 3 步在 `decisions.json` 里逐条处理。",
              "**编辑铁律**：`minimal` 必须以「降AI」文字为底稿做词/短语级微调（目标正文重合度 ≥ 85%）。"
              "**严禁同义词回滚**（如把降AI的 discharge/hoisting/validated/early 换回原文的 unloading/lifting/confirmed/preliminary，或把降AI句式改回原文祈使句）；"
              "只要未改变事实边界、未改错型号/规格/材质/标准，一字不改保留降AI原文，仅摘句写进 `cites` 并将 `fixed` 设为 `false`。",
              "**提到资料包的降AI句**（如 There is no information in the pack...）不要删句，也不要改成第三人称中性句（KUNGU states/notes、the agreement 会让 AI 率回升）："
              "只把资料包短语换成第一人称 on file 说法，每处换不同说法（on our files / that we have on file / we currently have on file / We have nothing on file as yet），"
              "其余（含 we/our 口吻和笨拙语序）一字不改；transport and discharge guidance、FAQ section、overseas project checklist 等具名文件原样保留，不要换成 on file。",
              "**补限定条件**必须借用该降AI句里已有的词和结构并进原句，不要另起独立的祈使/模板短句（如 Do not assume ... / Responsibilities will differ ...）。", ""]
    for u, idx in zip(units, pairs):
        htext = " ".join(hum[j] for j in idx)
        cites = by_unit.get(u["id"], [])
        flags = []
        if not idx:
            flags.append("降AI版里没对上（缺失或被合并）")
        if len(idx) > 1:
            flags.append(f"对上了 {len(idx)} 段降AI文字（可能拆段或混入相邻段）")
        if u["links"]:
            flags.append("含链接：" + "、".join(f"「{l['anchor']}」" for l in u["links"]))
        if u["mixed_format"]:
            flags.append("原文本段有多种字体格式，还原后统一成该段主体格式")
        in_outline = not format_only and u["kind"] in {"h2", "h3"} and norm(u["text"]) in outline_set
        is_locked = ((u["kind"] == "h1" and bool(title) and lock_mode in {"h1", "outline"})
                     or (in_outline and lock_mode == "outline"))
        if is_locked:
            flags.append("锁定标题，沿用" + ("大纲标题" if u["kind"] == "h1" else "原文"))
        elif in_outline or (u["kind"] == "h1" and not format_only):
            flags.append("大纲标题：保留降AI标题文字")
        if u["media"]:
            flags.append(f"本段含 {u['media']} 个图片/对象，原样保留")
        if u.get("comments"):
            flags.append(f"本段含 {u['comments']} 条原稿批注，原样保留")
        if is_locked:
            style = []
        elif u["kind"] in HEADING_KINDS:
            style = style_flags(htext, u["text"], convention, absolute, language) + heading_flags(htext, u["text"], keywords)
        else:
            style = (style_flags(htext, u["text"], convention, absolute, language) + term_flags(htext, u["text"], keywords)
                     + source_flags(htext))
        flags += style
        plan_units.append({"id": u["id"], "kind": u["kind"], "where": u["where"], "section": u["section"],
                           "original": u["text"], "humanized": htext, "humanized_index": idx, "locked": is_locked, "outline": in_outline,
                           "links": u["links"], "media": u["media"], "old_cites": [{"quote": q, "ids": ids} for q, ids in cites]})
        need_decision = (not is_locked and (not idx or len(idx) > 1 or u["links"])) if format_only else (not is_locked and (cites or not idx or u["links"] or style))
        if need_decision:
            decisions[u["id"]] = {"status": PENDING, "minimal": htext or u["text"], "cites": [], "fixed": False, "note": ""}
        label = {"h1": "H1", "h2": "H2", "h3": "H3", "list": "列表", "cell": u["where"], "para": "段落"}.get(u["kind"], u["kind"])
        sheet += [f"## {u['id']} · {label}" + (f" · 所在节：{u['section']}" if u["section"] and u["kind"] != "h1" else ""), ""]
        if flags:
            sheet += [f"> {'；'.join(flags)}", ""]
        sheet += [f"- 原文：{u['text']}", f"- 降AI：{htext or '（无）'}"]
        for q, ids in cites:
            sheet.append(f"- 原引用 `{q}` → {', '.join(ids)}")
            for fid in ids:
                if fid in facts:
                    sheet.append(f"  - [{fid}] {facts[fid].get('text', '')}")
        sheet.append("")
    if unplaced:
        sheet += ["## 原引用表里没在原文找到位置的条目", ""] + [f"- `{q}` → {', '.join(ids)}" for q, ids in unplaced] + [""]
    if len(hum) and not any(pairs):
        print("警告：没有任何段落对上，确认两个文件是同一篇文章。", file=sys.stderr)

    meta = {"original": str(original), "humanized": str(humanized), "record": str(record) if record else "", "format_only": format_only,
            "lock_headings": lock_mode,
            "title": title, "vault": fields.get("vault", ""), "constraints": fields.get("constraints", ""), "spelling": convention,
            "keywords": keywords, "language": language, "inventory": docx_inventory(original),
            "created": datetime.now().isoformat(timespec="seconds"), "units": plan_units,
            "humanized_units": hum, "unplaced_old_cites": [{"quote": q, "ids": ids} for q, ids in unplaced]}
    (work / "plan.json").write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
    (work / "decisions.json").write_text(json.dumps(decisions, ensure_ascii=False, indent=2), encoding="utf-8")
    (work / "工作单.md").write_text("\n".join(sheet), encoding="utf-8")
    print(json.dumps({"work": str(work), "record": str(record) if record else "", "format_only": format_only,
                      "original": str(original), "humanized": str(humanized), "title": title, "units": len(units),
                      "humanized_paragraphs": len(hum), "to_review": len(decisions),
                      "unaligned": [u["id"] for u, p in zip(units, pairs) if not p],
                      "unplaced_old_cites": len(unplaced)}, ensure_ascii=False, indent=2))
    return 0


# ---------------------------------------------------------------- build

def build_runs(text: str, rpr: str, links: list[dict[str, Any]], link_rpr: dict[str, str]) -> tuple[str, list[str]]:
    """Plain text -> runs, re-linking each original anchor at its first case-insensitive occurrence."""
    spans, missing = [], []
    low = text.lower()
    for l in links:
        k = low.find(l["anchor"].lower())
        while k >= 0 and any(s <= k < e for s, e, _ in spans):
            k = low.find(l["anchor"].lower(), k + 1)
        if k < 0:
            missing.append(l["anchor"])
        else:
            spans.append((k, k + len(l["anchor"]), l))
    spans.sort(key=lambda s: s[0])
    out, pos = [], 0

    def run(t: str, rp: str) -> str:
        return f'<w:r>{rp}<w:t xml:space="preserve">{escape(t)}</w:t></w:r>'
    for s, e, l in spans:
        if s > pos:
            out.append(run(text[pos:s], rpr))
        out.append(f'<w:hyperlink {l["attrs"]}>{run(text[s:e], link_rpr.get(l["attrs"], rpr))}</w:hyperlink>')
        pos = e
    if pos < len(text):
        out.append(run(text[pos:], rpr))
    return "".join(out), missing


def rewrite_paragraph(p: str, new_runs: str) -> str:
    if p.endswith("/>"):
        return p[:-2] + ">" + new_runs + "</w:p>"
    head = re.match(r"<w:p(?=[ >])[^>]*>", p).group(0)
    ppr = re.search(r"(?s)<w:pPr>.*?</w:pPr>", p)
    return head + (ppr.group(0) if ppr else "") + new_runs + "</w:p>"


def restored_texts(plan: dict[str, Any], decisions: dict[str, Any]) -> dict[str, Any]:
    texts, rows = {}, []
    for u in plan["units"]:
        d = decisions.get(u["id"])
        if u.get("locked"):
            texts[u["id"]] = plan["title"] if u["kind"] == "h1" and plan.get("title") else u["original"]
        elif d:
            texts[u["id"]] = d.get("minimal") or u["humanized"] or u["original"]
        else:
            texts[u["id"]] = u["humanized"] or u["original"]
        if d:
            rows += [(c[0], [x.strip() for x in re.split(r"[,，、\s]+", c[1]) if x.strip()]) if isinstance(c, list)
                     else (c["quote"], c["ids"]) for c in d.get("cites") or []]
    return {"texts": texts, "rows": rows}


def write_docx(original: Path, units: list[dict[str, Any]], texts: dict[str, str], dest: Path,
               anchor_overrides: dict[str, dict[str, str]] | None = None) -> list[str]:
    """Rewrite only the text of each unit inside the original package: styles, numbering, images (word/media),
    text boxes, headers/footers, relationships and page setup all come from the original untouched."""
    with zipfile.ZipFile(original) as z:
        raw = z.read("word/document.xml").decode("utf-8")
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    xml, boxes = mask_textboxes(raw)
    problems, cursor, parts = [], 0, []
    for u in units:
        k = xml.find(u["xml"], cursor)
        if k < 0:
            raise SystemExit(f"{u['id']} 在原文 XML 里定位失败，原文文件是否在 prepare 后被改过？")
        overrides = (anchor_overrides or {}).get(u["id"]) or {}
        links = [{**l, "anchor": overrides.get(l["anchor"]) or l["anchor"]} for l in u["links"]]
        runs, missing = build_runs(texts[u["id"]], u["rpr"], links, u["link_rpr"])
        problems += [f"{u['id']} 找不到链接锚文本「{m}」" for m in missing]
        runs = "".join(u.get("keep_before", [])) + runs + "".join(u.get("keep_after", []))
        parts += [xml[cursor:k], rewrite_paragraph(u["xml"], runs)]
        cursor = k + len(u["xml"])
    parts.append(xml[cursor:])
    doc = unmask_textboxes("".join(parts), boxes).encode("utf-8")
    tmp = dest.with_suffix(".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as out:
        for info, data in items:
            out.writestr(info, doc if info.filename == "word/document.xml" else data)
    os.replace(tmp, dest)
    return problems


def compile_scripts(a: argparse.Namespace) -> Path:
    cands = [clean_raw_path(a.compile_scripts)] if getattr(a, "compile_scripts", None) else []
    here = Path(__file__).resolve().parents[2]
    cands += [os.environ.get("COMPILE_KB_SCRIPTS"), here / "compile-enterprise-knowledge" / "scripts",
              Path.home() / ".codex" / "skills" / "compile-enterprise-knowledge" / "scripts"]
    for c in cands:
        if c and (Path(c) / "check_article.py").is_file():
            return Path(c)
    raise SystemExit("找不到 compile-enterprise-knowledge 的 check_article.py，请用 --compile-scripts 指定其 scripts 目录。")


def run_check(scripts: Path, article: Path, record: Path, citations: Path, output: Path, trace: Path,
              vault: str, task: Path | None = None) -> dict[str, Any]:
    cmd = [sys.executable, str(scripts / "check_article.py"), "--article", str(article), "--citations", str(citations),
           "--output", str(output), "--trace-output", str(trace), "--json"]
    for md in sorted(record.glob("资料包*.md")):
        cmd += ["--pack", str(md)]
    if vault and Path(vault).is_dir():
        cmd += ["--vault", vault]
    if task:
        cmd += ["--task", str(task)]
    env = {**os.environ, "PYTHONIOENCODING": "utf-8", "PYTHONUTF8": "1"}
    res = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", env=env, cwd=str(scripts))
    if res.returncode not in (0, 1):
        raise SystemExit(f"check_article.py 失败：\n{res.stderr or res.stdout}")
    return json.loads(res.stdout[res.stdout.find("{"):])


WORD_RE = re.compile(r"[A-Za-z0-9]+(?:['’.-][A-Za-z0-9]+)*")


def words(texts: list[str]) -> int:
    return sum(len(WORD_RE.findall(t)) for t in texts)


def cmd_build(a: argparse.Namespace) -> int:
    work = clean_raw_path(a.work)
    plan = json.loads((work / "plan.json").read_text(encoding="utf-8"))
    decisions = json.loads((work / "decisions.json").read_text(encoding="utf-8"))
    pending = [k for k, d in decisions.items() if d.get("status") != DONE]
    if pending:
        raise SystemExit(f"decisions.json 里还有 {len(pending)} 条没核对（status 不是「{DONE}」）：{', '.join(pending)}")
    plan_units = {u["id"]: u for u in plan["units"]}
    errors = []
    for k, d in decisions.items():
        minimal = d.get("minimal") or ""
        for c in d.get("cites") or []:
            q = c[0] if isinstance(c, list) else c.get("quote", "")
            if norm(q) not in norm(minimal):
                errors.append(f"{k} 的引用原话不在它的 minimal 文字里：`{q}`")
        overrides = d.get("anchor_overrides") or {}
        for l in plan_units.get(k, {}).get("links", []):
            effective_anchor = overrides.get(l["anchor"]) or l["anchor"]
            if effective_anchor.lower() not in minimal.lower():
                errors.append(f"{k} 的 minimal 里缺少链接锚文本「{effective_anchor}」（原样写进句子里，脚本会自动挂链接）")
    if errors:
        raise SystemExit("decisions.json 需要先修正：\n- " + "\n- ".join(errors))
    original, humanized = Path(plan["original"]), Path(plan["humanized"])
    units = {u["id"]: u for u in original_units(original)}
    if [u["id"] for u in plan["units"]] != list(units):
        raise SystemExit("原文 DOCX 的结构和 prepare 时不一致，请重新 prepare。")
    out_dir = clean_raw_path(a.out_dir) if a.out_dir else humanized.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    restored = restored_texts(plan, decisions)
    anchor_overrides = {k: d["anchor_overrides"] for k, d in decisions.items() if d.get("anchor_overrides")}

    if plan.get("format_only"):
        dest = out_dir / f"{humanized.stem}-格式还原.docx"
        texts = restored["texts"]
        problems = write_docx(original, list(units.values()), texts, dest, anchor_overrides=anchor_overrides)
        result = {"docx": str(dest), "problems": problems, "words": words(list(texts.values())),
                  "texts": texts, "inventory": docx_inventory(dest)}
        report = format_only_quality_report(plan, decisions, result)
        (work / "质量报告.md").write_text(report, encoding="utf-8")
        (work / "修改说明.md").write_text(change_notes(plan, decisions), encoding="utf-8")
        print(report)
        return 0

    record = Path(plan["record"])
    scripts = compile_scripts(a)
    old_ids = {i for u in plan["units"] for c in u["old_cites"] for i in c["ids"]} | {i for c in plan["unplaced_old_cites"] for i in c["ids"]}
    dest = out_dir / f"{humanized.stem}-还原.docx"
    problems = write_docx(original, list(units.values()), restored["texts"], dest, anchor_overrides=anchor_overrides)
    cit = work / "引用表.md"
    cit.write_text(citation_table(restored["rows"]), encoding="utf-8")
    chk = run_check(scripts, dest, record, cit, work / "核对提示.md", work / "引用追溯.md", plan["vault"])
    new_ids = {i for _, ids in restored["rows"] for i in ids}
    result = {"docx": str(dest), "problems": problems, "check": chk, "lost_ids": sorted(old_ids - new_ids, key=_idkey),
              "words": words(list(restored["texts"].values())), "texts": restored["texts"],
              "inventory": docx_inventory(dest)}
    report = quality_report(plan, decisions, result)
    (work / "质量报告.md").write_text(report, encoding="utf-8")
    (work / "修改说明.md").write_text(change_notes(plan, decisions), encoding="utf-8")
    print(report)
    return 0


def _idkey(s: str) -> tuple[str, int]:
    m = re.match(r"([A-Za-z]+)(\d+)", s)
    return (m.group(1), int(m.group(2))) if m else (s, 0)


def keep_ratio(plan: dict[str, Any], texts: dict[str, str]) -> float:
    hum = " ".join(plan["humanized_units"])
    new = " ".join(texts[u["id"]] for u in plan["units"])
    return difflib.SequenceMatcher(None, hum.split(), new.split(), autojunk=False).ratio()


def body_keep_ratio(plan: dict[str, Any], texts: dict[str, str]) -> float:
    body_units = [u for u in plan["units"] if not u.get("locked") and u["humanized"].strip()]
    if not body_units:
        return keep_ratio(plan, texts)
    hum = " ".join(u["humanized"] for u in body_units)
    new = " ".join(texts[u["id"]] for u in body_units)
    return difflib.SequenceMatcher(None, hum.split(), new.split(), autojunk=False).ratio()


def overwritten_units(plan: dict[str, Any], decisions: dict[str, Any], texts: dict[str, str]) -> tuple[list[str], list[str]]:
    hard_fails: list[str] = []
    warnings: list[str] = []
    for u in plan["units"]:
        if u.get("locked") or len(u["humanized"].split()) < 12:
            continue
        r = difflib.SequenceMatcher(None, u["humanized"].split(), texts[u["id"]].split(), autojunk=False).ratio()
        d = decisions.get(u["id"])
        if not (d and d.get("fixed")) and r < 0.85:
            hard_fails.append(f"{u['id']}（非知识修改却改写过多，与降AI重合度仅 {r:.0%}）")
        elif (d and d.get("fixed")) and r < 0.75:
            warnings.append(f"{u['id']}（知识修正改动偏大，与降AI重合度 {r:.0%}，请检查是否做了同义词回滚或整句重写，建议只改出错词/从句）")
    return hard_fails, warnings


def quality_report(plan: dict[str, Any], decisions: dict[str, Any], result: dict[str, Any]) -> str:
    rng = re.search(r"(\d{3,5})\s*[–~-]\s*(\d{3,5})\s*(?:英文)?(?:词|字|words?)", plan.get("constraints", ""), re.I)
    inv0 = plan.get("inventory") or docx_inventory(Path(plan["original"]))
    keywords = plan.get("keywords") or []
    count_kw = lambda texts, k: sum(t.lower().count(k.lower()) for t in texts)
    orig_links = [(u["id"], l) for u in plan["units"] for l in u["links"]]
    lines = [f"# 降AI还原质量报告：{plan['title']}", "",
             f"- 原文 {words([u['original'] for u in plan['units']])} 词；降AI版 {words(plan['humanized_units'])} 词"
             + (f"；要求 {rng.group(1)}–{rng.group(2)} 词" if rng else ""),
             f"- 原文链接 {len(orig_links)} 个：" + "；".join(f"{l['anchor']} → {l['target']}" for _, l in orig_links), ""]
    lines += ["| 检查项 | 结果 |", "| --- | --- |"]

    def row(name: str, val: str) -> None:
        lines.append(f"| {name} | {val} |")

    def mark(ok: bool, text: str) -> str:
        return ("✅ " if ok else "❌ ") + text

    heading_rows(plan, result["texts"], keywords, row, mark)
    row("结构（标题/列表/表格沿用原文）", mark(True, f"{len(plan['units'])} 个单元"))
    row("图片/文本框/表格/批注与原文一致", mark(all(result["inventory"].get(k, 0) == inv0.get(k, 0) for k in ("图片", "媒体文件", "文本框", "表格", "批注")),
                                             "，".join(f"{k} {result['inventory'].get(k, 0)}/{inv0.get(k, 0)}" for k in ("图片", "媒体文件", "文本框", "表格", "批注"))))
    row("链接锚文本与目标", mark(not result["problems"], f"{len(orig_links) - len(result['problems'])}/{len(orig_links)}"))
    row("链接不指向联系页", mark(not any("contact" in l["target"].lower() for _, l in orig_links), "是"))

    c = result["check"].get("citations") or {}
    n = len(c.get("rows", []))
    row("引用表通过", mark(n > 0 and not c.get("failed_rows"), f"{n - c.get('failed_rows', 0)}/{n}"))
    row("硬事实覆盖", mark(c.get("verified_facts") == c.get("total_facts"),
                         f"{c.get('verified_facts')}/{c.get('total_facts')}（{c.get('coverage_rate')}）"))
    row("资料包里没有的说法", mark(not result["check"].get("missing"), "、".join(m["text"] for m in result["check"].get("missing") or []) or "无"))
    row("口径避坑/竞品", mark(not (result["check"].get("risky") or result["check"].get("competitors")),
                               "、".join([m["text"] for m in result["check"].get("risky") or []] + list(result["check"].get("competitors") or [])) or "无"))
    row("原文知识点保留", mark(not result["lost_ids"], ("丢失 " + "、".join(result["lost_ids"])) if result["lost_ids"] else "全部保留"))
    row("词数", mark(not rng or int(rng.group(1)) <= result["words"] <= int(rng.group(2)), str(result["words"])))
    orig_texts = [u["original"] for u in plan["units"]]
    if keywords:
        pairs = [(k, count_kw(result["texts"].values(), k), count_kw(orig_texts, k)) for k in keywords]
        row("⚠ 关键词出现次数（还原/原文）", ("⚠ " if any(cnt < o for _, cnt, o in pairs) else "✅ ") + "；".join(f"{k} {cnt}/{o}" for k, cnt, o in pairs))
    convention = plan.get("spelling") or spelling_convention(" ".join(orig_texts))
    absolute = absolute_re(keyword_nouns(keywords))
    language = plan.get("language") or "en"
    result["style"] = {u["id"]: f for u in plan["units"] if not u.get("locked")
                       for f in [style_flags(result["texts"][u["id"]], u["original"], convention, absolute, language)
                                 + term_flags(result["texts"][u["id"]], u["original"], keywords)] if f}

    def count_label(prefix: str) -> str:
        cnt = sum(1 for fs in result["style"].values() for f in fs if prefix in f)
        return ("⚠ " if cnt else "✅ ") + f"{cnt} 处"

    row("⚠ 丢失的术语/型号/数字（提醒）", count_label("丢了术语"))
    row("⚠ 新增绝对范围词（提醒）", count_label("绝对范围词"))
    sources = {u["id"]: f for u in plan["units"] if not u.get("locked") and u["kind"] not in HEADING_KINDS
               for f in [source_flags(result["texts"][u["id"]])] if f}
    row("⚠ 正文仍提到资料包（提醒）", ("⚠ " if sources else "✅ ") + f"{len(sources)} 处")
    repeats = repeated_on_file([u["humanized"] for u in plan["units"]], [result["texts"][u["id"]] for u in plan["units"]])
    row("⚠ 重复的 on file 替换说法（提醒）", ("⚠ " + "；".join(repeats)) if repeats else "✅ 无")
    sent = {}
    for u in plan["units"]:
        if u.get("locked") or u["kind"] in HEADING_KINDS or not u["humanized"].strip():
            continue
        dropped, added = sentence_changes(u["humanized"], result["texts"][u["id"]])
        if dropped or added:
            sent[u["id"]] = (dropped, added)
    n_drop = sum(len(d) for d, _ in sent.values())
    n_add = sum(len(a) for _, a in sent.values())
    row("⚠ 整句删掉的降AI句（提醒）", ("⚠ " if n_drop else "✅ ") + f"{n_drop} 句")
    row("⚠ 新增独立短句/模板句（提醒）", ("⚠ " if n_add else "✅ ") + f"{n_add} 句")
    row("与降AI版文字重合度", f"{keep_ratio(plan, result['texts']):.0%}")
    hard_fails, warnings = overwritten_units(plan, decisions, result["texts"])
    bk = body_keep_ratio(plan, result["texts"])
    detail = f"{bk:.0%}" + (f"（{len(hard_fails)} 段过度重写）" if hard_fails else "")
    row("降AI保真度（正文，不含锁定标题）", mark(bk >= 0.85 and not hard_fails, detail))

    lines += ["", "说明：重合度越高越接近降AI版（AI 率通常越低）。",
              "⚠ 各项只提醒不挡交付：丢失的术语指原文该段有、还原稿没有的型号/规格/缩写/专有名词/关键词（降AI常把专业术语换成近义词），"
              "确认是有意删去还是需要补回；绝对范围词指原文该段没有、还原稿里出现的 all models / always / guaranteed 等，"
              "有资料支撑（如某系列全部型号同一分辨率）可保留，否则改回原文的限定说法；关键词次数少于原文时检查 SEO 是否受影响。",
              "整句删掉的降AI句：若是提到资料包的句子，应只把资料包短语换成第一人称 on file 说法后保留，而不是删掉（删掉笨拙句会让文字变顺、AI 率回升）；"
              "同一 on file 说法出现多次会形成新的重复模式（P-007 实测 29.9% vs 14.5%），每处换不同说法，具名文件（guidance/FAQ section/checklist）不要替换；"
              "新增独立短句：限定条件应借降AI句已有的词并入原句，不要另起 Do not assume ... 之类模板句。",
              "check_article.py 只核对原话在不在、数字和编号对不对；句意是否走样以 decisions.json 的逐条核对为准。", ""]
    long_body = [u for u in plan["units"] if not u.get("locked") and len(u["humanized"].split()) >= 12]
    fixed_long = sum(1 for u in long_body if (decisions.get(u["id"]) or {}).get("fixed"))
    lines += ["## 交付与检查明细", "", f"- 文件：`{result['docx']}`", "- 引用表：`引用表.md`；核对提示：`核对提示.md`；引用追溯：`引用追溯.md`"]
    lines += [f"- ❌ {p}" for p in result["problems"]]
    lines += [f"- ❌ 过度重写：{item}" for item in hard_fails]
    if len(long_body) >= 4 and fixed_long / len(long_body) > 0.50:
        lines.append(f"- ⚠ 标记 fixed=true 的正文段偏多（{fixed_long}/{len(long_body)} 段），请复查是否把无实质事实偏差的同义改写也改回了原文措辞。")
    lines += [f"- ⚠ 改动偏大：{item}" for item in warnings]
    unc = c.get("uncovered") or []
    if unc:
        lines.append("- 未标引用的硬事实：" + "、".join(x["text"] for x in unc))
    lines += [f"- ⚠ {uid}：{'；'.join(fs)}" for uid, fs in result["style"].items()]
    lines += [f"- ⚠ {uid}：{'；'.join(fs)}" for uid, fs in sources.items()]
    for uid, (dropped, added) in sent.items():
        lines += [f"- ⚠ {uid} 整句删掉降AI句：「{x}」" for x in dropped]
        lines += [f"- ⚠ {uid} 新增独立短句：「{x}」" for x in added]
    lines.append("")
    return "\n".join(lines)


def heading_rows(plan: dict[str, Any], texts: dict[str, str], keywords: list[str], row, mark) -> None:
    """Headings keep the humanized wording by default; only lost outline keywords go back in."""
    heads = [u for u in plan["units"] if u["kind"] in HEADING_KINDS]
    locked = [u for u in heads if u.get("locked")]
    if locked:
        expect = lambda u: plan["title"] if u["kind"] == "h1" and plan.get("title") else u["original"]
        row("锁定标题沿用原文（--lock-headings）", mark(all(texts[u["id"]] == expect(u) for u in locked), f"{len(locked)} 个"))
    free = [u for u in heads if not u.get("locked")]
    kept = [u for u in free if texts[u["id"]].strip() == u["humanized"].strip()]
    rolled = [u["id"] for u in free if u["humanized"].strip() and norm(texts[u["id"]]) == norm(u["original"])
              and norm(u["original"]) != norm(u["humanized"])]
    row("标题保留降AI文字", mark(not rolled, f"{len(kept)}/{len(free)} 个原样保留"
                                + (f"；整句回滚成原文：{'、'.join(rolled)}（只补关键词，不要回滚）" if rolled else "")))
    lost = [f"{u['id']} 丢了「{'、'.join(k)}」" for u in free for k in [heading_lost_keywords(texts[u["id"]], u["original"], keywords)] if k]
    if keywords:
        row("标题保留大纲关键词", mark(not lost, "；".join(lost) or "全部保留"))


def format_only_quality_report(plan: dict[str, Any], decisions: dict[str, Any], result: dict[str, Any]) -> str:
    inv0 = plan.get("inventory") or docx_inventory(Path(plan["original"]))
    orig_links = [(u["id"], l) for u in plan["units"] for l in u["links"]]
    overrides = [(uid, orig_a, new_a) for uid, d in decisions.items() for orig_a, new_a in (d.get("anchor_overrides") or {}).items()]
    orig_texts = [u["original"] for u in plan["units"]]
    keywords = plan.get("keywords") or []
    convention = plan.get("spelling") or spelling_convention(" ".join(orig_texts))
    absolute = absolute_re(keyword_nouns(keywords))
    language = plan.get("language") or "en"
    style = {u["id"]: f for u in plan["units"] if not u.get("locked")
             for f in [style_flags(result["texts"][u["id"]], u["original"], convention, absolute, language)
                       + term_flags(result["texts"][u["id"]], u["original"], keywords)] if f}

    def mark(ok: bool, text: str) -> str:
        return ("✅ " if ok else "❌ ") + text

    head_lines: list[str] = []
    heading_rows(plan, result["texts"], [], lambda name, val: head_lines.append(f"| {name} | {val} |"), mark)
    inv_keys = ("图片", "媒体文件", "文本框", "表格", "批注")
    inv_ok = all(result["inventory"].get(k, 0) == inv0.get(k, 0) for k in inv_keys)
    inv_summary = "，".join(f"{k} {result['inventory'].get(k, 0)}/{inv0.get(k, 0)}" for k in inv_keys)
    link_summary = f"{len(orig_links) - len(result['problems'])}/{len(orig_links)}"
    no_contact = not any("contact" in l["target"].lower() for _, l in orig_links)
    links_header = "；".join(f"{l['anchor']} → {l['target']}" for _, l in orig_links) if orig_links else "无"

    def count_cell(prefix: str) -> str:
        n = sum(1 for fs in style.values() for f in fs if prefix in f)
        return ("⚠ " if n else "✅ ") + f"{n} 处"

    unit_count = f"{len(plan['units'])} 个单元"
    no_contact_text = "是" if no_contact else "否"
    overlap_text = f"{keep_ratio(plan, result['texts']):.0%}"
    lines = [
        f"# 降AI纯格式还原质量报告：{plan['title'] or Path(plan['original']).stem}", "",
        "> ⚠ 本次为纯格式还原模式（--format-only），未做知识库资料包复核与引用表核对，未更新写作记录与文章台账。", "",
        f"- 原文 {words(orig_texts)} 词；降AI版 {words(plan['humanized_units'])} 词",
        f"- 原文链接 {len(orig_links)} 个：{links_header}", "",
        "| 检查项 | 纯格式还原 |",
        "| --- | --- |",
        *head_lines,
        f"| 结构（标题/列表/表格沿用原文） | {mark(True, unit_count)} |",
        f"| 图片/文本框/表格/批注与原文一致 | {mark(inv_ok, inv_summary)} |",
        f"| 链接锚文本与目标 | {mark(not result['problems'], link_summary)} |",
        f"| 链接不指向联系页 | {mark(no_contact, no_contact_text)} |",
        f"| 词数 | ✅ {result['words']} |",
        f"| ⚠ 丢失的术语/型号/数字（提醒） | {count_cell('丢了术语')} |",
        f"| ⚠ 新增绝对范围词（提醒） | {count_cell('绝对范围词')} |",
        f"| 与降AI版文字重合度 | {overlap_text} |",
        "",
        f"- 文件：`{result['docx']}`",
    ]
    for uid, orig_a, new_a in overrides:
        lines.append(f"- ⚠ {uid} 链接锚文本替换：「{orig_a}」→「{new_a}」（已保留原链接目标与样式）")
    lines += [f"- ❌ {p}" for p in result["problems"]]
    lines += [f"- ⚠ {uid}：{'；'.join(fs)}" for uid, fs in style.items()]
    lines.append("")
    return "\n".join(lines)


def change_notes(plan: dict[str, Any], decisions: dict[str, Any]) -> str:
    lines = [f"# 修改说明：{plan['title']}", "", "只列出相对降AI版有改动的单元。", ""]
    texts = restored_texts(plan, decisions)["texts"]
    for u in plan["units"]:
        d = decisions.get(u["id"])
        new = texts[u["id"]]
        if new.strip() == u["humanized"].strip():
            continue
        tag = "（知识修正）" if d and d.get("fixed") else ""
        lines += [f"## {u['id']}{tag}", "", f"- 降AI：{u['humanized'] or '（无）'}", f"- 还原：{new}"]
        if d and d.get("note"):
            lines.append(f"- 理由：{d['note']}")
        lines.append("")
    return "\n".join(lines)


# ---------------------------------------------------------------- finalize

def cmd_finalize(a: argparse.Namespace) -> int:
    work = clean_raw_path(a.work)
    plan = json.loads((work / "plan.json").read_text(encoding="utf-8"))
    if plan.get("format_only"):
        raise SystemExit("纯格式还原模式（--format-only）没有关联 10_写作记录，不能执行 finalize。")
    record = Path(plan["record"])
    humanized = Path(plan["humanized"])
    docx = clean_raw_path(a.docx) if a.docx else (clean_raw_path(a.out_dir) if a.out_dir else humanized.parent) / f"{humanized.stem}-还原.docx"
    src_cit = work / "引用表.md"
    if not docx.is_file() or not src_cit.is_file():
        raise SystemExit(f"没找到 {docx} 或 {src_cit}，先运行 build。")
    arch = record / "_原文版"
    if not (arch / "引用表.md").is_file():
        arch.mkdir(exist_ok=True)
        for f in RECORD_FILES:
            if (record / f).is_file():
                shutil.copy2(record / f, arch / f)
        archived = str(arch)
    else:
        stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
        hist = record / "_历史" / stamp
        n = 1
        while hist.exists():
            hist = record / "_历史" / f"{stamp}-{n}"
            n += 1
        hist.mkdir(parents=True)
        for f in RECORD_FILES:
            if (record / f).is_file():
                shutil.copy2(record / f, hist / f)
        archived = str(hist)
    shutil.copy2(src_cit, record / "引用表.md")
    chk = run_check(compile_scripts(a), docx, record, record / "引用表.md", record / "核对提示.md", record / "引用追溯.md",
                    plan["vault"], task=record / "大纲.md")
    c = chk.get("citations") or {}
    outline = record / "大纲.md"
    note = (f"- 降AI还原（{datetime.now():%Y-%m-%d}）：交付稿 `{docx}`，基于降AI稿 `{humanized.name}`；"
            f"引用表 {len(c.get('rows', [])) - c.get('failed_rows', 0)}/{len(c.get('rows', []))} 条通过，"
            f"硬事实 {c.get('verified_facts')}/{c.get('total_facts')}（{c.get('coverage_rate')}）；"
            f"原文版引用记录在 `_原文版`" + ("" if Path(archived) == arch else f"，上一版还原记录归档在 `{Path(archived).relative_to(record)}`")
            + f"；过程文件在 `{work.relative_to(record) if work.is_relative_to(record) else work}`。")
    lines = outline.read_text(encoding="utf-8").rstrip("\n").splitlines()
    same = [i for i, l in enumerate(lines) if l.startswith("- 降AI还原（") and f"`{docx}`" in l]
    if same:
        lines[same[-1]] = note
        lines = [l for i, l in enumerate(lines) if i not in same[:-1]]
    else:
        lines.append(note)
    outline.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(json.dumps({"record": str(record), "docx": str(docx), "archived": archived,
                      "citations_ok": len(c.get("rows", [])) - c.get("failed_rows", 0), "citations": len(c.get("rows", [])),
                      "coverage": c.get("coverage_rate"), "missing": [m["text"] for m in chk.get("missing") or []]},
                     ensure_ascii=False, indent=2))
    return 0


def main() -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except Exception:
            pass
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = p.add_subparsers(dest="cmd", required=True)
    pp = sub.add_parser("prepare")
    pp.add_argument("--original", required=True, help="写作 Skill 交付的原文 DOCX（或所在文件夹）")
    pp.add_argument("--humanized", required=True, help="降AI后的 DOCX/TXT/MD（或所在文件夹 / search-ms: 地址）")
    pp.add_argument("--record", help="本篇的 04_文章任务/10_写作记录/<task_key> 目录")
    pp.add_argument("--vault", help="知识库目录；不给 --record 时按 H1 标题查找写作记录")
    pp.add_argument("--work", help="过程目录，默认 <写作记录>/降AI还原/<降AI文件名>")
    pp.add_argument("--format-only", action="store_true", help="纯格式还原模式：只套原文骨架与链接，不做知识库复核与写回")
    pp.add_argument("--lock-headings", choices=["none", "h1", "outline"], default="none",
                    help="标题锁定：none（默认，保留降AI标题，只补丢失的大纲关键词）；h1（H1 用大纲 title_or_topic）；"
                         "outline（H1 + 大纲 H2/H3 沿用原文，旧行为，会推高 AI 率）")
    pp.add_argument("--force", action="store_true")
    for name in ("build", "finalize"):
        sp = sub.add_parser(name)
        sp.add_argument("--work", required=True)
        sp.add_argument("--out-dir", help="还原版 DOCX 输出目录，默认与降AI版同目录")
        sp.add_argument("--compile-scripts", help="compile-enterprise-knowledge/scripts 目录")
        if name == "finalize":
            sp.add_argument("--version", default="minimal", help="兼容保留参数，可不填")
            sp.add_argument("--docx", help="最终交付的 DOCX（人工在 Word 里又改过时指定）")
    a = p.parse_args()
    return {"prepare": cmd_prepare, "build": cmd_build, "finalize": cmd_finalize}[a.cmd](a)


if __name__ == "__main__":
    sys.exit(main())
