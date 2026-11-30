#!/usr/bin/env python3
"""Restore a humanized (Phrasly etc.) article onto its original DOCX skeleton and re-check it against the
knowledge pack the writer used.

  prepare   align original and humanized units, write the worksheet and decisions.json
  build     write two DOCX versions (最小改动 / 整句回原文), their 引用表, check them, write 质量报告.md
  finalize  make the chosen version the article's official 10_写作记录 (原文版 archived) and update the ledger
"""

from __future__ import annotations

import argparse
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
from xml.sax.saxutils import escape

VERSIONS = {"minimal": "最小改动", "revert": "整句回原文"}
RECORD_FILES = ["引用表.md", "引用追溯.md", "核对提示.md"]
PENDING = "待处理"
DONE = "已核对"

# ---------------------------------------------------------------- DOCX reading

BLOCK_RE = re.compile(r"(?s)<w:tbl>.*?</w:tbl>|<w:p(?=[ >/])[^>]*/>|<w:p(?=[ >])[^>]*>.*?</w:p>")
PARA_RE = re.compile(r"(?s)<w:p(?=[ >/])[^>]*/>|<w:p(?=[ >])[^>]*>.*?</w:p>")
PIECE_RE = re.compile(r"(?s)<w:hyperlink\b[^>]*>.*?</w:hyperlink>|<w:r(?=[ >])[^>]*>.*?</w:r>|<w:r/>")
TEXT_RE = re.compile(r"(?s)<w:t(?:\s[^>]*)?>(.*?)</w:t>|<w:t(?:\s[^>]*)?/>|<w:(tab|br|cr)\b[^>]*/>")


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


def kind_of(style: str, p: str) -> str:
    s = style.lower().replace(" ", "")
    m = re.match(r"(?:heading|标题)(\d)", s)
    if m:
        return f"h{m.group(1)}"
    if s == "title":
        return "h1"
    if "list" in s or "<w:numPr>" in p:
        return "list"
    return "para"


def parse_paragraph(p: str, rels: dict[str, str]) -> dict[str, Any]:
    text, links, rprs, link_rpr = [], [], [], {}
    for m in PIECE_RE.finditer(p):
        piece = m.group(0)
        if piece.startswith("<w:hyperlink"):
            rid = re.search(r'r:id="([^"]+)"', piece)
            anchor = run_text(piece)
            if rid and anchor.strip():
                rp = re.search(r"(?s)<w:rPr>.*?</w:rPr>", piece)
                links.append({"rid": rid.group(1), "anchor": anchor, "target": rels.get(rid.group(1), "")})
                link_rpr[rid.group(1)] = rp.group(0) if rp else ""
            text.append(anchor)
            continue
        t = run_text(piece)
        if t:
            rp = re.search(r"(?s)<w:rPr>.*?</w:rPr>", piece)
            rprs.append(rp.group(0) if rp else "")
            text.append(t)
    return {"text": "".join(text), "links": links, "rpr": rprs[0] if rprs else "",
            "link_rpr": link_rpr, "mixed_format": len(set(rprs)) > 1}


def read_docx(path: Path) -> tuple[str, dict[str, str]]:
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf-8")
        rels_xml = z.read("word/_rels/document.xml.rels").decode("utf-8") if "word/_rels/document.xml.rels" in z.namelist() else ""
    rels = {}
    for tag in re.findall(r"<Relationship\b[^>]*>", rels_xml):
        rid, target = re.search(r'Id="([^"]+)"', tag), re.search(r'Target="([^"]+)"', tag)
        if rid and target:
            rels[rid.group(1)] = unescape(target.group(1))
    return xml, rels


def original_units(path: Path) -> list[dict[str, Any]]:
    """Text-bearing units of the original, in reading order, with their XML spans for rewriting."""
    xml, rels = read_docx(path)
    units: list[dict[str, Any]] = []
    heading = ""
    tcount = 0
    for b in BLOCK_RE.finditer(xml):
        block = b.group(0)
        if block.startswith("<w:tbl>"):
            tcount += 1
            for r, row in enumerate(re.findall(r"(?s)<w:tr\b.*?</w:tr>", block), 1):
                for c, cell in enumerate(re.findall(r"(?s)<w:tc>.*?</w:tc>", row), 1):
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
        kind = kind_of(style, block)
        if kind.startswith("h"):
            heading = info["text"].strip()
        units.append({**info, "kind": kind, "style": style, "where": "", "section": heading, "xml": block})
    for i, u in enumerate(units, 1):
        u["id"] = f"U{i:02d}"
    return units


def humanized_units(path: Path) -> list[str]:
    xml, _ = read_docx(path)
    out = []
    for p in PARA_RE.finditer(xml):
        t = re.sub(r"\s+", " ", run_text(p.group(0))).strip()
        if t:
            out.append(t)
    return out


# ---------------------------------------------------------------- alignment

STOP = set("""a an the and or of to in on for with by at as is are be been being it its this that these those
from into than then so such can may must should would will not no yes all any each more most other some""".split())


def _feats(s: str) -> tuple[set[str], set[str]]:
    words = re.findall(r"[a-z0-9]+", s.lower())
    content = {w[:5] for w in words if w not in STOP and len(w) > 2}
    hard = {w.lower() for w in re.findall(r"\b\w*\d\w*\b|\b[A-Z][A-Za-z]*[A-Z]\w*\b|\b(?:Windows|Mac|Android|AirPlay|TranScreen)\b", s)}
    return content, hard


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


# ---------------------------------------------------------------- style reminders (absolute wording, UK/US spelling)

ABSOLUTE_RE = re.compile(
    r"\b(?:all|every)\s+(?:(?:T\s+Series|[A-Z][\w-]*)\s+)?(?:models?|products?|panels?|displays?|devices?|screens?|units?|versions?|series)\b"
    r"|\b(?:always|never|guarantee[sd]?|guaranteed|without exception|fully compatible|completely|100\s?%)\b"
    r"|\bany\s+(?:device|mac|pc|laptop|phone|platform|network|room|meeting software)s?\b", re.I)

# (UK pattern, US pattern); stems cover the -ise/-ize family, the rest are whole words.
_ISE = r"(?:authori|organi|optimi|recogni|customi|prioriti|minimi|maximi|standardi|utili|synchroni|visuali|finali|initiali|categori|summari|apologi|capitali|personali|centrali|digiti|moderni|stabili|speciali)"
SPELLING_PAIRS = [
    (rf"\b{_ISE}s(?:e|ed|es|ing|ation|ations|er|ers)\b", rf"\b{_ISE}z(?:e|ed|es|ing|ation|ations|er|ers)\b"),
    (r"\b(?:colour|behaviour|favour|honour|labour|neighbour|flavour|harbour|rumour|humour)(?:s|ed|ing|ite|ites|able)?\b",
     r"\b(?:color|behavior|favor|honor|labor|neighbor|flavor|harbor|rumor|humor)(?:s|ed|ing|ite|ites|able)?\b"),
    (r"\b(?:centre|fibre|litre|theatre|calibre)s?\b", r"\b(?:center|fiber|liter|theater|caliber)s?\b"),
    (r"\b(?:analys(?:e|ed|es|ing)|catalogue[sd]?|programmes?|defence|licence[sd]?|grey|aluminium|tyres?|enquir(?:y|ies))\b",
     r"\b(?:analyz(?:e|ed|es|ing)|catalog(?:s|ed)?|programs?|defense|license[sd]?|gray|aluminum|tires?|inquir(?:y|ies))\b"),
    (r"\b(?:travell|modell|cancell|labell|signall|channell)(?:ed|ing|er|ers)\b", r"\b(?:travel|model|cancel|label|signal|channel)(?:ed|ing|er|ers)\b"),
]


def spelling_convention(text: str) -> str:
    uk = sum(len(re.findall(u, text, re.I)) for u, _ in SPELLING_PAIRS)
    us = sum(len(re.findall(s, text, re.I)) for _, s in SPELLING_PAIRS)
    return "UK" if uk > us else "US"


def style_flags(text: str, reference: str, convention: str) -> list[str]:
    """Absolute wording not present in the reference text, and spellings off the article's convention."""
    ref = reference.lower()
    flags = [f"绝对范围词「{m.group(0)}」" for m in ABSOLUTE_RE.finditer(text) if re.sub(r"\s+", " ", m.group(0).lower()) not in ref]
    wrong = [m.group(0) for uk, us in SPELLING_PAIRS for m in re.finditer(uk if convention == "US" else us, text, re.I)]
    if wrong:
        flags.append(f"{'英式' if convention == 'US' else '美式'}拼写「{'、'.join(dict.fromkeys(wrong))}」（原文为{'美式' if convention == 'US' else '英式'}）")
    return list(dict.fromkeys(flags))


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


# ---------------------------------------------------------------- prepare

def cmd_prepare(a: argparse.Namespace) -> int:
    original, humanized = Path(a.original).resolve(), Path(a.humanized).resolve()
    units = original_units(original)
    h1 = next((u["text"].strip() for u in units if u["kind"] == "h1"), "")
    record = Path(a.record).resolve() if a.record else find_record(Path(a.vault).resolve(), h1, original) if a.vault else None
    if not record or not (record / "大纲.md").is_file():
        raise SystemExit("找不到写作记录目录（需要含 大纲.md），请用 --record 或 --vault 指定。")
    outline_text = (record / "大纲.md").read_text(encoding="utf-8")
    fields = parse_front(outline_text)
    title = fields.get("title_or_topic") or h1
    locked = outline_headings(outline_text)
    hum = humanized_units(humanized)
    pairs = align([u["text"] for u in units], hum)
    old_rows = parse_citations(original_records(record) / "引用表.md")
    facts = load_facts(record)
    unplaced = []
    by_unit: dict[str, list[tuple[str, list[str]]]] = {}
    for q, ids in old_rows:
        u = next((u for u in units if norm(q) in norm(u["text"])), None)
        if u:
            by_unit.setdefault(u["id"], []).append((q, ids))
        else:
            unplaced.append((q, ids))

    work = Path(a.work).resolve() if a.work else record / "降AI还原" / humanized.stem
    if (work / "decisions.json").is_file() and not a.force:
        raise SystemExit(f"{work} 已有 decisions.json；要重新开始请加 --force（会覆盖已填写的决定）。")
    work.mkdir(parents=True, exist_ok=True)

    convention = spelling_convention(" ".join(u["text"] for u in units))
    plan_units, decisions, sheet = [], {}, []
    sheet += [f"# 降AI还原工作单：{title}", "",
              f"- 原文：`{original}`", f"- 降AI版：`{humanized}`", f"- 写作记录：`{record}`",
              f"- 锁定标题（H1 一律用它）：**{title}**", "",
              "每个单元给出：原文、对齐到的降AI文字、原文引用的知识点（K/R 原文）。按 SKILL.md 第 3 步在 `decisions.json` 里逐条处理。", ""]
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
            flags.append("原文本段有多种字体格式，还原后统一成首段格式")
        is_locked = u["kind"] == "h1" or (u["kind"] in {"h2", "h3"} and norm(u["text"]) in locked)
        if is_locked and u["kind"] != "h1":
            flags.append("大纲锁定标题，沿用原文")
        style = [] if is_locked else style_flags(htext, u["text"], convention)
        flags += style
        plan_units.append({"id": u["id"], "kind": u["kind"], "where": u["where"], "section": u["section"],
                           "original": u["text"], "humanized": htext, "humanized_index": idx, "locked": is_locked,
                           "links": u["links"], "old_cites": [{"quote": q, "ids": ids} for q, ids in cites]})
        if not is_locked and (cites or not idx or u["links"] or style):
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

    meta = {"original": str(original), "humanized": str(humanized), "record": str(record), "title": title,
            "vault": fields.get("vault", ""), "constraints": fields.get("constraints", ""), "spelling": convention,
            "created": datetime.now().isoformat(timespec="seconds"), "units": plan_units,
            "humanized_units": hum, "unplaced_old_cites": [{"quote": q, "ids": ids} for q, ids in unplaced]}
    (work / "plan.json").write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
    (work / "decisions.json").write_text(json.dumps(decisions, ensure_ascii=False, indent=2), encoding="utf-8")
    (work / "工作单.md").write_text("\n".join(sheet), encoding="utf-8")
    print(json.dumps({"work": str(work), "record": str(record), "title": title, "units": len(units),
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
        out.append(f'<w:hyperlink r:id="{l["rid"]}">{run(text[s:e], link_rpr.get(l["rid"], rpr))}</w:hyperlink>')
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


def version_texts(plan: dict[str, Any], decisions: dict[str, Any]) -> dict[str, dict[str, Any]]:
    out = {}
    for v in VERSIONS:
        texts, rows = {}, []
        for u in plan["units"]:
            d = decisions.get(u["id"])
            if u["kind"] == "h1":
                texts[u["id"]] = plan["title"]
            elif u.get("locked"):
                texts[u["id"]] = u["original"]
            elif v == "revert" and d and d.get("fixed"):
                texts[u["id"]] = u["original"]
                rows += [(c["quote"], c["ids"]) for c in u["old_cites"]]
                continue
            elif d:
                texts[u["id"]] = d.get("minimal") or u["humanized"] or u["original"]
            else:
                texts[u["id"]] = u["humanized"] or u["original"]
            if d:
                rows += [(c[0], [x.strip() for x in re.split(r"[,，、\s]+", c[1]) if x.strip()]) if isinstance(c, list)
                         else (c["quote"], c["ids"]) for c in d.get("cites") or []]
        out[v] = {"texts": texts, "rows": rows}
    return out


def write_docx(original: Path, units: list[dict[str, Any]], texts: dict[str, str], dest: Path) -> list[str]:
    with zipfile.ZipFile(original) as z:
        xml = z.read("word/document.xml").decode("utf-8")
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    problems, cursor, parts = [], 0, []
    for u in units:
        k = xml.find(u["xml"], cursor)
        if k < 0:
            raise SystemExit(f"{u['id']} 在原文 XML 里定位失败，原文文件是否在 prepare 后被改过？")
        runs, missing = build_runs(texts[u["id"]], u["rpr"], u["links"], u["link_rpr"])
        problems += [f"{u['id']} 找不到链接锚文本「{m}」" for m in missing]
        parts += [xml[cursor:k], rewrite_paragraph(u["xml"], runs)]
        cursor = k + len(u["xml"])
    parts.append(xml[cursor:])
    tmp = dest.with_suffix(".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as out:
        for info, data in items:
            out.writestr(info, "".join(parts).encode("utf-8") if info.filename == "word/document.xml" else data)
    os.replace(tmp, dest)
    return problems


def compile_scripts(a: argparse.Namespace) -> Path:
    cands = [a.compile_scripts] if getattr(a, "compile_scripts", None) else []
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
    work = Path(a.work).resolve()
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
        for l in plan_units.get(k, {}).get("links", []):
            if l["anchor"].lower() not in minimal.lower():
                errors.append(f"{k} 的 minimal 里缺少链接锚文本「{l['anchor']}」（原样写进句子里，脚本会自动挂链接）")
    if errors:
        raise SystemExit("decisions.json 需要先修正：\n- " + "\n- ".join(errors))
    original, humanized, record = Path(plan["original"]), Path(plan["humanized"]), Path(plan["record"])
    units = {u["id"]: u for u in original_units(original)}
    if [u["id"] for u in plan["units"]] != list(units):
        raise SystemExit("原文 DOCX 的结构和 prepare 时不一致，请重新 prepare。")
    scripts = compile_scripts(a)
    out_dir = Path(a.out_dir).resolve() if a.out_dir else humanized.parent
    versions = version_texts(plan, decisions)
    old_ids = {i for u in plan["units"] for c in u["old_cites"] for i in c["ids"]} | {i for c in plan["unplaced_old_cites"] for i in c["ids"]}
    results = {}
    for v, label in VERSIONS.items():
        dest = out_dir / f"{humanized.stem}-还原-{label}.docx"
        problems = write_docx(original, list(units.values()), versions[v]["texts"], dest)
        cit = work / f"引用表-{label}.md"
        cit.write_text(citation_table(versions[v]["rows"]), encoding="utf-8")
        chk = run_check(scripts, dest, record, cit, work / f"核对提示-{label}.md", work / f"引用追溯-{label}.md", plan["vault"])
        new_ids = {i for _, ids in versions[v]["rows"] for i in ids}
        results[v] = {"docx": str(dest), "problems": problems, "check": chk, "lost_ids": sorted(old_ids - new_ids, key=_idkey),
                      "words": words(list(versions[v]["texts"].values())), "texts": versions[v]["texts"]}
    report = quality_report(plan, decisions, results)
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


def quality_report(plan: dict[str, Any], decisions: dict[str, Any], results: dict[str, Any]) -> str:
    rng = re.search(r"(\d{3,5})\s*[–~-]\s*(\d{3,5})\s*(?:英文)?词", plan.get("constraints", ""))
    orig_links = [(u["id"], l) for u in plan["units"] for l in u["links"]]
    lines = [f"# 降AI还原质量报告：{plan['title']}", "",
             f"- 原文 {words([u['original'] for u in plan['units']])} 词；降AI版 {words(plan['humanized_units'])} 词"
             + (f"；要求 {rng.group(1)}–{rng.group(2)} 词" if rng else ""),
             f"- 原文链接 {len(orig_links)} 个：" + "；".join(f"{l['anchor']} → {l['target']}" for _, l in orig_links), ""]
    lines += ["| 检查项 | " + " | ".join(VERSIONS.values()) + " |", "| --- |" + " --- |" * len(VERSIONS)]

    def row(name: str, fn) -> None:
        lines.append(f"| {name} | " + " | ".join(fn(results[v]) for v in VERSIONS) + " |")

    def mark(ok: bool, text: str) -> str:
        return ("✅ " if ok else "❌ ") + text
    row("H1 = 锁定标题", lambda r: mark(r["texts"][plan["units"][0]["id"]] == plan["title"] if plan["units"] and plan["units"][0]["kind"] == "h1" else False, plan["title"]))
    locked = [u for u in plan["units"] if u.get("locked") and u["kind"] != "h1"]
    row("大纲 H2/H3 沿用原文", lambda r: mark(all(r["texts"][u["id"]] == u["original"] for u in locked), f"{len(locked)} 个"))
    row("结构（标题/列表/表格沿用原文）", lambda r: mark(True, f"{len(plan['units'])} 个单元"))
    row("链接锚文本与目标", lambda r: mark(not r["problems"], f"{len(orig_links) - len(r['problems'])}/{len(orig_links)}"))
    row("链接不指向联系页", lambda r: mark(not any("contact" in l["target"].lower() for _, l in orig_links), "是"))

    def cit(r):
        c = r["check"].get("citations") or {}
        n = len(c.get("rows", []))
        return mark(n > 0 and not c.get("failed_rows"), f"{n - c.get('failed_rows', 0)}/{n}")
    row("引用表通过", cit)
    row("硬事实覆盖", lambda r: (lambda c: mark(c.get("verified_facts") == c.get("total_facts"),
                                         f"{c.get('verified_facts')}/{c.get('total_facts')}（{c.get('coverage_rate')}）"))(r["check"].get("citations") or {}))
    row("资料包里没有的说法", lambda r: mark(not r["check"].get("missing"), "、".join(m["text"] for m in r["check"].get("missing") or []) or "无"))
    row("口径避坑/竞品", lambda r: mark(not (r["check"].get("risky") or r["check"].get("competitors")),
                                    "、".join([m["text"] for m in r["check"].get("risky") or []] + list(r["check"].get("competitors") or [])) or "无"))
    row("原文知识点保留", lambda r: mark(not r["lost_ids"], ("丢失 " + "、".join(r["lost_ids"])) if r["lost_ids"] else "全部保留"))
    row("词数", lambda r: mark(not rng or int(rng.group(1)) <= r["words"] <= int(rng.group(2)), str(r["words"])))
    convention = plan.get("spelling") or spelling_convention(" ".join(u["original"] for u in plan["units"]))
    for r in results.values():
        r["style"] = {u["id"]: f for u in plan["units"] if not u.get("locked")
                      for f in [style_flags(r["texts"][u["id"]], u["original"], convention)] if f}
    row("⚠ 新增绝对范围词（提醒）", lambda r: (lambda n: ("⚠ " if n else "✅ ") + f"{n} 处")(
        sum(1 for fs in r["style"].values() for f in fs if f.startswith("绝对"))))
    row(f"⚠ 拼写混用（原文{'美式' if convention == 'US' else '英式'}，提醒）", lambda r: (lambda n: ("⚠ " if n else "✅ ") + f"{n} 处")(
        sum(1 for fs in r["style"].values() for f in fs if "拼写" in f)))
    row("与降AI版文字重合度", lambda r: f"{keep_ratio(plan, r['texts']):.0%}")
    lines += ["", "说明：重合度越高越接近降AI版（AI 率通常越低）；“整句回原文”版本把标记为 fixed 的单元整段换回原文。",
              "⚠ 两项只提醒不挡交付：绝对范围词指原文该段没有、还原稿里出现的 all models / always / guaranteed 等，"
              "有资料支撑（如某系列全部型号同一分辨率）可保留，否则改回原文的限定说法；拼写按原文惯例统一。",
              "check_article.py 只核对原话在不在、数字和编号对不对；句意是否走样以 decisions.json 的逐条核对为准。", ""]
    for v, label in VERSIONS.items():
        r = results[v]
        lines += [f"## {label}", "", f"- 文件：`{r['docx']}`", f"- 引用表：`引用表-{label}.md`；核对提示：`核对提示-{label}.md`；引用追溯：`引用追溯-{label}.md`"]
        lines += [f"- ❌ {p}" for p in r["problems"]]
        unc = (r["check"].get("citations") or {}).get("uncovered") or []
        if unc:
            lines.append("- 未标引用的硬事实：" + "、".join(x["text"] for x in unc))
        lines += [f"- ⚠ {uid}：{'；'.join(fs)}" for uid, fs in r["style"].items()]
        lines.append("")
    return "\n".join(lines)


def change_notes(plan: dict[str, Any], decisions: dict[str, Any]) -> str:
    lines = [f"# 修改说明：{plan['title']}", "", "只列出相对降AI版有改动的单元。", ""]
    for u in plan["units"]:
        d = decisions.get(u["id"])
        new = (plan["title"] if u["kind"] == "h1" else u["original"] if u.get("locked")
               else (d.get("minimal") if d else None) or u["humanized"] or u["original"])
        if new.strip() == u["humanized"].strip():
            continue
        tag = "（知识修正，整句回原文版用原文）" if d and d.get("fixed") else ""
        lines += [f"## {u['id']}{tag}", "", f"- 降AI：{u['humanized'] or '（无）'}", f"- 还原：{new}"]
        if d and d.get("note"):
            lines.append(f"- 理由：{d['note']}")
        lines.append("")
    return "\n".join(lines)


# ---------------------------------------------------------------- finalize

def cmd_finalize(a: argparse.Namespace) -> int:
    work = Path(a.work).resolve()
    plan = json.loads((work / "plan.json").read_text(encoding="utf-8"))
    record, label = Path(plan["record"]), VERSIONS[a.version]
    humanized = Path(plan["humanized"])
    docx = Path(a.docx).resolve() if a.docx else (Path(a.out_dir).resolve() if a.out_dir else humanized.parent) / f"{humanized.stem}-还原-{label}.docx"
    src_cit = work / f"引用表-{label}.md"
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
        hist = record / "_历史" / datetime.now().strftime("%Y%m%d-%H%M%S")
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
    note = (f"- 降AI还原（{datetime.now():%Y-%m-%d}）：交付稿 `{docx}`（{label}版），基于降AI稿 `{humanized.name}`；"
            f"引用表 {len(c.get('rows', [])) - c.get('failed_rows', 0)}/{len(c.get('rows', []))} 条通过，"
            f"硬事实 {c.get('verified_facts')}/{c.get('total_facts')}（{c.get('coverage_rate')}）；"
            f"原文版引用记录在 `_原文版`" + ("" if Path(archived) == arch else f"，上一版还原记录归档在 `{Path(archived).relative_to(record)}`")
            + f"；过程文件在 `{work.relative_to(record) if work.is_relative_to(record) else work}`。")
    text = outline.read_text(encoding="utf-8").rstrip("\n")
    outline.write_text(text + "\n" + note + "\n", encoding="utf-8")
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
    pp.add_argument("--original", required=True, help="写作 Skill 交付的原文 DOCX")
    pp.add_argument("--humanized", required=True, help="降AI后的 DOCX")
    pp.add_argument("--record", help="本篇的 04_文章任务/10_写作记录/<task_key> 目录")
    pp.add_argument("--vault", help="知识库目录；不给 --record 时按 H1 标题查找写作记录")
    pp.add_argument("--work", help="过程目录，默认 <写作记录>/降AI还原/<降AI文件名>")
    pp.add_argument("--force", action="store_true")
    for name in ("build", "finalize"):
        sp = sub.add_parser(name)
        sp.add_argument("--work", required=True)
        sp.add_argument("--out-dir", help="还原版 DOCX 输出目录，默认与降AI版同目录")
        sp.add_argument("--compile-scripts", help="compile-enterprise-knowledge/scripts 目录")
        if name == "finalize":
            sp.add_argument("--version", required=True, choices=list(VERSIONS))
            sp.add_argument("--docx", help="最终交付的 DOCX（人工在 Word 里又改过时指定）")
    a = p.parse_args()
    return {"prepare": cmd_prepare, "build": cmd_build, "finalize": cmd_finalize}[a.cmd](a)


if __name__ == "__main__":
    sys.exit(main())
