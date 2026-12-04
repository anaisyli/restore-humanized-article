#!/usr/bin/env python3
"""A humanized article is put back on its original DOCX skeleton and re-checked against its material pack."""

from __future__ import annotations

import json
import shutil
import subprocess
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from urllib.parse import quote

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scripts" / "restore_article.py"
sys.path.insert(0, str(ROOT / "scripts"))

import restore_article as ra  # noqa: E402

COMPILE = next((p for p in [ROOT.parent / "compile-enterprise-knowledge" / "scripts",
                            Path.home() / ".codex/skills/compile-enterprise-knowledge/scripts"]
                if (p / "check_article.py").is_file()), None)

NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')
LINK = "https://www.example.com/products/widget"


def para(text: str, style: str = "", bold: bool = False) -> str:
    ppr = f'<w:pPr><w:pStyle w:val="{style}"/></w:pPr>' if style else ""
    rpr = "<w:rPr><w:b/></w:rPr>" if bold else ""
    return f"<w:p>{ppr}<w:r>{rpr}<w:t xml:space=\"preserve\">{text}</w:t></w:r></w:p>"


def link_para(before: str, anchor: str, after: str) -> str:
    return (f'<w:p><w:r><w:t xml:space="preserve">{before}</w:t></w:r><w:hyperlink r:id="rId9"><w:r><w:rPr><w:b/>'
            f'<w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr><w:t>{anchor}</w:t></w:r></w:hyperlink>'
            f'<w:r><w:t xml:space="preserve">{after}</w:t></w:r></w:p>')


def table(rows: list[list[str]]) -> str:
    trs = "".join("<w:tr>" + "".join(f"<w:tc>{para(c)}</w:tc>" for c in r) + "</w:tr>" for r in rows)
    return f"<w:tbl><w:tblPr/>{trs}</w:tbl>"


DRAWING = ('<w:r><w:drawing><wp:inline><wp:docPr id="1" name="Picture 1" descr="widget panel in a meeting room"/>'
           '<a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rId5"/></pic:blipFill></pic:pic>'
           '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>')
TEXTBOX = ('<w:r><w:pict><v:shape><v:textbox><w:txbxContent><w:p><w:r><w:t>Callout text</w:t></w:r></w:p>'
           '</w:txbxContent></v:textbox></v:shape></w:pict></w:r>')
STYLES = ('<?xml version="1.0"?><w:styles ' + NS + '>'
          '<w:style w:type="paragraph" w:styleId="1"><w:name w:val="heading 1"/></w:style>'
          '<w:style w:type="paragraph" w:styleId="2"><w:name w:val="heading 2"/></w:style></w:styles>')


def make_docx(path: Path, body: str, link: bool = True, styles: str = "") -> None:
    rels = ('<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + (f'<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
               f'Target="{LINK}" TargetMode="External"/>' if link else "")
            + ('<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
               'Target="media/image1.png"/>' if "rId5" in body else "") + "</Relationships>")
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="xml" ContentType="application/xml"/></Types>')
        z.writestr("word/document.xml", f'<?xml version="1.0"?><w:document {NS}><w:body>{body}<w:sectPr/></w:body></w:document>')
        z.writestr("word/_rels/document.xml.rels", rels)
        if styles:
            z.writestr("word/styles.xml", styles)
        if "rId5" in body:
            z.writestr("word/media/image1.png", b"\x89PNG fake image bytes")


ORIGINAL = "".join([
    para("Widget Panels for Meeting Rooms", "Heading1"),
    para("A meeting room screen must let people share quickly and keep working when the network changes."),
    para("Network Planning", "Heading2"),
    para("Local projection requires the sender and receiver on the same LAN, and 5G Wi-Fi is recommended."),
    link_para("Pick a ", "widget panel", " that fits the room."),
    table([["Need", "Choice"], ["Many screens", "Nine-screen mode with 1509 activation"]]),
    para("FAQ", "Heading2"),
    para("Does the panel need setup?", "Heading3"),
    para("Yes. Mac senders may need four permissions before the first share."),
])

HUMANIZED = "".join(para(t, bold=True) for t in [
    "Widget Panels",
    "It is not enough for a meeting room screen to look good; sharing must be quick and survive network changes.",
    "Planning the network",
    "Senders and receivers should all be on one local network, preferably over 5GHz.",
    "The right size of panel will depend on the room.",
    "Need", "Choice", "Many screens", "Up to 9 screens",
    "Common questions",
    "Is any preparation needed?",
    "Yes. Macs will need several permissions before they first share.",
])

PACK_MD = """# 写作资料包

## 一、客户专属事实（可以代表公司写）

### 产品-Widget#投屏

[K1] 本地投屏要求接收端与发射端处于同一局域网，建议使用 5G Wi-Fi。

[K2] 九分屏限定 1509 激活版本。

[K3] Mac 首次投屏需完成四项授权。
"""

FACTS = [{"id": "K1", "text": "本地投屏要求接收端与发射端处于同一局域网，建议使用 5G Wi-Fi。", "layer": "客户知识", "page": "产品-Widget", "section": "投屏", "sources": []},
         {"id": "K2", "text": "九分屏限定 1509 激活版本。", "layer": "客户知识", "page": "产品-Widget", "section": "投屏", "sources": []},
         {"id": "K3", "text": "Mac 首次投屏需完成四项授权。", "layer": "客户知识", "page": "产品-Widget", "section": "投屏", "sources": []}]

OUTLINE = """---
task_key: 2026-01-01-T-widget
vault: ""
writing_skill: test-writer
outline_status: 已确认
status: 已交付
title_or_topic: Widget Panels for Meeting Rooms
keywords: [meeting room]
constraints: 20–200 英文词
---

## 大纲

- H1 Widget Panels for Meeting Rooms
- Network Planning
- FAQ

## 交付记录

- 最终交付：test
"""

OLD_CITES = """| 文章原文 | 引用 |
| --- | --- |
| Local projection requires the sender and receiver on the same LAN, and 5G Wi-Fi is recommended. | K1 |
| Nine-screen mode with 1509 activation | K2 |
| Mac senders may need four permissions before the first share. | K3 |
"""


def run(*args: str) -> subprocess.CompletedProcess:
    return subprocess.run([sys.executable, str(SCRIPT), *args], capture_output=True, text=True, encoding="utf-8")


class RestoreTest(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        base = Path(self.tmp.name)
        self.deliver = base / "交付"
        self.deliver.mkdir()
        self.original = self.deliver / "Widget Panels for Meeting Rooms.docx"
        self.humanized = self.deliver / "humanized.docx"
        make_docx(self.original, ORIGINAL)
        make_docx(self.humanized, HUMANIZED, link=False)
        self.record = base / "kb" / "04_文章任务" / "10_写作记录" / "2026-01-01-T-widget"
        self.record.mkdir(parents=True)
        (self.record / "大纲.md").write_text(OUTLINE, encoding="utf-8")
        (self.record / "资料包.md").write_text(PACK_MD, encoding="utf-8")
        (self.record / "资料包.json").write_text(json.dumps({"facts": FACTS}, ensure_ascii=False), encoding="utf-8")
        (self.record / "引用表.md").write_text(OLD_CITES, encoding="utf-8")
        (self.record / "引用追溯.md").write_text("原文版追溯\n", encoding="utf-8")
        (self.record / "核对提示.md").write_text("原文版提示\n", encoding="utf-8")
        self.work = self.record / "降AI还原" / "humanized"

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def prepare(self, *extra: str) -> dict:
        res = run("prepare", "--original", str(self.original), "--humanized", str(self.humanized),
                  "--vault", str(self.record.parents[2]), *extra)
        self.assertEqual(res.returncode, 0, res.stderr)
        return json.loads(res.stdout)

    H1_FIX = "Widget Panels for a Meeting Room"

    def fix_h1(self, plan: dict, decisions: dict) -> None:
        """The humanized H1 dropped the outline keyword: only the keyword goes back in, not the original heading."""
        h1 = next(u["id"] for u in plan["units"] if u["kind"] == "h1")
        decisions[h1] = {"status": "已核对", "minimal": self.H1_FIX, "fixed": False, "note": "补关键词", "cites": []}

    def test_alignment_follows_order_despite_rewording(self) -> None:
        units = ra.original_units(self.original)
        pairs = ra.align([u["text"] for u in units], ra.humanized_units(self.humanized))
        self.assertEqual(pairs, [[i] for i in range(len(units))])

    def test_style_flags_absolute_wording_and_spelling(self) -> None:
        ref = "Brightness should be confirmed for each model, and authorization is needed."
        flags = ra.style_flags("All models are guaranteed; authorisation and colour vary.", ref, "US")
        self.assertTrue(any("all models" in f.lower() for f in flags))
        self.assertTrue(any("guaranteed" in f for f in flags))
        self.assertFalse(any("拼写" in f for f in flags))
        self.assertEqual(ra.style_flags("Authorisation, colour, organise, analysing, and analyses vary.", "", "US"), [])
        self.assertEqual(ra.style_flags("Note however that this is not universally presumed for all projects.", "", "US"), [])
        self.assertEqual(ra.style_flags("This is not always guaranteed.", "", "US"), [])
        self.assertEqual(ra.style_flags("All models share one resolution.", "All models share 4K.", "US"), [])
        self.assertEqual(ra.style_flags("Otherwise, the enterprise can advertise this.", "", "US"), [])

    def test_images_textboxes_and_localized_heading_styles_survive(self) -> None:
        body = ("<w:p><w:pPr><w:pStyle w:val=\"1\"/></w:pPr><w:r><w:t>Widget Panels for Meeting Rooms</w:t></w:r></w:p>"
                + f"<w:p>{DRAWING}</w:p>"
                + f"<w:p>{DRAWING}<w:r><w:t xml:space=\"preserve\">Figure 1. A panel in a small room.</w:t></w:r></w:p>"
                + f"<w:p><w:bookmarkStart w:id=\"0\" w:name=\"net\"/><w:r><w:t>Plan the network early.</w:t></w:r>{TEXTBOX}<w:bookmarkEnd w:id=\"0\"/></w:p>"
                + "<w:p><w:pPr><w:pStyle w:val=\"2\"/></w:pPr><w:r><w:t>FAQ</w:t></w:r></w:p>")
        src, dest = self.deliver / "img.docx", self.deliver / "img-out.docx"
        make_docx(src, body, link=False, styles=STYLES)
        units = ra.original_units(src)
        self.assertEqual([u["kind"] for u in units], ["h1", "para", "para", "h2"])
        self.assertNotIn("Callout", " ".join(u["text"] for u in units))
        texts = {u["id"]: u["text"].upper() for u in units}
        ra.write_docx(src, units, texts, dest)
        xml, _, _ = ra.read_docx(dest)
        self.assertEqual(ra.docx_inventory(dest), ra.docx_inventory(src))
        self.assertEqual(xml.count("<w:drawing>"), 2)
        self.assertIn("FIGURE 1. A PANEL IN A SMALL ROOM.", xml)
        self.assertLess(xml.index("<w:drawing>", xml.index("<w:drawing>") + 1), xml.index("FIGURE 1"))
        self.assertIn("<w:t>Callout text</w:t>", xml)
        self.assertLess(xml.index("PLAN THE NETWORK EARLY."), xml.index("Callout text"))
        self.assertIn('<w:bookmarkStart w:id="0" w:name="net"/>', xml)
        with zipfile.ZipFile(dest) as z:
            self.assertEqual(z.read("word/media/image1.png"), b"\x89PNG fake image bytes")

    def test_humanized_text_paste_is_accepted(self) -> None:
        txt = self.deliver / "humanized.txt"
        txt.write_text("# Widget Panels\n\nIt is **not** enough to look good.\n\n- First point\n| Need | Choice |\n|---|---|\n| A | B |\n",
                       encoding="utf-8")
        self.assertEqual(ra.humanized_units(txt), ["Widget Panels", "It is not enough to look good.", "First point",
                                                   "Need", "Choice", "A", "B"])

    def test_cross_industry_terms_and_scope(self) -> None:
        ref = "The DN50 butterfly valve uses a PTFE seat rated to PN16."
        flags = ra.term_flags("The 2-inch flap valve uses a Teflon seat rated to PN16.", ref, ["butterfly valve"])
        self.assertEqual(len(flags), 1)
        for t in ("DN50", "PTFE", "butterfly valve"):
            self.assertIn(t, flags[0])
        self.assertNotIn("PN16", flags[0])
        absolute = ra.absolute_re(ra.keyword_nouns(["butterfly valves", "self-ordering kiosk"]))
        self.assertTrue(ra.style_flags("All our valves are tested.", "Valves are tested.", "US", absolute))
        self.assertTrue(ra.style_flags("Every kiosk ships fast.", "Kiosks ship fast.", "US", absolute))
        self.assertTrue(ra.style_flags("Every fabric grade works.", "Grades vary.", "US", absolute))
        self.assertEqual(ra.style_flags("Alle Ventile sind geprüft.", "", "US", absolute, "de"), [])

    def test_prepare_finds_record_by_title_and_lists_decisions(self) -> None:
        out = self.prepare()
        self.assertEqual(Path(out["record"]), self.record)
        decisions = json.loads((self.work / "decisions.json").read_text(encoding="utf-8"))
        plan = json.loads((self.work / "plan.json").read_text(encoding="utf-8"))
        by_text = {u["original"]: u for u in plan["units"]}
        self.assertFalse(any(u["locked"] for u in plan["units"]))
        self.assertTrue(by_text["Network Planning"]["outline"])
        self.assertFalse(by_text["Does the panel need setup?"]["outline"])
        cited = {u["id"] for u in plan["units"] if u["old_cites"]}
        linked = {u["id"] for u in plan["units"] if u["links"]}
        h1 = by_text["Widget Panels for Meeting Rooms"]["id"]
        self.assertEqual(set(decisions), cited | linked | {h1})
        self.assertEqual(decisions[h1]["minimal"], "Widget Panels")
        texts = ra.restored_texts(plan, {})["texts"]
        self.assertEqual(texts[by_text["Network Planning"]["id"]], "Planning the network")
        self.assertEqual(texts[by_text["FAQ"]["id"]], "Common questions")
        self.assertEqual(out["unplaced_old_cites"], 0)
        sheet = (self.work / "工作单.md").read_text(encoding="utf-8")
        self.assertIn("[K2] 九分屏限定 1509 激活版本。", sheet)
        self.assertIn("标题丢了大纲关键词「meeting room」", sheet)

    def test_lock_headings_option_keeps_old_behavior(self) -> None:
        self.prepare("--lock-headings", "outline")
        plan = json.loads((self.work / "plan.json").read_text(encoding="utf-8"))
        by_text = {u["original"]: u for u in plan["units"]}
        self.assertTrue(by_text["Widget Panels for Meeting Rooms"]["locked"])
        self.assertTrue(by_text["Network Planning"]["locked"])
        self.assertFalse(by_text["Does the panel need setup?"]["locked"])
        texts = ra.restored_texts(plan, {})["texts"]
        self.assertEqual(texts[by_text["Network Planning"]["id"]], "Network Planning")
        self.assertEqual(texts[by_text["Widget Panels for Meeting Rooms"]["id"]], "Widget Panels for Meeting Rooms")

    def test_source_mentions_and_sentence_changes(self) -> None:
        self.assertTrue(ra.source_flags("There is no information in the pack about the packed size."))
        self.assertTrue(ra.source_flags("Whilst there is currently information in our knowledge pack relating to the K1."))
        self.assertTrue(ra.source_flags("The K1 data within our available knowledge pack is flagged."))
        for named in ("These are highlighted within the overseas project checklist.",
                      "As noted in the transport and discharge guidance, this will differ.",
                      "Although the FAQ section highlights common provision.",
                      "The camp should check the power source before delivery.",
                      "We have nothing on file as yet on the packed size and weight of the K1.",
                      "The K1 data we currently have on file is flagged."):
            self.assertEqual(ra.source_flags(named), [], named)
        self.assertEqual(ra.repeated_on_file(["a", "b"], ["data on our files", "data that we have on file",
                                                          "data we currently have on file", "We have nothing on file as yet on it"]), [])
        self.assertTrue(ra.repeated_on_file(["As noted in the guidance.", "Although the FAQ section highlights it."],
                                            ["As noted in what we have on file.", "Although what we have on file highlights it."]))
        hum = ("There is no information in the pack about the packed size of the K1. "
               "The base needs to be level, which is something the camp will have to sort out.")
        restored = ("KUNGU has not yet confirmed the packed size of the K1. "
                    "The base needs to be level, which is something the camp will have to sort out. "
                    "Do not assume these are standard K1 fittings.")
        dropped, added = ra.sentence_changes(hum, restored)
        self.assertEqual(dropped, ["There is no information in the pack about the packed size of the K1."])
        self.assertEqual(added, ["Do not assume these are standard K1 fittings."])
        merged = ("There is no information yet about the packed size of the K1. "
                  "The base needs to be level, which is something the camp will have to sort out, as the order states.")
        self.assertEqual(ra.sentence_changes(hum, merged), ([], []))

    def test_build_refuses_pending_and_missing_anchor(self) -> None:
        self.prepare()
        res = run("build", "--work", str(self.work))
        self.assertNotEqual(res.returncode, 0)
        self.assertIn("没核对", res.stderr)
        decisions = json.loads((self.work / "decisions.json").read_text(encoding="utf-8"))
        for d in decisions.values():
            d["status"] = "已核对"
        (self.work / "decisions.json").write_text(json.dumps(decisions, ensure_ascii=False), encoding="utf-8")
        res = run("build", "--work", str(self.work))
        self.assertNotEqual(res.returncode, 0)
        self.assertIn("widget panel", res.stderr)

    @unittest.skipUnless(COMPILE, "compile-enterprise-knowledge/scripts/check_article.py not found")
    def test_build_and_finalize(self) -> None:
        self.prepare()
        plan = json.loads((self.work / "plan.json").read_text(encoding="utf-8"))
        ids = {u["original"]: u["id"] for u in plan["units"]}
        fixes = {
            "Local projection requires the sender and receiver on the same LAN, and 5G Wi-Fi is recommended.":
                ("Senders and receivers should all be on one local network, preferably over 5G Wi-Fi.", "K1", True),
            "Pick a widget panel that fits the room.": ("The right size of widget panel will depend on the room.", None, False),
            "Nine-screen mode with 1509 activation": ("Up to 9 screens with 1509 activation", "K2", True),
            "Yes. Mac senders may need four permissions before the first share.":
                ("Yes. Macs may need four permissions before they first share.", "K3", True),
        }
        decisions = json.loads((self.work / "decisions.json").read_text(encoding="utf-8"))
        for orig, (text, fid, fixed) in fixes.items():
            decisions[ids[orig]] = {"status": "已核对", "minimal": text, "fixed": fixed, "note": "test",
                                    "cites": [{"quote": text, "ids": [fid]}] if fid else []}
        self.fix_h1(plan, decisions)
        (self.work / "decisions.json").write_text(json.dumps(decisions, ensure_ascii=False), encoding="utf-8")
        res = run("build", "--work", str(self.work))
        self.assertEqual(res.returncode, 0, res.stderr)
        report = (self.work / "质量报告.md").read_text(encoding="utf-8")
        self.assertNotIn("❌", report)
        self.assertIn("标题保留降AI文字 | ✅", report)
        self.assertIn("标题保留大纲关键词 | ✅", report)

        out = self.deliver / "humanized-还原.docx"
        self.assertTrue(out.is_file())
        self.assertFalse((self.deliver / "humanized-还原-整句回原文.docx").exists())
        xml, rels, _ = ra.read_docx(out)
        self.assertIn(self.H1_FIX, xml)
        self.assertIn('<w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t xml:space="preserve">Planning the network', xml)
        self.assertIn('<w:t xml:space="preserve">Common questions</w:t>', xml)
        self.assertNotIn("Network Planning", xml)
        self.assertIn("Is any preparation needed?", xml)
        self.assertIn('<w:hyperlink r:id="rId9">', xml)
        self.assertEqual(rels["rId9"], LINK)
        self.assertEqual(xml.count("<w:tbl>"), 1)
        self.assertIn("preferably over 5G Wi-Fi", xml)
        self.assertNotIn("5GHz", xml)

        res = run("finalize", "--work", str(self.work))
        self.assertEqual(res.returncode, 0, res.stderr)
        self.assertEqual((self.record / "_原文版" / "引用表.md").read_text(encoding="utf-8"), OLD_CITES)
        self.assertIn("preferably over 5G Wi-Fi", (self.record / "引用表.md").read_text(encoding="utf-8"))
        self.assertIn("通过", (self.record / "引用追溯.md").read_text(encoding="utf-8"))
        self.assertEqual((self.record / "大纲.md").read_text(encoding="utf-8").count("降AI还原（"), 1)

        res = run("finalize", "--work", str(self.work))
        self.assertEqual(res.returncode, 0, res.stderr)
        self.assertEqual((self.record / "_原文版" / "引用表.md").read_text(encoding="utf-8"), OLD_CITES)
        self.assertEqual(len(list((self.record / "_历史").iterdir())), 1)
        self.assertEqual((self.record / "大纲.md").read_text(encoding="utf-8").count("降AI还原（"), 1)

        edited = self.deliver / "humanized-手改终稿.docx"
        shutil.copy2(out, edited)
        res = run("finalize", "--work", str(self.work), "--docx", str(edited))
        self.assertEqual(res.returncode, 0, res.stderr)
        outline = (self.record / "大纲.md").read_text(encoding="utf-8")
        self.assertEqual(outline.count("降AI还原（"), 2)

    def test_mixed_format_picks_dominant_run_not_bold_leadin(self) -> None:
        mixed = ("<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space=\"preserve\">Pressure imbalance: </w:t></w:r>"
                 "<w:r><w:t xml:space=\"preserve\">Check upper and lower manifolds when coverage drops across the board.</w:t></w:r></w:p>")
        pure_bold_h2 = para("Inspection Checklist", "Heading2", bold=True)
        src, dest = self.deliver / "mixed.docx", self.deliver / "mixed-out.docx"
        make_docx(src, mixed + pure_bold_h2, link=False)
        units = ra.original_units(src)
        self.assertEqual(units[0]["rpr"], "")
        self.assertTrue(units[0]["mixed_format"])
        self.assertEqual(units[1]["rpr"], "<w:rPr><w:b/></w:rPr>")
        ra.write_docx(src, units, {units[0]["id"]: "Inspect both spray banks whenever flow fluctuates.",
                                    units[1]["id"]: "Inspection Checklist"}, dest)
        xml, _, _ = ra.read_docx(dest)
        self.assertIn("<w:r><w:t xml:space=\"preserve\">Inspect both spray banks whenever flow fluctuates.</w:t></w:r>", xml)
        self.assertNotIn("<w:b/></w:rPr><w:t xml:space=\"preserve\">Inspect both spray banks", xml)
        self.assertIn("<w:rPr><w:b/></w:rPr><w:t xml:space=\"preserve\">Inspection Checklist", xml)

    def test_docx_humanized_cleans_markdown_but_keeps_technical_asterisks(self) -> None:
        doc = self.deliver / "md_hum.docx"
        body = "".join(para(t) for t in [
            "**Key point:** Check M3*18T and *critical* alignment.",
            "* Replace worn nozzle",
            "1. Verify 100 * 200 mm plate",
            "See [product page](https://example.com) now.",
            "2026. Keep this year prefix.",
            "**Unclosed bold",
        ])
        make_docx(doc, body, link=False)
        got = ra.humanized_units(doc)
        self.assertEqual(got, [
            "Key point: Check M3*18T and critical alignment.",
            "Replace worn nozzle",
            "Verify 100 * 200 mm plate",
            "See product page now.",
            "2026. Keep this year prefix.",
            "Unclosed bold",
        ])

    def test_trailing_seo_metadata_table_is_preserved_untouched(self) -> None:
        content_tbl = table([["Symptom", "Fix"], ["Clogged tip", "Clean orifice"]])
        seo_tbl = table([
            ["Meta Title", "PCB Etching Spray Nozzles Guide"],
            ["Meta Description", "How to diagnose uneven spray coverage."],
            ["URL Slug", "pcb-etching-spray-nozzles"],
            ["Focus Keyword", "PCB etching spray nozzles"],
        ])
        orig_doc = self.deliver / "with_seo.docx"
        hum_doc = self.deliver / "no_seo_hum.docx"
        out_doc = self.deliver / "with_seo_out.docx"
        make_docx(orig_doc, para("Spray Nozzles", "Heading1") + para("Keep upper and lower pressure matched.") + content_tbl + seo_tbl, link=False)
        make_docx(hum_doc, para("Spray Nozzles") + para("Match upper and lower manifold pressure.") + para("Symptom") + para("Fix") + para("Clogged tip") + para("Clean orifice"), link=False)
        units = ra.original_units(orig_doc)
        self.assertNotIn("Meta Title", " ".join(u["text"] for u in units))
        self.assertIn("Clogged tip", " ".join(u["text"] for u in units))
        pairs = ra.align([u["text"] for u in units], ra.humanized_units(hum_doc))
        self.assertEqual(pairs, [[i] for i in range(len(units))])
        texts = {u["id"]: ("Match upper and lower manifold pressure." if "pressure matched" in u["text"] else u["text"]) for u in units}
        ra.write_docx(orig_doc, units, texts, out_doc)
        self.assertEqual(ra.docx_inventory(out_doc)["表格"], 2)
        out_xml, _, _ = ra.read_docx(out_doc)
        self.assertIn("pcb-etching-spray-nozzles", out_xml)
        self.assertIn("Match upper and lower manifold pressure.", out_xml)

    def test_tolerant_paths_brackets_search_ms_and_folders(self) -> None:
        base = Path(self.tmp.name)
        orig_dir = base / "启星源_1201_最终"
        hum_dir = base / "启星源-重改"
        orig_dir.mkdir()
        hum_dir.mkdir()
        en_orig = orig_dir / "PCB Spray Nozzles.docx"
        zh_orig = orig_dir / "PCB 喷嘴中文版.docx"
        make_docx(en_orig, ORIGINAL)
        make_docx(zh_orig, para("中文喷嘴文章", "Heading1") + para("这是中文正文内容，用于区分中英文文件。"), link=False)
        (orig_dir / "SEO.xlsx").write_bytes(b"fake xlsx")
        (orig_dir / "~$PCB Spray Nozzles.docx").write_bytes(b"lock file")
        en_hum = hum_dir / "humanized_en.docx"
        make_docx(en_hum, HUMANIZED, link=False)

        search_uri = f'search-ms:displayname=“桌面”中的搜索结果&crumb=location:{quote(str(hum_dir), safe="")}'
        self.assertEqual(ra.clean_raw_path(f"<{orig_dir}>"), orig_dir.resolve())
        self.assertEqual(ra.clean_raw_path(search_uri), hum_dir.resolve())

        res = run("prepare", "--original", f"<{orig_dir}>", "--humanized", search_uri, "--vault", f"<{self.record.parents[2]}>")
        self.assertEqual(res.returncode, 0, res.stderr)
        out = json.loads(res.stdout)
        self.assertEqual(Path(out["original"]), en_orig.resolve())
        self.assertEqual(Path(out["humanized"]), en_hum.resolve())

        # Ambiguous folder with two English originals must fail cleanly listing both candidates
        make_docx(orig_dir / "Another English Article.docx", para("Another Article", "Heading1") + para("Second English text."), link=False)
        res_amb = run("prepare", "--original", str(orig_dir), "--humanized", str(en_hum), "--format-only")
        self.assertNotEqual(res_amb.returncode, 0)
        self.assertIn("PCB Spray Nozzles.docx", res_amb.stderr)
        self.assertIn("Another English Article.docx", res_amb.stderr)

    def test_format_only_mode_and_anchor_overrides(self) -> None:
        img_body = ORIGINAL + f"<w:p>{DRAWING}</w:p>"
        orig_img = self.deliver / "orig_img.docx"
        hum_no_anchor = self.deliver / "hum_no_anchor.docx"
        make_docx(orig_img, img_body)
        hum_changed = "".join(para(t, bold=True) for t in [
            "Widget Panels",
            "It is not enough for a meeting room screen to look good; sharing must be quick and survive network changes.",
            "Planning the network",
            "Senders and receivers should all be on one local network, preferably over 5GHz.",
            "The right size of display board will depend on the room.",
            "Need", "Choice", "Many screens", "Up to 9 screens",
            "Common questions",
            "Is any preparation needed?",
            "Yes. Macs will need several permissions before they first share.",
        ])
        make_docx(hum_no_anchor, hum_changed, link=False)

        work_fo = self.deliver / "work_fo"
        res = run("prepare", "--original", str(orig_img), "--humanized", str(hum_no_anchor), "--format-only", "--work", str(work_fo))
        self.assertEqual(res.returncode, 0, res.stderr)
        decisions = json.loads((work_fo / "decisions.json").read_text(encoding="utf-8"))
        plan = json.loads((work_fo / "plan.json").read_text(encoding="utf-8"))
        link_uid = next(u["id"] for u in plan["units"] if u["links"])
        for d in decisions.values():
            d["status"] = "已核对"
        decisions[link_uid]["anchor_overrides"] = {"widget panel": "display board"}
        (work_fo / "decisions.json").write_text(json.dumps(decisions, ensure_ascii=False), encoding="utf-8")

        res_b = run("build", "--work", str(work_fo))
        self.assertEqual(res_b.returncode, 0, res_b.stderr)
        out_docx = self.deliver / "hum_no_anchor-格式还原.docx"
        self.assertTrue(out_docx.is_file())
        self.assertEqual(ra.docx_inventory(out_docx), ra.docx_inventory(orig_img))
        xml, rels, _ = ra.read_docx(out_docx)
        self.assertIn('<w:hyperlink r:id="rId9"><w:r><w:rPr><w:b/><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr><w:t xml:space="preserve">display board</w:t></w:r></w:hyperlink>', xml)
        self.assertEqual(rels["rId9"], LINK)
        report = (work_fo / "质量报告.md").read_text(encoding="utf-8")
        self.assertIn("未做知识库资料包复核", report)
        self.assertNotIn("❌", report)

        res_f = run("finalize", "--work", str(work_fo))
        self.assertNotEqual(res_f.returncode, 0)
        self.assertIn("format-only", res_f.stderr)

    @unittest.skipUnless(COMPILE, "compile-enterprise-knowledge/scripts/check_article.py not found")
    def test_minimal_fidelity_gate_flags_overwritten_paragraphs(self) -> None:
        self.prepare()
        plan = json.loads((self.work / "plan.json").read_text(encoding="utf-8"))
        ids = {u["original"]: u["id"] for u in plan["units"]}
        decisions = json.loads((self.work / "decisions.json").read_text(encoding="utf-8"))
        overwrites = {
            "Local projection requires the sender and receiver on the same LAN, and 5G Wi-Fi is recommended.":
                ("Connect both devices to one LAN segment with 5G Wi-Fi enabled for local projection.", "K1", False),
            "Pick a widget panel that fits the room.":
                ("Select an appropriately sized widget panel tailored to the room dimensions.", None, False),
            "Nine-screen mode with 1509 activation": ("Nine-screen mode requires 1509 activation", "K2", True),
            "Yes. Mac senders may need four permissions before the first share.":
                ("Mac clients require four system permissions ahead of initial wireless sharing.", "K3", True),
        }
        for orig, (text, fid, fixed) in overwrites.items():
            decisions[ids[orig]] = {"status": "已核对", "minimal": text, "fixed": fixed, "note": "rewrite",
                                    "cites": [{"quote": text, "ids": [fid]}] if fid else []}
        h1 = next(u["id"] for u in plan["units"] if u["kind"] == "h1")
        decisions[h1] = {"status": "已核对", "minimal": "Widget Panels for Meeting Rooms", "fixed": False, "note": "", "cites": []}
        (self.work / "decisions.json").write_text(json.dumps(decisions, ensure_ascii=False), encoding="utf-8")
        res = run("build", "--work", str(self.work))
        self.assertEqual(res.returncode, 0, res.stderr)
        report = (self.work / "质量报告.md").read_text(encoding="utf-8")
        self.assertIn("降AI保真度（正文，不含锁定标题） | ❌", report)
        self.assertIn(f"过度重写：{ids['Local projection requires the sender and receiver on the same LAN, and 5G Wi-Fi is recommended.']}", report)
        self.assertIn(f"整句回滚成原文：{h1}", report)
        _, warns = ra.overwritten_units(
            {"units": [{"id": "U99", "locked": False, "humanized": "word " * 13}]},
            {"U99": {"fixed": True}},
            {"U99": "word " * 8 + "changed " * 5},
        )
        self.assertTrue(any("U99" in w and "同义词回滚" in w for w in warns))

    def test_original_comments_survive_single_and_multi_paragraph(self) -> None:
        p1 = ('<w:p><w:r><w:t xml:space="preserve">Check </w:t></w:r>'
              '<w:commentRangeStart w:id="0"/>'
              '<w:r><w:t xml:space="preserve">the K1 footprint</w:t></w:r>'
              '<w:commentRangeEnd w:id="0"/>'
              '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="0"/></w:r>'
              '<w:r><w:t xml:space="preserve"> against the drawing.</w:t></w:r></w:p>')
        p2 = ('<w:p><w:commentRangeStart w:id="1"/>'
              '<w:r><w:t xml:space="preserve">Second paragraph starts a span.</w:t></w:r></w:p>')
        p3 = ('<w:p><w:r><w:t xml:space="preserve">Third paragraph ends the span.</w:t></w:r>'
              '<w:commentRangeEnd w:id="1"/>'
              '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="1"/></w:r></w:p>')
        src, dest = self.deliver / "comments.docx", self.deliver / "comments-out.docx"
        make_docx(src, p1 + p2 + p3, link=False)
        comments_xml = (f'<?xml version="1.0" encoding="UTF-8"?><w:comments {NS}>'
                        '<w:comment w:id="0" w:author="Reviewer"><w:p><w:r><w:t>K12, K14</w:t></w:r></w:p></w:comment>'
                        '<w:comment w:id="1" w:author="Reviewer"><w:p><w:r><w:t>Span check</w:t></w:r></w:p></w:comment>'
                        '</w:comments>').encode("utf-8")
        with zipfile.ZipFile(src, "a") as z:
            z.writestr("word/comments.xml", comments_xml)

        units = ra.original_units(src)
        self.assertEqual(len(units), 3)
        self.assertEqual(units[0]["comments"], 1)
        self.assertEqual(units[2]["comments"], 1)
        texts = {
            units[0]["id"]: "Verify the K1 dimensions on the drawing.",
            units[1]["id"]: "Paragraph two keeps the comment start.",
            units[2]["id"]: "Paragraph three keeps the comment end.",
        }
        ra.write_docx(src, units, texts, dest)
        self.assertEqual(ra.docx_inventory(dest), ra.docx_inventory(src))
        self.assertEqual(ra.docx_inventory(dest)["批注"], 2)
        xml, _, _ = ra.read_docx(dest)
        ET.fromstring(xml)
        self.assertIn('<w:commentRangeStart w:id="0"/>', xml)
        self.assertIn('<w:commentRangeEnd w:id="0"/>', xml)
        self.assertIn('<w:commentReference w:id="0"/>', xml)
        self.assertIn('<w:commentRangeStart w:id="1"/>', xml)
        self.assertIn('<w:commentRangeEnd w:id="1"/>', xml)
        self.assertIn('<w:commentReference w:id="1"/>', xml)
        self.assertLess(xml.index('<w:commentRangeStart w:id="0"/>'), xml.index("Verify the K1 dimensions"))
        self.assertLess(xml.index("Verify the K1 dimensions"), xml.index('<w:commentRangeEnd w:id="0"/>'))
        self.assertLess(xml.index('<w:commentRangeStart w:id="1"/>'), xml.index("Paragraph two keeps the comment start."))
        self.assertLess(xml.index("Paragraph three keeps the comment end."), xml.index('<w:commentRangeEnd w:id="1"/>'))
        with zipfile.ZipFile(dest) as z:
            self.assertEqual(z.read("word/comments.xml"), comments_xml)


if __name__ == "__main__":
    unittest.main()
