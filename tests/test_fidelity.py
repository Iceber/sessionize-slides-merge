import io
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

from lxml import etree
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.opc.package import Part
from pptx.util import Inches, Pt

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "skills/sessionize-slides-merge/scripts"))
import playback as slides


def presentation(title):
    deck = slides.Presentation()
    page = deck.slides.add_slide(deck.slide_layouts[0])
    page.shapes.title.text = title
    return deck


def resource(owner, kind, name, content_type, data):
    return owner.relate_to(Part(slides.PackURI(name), content_type, owner.package, data), kind)


def attach_authors(deck, name):
    authors = etree.Element(slides.P + "cmAuthorLst")
    etree.SubElement(
        authors, slides.P + "cmAuthor", id="0", name=name, initials=name[:1], lastIdx="1", clrIdx="0"
    )
    resource(
        deck.part,
        slides.RT.COMMENT_AUTHORS,
        "/ppt/commentAuthors.xml",
        slides.CT.PML_COMMENT_AUTHORS,
        etree.tostring(authors),
    )
    comments = etree.Element(slides.P + "cmLst")
    note = etree.SubElement(comments, slides.P + "cm", authorId="0", idx="1")
    etree.SubElement(note, slides.P + "pos", x="10", y="10")
    etree.SubElement(note, slides.P + "text").text = name
    resource(
        deck.slides[0].part,
        slides.RT.COMMENTS,
        "/ppt/comments/comment1.xml",
        slides.CT.PML_COMMENTS,
        etree.tostring(comments),
    )


class FidelityTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.folder = Path(folder.name)
        self.out = self.folder / "merged.pptx"

    def test_real_embedded_fonts_roundtrip(self):
        path = next(Path("主会场").glob("0930-*.pptx"), None)
        if path is None:
            self.skipTest("主会场真实回归样本不在当前目录")
        source, dest = slides.Presentation(path), slides.Presentation(path)
        dest.part._element.remove(dest.part._element.find(slides.P + "embeddedFontLst"))
        for rel in list(dest.part.rels.values()):
            if rel.reltype == slides.RT.FONT:
                dest.part.rels.pop(rel.rId)
        self.assertTrue(slides.merge_room([("base", dest), ("source", source)], self.out))
        self.assertEqual(slides.embedded_faces(source), slides.embedded_faces(slides.Presentation(self.out)))
        self.assertTrue(any(name == "caveat" for name, _ in slides.embedded_faces(source)))
        review = slides.manual_review_pages(source, len(source.slides))
        city_page = next(item for item in review if item["source_page"] == 24)
        self.assertIn("嵌入字体", city_page["reasons"])
        self.assertEqual(city_page["output_page"], len(source.slides) + 24)

    def test_author_collisions_show_order_and_accessibility(self):
        base, source = presentation("Base"), presentation("Imported")
        for deck, author in ((base, "One"), (source, "Two")):
            attach_authors(deck, author)
            deck.slides[0].notes_slide.notes_text_frame.text = author
        slide = source.slides[0]
        slide._element.set("show", "0")
        slide.shapes.title._element.nvSpPr.cNvPr.set("descr", "accessible title")
        slide.shapes.title.text_frame.paragraphs[0].runs[0].hyperlink.address = "https://example.org/talk"
        etree.SubElement(etree.SubElement(slide._element, slides.P + "transition"), slides.P + "fade")
        shows = etree.SubElement(source.part._element, slides.P + "custShowLst")
        show = etree.SubElement(shows, slides.P + "custShow", name="Program", id="7")
        entry = etree.SubElement(etree.SubElement(show, slides.P + "sldLst"), slides.P + "sld")
        entry.set(slides.qn("r:id"), source.part._element.sldIdLst[0].rId)
        self.assertTrue(slides.merge_room([("首页", base), ("talk", source)], self.out))
        saved = slides.Presentation(self.out)
        self.assertEqual([s.notes_slide.notes_text_frame.text for s in saved.slides], ["One", "Two"])
        ids = [
            etree.fromstring(s.part.part_related_by(slides.RT.COMMENTS).blob)[0].get("authorId")
            for s in saved.slides
        ]
        self.assertNotEqual(*ids)
        self.assertEqual(saved.slides[1].shapes.title._element.nvSpPr.cNvPr.get("descr"), "accessible title")
        self.assertEqual(saved.slides[1]._element.get("show"), "0")
        self.assertEqual(
            saved.slides[1].shapes.title.text_frame.paragraphs[0].runs[0].hyperlink.address,
            "https://example.org/talk",
        )
        entry = next(saved.part._element.iter(slides.P + "sld"))
        self.assertIs(saved.part.related_part(entry.get(slides.qn("r:id"))), saved.slides[1].part)

    def test_line_break_policy_reports_only_affected_pptx(self):
        decks, audit = [], {}
        for label, raw in [
            ("base", "1"),
            ("enabled", "true"),
            ("implicit", None),
            ("off", "0"),
            ("disabled", "false"),
            ("pdf", None),
        ]:
            deck = presentation(label)
            if raw is not None:
                deck.part._element.set("strictFirstAndLastChars", raw)
            decks.append((label, deck))
            audit[label] = (
                {"file": f"Room/{label}.pptx"} if label != "pdf" else {"file": "Room/pdf.pdf", "pdf_dpi": 300}
            )
        with redirect_stdout(io.StringIO()) as log:
            self.assertTrue(slides.merge_room(decks, self.out, audit))
        self.assertEqual(slides.Presentation(self.out).part._element.get("strictFirstAndLastChars"), "0")
        affected = {
            label: record["strictFirstAndLastChars"]
            for label, record in audit.items()
            if "strictFirstAndLastChars" in record
        }
        self.assertEqual(
            affected,
            {
                label: {"source": raw, "output": False}
                for label, raw in [("base", "1"), ("enabled", "true"), ("implicit", None)]
            },
        )
        reports = [line for line in log.getvalue().splitlines() if line.startswith("[换行设置调整]")]
        self.assertEqual(len(reports), 3)
        for label in affected:
            self.assertTrue(any(audit[label]["file"] in line for line in reports))

    def test_line_break_normalization_does_not_mask_other_conflicts(self):
        first, second = presentation("one"), presentation("two")
        second.part._element.set("rtl", "1")
        with self.assertRaisesRegex(slides.FidelityError, "rtl"):
            slides.merge_room([("one", first), ("two", second)], self.out)

    def test_table_style_and_chart_workbook(self):
        decks = [(label, presentation(label)) for label in ("Base", "Source")]
        for label, deck in decks:
            deck.slides[0].shapes.add_table(1, 1, 0, 0, Inches(2), Inches(1))
            part = deck.part.part_related_by(slides.RT.TABLE_STYLES)
            root = etree.fromstring(part.blob)
            etree.SubElement(root, slides.A + "tblStyle", styleId=root.get("def"), styleName=label)
            part.blob = etree.tostring(root)
        source = decks[1][1]
        data = CategoryChartData()
        data.categories = ["A", "B"]
        data.add_series("Series", [1, 2])
        source.slides[0].shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, 0, 0, Inches(5), Inches(3), data)
        self.assertTrue(slides.merge_room(decks, self.out))
        saved = slides.Presentation(self.out)
        keys = [next(page._element.iter(slides.A + "tableStyleId")).text for page in saved.slides]
        self.assertNotEqual(*keys)
        self.assertEqual(saved.slides[1].shapes[-1].chart.series[0].values, (1.0, 2.0))

    def test_print_resources_do_not_affect_playback(self):
        decks = [(name, presentation(name)) for name in ("Base", "Speaker")]
        audit = {name: {} for name, _ in decks}
        for name, deck in decks:
            deck.slides[0].notes_slide.notes_text_frame.text = name + " notes"
            handout = etree.Element(slides.P + "handoutMaster")
            etree.SubElement(handout, slides.P + "cSld", name=name)
            rid = resource(
                deck.part,
                slides.RT.HANDOUT_MASTER,
                "/ppt/handoutMasters/handoutMaster1.xml",
                slides.CT.PML_HANDOUT_MASTER,
                etree.tostring(handout),
            )
            registration = etree.SubElement(deck.part._element, slides.P + "handoutMasterIdLst")
            etree.SubElement(registration, slides.P + "handoutMasterId").set(slides.qn("r:id"), rid)
            theme = deck.slide_masters[0].part.part_related_by(slides.RT.THEME)
            deck.part.related_part(rid).relate_to(theme, slides.RT.THEME)
        self.assertTrue(slides.merge_room(decks, self.out, audit))
        result = slides.Presentation(self.out)
        self.assertEqual(
            [page.notes_slide.notes_text_frame.text for page in result.slides],
            ["Base notes", "Speaker notes"],
        )
        self.assertFalse(
            any(
                rel.reltype in (slides.RT.HANDOUT_MASTER, slides.RT.PRINTER_SETTINGS)
                for rel in result.part.rels.values()
            )
        )
        for record in audit.values():
            self.assertIn("ppt/handoutMasters/handoutMaster1.xml", record["print_only_parts"])
            self.assertNotIn("ppt/theme/theme1.xml", record["print_only_parts"])

    def test_builtin_table_style_is_not_shadowed(self):
        decks = [(name, presentation(name)) for name in ("Base", "Speaker")]
        for _, deck in decks:
            deck.slides[0].shapes.add_table(1, 1, 0, 0, Inches(2), Inches(1))
        styles_part = decks[0][1].part.part_related_by(slides.RT.TABLE_STYLES)
        root = etree.fromstring(styles_part.blob)
        builtin = root.get("def")
        etree.SubElement(root, slides.A + "tblStyle", styleId=builtin, styleName="Local override")
        styles_part.blob = etree.tostring(root)
        self.assertTrue(slides.merge_room(decks, self.out))
        saved = slides.Presentation(self.out)
        self.assertNotEqual(next(saved.slides[0]._element.iter(slides.A + "tableStyleId")).text, builtin)
        self.assertEqual(next(saved.slides[1]._element.iter(slides.A + "tableStyleId")).text, builtin)

    def test_resource_graph_and_scale(self):
        base, src = presentation("Base"), presentation("Source")
        src.slide_width //= 2
        src.slide_height //= 2
        shape = src.slides[0].shapes.add_textbox(Inches(1), Inches(1), Inches(2), Inches(1))
        shape.text = "Scaled"
        shape.text_frame.paragraphs[0].runs[0].font.size = Pt(12)
        owner = src.slides[0].part
        for kind, partname, ctype, data in (
            (
                slides.RT.OLE_OBJECT,
                "/ppt/embeddings/oleObject1.bin",
                "application/vnd.openxmlformats-officedocument.oleObject",
                b"opaque bytes",
            ),
            (slides.RT.VIDEO, "/ppt/media/video1.mp4", "video/mp4", b"video fixture"),
            (
                slides.RT.DIAGRAM_DATA,
                "/ppt/diagrams/data1.xml",
                "application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml",
                b"<root/>",
            ),
        ):
            resource(owner, kind, partname, ctype, data)
        self.assertTrue(slides.merge_room([("Base", base), ("Source", src)], self.out))
        saved = slides.Presentation(self.out)
        result = saved.slides[1].shapes[-1]
        self.assertEqual(
            (result.left, result.width, result.text_frame.paragraphs[0].runs[0].font.size),
            (Inches(2), Inches(4), Pt(24)),
        )
        for kind in (slides.RT.OLE_OBJECT, slides.RT.VIDEO, slides.RT.DIAGRAM_DATA):
            self.assertEqual(
                owner.part_related_by(kind).blob, saved.slides[1].part.part_related_by(kind).blob
            )

    def test_unknown_relation_and_orphan_are_blocked(self):
        deck = presentation("Unknown feature")
        resource(
            deck.part, "urn:vendor:private", "/ppt/private.bin", "application/octet-stream", b"preserve me"
        )
        deck.save(self.out)
        with self.assertRaisesRegex(slides.FidelityError, "未验证的关系"):
            slides.package_inventory(self.out)
        presentation("Orphan").save(self.out)
        with ZipFile(self.out, "a") as archive:
            archive.writestr("ppt/media/unused.xml", b"<unused/>")
        with self.assertRaisesRegex(slides.FidelityError, "游离部件"):
            slides.package_inventory(self.out)

    def test_preserve_significant_xml_whitespace(self):
        source = presentation("Whitespace")
        notes = source.slides[0].notes_slide.notes_text_frame
        notes.text = "Seed"
        text = next(node for node in notes._txBody.iter(slides.A + "t") if node.text == "Seed")
        text.text = " \n- "
        source.save(self.out)
        loaded = slides.read_deck(self.out, *slides.package_inventory(self.out))
        origin = loaded.slides[0].notes_slide.part
        copied = slides.PartImporter(slides.Presentation(), set()).copy(origin)
        for part in (origin, copied):
            self.assertIn(" \n- ", [node.text for node in part._element.iter(slides.A + "t")])

    def test_incompatible_notes_master_is_not_rebound(self):
        source, dest = presentation("one"), presentation("two")
        source.slides[0].notes_slide.notes_text_frame.text = "Speaker notes"
        first, second = source.part.notes_master_part, dest.part.notes_master_part
        first._element.set("showMasterSp", "0")
        self.assertNotEqual(slides.resource_signature(first), slides.resource_signature(second))
        mapping, *_ = slides.import_deck(dest, source, set(), slides.master_id_counter(dest))
        notes = next(part for part in mapping if part.content_type == slides.CT.PML_NOTES_SLIDE)
        relation = next(rel for rel in mapping[notes].rels.values() if rel.reltype == slides.RT.NOTES_MASTER)
        self.assertIsNot(relation.target_part, dest.part.notes_master_part)
        self.assertEqual(relation.target_part.blob, first.blob)
        self.assertEqual(len(dest.slides), 2)

    def test_presentation_guides_are_merged_without_id_collision(self):
        base, source = presentation("Base"), presentation("Source")
        uri = "{EFAFB233-063F-42B5-8137-9DF3F51BA10A}"
        ns = "http://schemas.microsoft.com/office/powerpoint/2012/main"
        for deck, positions in ((base, (100,)), (source, (200, 300))):
            ext_list = etree.SubElement(deck.part._element, slides.P + "extLst")
            ext = etree.SubElement(ext_list, slides.P + "ext", uri=uri)
            guides = etree.SubElement(ext, "{" + ns + "}sldGuideLst", nsmap={"p15": ns})
            for guide_id, pos in enumerate(positions, 1):
                etree.SubElement(guides, "{" + ns + "}guide", id=str(guide_id), orient="horz", pos=str(pos))
        self.assertTrue(slides.merge_room([("Base", base), ("Source", source)], self.out))
        saved = slides.Presentation(self.out)
        ext = next(node for node in saved.part._element.iter(slides.P + "ext") if node.get("uri") == uri)
        guide_nodes = list(ext[0])
        self.assertEqual(len(guide_nodes), 3)
        self.assertEqual(len({node.get("id") for node in guide_nodes}), 3)
        self.assertEqual({node.get("pos") for node in guide_nodes}, {"100", "200", "300"})

    def test_presentation_show_properties_union_and_conflict(self):
        dest, src = presentation("base"), presentation("source")

        def attach(deck, show_attrs):
            root = etree.Element(slides.P + "presentationPr")
            show = etree.SubElement(root, slides.P + "showPr", **show_attrs)
            etree.SubElement(show, slides.P + "present")
            etree.SubElement(show, slides.P + "sldAll")
            color = etree.SubElement(show, slides.P + "penClr")
            etree.SubElement(color, slides.A + "srgbClr", val="FF0000")
            rel = next(rel for rel in deck.part.rels.values() if rel.reltype == slides.RT.PRES_PROPS)
            rel.target_part.blob = etree.tostring(root)

        attach(dest, {"useTimings": "0"})
        attach(src, {"showNarration": "1"})
        importer = slides.PartImporter(dest, set())
        slides.merge_presentation_properties(dest, src, importer)
        result = dest.part.part_related_by(slides.RT.PRES_PROPS).blob
        slides.verify_presentation_properties(src.part.part_related_by(slides.RT.PRES_PROPS).blob, result)
        attach_conflict = presentation("conflict")
        attach(attach_conflict, {"useTimings": "1"})
        with self.assertRaisesRegex(slides.FidelityError, "useTimings"):
            slides.merge_presentation_properties(dest, attach_conflict, slides.PartImporter(dest, set()))

    def test_readonly_recommended_publication(self):
        def source(label, value):
            deck = presentation(label)
            if value is not None:
                props = deck.part.part_related_by(slides.RT.PRES_PROPS)
                root = etree.fromstring(props.blob)
                extensions = root.find(slides.P + "extLst")
                if extensions is None:
                    extensions = etree.SubElement(root, slides.P + "extLst")
                ext = etree.SubElement(
                    extensions, slides.P + "ext", uri="{1BD7E111-0CB8-44D6-8891-C1BB2F81B7CC}"
                )
                tag = "{http://schemas.microsoft.com/office/powerpoint/2017/10/main}readonlyRecommended"
                etree.SubElement(ext, tag, val=value)
                props.blob = etree.tostring(root)
            path = self.folder / (label + ".pptx")
            deck.save(path)
            return label, path

        for first, second, enabled in (
            (None, "true", True),
            ("1", "false", True),
            ("0", "1", True),
            (None, "false", False),
            (None, None, None),
        ):
            with self.subTest(first=first, second=second):
                inputs = [source("a", first), source("b", second)]
                hashes = {str(path): slides.file_sha256(path) for _, path in inputs}
                slides.publish_room(inputs, self.out, hashes)
                result = slides.Presentation(self.out)
                self.assertEqual([s.shapes.title.text for s in result.slides], ["a", "b"])
                root = etree.fromstring(result.part.part_related_by(slides.RT.PRES_PROPS).blob)
                values = root.xpath('.//*[local-name()="readonlyRecommended"]/@val')
                if enabled is None:
                    self.assertEqual(values, [])
                else:
                    self.assertEqual(len(values), 1)
                    self.assertEqual(values[0] in ("1", "true"), enabled)
        prior = slides.file_sha256(self.out)
        label, invalid = source("invalid", "maybe")
        with self.assertRaisesRegex(slides.FidelityError, "readonlyRecommended"):
            slides.publish_room([(label, invalid)], self.out, {str(invalid): slides.file_sha256(invalid)})
        self.assertEqual(slides.file_sha256(self.out), prior)

    def test_pdf_release_and_atomic_failure(self):
        original = self.folder / "talk.pptx"
        presentation("Visible page").save(original)
        pdf = self.folder / "pages.pdf"
        with slides.pymupdf.open() as doc:
            for text in ("Page A", "Page B"):
                doc.new_page(width=720, height=540).insert_text((50, 80), text, fontsize=30)
            doc.save(pdf)
        inputs = [("talk", original), ("pdf", pdf)]
        hashes = {str(path): slides.file_sha256(path) for _, path in inputs}
        with patch("subprocess.Popen", side_effect=AssertionError("发布不应启动外部渲染器")):
            receipt = slides.publish_room(inputs, self.out, hashes)
        self.assertEqual(len(receipt["sources"]["pdf"]["pages"]), 2)
        self.assertEqual(
            [
                (item["source_page"], item["output_page"])
                for item in receipt["sources"]["pdf"]["manual_review"]
            ],
            [(1, 2), (2, 3)],
        )
        self.assertEqual(len(slides.Presentation(self.out).slides), 3)
        with (
            patch.object(
                slides, "verify_originals", side_effect=slides.FidelityError("different source content")
            ),
            self.assertRaisesRegex(slides.FidelityError, "different source content"),
        ):
            slides.publish_room(inputs, self.out, hashes)
        self.assertEqual(slides.file_sha256(self.out), receipt["sha256"])
        self.assertTrue(slides.receipt_matches(receipt, receipt["inputs"], self.out))
        self.assertFalse(slides.receipt_matches({}, receipt["inputs"], self.out))
        self.assertFalse(slides.receipt_matches(dict(receipt, sha256="changed"), receipt["inputs"], self.out))
        self.assertFalse(list(self.folder.glob(".verify-*")))

    def test_real_wps_chart_extension_roundtrip(self):
        path = next(Path("AI Infra & LLM Serving").glob("1430-*.pptx"), None)
        if path is None:
            self.skipTest("WPS 图表样本不在当前目录")
        inventory, graph = slides.package_inventory(path)
        source = slides.read_deck(path, inventory, graph)
        original_charts = {
            name: digest for name, (ctype, digest) in inventory.items() if name.startswith("ppt/charts/chart")
        }
        self.assertTrue(
            slides.merge_room(
                [("base", source), ("wps-chart", slides.read_deck(path, inventory, graph))], self.out
            )
        )
        result, _ = slides.package_inventory(self.out)
        self.assertGreaterEqual(
            sum(
                1
                for name, (_, digest) in result.items()
                if name.startswith("ppt/charts/chart") and digest in original_charts.values()
            ),
            len(original_charts),
        )

    def test_orphan_media_is_copied_with_original_hash(self):
        path = next(Path("AI Observability & Reliability").glob("1600-*.pptx"), None)
        if path is None:
            self.skipTest("Knsight 样本不在当前目录")
        inventory, graph = slides.package_inventory(path)
        source = slides.read_deck(path, inventory, graph)
        reachable = {str(part.partname).lstrip("/") for part in source.part.package.iter_parts()}
        orphaned = {name for name in inventory if name.startswith("ppt/media/") and name not in reachable}
        self.assertEqual(len(orphaned), 24)
        self.assertTrue(
            slides.merge_room(
                [("base", source), ("knsight", slides.read_deck(path, inventory, graph))], self.out
            )
        )
        result, _ = slides.package_inventory(self.out)
        result_hashes = {digest for name, (_, digest) in result.items() if name.startswith("ppt/media/")}
        for name in orphaned:
            self.assertIn(inventory[name][1], result_hashes)


if __name__ == "__main__":
    unittest.main()
