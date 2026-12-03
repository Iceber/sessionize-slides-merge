"""Assemble native slides and verify source fidelity before atomic publication."""

import base64
import collections
import copy
import hashlib
import io
import itertools
import posixpath
import re
import tempfile
import uuid
import zipfile
from pathlib import Path

import pymupdf
from lxml import etree
from opc_audit import PRES_PROPS_TYPE, READONLY_TAG, FidelityError, package_inventory
from pptx import Presentation
from pptx.opc.constants import CONTENT_TYPE as CT
from pptx.opc.constants import RELATIONSHIP_TARGET_MODE as RTM
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part, PartFactory, XmlPart, _Relationship
from pptx.opc.packuri import PackURI
from pptx.oxml import element_class_lookup
from pptx.oxml.ns import qn
from pptx.package import Package

PDF_RENDER_DPI = 300
EMU_PER_POINT = 12700
MERGE_POLICY = "audited-playback-4-manual-review"

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
P14 = "{http://schemas.microsoft.com/office/powerpoint/2010/main}"
SECTION_EXT_URI = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"

SCALED_TYPES = {CT.PML_SLIDE, CT.PML_SLIDE_LAYOUT, CT.PML_SLIDE_MASTER, CT.DML_CHART}
_RUN_ATTRS = ("sz", "spc")
_PARA_ATTRS = ("marL", "marR", "indent", "defTabSz")
_LINE_TAGS = ("ln", "lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr", "uLn")
_PARA_TAGS = ("pPr", "defPPr", *(f"lvl{n}pPr" for n in range(1, 10)))
SCALED_ATTRS = {
    A + tag: attrs
    for tags, attrs in (
        (("off", "chOff"), ("x", "y")),
        (("ext", "chExt"), ("cx", "cy")),
        (_LINE_TAGS, ("w",)),
        (("rPr", "defRPr", "endParaRPr"), _RUN_ATTRS),
        (_PARA_TAGS, _PARA_ATTRS),
        (("spcPts", "buSzPts"), ("val",)),
        (("tab",), ("pos",)),
        (("bodyPr",), ("lIns", "tIns", "rIns", "bIns")),
        (("gridCol",), ("w",)),
        (("tr",), ("h",)),
        (("tcPr",), ("marL", "marR", "marT", "marB")),
        (("outerShdw", "innerShdw", "reflection"), ("blurRad", "dist")),
        (("glow", "softEdge"), ("rad",)),
    )
    for tag in tags
}
DEFAULT_INSETS = {"lIns": 91440, "tIns": 45720, "rIns": 91440, "bIns": 45720}
DEFAULT_CELL_MARGINS = {"marL": 91440, "marT": 45720, "marR": 91440, "marB": 45720}

# schema 规定的子元素顺序；同一元组内的元素互斥
RUN_ORDER = (
    ("ln",),
    ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"),
    ("effectLst", "effectDag"),
    ("highlight",),
    ("uLnTx", "uLn"),
    ("uFillTx", "uFill"),
    ("latin",),
    ("ea",),
    ("cs",),
    ("sym",),
    ("hlinkClick",),
    ("hlinkMouseOver",),
    ("rtl",),
    ("extLst",),
)
PARA_ORDER = (
    ("lnSpc",),
    ("spcBef",),
    ("spcAft",),
    ("buClrTx", "buClr"),
    ("buSzTx", "buSzPct", "buSzPts"),
    ("buFontTx", "buFont"),
    ("buNone", "buAutoNum", "buChar", "buBlip"),
    ("tabLst",),
    ("defRPr",),
    ("extLst",),
)
LEVEL_TAGS = [f"{A}lvl{n}pPr" for n in range(1, 10)]
LIST_ORDER = (("defPPr",), *((f"lvl{n}pPr",) for n in range(1, 10)), ("extLst",))
CHILD_ORDER = {A + "defRPr": RUN_ORDER, **dict.fromkeys(LEVEL_TAGS, PARA_ORDER)}


def file_sha256(path):
    with path.open("rb") as file:
        return hashlib.file_digest(file, "sha256").hexdigest()


def alloc_partname(partname, used):
    prefix, _, ext = re.fullmatch(r"(.*?)(\d*)(\.[^./]+)?", partname).groups()
    index = 1
    while (name := f"{prefix}{index}{ext or ''}") in used:
        index += 1
    used.add(name)
    return PackURI(name)


def master_id_counter(prs):
    """母版与版式共用同一 ID 空间（>= 2^31），合并后必须全局唯一。"""
    elements = list(prs.part._element.iter(P + "sldMasterId"))
    for master in prs.slide_masters:
        elements += master.element.iter(P + "sldLayoutId")
    ids = [int(e.get("id")) for e in elements if e.get("id")]
    return itertools.count(max([2147483647, *ids]) + 1)


def load_part(partname, content_type, package, data):
    cls = PartFactory.part_type_for.get(content_type, Part)
    if issubclass(cls, XmlPart):
        parser = etree.XMLParser(remove_blank_text=False, resolve_entities=False, no_network=True)
        parser.set_element_class_lookup(element_class_lookup)
        return cls(partname, content_type, package, etree.fromstring(data, parser))
    return cls.load(partname, content_type, package, data)


def read_deck(path, inventory, graph):
    package = Package(str(path))
    with zipfile.ZipFile(path) as archive:
        parts = {
            name: load_part(PackURI("/" + name), content_type, package, archive.read(name))
            for name, (content_type, _) in inventory.items()
        }
    for name, edges in graph.items():
        owner = parts[name] if name else package
        base = owner.partname.baseURI if name else "/"
        for key, (kind, external, target) in edges.items():
            owner._rels._rels[key] = _Relationship(
                base,
                key,
                kind,
                RTM.EXTERNAL if external else RTM.INTERNAL,
                target if external else parts[target],
            )
    document = package.main_document_part
    if document.content_type != CT.PML_PRESENTATION_MAIN:
        raise FidelityError(f"{path}: 不支持的演示文稿类型 {document.content_type}")
    package._source_parts = parts
    return document.presentation


def package_parts(package):
    return getattr(
        package, "_source_parts", {str(part.partname).lstrip("/"): part for part in package.iter_parts()}
    )


class PartImporter:
    def __init__(self, dest, used):
        self.package = dest.part.package
        self.used = used
        self.used.update(str(part.partname) for part in self.package.iter_parts())
        self.clones = {}
        self.table_style_remap = {}
        self.author_remap = {}

    def reuse(self, source, existing):
        if source in self.clones:
            if self.clones[source] is not existing:
                raise FidelityError(f"资源映射冲突：{source.partname}")
            return
        self.clones[source] = existing
        for rel in source.rels.values():
            if not rel.is_external:
                self.reuse(rel.target_part, existing.related_part(rel.rId))

    def copy(self, part):
        if part in self.clones:
            return self.clones[part]
        cloned = load_part(
            alloc_partname(part.partname, self.used), part.content_type, self.package, part.blob
        )
        self.clones[part] = cloned
        for rel in part.rels.values():
            if rel.is_external:
                target, mode = rel.target_ref, RTM.EXTERNAL
            else:
                target = self.copy(rel.target_part)
                mode = RTM.INTERNAL
            cloned.rels._rels[rel.rId] = _Relationship(
                cloned.partname.baseURI, rel.rId, rel.reltype, mode, target
            )
        return cloned


def resource_signature(part, ancestors=()):
    if part in ancestors:
        return ("cycle", ancestors.index(part))
    return (
        part.content_type,
        hashlib.sha256(part.blob).digest(),
        tuple(
            sorted(
                (
                    rel.rId,
                    rel.reltype,
                    rel.is_external,
                    rel.target_ref
                    if rel.is_external
                    else resource_signature(rel.target_part, (*ancestors, part)),
                )
                for rel in part.rels.values()
            )
        ),
    )


def prepare_playback(prs):
    package = prs.part.package
    inventory = package_parts(package)
    before = set(package.iter_parts())
    registration = prs.part._element.find(P + "handoutMasterIdLst")
    if registration is not None:
        prs.part._element.remove(registration)
    for rel in list(prs.part.rels.values()):
        if rel.reltype in (RT.HANDOUT_MASTER, RT.PRINTER_SETTINGS):
            prs.part.rels.pop(rel.rId)
    used_notes_masters = {
        edge.target_part
        for owner in package.iter_parts()
        if owner is not prs.part
        for edge in owner.rels.values()
        if not edge.is_external and edge.reltype == RT.NOTES_MASTER
    }
    for rel in list(prs.part.rels.values()):
        if rel.reltype == RT.NOTES_MASTER and rel.target_part not in used_notes_masters:
            for entry in prs.part._element.findall(f"{P}notesMasterIdLst/{P}notesMasterId"):
                if entry.get(qn("r:id")) == rel.rId:
                    parent = entry.getparent()
                    parent.remove(entry)
                    if not len(parent):
                        prs.part._element.remove(parent)
            prs.part.rels.pop(rel.rId)
    print_only = before.difference(package.iter_parts())
    package._source_parts = {name: part for name, part in inventory.items() if part not in print_only}
    return sorted(str(part.partname).lstrip("/") for part in print_only)


def merge_comment_authors(dest, src, importer):
    source = next((rel for rel in src.part.rels.values() if rel.reltype == RT.COMMENT_AUTHORS), None)
    if source is None:
        return
    current = next((rel for rel in dest.part.rels.values() if rel.reltype == RT.COMMENT_AUTHORS), None)
    if current is None:
        dest.part.relate_to(importer.copy(source.target_part), source.reltype)
        return
    authors = etree.fromstring(current.target_part.blob)
    next_id = max((int(author.get("id")) for author in authors), default=-1) + 1
    remap = {}
    for author in etree.fromstring(source.target_part.blob):
        old_id = author.get("id")
        if author.tag != P + "cmAuthor" or old_id in remap or old_id is None:
            raise ValueError("无法识别或重复的批注作者记录")
        remap[old_id] = str(next_id)
        author.set("id", str(next_id))
        authors.append(author)
        next_id += 1
    current.target_part.blob = etree.tostring(authors, encoding="UTF-8", xml_declaration=True)
    importer.clones[source.target_part] = current.target_part
    importer.author_remap = remap
    for source_part, cloned in importer.clones.items():
        if source_part.content_type != CT.PML_COMMENTS:
            continue
        comments = etree.fromstring(source_part.blob)
        for comment in comments.iter(P + "cm"):
            comment.set("authorId", remap[comment.get("authorId")])
        cloned.blob = etree.tostring(comments, encoding="UTF-8", xml_declaration=True)


def merge_custom_shows(dest, src, importer):
    source = src.part._element.find(P + "custShowLst")
    if source is None:
        return
    target = dest.part._element.find(P + "custShowLst")
    if target is None:
        target = etree.Element(source.tag)
        dest.part._element.insert_element_before(
            target,
            "p:photoAlbum",
            "p:custDataLst",
            "p:kinsoku",
            "p:defaultTextStyle",
            "p:modifyVerifier",
            "p:extLst",
        )
    for show in source:
        if any(item.get("name") == show.get("name") or item.get("id") == show.get("id") for item in target):
            raise ValueError(f"自定义放映名称或 ID 冲突：{show.get('name')}")
        cloned = copy.deepcopy(show)
        for entry in cloned.iter(P + "sld"):
            slide = src.part.related_part(entry.get(qn("r:id")))
            entry.set(qn("r:id"), dest.part.relate_to(importer.clones[slide], RT.SLIDE))
        target.append(cloned)


def compare_document_settings(dest, src):
    def profile(prs):
        root = prs.part._element
        domain = {
            P + name
            for name in (
                "sldMasterIdLst",
                "notesMasterIdLst",
                "handoutMasterIdLst",
                "sldIdLst",
                "sldSz",
                "embeddedFontLst",
                "custShowLst",
                "extLst",
            )
        }
        result = {
            tag: value
            for tag, value in root.attrib.items()
            if tag not in ("embedTrueTypeFonts", "saveSubsetFonts", "autoCompressPictures")
        }
        for node in root:
            if node.tag not in domain:
                if node.tag not in {P + name for name in ("notesSz", "defaultTextStyle", "kinsoku")}:
                    raise FidelityError(f"未验证的演示文稿全局节点：{node.tag}")
                if node.tag not in (P + "defaultTextStyle", P + "notesSz"):
                    result[node.tag] = etree.tostring(node, method="c14n", exclusive=True)
        for ext in root.iterfind(f"{P}extLst/{P}ext"):
            if ext.get("uri") not in (
                SECTION_EXT_URI,
                "{EFAFB233-063F-42B5-8137-9DF3F51BA10A}",
                "{2D200454-40CA-4A62-9FC3-DE9A4176ACB9}",
            ):
                result["extension:" + ext.get("uri")] = etree.tostring(ext, method="c14n", exclusive=True)
        return result

    first, second = profile(dest), profile(src)
    conflicts = sorted(key for key in first.keys() | second.keys() if first.get(key) != second.get(key))
    if conflicts:
        raise FidelityError(
            "全局设置无法同时生效："
            + ", ".join(key.split("/")[-1].split("}")[-1] or key for key in conflicts)
        )
    for key in ("embedTrueTypeFonts", "saveSubsetFonts"):
        if src.part._element.get(key) in ("1", "true"):
            dest.part._element.set(key, "1")
    if src.part._element.get("autoCompressPictures") in ("0", "false"):
        dest.part._element.set("autoCompressPictures", "0")


def readonly_setting(properties):
    return properties.find(f"{P}extLst/{P}ext/{READONLY_TAG}")


def recommends_readonly(setting):
    return setting.get("val").strip() in ("1", "true")


def merge_presentation_properties(dest, src, importer):
    source = next((rel.target_part for rel in src.part.rels.values() if rel.reltype == RT.PRES_PROPS), None)
    if source is None:
        return
    target_rel = next((rel for rel in dest.part.rels.values() if rel.reltype == RT.PRES_PROPS), None)
    if target_rel is None:
        target = importer.copy(source)
        dest.part.relate_to(target, RT.PRES_PROPS)
    else:
        target = target_rel.target_part
        base = etree.fromstring(target.blob)
        incoming = etree.fromstring(source.blob)
        base_show, source_show = base.find(P + "showPr"), incoming.find(P + "showPr")
        if base_show is None and source_show is not None:
            base_show = copy.deepcopy(source_show)
            base.insert(0, base_show)
        elif base_show is not None and source_show is not None:
            for name, value in source_show.attrib.items():
                previous = base_show.get(name)
                if previous is not None and previous != value:
                    raise FidelityError(f"无法合并互相冲突的放映设置：{name}={previous}/{value}")
                base_show.set(name, value)
            names = {etree.QName(child).localname for child in base_show}
            incoming_names = {etree.QName(child).localname for child in source_show}
            modes = (names & {"present", "win"}) | (incoming_names & {"present", "win"})
            if len(modes) > 1:
                raise FidelityError(f"无法合并互相冲突的播放窗口模式：{sorted(modes)}")
            ranges = (names & {"sldAll", "sldRg", "custShow"}) | (
                incoming_names & {"sldAll", "sldRg", "custShow"}
            )
            if len(ranges) > 1:
                raise FidelityError(f"无法合并互相冲突的放映范围：{sorted(ranges)}")
            for child in source_show:
                local = etree.QName(child).localname
                previous = next((item for item in base_show if etree.QName(item).localname == local), None)
                if previous is None:
                    base_show.append(copy.deepcopy(child))
                elif canonical(previous) != canonical(child):
                    if local == "extLst":
                        known = {item.get("uri"): item for item in previous}
                        for item in child:
                            old = known.get(item.get("uri"))
                            if old is None:
                                previous.append(copy.deepcopy(item))
                            elif canonical(old) != canonical(item):
                                raise FidelityError(f"放映扩展冲突：{item.get('uri')}")
                    elif local == "penClr":
                        raise FidelityError("放映激光笔颜色冲突")
                    else:
                        raise FidelityError(f"放映设置冲突：{local}")
        colors, source_colors = base.find(P + "clrMru"), incoming.find(P + "clrMru")
        if source_colors is not None:
            if colors is None:
                colors = etree.Element(P + "clrMru")
                extensions = base.find(P + "extLst")
                if extensions is None:
                    base.append(colors)
                else:
                    extensions.addprevious(colors)
            known = {canonical(item) for item in colors}
            for item in source_colors:
                if canonical(item) not in known:
                    colors.append(copy.deepcopy(item))
        setting = readonly_setting(incoming)
        if setting is not None:
            previous = readonly_setting(base)
            if previous is None:
                extensions = base.find(P + "extLst")
                if extensions is None:
                    extensions = etree.SubElement(base, P + "extLst")
                extensions.append(copy.deepcopy(setting.getparent()))
            elif recommends_readonly(setting):
                previous.set("val", "1")
        target.blob = etree.tostring(base, encoding="UTF-8", xml_declaration=True)
    importer.clones[source] = target


def verify_presentation_properties(source_bytes, result_bytes):
    source, result = etree.fromstring(source_bytes), etree.fromstring(result_bytes)
    setting = readonly_setting(source)
    if setting is not None:
        merged = readonly_setting(result)
        if merged is None or (recommends_readonly(setting) and not recommends_readonly(merged)):
            raise FidelityError("合并稿缺失来源 readonlyRecommended 设置")
    source_show, result_show = source.find(P + "showPr"), result.find(P + "showPr")
    if source_show is not None:
        if result_show is None or any(
            result_show.get(key) != value for key, value in source_show.attrib.items()
        ):
            raise FidelityError("演示文稿级放映属性没有保留来源设置")
        for child in source_show:
            local = etree.QName(child).localname
            previous = next((item for item in result_show if etree.QName(item).localname == local), None)
            if previous is None:
                raise FidelityError(f"放映设置缺失：{local}")
            if local == "extLst":
                result_ext = {item.get("uri"): item for item in previous}
                if any(
                    item.get("uri") not in result_ext
                    or canonical(result_ext[item.get("uri")]) != canonical(item)
                    for item in child
                ):
                    raise FidelityError("放映扩展没有完整保留")
            elif canonical(previous) != canonical(child):
                raise FidelityError(f"放映设置没有保留来源定义：{local}")
    source_colors, result_colors = source.find(P + "clrMru"), result.find(P + "clrMru")
    if source_colors is not None and (
        result_colors is None
        or not {canonical(item) for item in source_colors} <= {canonical(item) for item in result_colors}
    ):
        raise FidelityError("最近使用的颜色记录未完整保留")


def map_global_fallbacks(dest, src, importer):
    merge_presentation_properties(dest, src, importer)
    merge_presentation_guides(dest, src)
    for kind in (RT.VIEW_PROPS, RT.THEME):
        source = next((rel for rel in src.part.rels.values() if rel.reltype == kind), None)
        if source is None:
            continue
        existing = next((rel for rel in dest.part.rels.values() if rel.reltype == kind), None)
        if existing is None:
            target = importer.copy(source.target_part)
            dest.part.relate_to(target, kind)
        else:
            target = existing.target_part
            if kind == RT.THEME:
                masters = [master.part for master in src.slide_masters]
                if any(
                    not any(rel.reltype == RT.THEME for rel in master.rels.values()) for master in masters
                ):
                    raise FidelityError("源文稿存在使用 presentation 根主题的母版，根主题不同不能无损合并")
                importer.copy(source.target_part)
                continue
            else:
                importer.reuse(source.target_part, target)
        importer.clones[source.target_part] = target


def merge_presentation_guides(dest, src):
    uri = "{EFAFB233-063F-42B5-8137-9DF3F51BA10A}"
    source = next(
        (ext for ext in src.part._element.iterfind(f"{P}extLst/{P}ext") if ext.get("uri") == uri), None
    )
    if source is None:
        return
    target = next(
        (ext for ext in dest.part._element.iterfind(f"{P}extLst/{P}ext") if ext.get("uri") == uri), None
    )
    if target is None:
        extensions = dest.part._element.find(P + "extLst")
        if extensions is None:
            extensions = etree.SubElement(dest.part._element, P + "extLst")
        target = copy.deepcopy(source)
        extensions.append(target)
        return
    source_lists, target_lists = list(source), list(target)
    if any(etree.QName(node).localname != "sldGuideLst" for node in source_lists + target_lists):
        raise FidelityError("未知的演示稿指南扩展结构")
    if not source_lists:
        return
    if not target_lists:
        target.extend(copy.deepcopy(source_lists))
        return
    guides = target_lists[0]
    existing = {guide.get("id"): guide for guide in guides}
    next_id = max((int(value) for value in existing if value and value.isdecimal()), default=0) + 1
    for guide in source_lists[0]:
        old_id = guide.get("id")
        prior = existing.get(old_id)
        if prior is not None and canonical(prior) == canonical(guide):
            continue
        cloned = copy.deepcopy(guide)
        if prior is not None:
            while str(next_id) in existing:
                next_id += 1
            cloned.set("id", str(next_id))
            next_id += 1
        guides.append(cloned)
        existing[cloned.get("id")] = cloned


def import_fonts(dest, src, importer):
    source = src.part._element.find(P + "embeddedFontLst")
    if source is None:
        return
    root = dest.part._element
    fonts = root.find(P + "embeddedFontLst")
    if fonts is None:
        fonts = etree.Element(P + "embeddedFontLst")
        root.insert_element_before(
            fonts,
            "p:custShowLst",
            "p:photoAlbum",
            "p:custDataLst",
            "p:kinsoku",
            "p:defaultTextStyle",
            "p:modifyVerifier",
            "p:extLst",
        )
    root.set("embedTrueTypeFonts", "1")
    existing = {entry.find(P + "font").get("typeface").casefold(): entry for entry in fonts}
    for entry in source:
        definition = entry.find(P + "font")
        name = definition.get("typeface").casefold()
        target = existing.get(name)
        if target is None:
            target = etree.SubElement(fonts, entry.tag, entry.attrib)
            target.append(copy.deepcopy(definition))
            existing[name] = target
        elif target.find(P + "font").attrib != definition.attrib:
            raise ValueError(f"字体定义冲突：{name}")
        for face in entry:
            if face is definition:
                continue
            if face.tag not in {P + style for style in ("regular", "bold", "italic", "boldItalic")}:
                raise ValueError(f"不支持的字体记录：{name} {face.tag}")
            rel = src.part.rels[face.get(qn("r:id"))]
            if (
                rel.reltype != RT.FONT
                or rel.is_external
                or rel.target_part.rels
                or not str(rel.target_part.partname).lower().endswith(".fntdata")
            ):
                raise FidelityError(f"未验证的嵌入字体编码或关系：{name}")
            previous = target.find(face.tag)
            if previous is not None:
                previous_part = dest.part.related_part(previous.get(qn("r:id")))
                if (
                    previous_part.blob != rel.target_part.blob
                    or previous_part.content_type != rel.target_part.content_type
                ):
                    raise ValueError(f"同名字形数据冲突：{name} {etree.QName(face).localname}")
                importer.reuse(rel.target_part, previous_part)
                continue
            cloned = copy.deepcopy(face)
            cloned.set(qn("r:id"), dest.part.relate_to(importer.copy(rel.target_part), rel.reltype))
            order = [P + style for style in ("font", "regular", "bold", "italic", "boldItalic")]
            index = next(
                (
                    index
                    for index, child in enumerate(target)
                    if order.index(child.tag) > order.index(face.tag)
                ),
                len(target),
            )
            target.insert(index, cloned)


def import_deck(dest, src, used, master_ids):
    importer = PartImporter(dest, used)
    compare_document_settings(dest, src)
    import_fonts(dest, src, importer)
    shared = {
        RT.PRES_PROPS,
        RT.VIEW_PROPS,
        RT.PRINTER_SETTINGS,
        RT.THEME,
        RT.COMMENT_AUTHORS,
        RT.TABLE_STYLES,
        RT.FONT,
    }
    global_parts = {rel.target_part for rel in src.part.rels.values() if rel.reltype in shared}
    map_global_fallbacks(dest, src, importer)
    for part in package_parts(src.part.package).values():
        if part is not src.part and part not in global_parts and str(part.partname).startswith("/ppt/"):
            importer.copy(part)

    presentation = dest.part._element
    slide_id_list = presentation.get_or_add_sldIdLst()
    slide_ids = []
    for slide_id in src.part._element.get_or_add_sldIdLst():
        slide_part = importer.copy(src.part.related_part(slide_id.rId))
        slide_ids.append(slide_id_list.add_sldId(dest.part.relate_to(slide_part, RT.SLIDE)).id)

    master_id_list = presentation.get_or_add_sldMasterIdLst()
    for master in src.slide_masters:
        importer.copy(master.part)
    merge_comment_authors(dest, src, importer)
    merge_custom_shows(dest, src, importer)
    for part, cloned in importer.clones.items():
        if part.content_type != CT.PML_SLIDE_MASTER:
            continue
        entry = etree.SubElement(master_id_list, P + "sldMasterId")
        entry.set("id", str(next(master_ids)))
        entry.set(qn("r:id"), dest.part.relate_to(cloned, RT.SLIDE_MASTER))
        for layout_id in cloned._element.iter(P + "sldLayoutId"):
            layout_id.set("id", str(next(master_ids)))

    import_table_styles(dest, src, importer)
    return importer.clones, slide_ids, importer.table_style_remap, importer.author_remap


def import_table_styles(dest, src, importer):
    def styles_part(prs):
        return next(
            (rel.target_part for rel in prs.part.rels.values() if rel.reltype == RT.TABLE_STYLES), None
        )

    dest_part, src_part = styles_part(dest), styles_part(src)
    if src_part is None:
        return
    if dest_part is None:
        dest.part.relate_to(importer.copy(src_part), RT.TABLE_STYLES)
        importer.table_style_remap = {
            style.get("styleId"): style.get("styleId") for style in etree.fromstring(src_part.blob)
        }
        return
    if src_part.rels or dest_part.rels:
        raise FidelityError("表格样式含独立关系，不能仅复制 XML")
    dest_root, src_root = etree.fromstring(dest_part.blob), etree.fromstring(src_part.blob)
    importer.clones[src_part] = dest_part
    importer.clones[src_part] = dest_part
    known = {style.get("styleId"): style for style in dest_root}
    remap = {}
    for style in src_root:
        key = style.get("styleId")
        if style.tag != A + "tblStyle" or not key or key in remap:
            raise FidelityError(f"无法安全迁移表格样式 {key}")
        new_key = key
        if key in known:
            if etree.tostring(known[key], method="c14n", exclusive=True) == etree.tostring(
                style, method="c14n", exclusive=True
            ):
                remap[key] = key
                continue
            new_key = "{" + str(uuid.uuid4()).upper() + "}"
        remap[key] = new_key
        style.set("styleId", new_key)
        dest_root.append(style)
        known[new_key] = style
    dest_part.blob = etree.tostring(dest_root, xml_declaration=True, encoding="UTF-8", standalone=True)
    importer.table_style_remap = remap
    importer.table_style_remap = remap
    for cloned in importer.clones.values():
        if cloned.content_type not in SCALED_TYPES:
            continue
        for table in cloned._element.iter(A + "tbl"):
            props = table.find(A + "tblPr")
            if props is None:
                props = etree.Element(A + "tblPr")
                table.insert(0, props)
            key = props.find(A + "tableStyleId")
            if key is None and props.find(A + "tableStyle") is None and src_root.get("def"):
                key = etree.Element(A + "tableStyleId")
                props.insert(0, key)
                key.text = src_root.get("def")
            if key is not None and key.text in remap:
                key.text = remap[key.text]


def free_text_bodies(root):
    """非占位符形状的 txBody：其文本属性不经版式/母版继承。"""
    for shape in root.iter(P + "sp"):
        body = shape.find(P + "txBody")
        if body is not None and shape.find(f"{P}nvSpPr/{P}nvPr/{P}ph") is None:
            yield body


def scale_lengths(root, scale):
    if scale == 1:
        return
    # 缺省内边距是绝对长度，先显式写出才能随内容一起缩放
    insets = [(body.find(A + "bodyPr"), DEFAULT_INSETS) for body in free_text_bodies(root)]
    for cell in root.iter(A + "tc"):
        cell_props = cell.find(A + "tcPr")
        if cell_props is None:
            cell_props = etree.SubElement(cell, A + "tcPr")
            cell.insert(len(cell.findall(A + "txBody")), cell_props)
        insets.append((cell_props, DEFAULT_CELL_MARGINS))
    for element, defaults in insets:
        for attr, value in defaults.items():
            if element is not None and attr not in element.attrib:
                element.set(attr, str(value))

    for element in root.iter(*SCALED_ATTRS):
        for attr in SCALED_ATTRS[element.tag]:
            value = element.get(attr)
            if value is not None:
                scaled = round(int(value) * scale)
                element.set(attr, str(max(scaled, 100) if attr == "sz" else scaled))


def default_text_levels(prs, scale=1):
    """演示文稿级 defaultTextStyle 的各级段落属性（缩放后的副本），以 lvlNpPr 标签为键。"""
    style = prs.part._element.find(P + "defaultTextStyle")
    if style is None:
        return {}
    style = copy.deepcopy(style)
    scale_lengths(style, scale)
    return {level.tag: level for level in style if level.tag in LEVEL_TAGS}


def fill_missing(target, attrib, children, order):
    """用默认值补齐 target 未设置的属性与子元素；target 已有的设置优先。"""
    for key, value in attrib.items():
        if key not in target.attrib:
            target.set(key, value)
    rank = {A + tag: index for index, group in enumerate(order) for tag in group}
    for child in children:
        index = rank.get(child.tag)
        if index is None:
            continue
        own = next((e for e in target if rank.get(e.tag) == index), None)
        if own is None:
            following = next((e for e in target if rank.get(e.tag, -1) > index), None)
            if following is None:
                target.append(copy.deepcopy(child))
            else:
                following.addprevious(copy.deepcopy(child))
        elif own.tag == child.tag and child.tag in CHILD_ORDER:
            fill_missing(own, child.attrib, child, CHILD_ORDER[child.tag])


def inherit_text_defaults(root, levels):
    """非占位符文本框与表格文字的默认样式继承自演示文稿级 defaultTextStyle，换底稿后会丢失，需写入各自的 lstStyle。"""
    if not levels:
        return
    # 单元格的字体/颜色/粗斜体由表格样式决定，不能被 lstStyle 覆盖
    cell_levels = copy.deepcopy(levels)
    for run_props in (level.find(A + "defRPr") for level in cell_levels.values()):
        if run_props is not None:
            del run_props[:]
            for attr in ("b", "i"):
                run_props.attrib.pop(attr, None)

    targets = [(body, levels) for body in free_text_bodies(root)]
    targets += [(body, cell_levels) for body in root.iter(A + "txBody")]
    for body, defaults in targets:
        used = set()
        for paragraph in body.findall(A + "p"):
            para_props = paragraph.find(A + "pPr")
            used.add(LEVEL_TAGS[int(para_props.get("lvl", 0)) if para_props is not None else 0])
        children = [defaults[tag] for tag in LEVEL_TAGS if tag in used and tag in defaults]
        if not children:
            continue
        list_style = body.find(A + "lstStyle")
        if list_style is None:
            list_style = etree.SubElement(body, A + "lstStyle")
            body.insert(1, list_style)  # 紧跟 bodyPr
        fill_missing(list_style, {}, children, LIST_ORDER)


def canonical(element):
    return etree.tostring(element, method="c14n", exclusive=True)


def transform_canvas(root, scale, offset, levels):
    scale_lengths(root, scale)
    if any(offset):
        for shape in root.iterfind(f"{P}cSld/{P}spTree/*"):
            for xfrm in (f"{P}spPr/{A}xfrm", f"{P}grpSpPr/{A}xfrm", f"{P}xfrm"):
                position = shape.find(f"{xfrm}/{A}off")
                if position is not None:
                    for attr, delta in zip(("x", "y"), offset):
                        position.set(attr, str(int(position.get(attr)) + delta))
    inherit_text_defaults(root, levels)


def embedded_faces(prs):
    return {
        (entry.find(P + "font").get("typeface").casefold(), face.tag): hashlib.sha256(
            prs.part.related_part(face.get(qn("r:id"))).blob
        ).hexdigest()
        for entry in prs.part._element.iter(P + "embeddedFont")
        for face in entry
        if face.get(qn("r:id"))
    }


def referenced_definitions(prs, pages):
    def related(kind):
        rel = next((edge for edge in prs.part.rels.values() if edge.reltype == kind), None)
        return etree.fromstring(rel.target_part.blob) if rel else None

    styles = related(RT.TABLE_STYLES)
    default = styles.get("def") if styles is not None else None
    by_id = {}
    for style in styles if styles is not None else ():
        key = style.attrib.pop("styleId")
        by_id[key] = canonical(style)
    authors = related(RT.COMMENT_AUTHORS)
    author_by_id = {}
    for author in authors if authors is not None else ():
        key = author.attrib.pop("id")
        author_by_id[key] = canonical(author)
    definitions = []
    for part in pages:
        tables = []
        for table in part._element.iter(A + "tbl"):
            key = table.findtext(f"{A}tblPr/{A}tableStyleId", default, namespaces={})
            tables.append(by_id.get(key, key))
        comments = []
        for rel in part.rels.values():
            if rel.reltype == RT.COMMENTS:
                comments.extend(
                    author_by_id[item.attrib["authorId"]]
                    for item in etree.fromstring(rel.target_part.blob).iter(P + "cm")
                )
        definitions.append((tables, comments))
    return definitions


def reserve_builtin_styles(prs, builtins):
    part = next((rel.target_part for rel in prs.part.rels.values() if rel.reltype == RT.TABLE_STYLES), None)
    if part is None:
        return {}
    root = etree.fromstring(part.blob)
    remap = {}
    for style in root:
        key = style.get("styleId")
        if key in builtins:
            remap[key] = "{" + str(uuid.uuid4()).upper() + "}"
            style.set("styleId", remap[key])
    if remap:
        if root.get("def") in remap:
            root.set("def", remap[root.get("def")])
        part.blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        for owner in package_parts(prs.part.package).values():
            if owner.content_type in SCALED_TYPES:
                for reference in owner._element.iter(A + "tableStyleId"):
                    if reference.text in remap:
                        reference.text = remap[reference.text]
    return remap


def write_sections(prs, sections):
    presentation = prs.part._element
    ext_list = presentation.find(P + "extLst")
    if ext_list is None:
        ext_list = etree.SubElement(presentation, P + "extLst")
    for ext in ext_list.findall(P + "ext"):
        if ext.get("uri") == SECTION_EXT_URI:
            ext_list.remove(ext)
    ext = etree.SubElement(ext_list, P + "ext", uri=SECTION_EXT_URI)
    section_list = etree.SubElement(ext, P14 + "sectionLst", nsmap={"p14": P14[1:-1]})
    for name, slide_ids in sections:
        section = etree.SubElement(
            section_list, P14 + "section", name=name, id=f"{{{str(uuid.uuid4()).upper()}}}"
        )
        id_list = etree.SubElement(section, P14 + "sldIdLst")
        for slide_id in slide_ids:
            etree.SubElement(id_list, P14 + "sldId", id=str(slide_id))


def verify_merged(out_path, expected):
    """重新读取已保存的合并文件，核对各节页数与源文件一致；返回问题描述列表。expected: [(节名称, 源文件页数)]"""
    prs = read_deck(out_path, *package_inventory(out_path))
    presentation = prs.part._element
    slide_ids = list(presentation.get_or_add_sldIdLst())
    sections = [
        (section.get("name"), [entry.get("id") for entry in section.iter(P14 + "sldId")])
        for section in presentation.iter(P14 + "section")
    ]

    problems = []
    total = sum(count for _, count in expected)
    if len(slide_ids) != total:
        problems.append(f"总页数：源文件合计 {total} 页，合并后 {len(slide_ids)} 页")
    if [(name, len(ids)) for name, ids in sections] != expected:
        problems.append(
            f"节名、顺序或页数不符：期望 {expected}，实际 {[(name, len(ids)) for name, ids in sections]}"
        )
    if len({entry.id for entry in slide_ids}) != total or len({entry.rId for entry in slide_ids}) != total:
        problems.append("页面 ID 或页面关系不唯一")
    if [slide_id for _, ids in sections for slide_id in ids] != [str(slide_id.id) for slide_id in slide_ids]:
        problems.append("节划分与幻灯片顺序不一致，有页面不在任何节内或顺序错位")
    broken = sum(1 for slide_id in slide_ids if slide_id.rId not in prs.part.rels)
    if broken:
        problems.append(f"{broken} 页幻灯片的内容部件缺失")
    registered = {master.part for master in prs.slide_masters}
    ids = [entry.get("id") for entry in presentation.iter(P + "sldMasterId")]
    ids.extend(
        entry.get("id") for master in prs.slide_masters for entry in master.element.iter(P + "sldLayoutId")
    )
    if (
        None in ids
        or len(ids) != len(set(ids))
        or any(slide.slide_layout.slide_master.part not in registered for slide in prs.slides)
    ):
        problems.append("母版或版式 ID 重复、缺失或引用未注册的母版")
    return problems


def append_orphan_media(path, mappings):
    with zipfile.ZipFile(path, "r") as source:
        present = set(source.namelist())
        original_types = source.read("[Content_Types].xml")
        original_entries = [
            (entry.filename, source.read(entry), entry.compress_type)
            for entry in source.infolist()
            if entry.filename != "[Content_Types].xml"
        ]
        types = etree.fromstring(original_types)
        defaults = {
            entry.get("Extension").lower(): entry.get("ContentType")
            for entry in types
            if entry.tag.endswith("}Default")
        }
    additions = {}
    for mapping in mappings:
        for clone in mapping.values():
            name = str(clone.partname).lstrip("/")
            if name in present:
                continue
            media = name.startswith("ppt/media/") and clone.content_type.split("/", 1)[0] in (
                "image",
                "audio",
                "video",
            )
            fallback_theme = name.startswith("ppt/theme/") and clone.content_type.endswith(".theme+xml")
            if not (media or fallback_theme):
                raise FidelityError(f"不能安全保留无引用部件：{name} ({clone.content_type})")
            previous = additions.get(name)
            if previous is not None and (
                previous.content_type != clone.content_type or previous.blob != clone.blob
            ):
                raise FidelityError(f"孤立媒体部件名称冲突：{name}")
            additions[name] = clone
    if not additions:
        return
    types = etree.fromstring(original_types)
    for name, clone in additions.items():
        ext = name.rsplit(".", 1)[-1].lower()
        if defaults.get(ext) != clone.content_type:
            etree.SubElement(
                types,
                types[0].tag.replace("Default", "Override"),
                PartName="/" + name,
                ContentType=clone.content_type,
            )
    tmp = path.with_name(path.name + ".verified")
    with zipfile.ZipFile(tmp, "w", compression=zipfile.ZIP_DEFLATED) as output:
        output.writestr(
            "[Content_Types].xml",
            etree.tostring(types, xml_declaration=True, encoding="UTF-8", standalone=True),
        )
        for name, data, compression in original_entries:
            output.writestr(name, data, compress_type=compression)
        for name, clone in additions.items():
            output.writestr(name, clone.blob, compress_type=zipfile.ZIP_STORED)
    tmp.replace(path)


def receipt_matches(receipt, fingerprint, out_path):
    return (
        receipt.get("policy") == MERGE_POLICY
        and receipt.get("inputs") == fingerprint
        and out_path.is_file()
        and receipt.get("sha256") == file_sha256(out_path)
    )


def merge_room(decks, out_path, audit=None, interludes=()):
    """按输入顺序组装并验证候选文件，画布和底稿选择不改变节顺序。"""
    expected = [(name, len(prs.part._element.get_or_add_sldIdLst())) for name, prs in decks]
    if len({name for name, _ in expected}) != len(expected) or any(count == 0 for _, count in expected):
        raise FidelityError("节名称重复或源演示文稿没有页面")
    for name, prs in decks:
        root = prs.part._element
        record = audit[name] if audit is not None else {}
        origin = record.get("file", name)
        raw = root.get("strictFirstAndLastChars")
        value = raw.strip() if raw is not None else None
        if value not in (None, "true", "1", "false", "0"):
            raise FidelityError(f"{origin}: strictFirstAndLastChars 不是合法布尔值：{raw!r}")
        if value in (None, "true", "1") and "pdf_dpi" not in record:
            record["strictFirstAndLastChars"] = {"source": raw, "output": False}
            original = "缺省（true）" if raw is None else raw
            print(f"[换行设置调整] {origin}：strictFirstAndLastChars {original} -> false")
        root.set("strictFirstAndLastChars", "0")
        omitted = prepare_playback(prs)
        if audit is not None:
            audit[name]["print_only_parts"] = omitted
    sizes = [(prs.slide_width, prs.slide_height) for _, prs in decks]
    target = collections.Counter(sizes).most_common(1)[0][0]
    base_index = next(
        (
            index
            for index, (name, prs) in enumerate(decks)
            if sizes[index] == target and name not in interludes
        ),
        sizes.index(target),
    )
    dest = decks[base_index][1]
    base_ids = [entry.id for entry in dest.part._element.get_or_add_sldIdLst()]
    base_inventory = package_parts(dest.part.package)
    base_parts = list(base_inventory.values())
    originals = [source_snapshot(prs) for _, prs in decks]
    source_fonts = [embedded_faces(prs) for _, prs in decks]
    show_plans = [
        [
            (
                show.get("name"),
                show.get("id"),
                [
                    str(prs.part.related_part(entry.get(qn("r:id"))).partname).lstrip("/")
                    for entry in show.iter(P + "sld")
                ],
            )
            for show in prs.part._element.iter(P + "custShow")
        ]
        for _, prs in decks
    ]
    definitions = [
        row
        for _, prs in decks
        for row in referenced_definitions(
            prs, (prs.part.related_part(entry.rId) for entry in prs.part._element.get_or_add_sldIdLst())
        )
    ]
    builtins = {key for tables, _ in definitions for key in tables if isinstance(key, str)}
    reserved = [reserve_builtin_styles(prs, builtins) for _, prs in decks]
    dst_levels = default_text_levels(dest)
    used = {str(part.partname) for part in base_parts}
    master_ids = master_id_counter(dest)

    sections, mappings = [], []
    for index, ((name, src), size) in enumerate(zip(decks, sizes)):
        if index == base_index:
            parts = base_parts
            slide_ids = base_ids
            mapping = {part: part for part in parts}
            style_remap = {}
            author_remap = {}
        else:
            try:
                mapping, slide_ids, style_remap, author_remap = import_deck(dest, src, used, master_ids)
            except (ValueError, KeyError) as error:
                raise FidelityError(f"{name}：{error}") from error
            parts = list(mapping.values())
        style_remap.update(
            {key: style_remap.get(new_key, new_key) for key, new_key in reserved[index].items()}
        )
        source_pages = [
            str(src.part.related_part(entry.rId).partname)
            for entry in src.part._element.sldIdLst
            if index != base_index or entry.id in base_ids
        ]
        scale = min(target[0] / size[0], target[1] / size[1])
        offset = tuple(round((extent - source * scale) / 2) for extent, source in zip(target, size))
        levels = {
            tag: level
            for tag, level in default_text_levels(src, scale).items()
            if tag not in dst_levels or canonical(level) != canonical(dst_levels[tag])
        }
        mappings.append(
            (
                name,
                size,
                {str(original.partname).lstrip("/"): clone for original, clone in mapping.items()},
                source_pages,
                scale,
                offset,
                levels,
                style_remap,
                author_remap,
            )
        )
        for part in parts:
            if part.content_type in SCALED_TYPES:
                transform_canvas(part._element, scale, offset, levels)
        sections.append((name, slide_ids))
        note = "" if size == target else f"（{size[0]}x{size[1]} 缩放 {scale:.2f} 倍适配）"
        print(f"  {name} — {len(slide_ids)} 页{note}")

    dest.slide_width, dest.slide_height = target
    order = dest.part._element.get_or_add_sldIdLst()
    by_id = {entry.id: entry for entry in order}
    order[:] = []
    for _, ids in sections:
        for slide_id in ids:
            order.append(by_id[slide_id])
    write_sections(dest, sections)
    dest.part.rename_slide_parts([slide_id.rId for slide_id in dest.part._element.get_or_add_sldIdLst()])
    out_path.parent.mkdir(parents=True, exist_ok=True)
    dest.save(str(out_path))
    append_orphan_media(out_path, [mapping for _, _, mapping, *_ in mappings])

    problems = verify_merged(out_path, expected)
    actual_parts, actual_graph = package_inventory(out_path)
    saved = read_deck(out_path, actual_parts, actual_graph)
    if saved.part._element.get("strictFirstAndLastChars") not in ("false", "0"):
        raise FidelityError("合并稿没有保存统一换行设置 strictFirstAndLastChars=false")
    result_fonts = embedded_faces(saved)
    ordered_pages = [
        str(mapping[page.lstrip("/")].partname) for _, _, mapping, pages, *_ in mappings for page in pages
    ]
    if ordered_pages != [
        str(saved.part.related_part(entry.rId).partname) for entry in saved.part._element.sldIdLst
    ]:
        raise FidelityError("保存后的物理页序与来源页面映射不一致")
    saved_shows = {
        (show.get("name"), show.get("id")): [
            str(saved.part.related_part(entry.get(qn("r:id"))).partname) for entry in show.iter(P + "sld")
        ]
        for show in saved.part._element.iter(P + "custShow")
    }
    if (
        referenced_definitions(
            saved, (saved.part.related_part(entry.rId) for entry in saved.part._element.sldIdLst)
        )
        != definitions
    ):
        raise FidelityError("保存后页面使用的表格样式或批注作者与来源不同")
    for (
        name,
        size,
        mapping,
        source_pages,
        scale,
        offset,
        levels,
        style_remap,
        author_remap,
    ), original, fonts, shows in zip(mappings, originals, source_fonts, show_plans):
        for show_name, show_id, pages in shows:
            if saved_shows.get((show_name, show_id)) != [str(mapping[page].partname) for page in pages]:
                raise FidelityError(f"{name}: 自定义放映页面或顺序变化：{show_name}")
        if not fonts.items() <= result_fonts.items():
            raise FidelityError(f"{name}: 字体清单、字形关系或字体数据变化")
        for origin, cloned in mapping.items():
            target_name = str(cloned.partname).lstrip("/")
            if actual_parts.get(target_name) != (
                cloned.content_type,
                hashlib.sha256(cloned.blob).hexdigest(),
            ):
                problems.append(f"{name}: 序列化后部件类型或内容不符 {origin} -> {target_name}")
            expected_edges = {
                rel.rId: (
                    rel.reltype,
                    rel.is_external,
                    rel.target_ref if rel.is_external else str(rel.target_part.partname).lstrip("/"),
                )
                for rel in cloned.rels.values()
            }
            if expected_edges != actual_graph.get(target_name, {}):
                problems.append(f"{name}: 序列化后关系图不符 {origin} -> {target_name}")
        check_source_graph(
            name,
            original,
            mapping,
            actual_parts,
            actual_graph,
            scale,
            offset,
            levels,
            style_remap,
            author_remap,
            out_path,
        )
        if audit is not None:
            audit[name]["pages"] = [str(mapping[page.lstrip("/")].partname) for page in source_pages]
            audit[name]["parts"] = {origin: str(clone.partname) for origin, clone in mapping.items()}
            audit[name]["canvas"] = {"source": list(size), "target": list(target)}
            audit[name]["scale"] = scale
            audit[name]["offset"] = offset
    for problem in problems:
        print(f"  [校验失败] {problem}")
    if not problems:
        print(f"  [结构校验通过] 共 {sum(count for _, count in expected)} 页，分节、部件和引用已核对")
    return not problems


def source_snapshot(prs):
    snapshot = {}
    for part in package_parts(prs.part.package).values():
        if part is prs.part or not str(part.partname).startswith("/ppt/"):
            continue
        origin = str(part.partname).lstrip("/")
        if origin in snapshot:
            continue
        edges = {
            rel.rId: (
                rel.reltype,
                rel.is_external,
                rel.target_ref if rel.is_external else str(rel.target_part.partname).lstrip("/"),
            )
            for rel in part.rels.values()
        }
        snapshot[origin] = (
            part.content_type,
            part.blob if part.content_type.endswith("+xml") else hashlib.sha256(part.blob).hexdigest(),
            edges,
        )
    return snapshot


def check_source_graph(
    label, snapshot, mapping, actual, graph, scale, offset, levels, style_remap, author_remap, path
):
    def retained_tree(node):
        for element in node.iter():
            if element.tag in (P + "sldLayoutId", P + "cm"):
                element.attrib.pop("id" if element.tag == P + "sldLayoutId" else "authorId", None)
            if element.tag == A + "tableStyleId":
                element.text = None
        return canonical(node)

    with zipfile.ZipFile(path) as archive:
        for origin, (ctype, data, edges) in snapshot.items():
            if origin not in mapping:
                raise FidelityError(f"{label}: 源部件没有映射：{origin}")
            result = str(mapping[origin].partname).lstrip("/")
            if actual[result][0] != ctype:
                raise FidelityError(f"{label}: 部件类型变化：{origin}")
            if isinstance(data, str):
                if actual[result][1] != data:
                    raise FidelityError(f"{label}: 二进制内容变化：{origin}")
            else:
                before, after = etree.fromstring(data), etree.fromstring(archive.read(result))
                if ctype == PRES_PROPS_TYPE:
                    verify_presentation_properties(data, archive.read(result))
                    continue
                if origin in ("ppt/viewProps.xml",) or origin.startswith("ppt/printerSettings/"):
                    continue
                if origin.endswith("tableStyles.xml"):
                    actual_styles = {style.get("styleId"): style for style in after}
                    for style in before:
                        mapped = style_remap.get(style.get("styleId"), style.get("styleId"))
                        target = actual_styles.get(mapped)
                        if target is None:
                            raise FidelityError(f"{label}: 表格样式缺失：{style.get('styleId')}")
                        original, copied = copy.deepcopy(style), copy.deepcopy(target)
                        original.attrib.pop("styleId", None)
                        copied.attrib.pop("styleId", None)
                        if canonical(original) != canonical(copied):
                            raise FidelityError(f"{label}: 表格样式定义变化：{style.get('styleId')}")
                    continue
                if origin.endswith("commentAuthors.xml"):
                    result_authors = {author.get("id"): author for author in after}
                    for author in before:
                        mapped = author_remap.get(author.get("id"), author.get("id"))
                        original, copied = copy.deepcopy(author), copy.deepcopy(result_authors[mapped])
                        original.attrib.pop("id", None)
                        copied.attrib.pop("id", None)
                        if canonical(original) != canonical(copied):
                            raise FidelityError(f"{label}: 批注作者资料变化：{author.get('id')}")
                    continue
                if ctype in SCALED_TYPES:
                    transform_canvas(before, scale, offset, levels)
                    for source_table, result_table in zip(
                        before.iter(A + "tbl"), after.iter(A + "tbl"), strict=True
                    ):
                        source_props, result_props = (
                            source_table.find(A + "tblPr"),
                            result_table.find(A + "tblPr"),
                        )
                        if result_props is not None and (
                            source_props is None or source_props.find(A + "tableStyleId") is None
                        ):
                            inserted = result_props.find(A + "tableStyleId")
                            if inserted is not None:
                                result_props.remove(inserted)
                            if source_props is None and not len(result_props) and not result_props.attrib:
                                result_table.remove(result_props)
                if retained_tree(before) != retained_tree(after):
                    raise FidelityError(f"{label}: 没有获准的 XML 内容差异：{origin} -> {result}")
            expected = {
                key: (kind, external, dest if external else str(mapping[dest].partname).lstrip("/"))
                for key, (kind, external, dest) in edges.items()
            }
            if graph.get(result, {}) != expected:
                raise FidelityError(f"{label}: 源资源关系被更改：{origin} -> {result}")


def pdf_deck(path):
    document = pymupdf.open(str(path))
    try:
        if not document.page_count:
            raise ValueError("PDF 没有页面")
        first_page = document[0]
        prs = Presentation()
        prs.slide_width = round(first_page.rect.width * EMU_PER_POINT)
        prs.slide_height = round(first_page.rect.height * EMU_PER_POINT)
        blank_layout = prs.slide_layouts[6]

        for page in document:
            slide = prs.slides.add_slide(blank_layout)
            pixmap = page.get_pixmap(
                matrix=pymupdf.Matrix(PDF_RENDER_DPI / 72, PDF_RENDER_DPI / 72), alpha=False
            )
            image = io.BytesIO(pixmap.tobytes("png"))
            page_width = round(page.rect.width * EMU_PER_POINT)
            page_height = round(page.rect.height * EMU_PER_POINT)
            scale = min(prs.slide_width / page_width, prs.slide_height / page_height)
            width, height = round(page_width * scale), round(page_height * scale)
            slide.shapes.add_picture(
                image,
                (prs.slide_width - width) // 2,
                (prs.slide_height - height) // 2,
                width=width,
                height=height,
            )
        if len(prs.slides) != document.page_count:
            raise FidelityError(f"{path}: PDF 渲染页数不一致")
        return prs
    finally:
        document.close()


def verify_originals(inputs, candidate, audit):
    parts, graph = package_inventory(candidate)
    with zipfile.ZipFile(candidate) as output:
        for label, path in inputs:
            record = audit[label]
            if path.suffix.lower() == ".pdf":
                with pymupdf.open(path) as pdf:
                    for page, slide in zip(pdf, record["pages"], strict=True):
                        name = slide.lstrip("/")
                        root = etree.fromstring(output.read(name))
                        images = root.findall(f"{P}cSld/{P}spTree/{P}pic/{P}blipFill/{A}blip")
                        if len(images) != 1:
                            raise FidelityError(f"{label}: PDF 第 {page.number + 1} 页不是单图页")
                        target = graph[name][images[0].get(qn("r:embed"))][2]
                        pix = page.get_pixmap(
                            matrix=pymupdf.Matrix(PDF_RENDER_DPI / 72, PDF_RENDER_DPI / 72), alpha=False
                        )
                        if parts[target][1] != hashlib.sha256(pix.tobytes("png")).hexdigest():
                            raise FidelityError(f"{label}: PDF 第 {page.number + 1} 页图像内容不符")
                continue
            unmapped = set(record["source_parts"]) - record["parts"].keys()
            with zipfile.ZipFile(path) as archive:
                doc = "ppt/presentation.xml"
                globals_allowed = {
                    RT.PRES_PROPS,
                    RT.VIEW_PROPS,
                    RT.TABLE_STYLES,
                    RT.COMMENT_AUTHORS,
                    RT.PRINTER_SETTINGS,
                    RT.THEME,
                }
                root = etree.fromstring(archive.read("ppt/_rels/presentation.xml.rels"))
                accounted = {doc, *record["package_metadata"], *record["print_only_parts"]}
                accounted.update(
                    posixpath.normpath(posixpath.join("ppt", edge.get("Target"))).lstrip("/")
                    for edge in root
                    if edge.get("Type") in globals_allowed
                )
            if unmapped - accounted:
                raise FidelityError(f"{label}: 无迁移策略的源部件：{sorted(unmapped - accounted)}")
            for origin, (ctype, digest) in record["source_parts"].items():
                if (
                    origin in record["parts"]
                    and not ctype.endswith(("+xml", "/xml"))
                    and parts[record["parts"][origin].lstrip("/")][1] != digest
                ):
                    raise FidelityError(f"{label}: 原始文件的二进制内容未保留：{origin}")


def manual_review_pages(prs, offset):
    root = prs.part._element
    embedded = {font.get("typeface") for font in root.iter(P + "font")}
    slides = root.get_or_add_sldIdLst()
    result = []
    for number, entry in enumerate(slides, 1):
        page = prs.part.related_part(entry.rId)._element
        reasons = []
        if number in (1, len(slides)):
            reasons.append("首末页")
        if any(
            node.get("typeface") in embedded
            for node in page.iter(A + "latin", A + "ea", A + "cs")
            if node.get("typeface")
        ):
            reasons.append("嵌入字体")
        for tag, reason in (
            (P + "graphicFrame", "图表或图形框"),
            (P + "timing", "动画"),
            (P + "transition", "切换"),
            (A + "videoFile", "视频"),
            (A + "audioFile", "音频"),
            (P14 + "media", "媒体"),
        ):
            if next(page.iter(tag), None) is not None:
                reasons.append(reason)
        if reasons:
            result.append({"source_page": number, "output_page": offset + number, "reasons": reasons})
    return result


def publish_room(inputs, out_path, hashes, interludes=()):
    if not inputs:
        raise FidelityError("没有可合并输入，保留旧文件")
    decks, audit = [], {}
    page_offset = 0
    for label, path in inputs:
        if not path.is_file() or path.suffix.lower() not in (".pdf", ".pptx"):
            raise FidelityError(f"{label}: 已提交的文件不存在或格式不支持：{path}")
        record = {"file": str(path), "sha256": hashes[str(path)]}
        if path.suffix.lower() == ".pdf":
            prs = pdf_deck(path)
            record["pdf_dpi"] = PDF_RENDER_DPI
        else:
            inventory, graph = package_inventory(path)
            prs = read_deck(path, inventory, graph)
            with zipfile.ZipFile(path) as archive:
                loaded = package_parts(prs.part.package)
                if loaded.keys() != inventory.keys():
                    raise FidelityError(f"{path}: 读取器未能保留全部源部件")
                for name, part in loaded.items():
                    ctype, digest = inventory[name]
                    if ctype != part.content_type:
                        raise FidelityError(f"{path}: 读取时部件类型变化：{name}")
                    if hashlib.sha256(part.blob).hexdigest() != digest and (
                        not ctype.endswith(("+xml", "/xml"))
                        or canonical(etree.fromstring(part.blob))
                        != canonical(etree.fromstring(archive.read(name)))
                    ):
                        raise FidelityError(f"{path}: 读取时部件内容变化：{name}")
                    edges = {
                        rel.rId: (
                            rel.reltype,
                            rel.is_external,
                            rel.target_ref if rel.is_external else str(rel.target_part.partname).lstrip("/"),
                        )
                        for rel in part.rels.values()
                    }
                    if edges != graph.get(name, {}):
                        raise FidelityError(f"{path}: 读取器更改了源关系：{name}")
                record["package_metadata"] = {
                    target: base64.b64encode(archive.read(target)).decode("ascii")
                    for kind, _, target in graph[""].values()
                    if kind != RT.OFFICE_DOCUMENT
                }
                record["source_presentation"] = base64.b64encode(
                    archive.read(str(prs.part.partname).lstrip("/"))
                ).decode("ascii")
                record["presentation_fallbacks"] = {
                    rel.reltype: base64.b64encode(rel.target_part.blob).decode("ascii")
                    for rel in prs.part.rels.values()
                    if rel.reltype in (RT.VIEW_PROPS, RT.PRINTER_SETTINGS)
                }
            record["source_parts"] = inventory
        record["manual_review"] = manual_review_pages(prs, page_offset)
        page_offset += len(prs.part._element.get_or_add_sldIdLst())
        decks.append((label, prs))
        audit[label] = record
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=out_path.parent, prefix=".verify-") as folder:
        candidate = Path(folder) / out_path.name
        if not merge_room(decks, candidate, audit, interludes):
            raise FidelityError("候选文件未通过结构验收")
        verify_originals(inputs, candidate, audit)
        if any(file_sha256(path) != hashes[str(path)] for _, path in inputs):
            raise FidelityError("验收期间源文件已变化，请重新执行")
        receipt = {
            "policy": MERGE_POLICY,
            "inputs": [[label, str(path), hashes[str(path)]] for label, path in inputs],
            "sha256": file_sha256(candidate),
            "sources": audit,
        }
        candidate.replace(out_path)
        print(f"[校验通过] {out_path}：结构与源内容校验通过，已发布；画面待人工复核")
        for label, record in audit.items():
            pages = "、".join(
                f"{item['source_page']}→{item['output_page']}" for item in record["manual_review"]
            )
            print(f"[人工复核] {out_path.name} | {label} | {record['file']} | 源页→合并页：{pages}")
    return receipt
