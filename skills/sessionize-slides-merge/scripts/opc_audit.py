import hashlib
import posixpath
from collections import Counter
from pathlib import PurePosixPath
from urllib.parse import unquote, urlsplit
from zipfile import ZipFile

from lxml import etree


class FidelityError(ValueError):
    pass


OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
PACKAGE = "http://schemas.openxmlformats.org/package/2006/relationships/"
DOCUMENT_RELS = {
    "slide",
    "slideMaster",
    "notesMaster",
    "handoutMaster",
    "font",
    "commentAuthors",
    "tableStyles",
    "presProps",
    "viewProps",
    "printerSettings",
    "theme",
}
DEPENDENCIES = {
    "slide",
    "slideLayout",
    "slideMaster",
    "notesSlide",
    "notesMaster",
    "theme",
    "themeOverride",
    "image",
    "chart",
    "chartUserShapes",
    "package",
    "oleObject",
    "diagramData",
    "diagramColors",
    "diagramLayout",
    "diagramQuickStyle",
    "audio",
    "video",
    "hyperlink",
    "comments",
    "tags",
    "hdphoto",
}
VENDOR_DEPS = {
    "http://schemas.microsoft.com/office/2007/relationships/media",
    "http://schemas.microsoft.com/office/2007/relationships/hdphoto",
    "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing",
}
ROOT_RELS = {OFFICE + kind for kind in ("officeDocument", "extended-properties", "custom-properties")} | {
    PACKAGE + "metadata/core-properties",
    PACKAGE + "metadata/thumbnail",
}
EXTENSIONS = {
    "sldGuideLst",
    "notesGuideLst",
    "creationId",
    "useLocalDpi",
    "hiddenFill",
    "imgProps",
    "hiddenLine",
    "themeFamily",
    "discardImageEditData",
    "defaultImageDpi",
    "chartTrackingRefBased",
    "media",
    "layout",
    "showLeaderLines",
    "leaderLines",
    "chartProps",
    "svgBlip",
    "modId",
    "colId",
    "rowId",
    "sectionLst",
    "wrappingTextBoxFlag",
    "uniqueId",
    "laserClr",
    "showMediaCtrls",
    "invertSolidFillFmt",
    "decorative",
    "designElem",
}
OFFICE_EXT_NS = "http://schemas.microsoft.com/office/"
WPS_CHART_EXT = ("{0b15fc19-7d7d-44ad-8c2d-2c3a37ce22c3}", "https://web.wps.cn/et/2018/main", "chartProps")


# MS-PPTX 2.2.16 (view mode) and 2.14.3.1 (required boolean val).
READONLY_URI = "{1BD7E111-0CB8-44D6-8891-C1BB2F81B7CC}"
READONLY_TAG = "{http://schemas.microsoft.com/office/powerpoint/2017/10/main}readonlyRecommended"
PML = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
PRES_PROPS_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"


def validate_readonly_extension(ext, root, content_type):
    parent = ext.getparent()
    return (
        content_type == PRES_PROPS_TYPE
        and root.tag == PML + "presentationPr"
        and parent.getparent() is root
        and parent.tag == PML + "extLst"
        and ext.tag == PML + "ext"
        and len(ext) == 1
        and not (ext.text or "").strip()
        and ext[0].tag == READONLY_TAG
        and len(ext[0]) == 0
        and not (ext[0].text or "").strip()
        and not (ext[0].tail or "").strip()
        and set(ext[0].attrib) == {"val"}
        and ext[0].get("val").strip() in ("1", "0", "true", "false")
    )


def package_inventory(path):
    with ZipFile(path) as archive:
        names = [item.filename for item in archive.infolist() if not item.is_dir()]
        duplicate = next(
            (name for name, count in Counter(n.lower() for n in names).items() if count > 1), None
        )
        if duplicate or archive.testzip():
            raise FidelityError(f"{path}: ZIP 重名或 CRC 错误：{duplicate or 'CRC'}")
        types = etree.fromstring(archive.read("[Content_Types].xml"))
        defaults = {
            item.get("Extension").lower(): item.get("ContentType") for item in types if item.get("Extension")
        }
        overrides = {
            item.get("PartName").lstrip("/"): item.get("ContentType")
            for item in types
            if item.get("PartName")
        }
        graph, parts, references = {}, {}, {}
        for name in names:
            if name == "[Content_Types].xml":
                continue
            data = archive.read(name)
            if name.endswith(".rels"):
                folder, basename = posixpath.split(name)
                if posixpath.basename(folder) != "_rels":
                    raise FidelityError(f"{path}: 非法关系路径 {name}")
                owner = posixpath.join(posixpath.dirname(folder), basename[:-5])
                edges = graph.setdefault(owner, {})
                for rel in etree.fromstring(data):
                    key, kind, target = (rel.get(attr) for attr in ("Id", "Type", "Target"))
                    external = rel.get("TargetMode") == "External"
                    if not key or key in edges or not target:
                        raise FidelityError(f"{path}: 非法或重复关系 {name}:{key}")
                    if not external:
                        target = posixpath.normpath(
                            posixpath.join(posixpath.dirname(owner), unquote(urlsplit(target).path))
                        ).lstrip("/")
                    edges[key] = kind, external, target
                continue
            content_type = overrides.get(name, defaults.get(PurePosixPath(name).suffix[1:].lower()))
            if not content_type:
                raise FidelityError(f"{path}: 部件无 Content Type：{name}")
            parts[name] = content_type, hashlib.sha256(data).hexdigest()
            if content_type.endswith(("+xml", "/xml")):
                root = etree.fromstring(data)
                seen_readonly = False
                for ext in root.iterfind(".//{*}ext[@uri]"):
                    if ext.get("uri").upper() == READONLY_URI:
                        if seen_readonly or not validate_readonly_extension(ext, root, content_type):
                            raise FidelityError(f"{path}: 非法或重复的 readonlyRecommended 扩展：{name}")
                        seen_readonly = True
                        continue
                    for child in ext:
                        tag = etree.QName(child)
                        known_office = tag.localname in EXTENSIONS and (tag.namespace or "").startswith(
                            OFFICE_EXT_NS
                        )
                        known_wps_chart = (
                            (ext.get("uri"), tag.namespace, tag.localname) == WPS_CHART_EXT
                            and len(child) == 0
                            and set(child.attrib) == {"chartId"}
                        )
                        if not known_office and not known_wps_chart:
                            raise FidelityError(f"{path}: 未验证的扩展：{name} {ext.get('uri')} {child.tag}")
                for action in root.xpath("//@action"):
                    if action.startswith("ppaction:") and action.split("?")[0] not in (
                        "ppaction://hlinksldjump",
                        "ppaction://hlinkshowjump",
                        "ppaction://customshow",
                        "ppaction://media",
                        "ppaction://hlinkfile",
                    ):
                        raise FidelityError(f"{path}: 外部依赖或未验证的放映动作：{name} {action}")
                references[name] = {
                    value
                    for node in root.iter()
                    for attr, value in node.attrib.items()
                    if attr.startswith("{" + OFFICE[:-1] + "}") and value
                }
        office = [
            target
            for kind, external, target in graph.get("", {}).values()
            if kind == OFFICE + "officeDocument" and not external
        ]
        if len(office) != 1:
            raise FidelityError(f"{path}: 演示文稿入口数量错误：{office}")
        for owner, edges in graph.items():
            if owner and owner not in parts:
                raise FidelityError(f"{path}: 关系所属部件不存在：{owner}")
            for key, (kind, external, target) in edges.items():
                if not external and target not in parts:
                    raise FidelityError(f"{path}: 悬空关系 {owner}:{key} -> {target}")
                supported = (
                    kind in ROOT_RELS
                    if not owner
                    else kind in {OFFICE + item for item in DOCUMENT_RELS}
                    if owner == office[0]
                    else kind in VENDOR_DEPS or kind in {OFFICE + item for item in DEPENDENCIES}
                )
                if not supported or (
                    external and (kind != OFFICE + "hyperlink" or not urlsplit(target).scheme)
                ):
                    raise FidelityError(f"{path}: 未验证的关系：{owner or '/'} {kind} -> {target}")
        for owner, refs in references.items():
            missing = refs - graph.get(owner, {}).keys()
            if missing:
                raise FidelityError(f"{path}: XML 引用了不存在的关系：{owner} {sorted(missing)}")
        reached, stack = set(), [""]
        while stack:
            owner = stack.pop()
            for _, external, target in graph.get(owner, {}).values():
                if not external and target not in reached:
                    reached.add(target)
                    stack.append(target)
        orphaned = parts.keys() - reached
        unsupported_orphans = [
            name
            for name in orphaned
            if not (
                (
                    name.startswith("ppt/media/")
                    and parts[name][0].split("/", 1)[0] in ("image", "audio", "video")
                )
                or (name.startswith("ppt/theme/") and parts[name][0].endswith(".theme+xml"))
            )
        ]
        if unsupported_orphans:
            raise FidelityError(f"{path}: 无法确认用途的游离部件：{sorted(unsupported_orphans)}")
        return parts, graph
