#!/usr/bin/env python3
"""Attach the ABS RibbonX parts to an Excel-saved native add-in."""

from argparse import ArgumentParser
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path, PurePosixPath
from posixpath import normpath
import re
from stat import S_IMODE
from tempfile import NamedTemporaryFile
from urllib.parse import urlsplit
from urllib.request import HTTPRedirectHandler, build_opener
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZIP_STORED, ZipFile, ZipInfo
import os
import sys


ROOT = Path(__file__).resolve().parents[1]
NATIVE = ROOT / "native"
DEFAULT_OUTPUT = ROOT / "dist" / "ABS.xlam"
TEMPLATE_PIN = NATIVE / "template.json"
RELEASE_DOWNLOADS = "https://github.com/abnershang/abs-xlsx-turbo/releases/download"
CONTENT_TYPES = "[Content_Types].xml"
ROOT_RELS = "_rels/.rels"
WORKBOOK = "xl/workbook.xml"
WORKBOOK_RELS = "xl/_rels/workbook.xml.rels"
VBA_PROJECT = "xl/vbaProject.bin"
RIBBON = "customUI/customUI14.xml"
RIBBON_RELS = "customUI/_rels/customUI14.xml.rels"
ICON = "customUI/images/abs.png"
ICON_ID = "AbsIcon"
RIBBON_ID = "rIdABSRibbon"
RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CONTENT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
SPREADSHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RIBBON_NS = "http://schemas.microsoft.com/office/2009/07/customui"
OFFICE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
RIBBON_REL = "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility"
OLD_RIBBON_REL = "http://schemas.microsoft.com/office/2006/relationships/ui/extensibility"
VBA_REL = "http://schemas.microsoft.com/office/2006/relationships/vbaProject"
XLAM_TYPE = "application/vnd.ms-excel.addin.macroEnabled.main+xml"
VBA_TYPE = "application/vnd.ms-office.vbaProject"
CFB_HEADER = bytes.fromhex("D0 CF 11 E0 A1 B1 1A E1")
PNG_HEADER = b"\x89PNG\r\n\x1a\n"
SHORTCUTS = {
    "RibbonFont": "T",
    "RibbonAutoFont": "A",
    "RibbonFill": "V",
    "RibbonBorder": "R",
    "RibbonNumber": "N",
    "RibbonAlign": "M",
    "RibbonDecimalUp": "Period",
    "RibbonDecimalDown": "Comma",
    "RibbonZoomIn": "K",
    "RibbonZoomOut": "L",
    "RibbonHideGridlines": "Z",
}


class HTTPSOnlyRedirects(HTTPRedirectHandler):
    def redirect_request(self, request, fp, code, message, headers, url):
        if urlsplit(url).scheme != "https":
            raise ValueError("The public template download redirected away from HTTPS")
        return super().redirect_request(request, fp, code, message, headers, url)


def download_template():
    pin = json.loads(TEMPLATE_PIN.read_text(encoding="utf-8"))
    if not isinstance(pin, dict):
        raise ValueError("Invalid template pin in native/template.json")
    tag_name, asset, digest = pin.get("tag"), pin.get("asset"), pin.get("sha256")
    if (not isinstance(tag_name, str) or not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9._-]*", tag_name) or
            not isinstance(asset, str) or not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9._-]*\.xlam", asset) or
            not isinstance(digest, str) or not re.fullmatch(r"[0-9a-f]{64}", digest)):
        raise ValueError("Invalid template pin in native/template.json")

    url = f"{RELEASE_DOWNLOADS}/{tag_name}/{asset}"
    try:
        with build_opener(HTTPSOnlyRedirects()).open(url, timeout=30) as response:
            template = response.read()
    except OSError as error:
        raise ValueError(f"Cannot download pinned template {tag_name}. Use --template FILE for an offline build") from error
    if sha256(template).hexdigest() != digest:
        raise ValueError(f"Pinned template {tag_name}/{asset} did not match its SHA-256")
    return BytesIO(template)


def tag(namespace, local_name):
    return f"{{{namespace}}}{local_name}"


def xml_part(parts, name, namespace, root_name):
    root = ET.fromstring(parts[name], parser=ET.XMLParser(
        target=ET.TreeBuilder(insert_comments=True, insert_pis=True)
    ))
    if root.tag != tag(namespace, root_name):
        raise ValueError(f"Unexpected XML root in {name}")
    return root


def xml_bytes(root, namespace):
    ET.register_namespace("", namespace)
    return ET.tostring(root, encoding="UTF-8", xml_declaration=True) + b"\n"


def load_parts(path):
    with ZipFile(path) as archive:
        parts = {}
        for entry in archive.infolist():
            name = entry.filename
            normalized = name.removesuffix("/")
            if (name in parts or "\\" in name or name.startswith("/") or
                    not normalized or str(PurePosixPath(normalized)) != normalized or
                    ".." in PurePosixPath(normalized).parts):
                raise ValueError(f"Invalid or duplicate package entry: {name}")
            parts[name] = archive.read(entry)
    return parts


def relationship_elements(root):
    relationships = root.findall(tag(RELS_NS, "Relationship"))
    ids = [item.get("Id") for item in relationships]
    if any(not identifier for identifier in ids) or len(ids) != len(set(ids)):
        raise ValueError("Missing or duplicate relationship IDs")
    return relationships


def resolve_target(parent, item):
    if item.get("TargetMode", "Internal") != "Internal":
        return None
    target = item.get("Target", "")
    if not target or "\\" in target:
        return None
    if target.startswith("/"):
        return normpath(target[1:])
    return normpath(f"{parent}/{target}" if parent else target)


def require_relationship(root, relationship_type, parent, target):
    matches = [item for item in relationship_elements(root) if item.get("Type") == relationship_type]
    if len(matches) != 1 or resolve_target(parent, matches[0]) != target:
        raise ValueError(f"Expected one internal relationship to {target}")
    return matches[0]


def content_type(root, name):
    part_name = "/" + name
    for node in root.findall(tag(CONTENT_NS, "Override")):
        if node.get("PartName") == part_name:
            return node.get("ContentType")
    extension = name.rsplit(".", maxsplit=1)[-1]
    for node in root.findall(tag(CONTENT_NS, "Default")):
        if node.get("Extension") == extension:
            return node.get("ContentType")
    return None


def validate_base(parts):
    types = xml_part(parts, CONTENT_TYPES, CONTENT_NS, "Types")
    if content_type(types, WORKBOOK) != XLAM_TYPE:
        raise ValueError("Save the VBA workbook from Excel in Excel Add-In (.xlam) format")
    if content_type(types, VBA_PROJECT) != VBA_TYPE or not parts[VBA_PROJECT].startswith(CFB_HEADER):
        raise ValueError("The Excel add-in is missing its native VBA project")
    root_rels = xml_part(parts, ROOT_RELS, RELS_NS, "Relationships")
    require_relationship(root_rels, OFFICE_REL + "/officeDocument", "", WORKBOOK)
    xml_part(parts, WORKBOOK, SPREADSHEET_NS, "workbook")
    workbook_rels = xml_part(parts, WORKBOOK_RELS, RELS_NS, "Relationships")
    require_relationship(workbook_rels, VBA_REL, "xl", VBA_PROJECT)
    return types, root_rels


def validate_ribbon(parts):
    types, root_rels = validate_base(parts)
    require_relationship(root_rels, RIBBON_REL, "", RIBBON)
    if content_type(types, RIBBON) != "application/xml" or content_type(types, ICON) != "image/png":
        raise ValueError("Invalid RibbonX or PNG content type")
    ribbon_rels = xml_part(parts, RIBBON_RELS, RELS_NS, "Relationships")
    image = require_relationship(ribbon_rels, OFFICE_REL + "/image", "customUI", ICON)
    if image.get("Id") != ICON_ID or not parts[ICON].startswith(PNG_HEADER):
        raise ValueError("The ABS ribbon icon is missing or invalid")

    ui = xml_part(parts, RIBBON, RIBBON_NS, "customUI")
    namespaces = {"ui": RIBBON_NS}
    home = ui.findall(".//ui:tab[@idMso='TabHome']//ui:button", namespaces)
    tabs = ui.findall(".//ui:tab[@id='absTab']", namespaces)
    if (len(home) != 1 or home[0].get("size") != "large" or home[0].get("label") != "ABS" or
            home[0].get("image") != ICON_ID or home[0].get("onAction") != "RibbonHome" or
            len(tabs) != 1 or tabs[0].get("label") != "ABS"):
        raise ValueError("The ABS ribbon or branded Home button is missing")
    buttons = tabs[0].findall(".//ui:button", namespaces)
    actions = {button.get("onAction"): button for button in buttons}
    if len(buttons) != len(SHORTCUTS) + 1 or actions.keys() != SHORTCUTS.keys() | {"RibbonHome"}:
        raise ValueError("Unexpected action set in the ABS ribbon")
    for action, key in SHORTCUTS.items():
        if actions[action].get("supertip") != f"Control+Shift+{key}":
            raise ValueError(f"Incorrect shortcut tooltip for {action}")
    if actions["RibbonHome"].get("label") != "About":
        raise ValueError("The ABS About action is missing")
    return parts[VBA_PROJECT]


def add_ribbon(parts):
    types, root_rels = validate_base(parts)
    for item in relationship_elements(root_rels):
        kind = item.get("Type")
        target = resolve_target("", item)
        if target == RIBBON and kind in {RIBBON_REL, OLD_RIBBON_REL}:
            root_rels.remove(item)
        elif kind == RIBBON_REL:
            raise ValueError(f"The template already has a different RibbonX part: {target}")
    ids = {item.get("Id") for item in relationship_elements(root_rels)}
    if RIBBON_ID in ids:
        raise ValueError(f"The template already uses relationship ID {RIBBON_ID}")
    ET.SubElement(root_rels, tag(RELS_NS, "Relationship"), {
        "Id": RIBBON_ID, "Type": RIBBON_REL, "Target": RIBBON,
    })
    for name, mime in ((RIBBON, "application/xml"), (ICON, "image/png")):
        for item in types.findall(tag(CONTENT_NS, "Override")):
            if item.get("PartName") == "/" + name:
                types.remove(item)
        ET.SubElement(types, tag(CONTENT_NS, "Override"), {
            "PartName": "/" + name, "ContentType": mime,
        })

    image_rels = ET.Element(tag(RELS_NS, "Relationships"))
    ET.SubElement(image_rels, tag(RELS_NS, "Relationship"), {
        "Id": ICON_ID, "Type": OFFICE_REL + "/image", "Target": "images/abs.png",
    })
    return {
        **parts,
        ROOT_RELS: xml_bytes(root_rels, RELS_NS),
        CONTENT_TYPES: xml_bytes(types, CONTENT_NS),
        RIBBON: (NATIVE / "customUI14.xml").read_bytes(),
        RIBBON_RELS: xml_bytes(image_rels, RELS_NS),
        ICON: (NATIVE / "icon.png").read_bytes(),
    }


def write_package(path, parts):
    mode = S_IMODE(path.stat().st_mode) if path.is_file() else 0o644
    with NamedTemporaryFile(dir=path.parent, prefix=".abs-xlam-", delete=False) as file:
        temporary = Path(file.name)
    try:
        with ZipFile(temporary, "w", compression=ZIP_STORED) as archive:
            for name, data in sorted(parts.items()):
                info = ZipInfo(name, (2000, 1, 1, 0, 0, 0))
                info.create_system = 3
                info.external_attr = (0o40755 if name.endswith("/") else 0o100644) << 16
                archive.writestr(info, data)
        if validate_ribbon(load_parts(temporary)) != parts[VBA_PROJECT]:
            raise ValueError("The written add-in did not preserve the VBA project bytes")
        temporary.chmod(mode)
        os.replace(temporary, path)
    finally:
        temporary.unlink(missing_ok=True)


def main():
    parser = ArgumentParser(description=__doc__)
    parser.add_argument("--template", type=Path, help="Local Excel-saved input instead of the pinned public template")
    parser.add_argument("--output", type=Path, help="Output add-in (default: dist/ABS.xlam)")
    parser.add_argument("--check", action="store_true", help="Validate dist/ABS.xlam or --template without downloading")
    args = parser.parse_args()
    if args.check and args.output:
        parser.error("--check does not write an output file")
    try:
        if args.check:
            source = args.template or DEFAULT_OUTPUT
            parts = load_parts(source)
            vba = validate_ribbon(parts)
            for part, source_file in ((RIBBON, "customUI14.xml"), (ICON, "icon.png")):
                if parts[part] != (NATIVE / source_file).read_bytes():
                    raise ValueError(f"Packaged {part} differs from native/{source_file}")
            print(f"Checked {source}")
        else:
            output = args.output or DEFAULT_OUTPUT
            parts = load_parts(args.template if args.template is not None else download_template())
            packaged = add_ribbon(parts)
            vba = validate_ribbon(packaged)
            if vba != parts[VBA_PROJECT]:
                raise ValueError("Packaging changed the Excel-saved VBA project")
            output.parent.mkdir(parents=True, exist_ok=True)
            write_package(output, packaged)
            print(f"Built {output}")
        print(f"VBA SHA-256: {sha256(vba).hexdigest()}")
    except (BadZipFile, ET.ParseError, KeyError, OSError, RuntimeError, ValueError) as error:
        print(f"ABS.xlam: {error}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
