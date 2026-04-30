#!/usr/bin/env python3
"""Remove Word comments and comment anchors while preserving tracked changes."""

from __future__ import annotations

import argparse
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
COMMENTS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"

ET.register_namespace("w", W_NS)
ET.register_namespace("", PKG_REL_NS)


def qn(ns: str, tag: str) -> str:
    return f"{{{ns}}}{tag}"


def w(tag: str) -> str:
    return qn(W_NS, tag)


def rel(tag: str) -> str:
    return qn(PKG_REL_NS, tag)


def read_zip(path: Path) -> tuple[dict[str, bytes], list[str]]:
    with zipfile.ZipFile(path, "r") as zf:
        names = zf.namelist()
        return {name: zf.read(name) for name in names}, names


def write_zip(path: Path, files: dict[str, bytes], order: list[str]) -> None:
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in order:
            if name in files:
                zf.writestr(name, files[name])
        for name in sorted(set(files) - set(order)):
            zf.writestr(name, files[name])


def parse_xml(files: dict[str, bytes], name: str) -> ET.Element:
    return ET.fromstring(files[name])


def serialize(root: ET.Element) -> bytes:
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def parent_map(root: ET.Element) -> dict[ET.Element, ET.Element]:
    return {child: parent for parent in root.iter() for child in list(parent)}


def story_part_names(files: dict[str, bytes]) -> list[str]:
    names = ["word/document.xml"]
    for name in sorted(files):
        if name.startswith(("word/header", "word/footer")) and name.endswith(".xml"):
            names.append(name)
    for name in ["word/footnotes.xml", "word/endnotes.xml"]:
        if name in files:
            names.append(name)
    return [name for name in names if name in files]


def remove_node(root: ET.Element, node: ET.Element) -> None:
    parents = parent_map(root)
    parent = parents.get(node)
    if parent is not None:
        parent.remove(node)


def strip_story_comments(root: ET.Element) -> int:
    removed = 0
    targets = {w("commentRangeStart"), w("commentRangeEnd")}
    for node in list(root.iter()):
        if node.tag in targets:
            remove_node(root, node)
            removed += 1

    for run in list(root.iter(w("r"))):
        if run.find(w("commentReference")) is not None:
            remove_node(root, run)
            removed += 1
    return removed


def strip_comments(in_docx: Path, out_docx: Path) -> None:
    files, order = read_zip(in_docx)
    removed = 0
    for name in story_part_names(files):
        root = parse_xml(files, name)
        removed += strip_story_comments(root)
        files[name] = serialize(root)

    files.pop("word/comments.xml", None)

    if "word/_rels/document.xml.rels" in files:
        root = parse_xml(files, "word/_rels/document.xml.rels")
        for relationship in list(root.findall(rel("Relationship"))):
            if relationship.get("Type") == COMMENTS_REL:
                root.remove(relationship)
                removed += 1
        files["word/_rels/document.xml.rels"] = serialize(root)

    if "[Content_Types].xml" in files:
        root = parse_xml(files, "[Content_Types].xml")
        for override in list(root.findall(qn(CT_NS, "Override"))):
            if override.get("PartName") == "/word/comments.xml":
                root.remove(override)
                removed += 1
        files["[Content_Types].xml"] = serialize(root)

    write_zip(out_docx, files, order)
    print(f"[OK] wrote {out_docx} (removed_comment_markup={removed})")


def main() -> int:
    parser = argparse.ArgumentParser(description="Remove comments from DOCX while keeping revisions.")
    parser.add_argument("input_docx", type=Path)
    parser.add_argument("--out", required=True, type=Path)
    args = parser.parse_args()
    strip_comments(args.input_docx, args.out)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
