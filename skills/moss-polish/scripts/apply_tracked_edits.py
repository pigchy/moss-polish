#!/usr/bin/env python3
"""Apply true Word tracked edits and comments to a DOCX file.

Manifest format:
[
  {"type": "replace", "part": "word/document.xml", "anchor": "...", "old": "...", "new": "..."},
  {"type": "delete", "anchor": "...", "old": "..."},
  {"type": "insert_after", "anchor": "...", "text": "..."},
  {"type": "insert_before", "anchor": "...", "text": "..."},
  {"type": "comment", "anchor": "...", "comment": "..."}
]

The patcher is conservative. It preserves existing tracked changes/comments and
fails with a clear error when an edit would cross an unsafe XML boundary.
"""

from __future__ import annotations

import argparse
import copy
import datetime as dt
import json
import posixpath
import sys
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
XML_NS = "http://www.w3.org/XML/1998/namespace"

ET.register_namespace("w", W_NS)
ET.register_namespace("r", R_NS)
ET.register_namespace("", PKG_REL_NS)

WORDPROCESSING_DOC = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
SETTINGS_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"
COMMENTS_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
SETTINGS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings"
COMMENTS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"


def qn(ns: str, tag: str) -> str:
    return f"{{{ns}}}{tag}"


def w(tag: str) -> str:
    return qn(W_NS, tag)


def rel(tag: str) -> str:
    return qn(PKG_REL_NS, tag)


def xml_attr(tag: str) -> str:
    return qn(XML_NS, tag)


class PatchError(RuntimeError):
    pass


def read_zip(path: Path) -> tuple[dict[str, bytes], list[str]]:
    with zipfile.ZipFile(path, "r") as zf:
        names = zf.namelist()
        return {name: zf.read(name) for name in names}, names


def write_zip(path: Path, files: dict[str, bytes], order: list[str]) -> None:
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        written: set[str] = set()
        for name in order:
            if name in files:
                zf.writestr(name, files[name])
                written.add(name)
        for name in sorted(set(files) - written):
            zf.writestr(name, files[name])


def parse_xml(files: dict[str, bytes], name: str) -> ET.Element:
    try:
        return ET.fromstring(files[name])
    except KeyError as exc:
        raise PatchError(f"Missing required part: {name}") from exc
    except ET.ParseError as exc:
        raise PatchError(f"Invalid XML in {name}: {exc}") from exc


def serialize(root: ET.Element) -> bytes:
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def parent_map(root: ET.Element) -> dict[ET.Element, ET.Element]:
    return {child: parent for parent in root.iter() for child in list(parent)}


def ancestor(node: ET.Element, tag: str, parents: dict[ET.Element, ET.Element]) -> ET.Element | None:
    cur = node
    while cur in parents:
        cur = parents[cur]
        if cur.tag == tag:
            return cur
    return None


def has_ancestor(node: ET.Element, tag: str, parents: dict[ET.Element, ET.Element]) -> bool:
    return ancestor(node, tag, parents) is not None


def clone_rpr(run: ET.Element) -> ET.Element | None:
    rpr = run.find(w("rPr"))
    return copy.deepcopy(rpr) if rpr is not None else None


def set_text_preserve(el: ET.Element, text: str) -> None:
    el.text = text
    if text[:1].isspace() or text[-1:].isspace():
        el.set(xml_attr("space"), "preserve")


def make_run_like(source_run: ET.Element | None, text: str, text_tag: str = "t") -> ET.Element:
    run = ET.Element(w("r"))
    if source_run is not None:
        rpr = clone_rpr(source_run)
        if rpr is not None:
            run.append(rpr)
    text_el = ET.SubElement(run, w(text_tag))
    set_text_preserve(text_el, text)
    return run


def make_del(runs_and_text: list[tuple[ET.Element, str]], cid: int, author: str, when: str) -> ET.Element:
    node = ET.Element(w("del"))
    node.set(w("id"), str(cid))
    node.set(w("author"), author)
    node.set(w("date"), when)
    for run, text in runs_and_text:
        node.append(make_run_like(run, text, "delText"))
    return node


def make_ins(text: str, cid: int, author: str, when: str, source_run: ET.Element | None) -> ET.Element:
    node = ET.Element(w("ins"))
    node.set(w("id"), str(cid))
    node.set(w("author"), author)
    node.set(w("date"), when)
    node.append(make_run_like(source_run, text, "t"))
    return node


def story_part_names(files: dict[str, bytes]) -> list[str]:
    names = ["word/document.xml"]
    prefixes = ("word/header", "word/footer")
    optional = ["word/footnotes.xml", "word/endnotes.xml"]
    for name in sorted(files):
        if name.startswith(prefixes) and name.endswith(".xml"):
            names.append(name)
    for name in optional:
        if name in files:
            names.append(name)
    return [name for name in names if name in files]


def paragraph_segments(p: ET.Element, parents: dict[ET.Element, ET.Element]) -> tuple[str, list[dict[str, Any]]]:
    text = ""
    segments: list[dict[str, Any]] = []
    for t in p.iter(w("t")):
        if has_ancestor(t, w("del"), parents):
            continue
        run = ancestor(t, w("r"), parents)
        if run is None:
            continue
        value = t.text or ""
        start = len(text)
        text += value
        segments.append({"t": t, "run": run, "start": start, "end": len(text), "text": value})
    return text, segments


def split_text_node(root: ET.Element, t_node: ET.Element, offset: int) -> None:
    text = t_node.text or ""
    if offset <= 0 or offset >= len(text):
        return
    parents = parent_map(root)
    run = ancestor(t_node, w("r"), parents)
    if run is None or run not in parents:
        raise PatchError("Cannot split text node without a parent run")
    non_props = [child for child in list(run) if child.tag != w("rPr")]
    if len(non_props) != 1 or non_props[0] is not t_node:
        raise PatchError("Refusing to split a complex run; use a smaller anchor or comment")

    container = parents[run]
    idx = list(container).index(run)
    before, after = text[:offset], text[offset:]
    new_runs: list[ET.Element] = []
    if before:
        new_runs.append(make_run_like(run, before, "t"))
    if after:
        new_runs.append(make_run_like(run, after, "t"))

    container.remove(run)
    for pos, new_run in enumerate(new_runs):
        container.insert(idx + pos, new_run)


def split_at(root: ET.Element, p: ET.Element, pos: int) -> None:
    parents = parent_map(root)
    _, segments = paragraph_segments(p, parents)
    for seg in segments:
        if seg["start"] < pos < seg["end"]:
            split_text_node(root, seg["t"], pos - seg["start"])
            return


def ensure_boundaries(root: ET.Element, p: ET.Element, start: int, end: int) -> None:
    if end < start:
        raise PatchError("Invalid range")
    split_at(root, p, end)
    split_at(root, p, start)


def find_range_in_paragraph(text: str, op: dict[str, Any]) -> tuple[int, int] | None:
    typ = op.get("type")
    anchor = op.get("anchor")
    if typ in {"replace", "delete"}:
        old = op.get("old")
        if not old:
            return None
        if anchor:
            anchor_start = text.find(anchor)
            if anchor_start >= 0:
                start = text.find(old, anchor_start, anchor_start + len(anchor))
                if start >= 0:
                    return start, start + len(old)
        start = text.find(old)
        if start >= 0:
            return start, start + len(old)
        return None

    if typ in {"insert_after", "insert_before", "comment"}:
        target = anchor or op.get("old")
        if not target:
            return None
        start = text.find(target)
        if start >= 0:
            return start, start + len(target)
    return None


def locate(root: ET.Element, op: dict[str, Any]) -> tuple[ET.Element, int, int, str] | None:
    parents = parent_map(root)
    for p in root.iter(w("p")):
        text, _ = paragraph_segments(p, parents)
        found = find_range_in_paragraph(text, op)
        if found is not None:
            return p, found[0], found[1], text
    return None


def unique_runs_for_range(
    p: ET.Element, parents: dict[ET.Element, ET.Element], start: int, end: int
) -> list[tuple[ET.Element, str]]:
    _, segments = paragraph_segments(p, parents)
    selected = [seg for seg in segments if seg["start"] >= start and seg["end"] <= end]
    if not selected:
        raise PatchError("No editable text nodes matched the requested range")

    result: list[tuple[ET.Element, str]] = []
    seen: set[int] = set()
    for seg in selected:
        run = seg["run"]
        rid = id(run)
        if rid in seen:
            continue
        seen.add(rid)
        run_text = "".join((t.text or "") for t in run.iter(w("t")))
        result.append((run, run_text))
    return result


def assert_same_container(runs: list[ET.Element], parents: dict[ET.Element, ET.Element]) -> ET.Element:
    containers = {parents.get(run) for run in runs}
    if len(containers) != 1 or None in containers:
        raise PatchError("Edit crosses incompatible XML containers")
    return next(iter(containers))  # type: ignore[return-value]


def next_id(roots: list[ET.Element]) -> int:
    values: list[int] = []
    for root in roots:
        for el in root.iter():
            raw = el.get(w("id"))
            if raw is None:
                continue
            try:
                values.append(int(raw))
            except ValueError:
                pass
    return max(values, default=0) + 1


def next_rel_id(rels_root: ET.Element) -> str:
    values: list[int] = []
    for r in rels_root.findall(rel("Relationship")):
        rid = r.get("Id", "")
        if rid.startswith("rId"):
            try:
                values.append(int(rid[3:]))
            except ValueError:
                pass
    return f"rId{max(values, default=0) + 1}"


def ensure_content_type(files: dict[str, bytes], part_name: str, content_type: str) -> None:
    root = parse_xml(files, "[Content_Types].xml")
    for override in root.findall(qn(CT_NS, "Override")):
        if override.get("PartName") == part_name:
            override.set("ContentType", content_type)
            files["[Content_Types].xml"] = serialize(root)
            return
    override = ET.SubElement(root, qn(CT_NS, "Override"))
    override.set("PartName", part_name)
    override.set("ContentType", content_type)
    files["[Content_Types].xml"] = serialize(root)


def ensure_document_relationship(files: dict[str, bytes], rel_type: str, target: str) -> None:
    rels_name = "word/_rels/document.xml.rels"
    if rels_name in files:
        root = parse_xml(files, rels_name)
    else:
        root = ET.Element(rel("Relationships"))
    for relationship in root.findall(rel("Relationship")):
        if relationship.get("Type") == rel_type and relationship.get("Target") == target:
            files[rels_name] = serialize(root)
            return
    relationship = ET.SubElement(root, rel("Relationship"))
    relationship.set("Id", next_rel_id(root))
    relationship.set("Type", rel_type)
    relationship.set("Target", target)
    files[rels_name] = serialize(root)


def ensure_settings(files: dict[str, bytes]) -> ET.Element:
    if "word/settings.xml" in files:
        root = parse_xml(files, "word/settings.xml")
    else:
        root = ET.Element(w("settings"))
        ensure_content_type(files, "/word/settings.xml", SETTINGS_CT)
        ensure_document_relationship(files, SETTINGS_REL, "settings.xml")
    if root.find(w("trackRevisions")) is None:
        root.insert(0, ET.Element(w("trackRevisions")))
    files["word/settings.xml"] = serialize(root)
    return root


def ensure_comments(files: dict[str, bytes]) -> ET.Element:
    if "word/comments.xml" in files:
        root = parse_xml(files, "word/comments.xml")
    else:
        root = ET.Element(w("comments"))
        ensure_content_type(files, "/word/comments.xml", COMMENTS_CT)
        ensure_document_relationship(files, COMMENTS_REL, "comments.xml")
    files["word/comments.xml"] = serialize(root)
    return root


def add_comment_body(comments_root: ET.Element, cid: int, author: str, when: str, text: str) -> None:
    comment = ET.SubElement(comments_root, w("comment"))
    comment.set(w("id"), str(cid))
    comment.set(w("author"), author)
    comment.set(w("date"), when)
    p = ET.SubElement(comment, w("p"))
    r = ET.SubElement(p, w("r"))
    t = ET.SubElement(r, w("t"))
    set_text_preserve(t, text)


def apply_replace_or_delete(
    root: ET.Element, op: dict[str, Any], cid: int, author: str, when: str
) -> int:
    located = locate(root, op)
    if located is None:
        raise PatchError(f"Could not find text for operation: {op}")
    p, start, end, _ = located
    ensure_boundaries(root, p, start, end)
    parents = parent_map(root)
    runs_and_text = unique_runs_for_range(p, parents, start, end)
    runs = [run for run, _ in runs_and_text]
    container = assert_same_container(runs, parents)
    idx = list(container).index(runs[0])
    for run in runs:
        container.remove(run)
    deletion = make_del(runs_and_text, cid, author, when)
    container.insert(idx, deletion)
    cid += 1
    new_text = op.get("new", "") if op.get("type") == "replace" else ""
    if new_text:
        insertion = make_ins(new_text, cid, author, when, runs[0])
        container.insert(idx + 1, insertion)
        cid += 1
    return cid


def apply_insert(root: ET.Element, op: dict[str, Any], cid: int, author: str, when: str) -> int:
    located = locate(root, op)
    if located is None:
        raise PatchError(f"Could not find anchor for operation: {op}")
    p, start, end, _ = located
    pos = end if op.get("type") == "insert_after" else start
    ensure_boundaries(root, p, pos, pos)
    parents = parent_map(root)
    _, segments = paragraph_segments(p, parents)
    text = op.get("text", "")
    if not text:
        return cid

    ref_run: ET.Element | None = None
    insert_after = op.get("type") == "insert_after"
    if insert_after:
        previous = [seg for seg in segments if seg["end"] <= pos]
        if previous:
            ref_run = previous[-1]["run"]
    else:
        following = [seg for seg in segments if seg["start"] >= pos]
        if following:
            ref_run = following[0]["run"]
    if ref_run is None and segments:
        ref_run = segments[0]["run"]

    insertion = make_ins(text, cid, author, when, ref_run)
    if ref_run is None:
        p.append(insertion)
    else:
        container = parents[ref_run]
        idx = list(container).index(ref_run)
        container.insert(idx + (1 if insert_after else 0), insertion)
    return cid + 1


def apply_comment(
    root: ET.Element,
    comments_root: ET.Element,
    op: dict[str, Any],
    cid: int,
    author: str,
    when: str,
) -> int:
    located = locate(root, op)
    if located is None:
        raise PatchError(f"Could not find comment anchor for operation: {op}")
    p, start, end, _ = located
    ensure_boundaries(root, p, start, end)
    parents = parent_map(root)
    runs_and_text = unique_runs_for_range(p, parents, start, end)
    runs = [run for run, _ in runs_and_text]
    container = assert_same_container(runs, parents)
    children = list(container)
    first_idx = children.index(runs[0])
    last_idx = children.index(runs[-1])

    start_marker = ET.Element(w("commentRangeStart"))
    start_marker.set(w("id"), str(cid))
    end_marker = ET.Element(w("commentRangeEnd"))
    end_marker.set(w("id"), str(cid))
    ref_run = ET.Element(w("r"))
    ref = ET.SubElement(ref_run, w("commentReference"))
    ref.set(w("id"), str(cid))

    container.insert(first_idx, start_marker)
    container.insert(last_idx + 2, end_marker)
    container.insert(last_idx + 3, ref_run)
    add_comment_body(comments_root, cid, author, when, op.get("comment", ""))
    return cid + 1


def normalize_manifest(data: Any) -> list[dict[str, Any]]:
    if isinstance(data, list):
        return data
    if isinstance(data, dict) and isinstance(data.get("edits"), list):
        return data["edits"]
    raise PatchError("Manifest must be a JSON list or an object with an 'edits' list")


def target_parts(files: dict[str, bytes], op: dict[str, Any]) -> list[str]:
    part = op.get("part")
    if part:
        if part not in files:
            raise PatchError(f"Requested part not found: {part}")
        return [part]
    return story_part_names(files)


def apply_manifest(in_docx: Path, manifest_path: Path, out_docx: Path, author: str) -> None:
    files, order = read_zip(in_docx)
    settings_root = ensure_settings(files)
    roots: dict[str, ET.Element] = {
        name: parse_xml(files, name) for name in story_part_names(files)
    }
    comments_root: ET.Element | None = None
    if "word/comments.xml" in files:
        comments_root = parse_xml(files, "word/comments.xml")

    with manifest_path.open("r", encoding="utf-8") as fh:
        edits = normalize_manifest(json.load(fh))

    all_roots = list(roots.values()) + [settings_root]
    if comments_root is not None:
        all_roots.append(comments_root)
    cid = next_id(all_roots)
    when = dt.datetime.now(dt.UTC).replace(microsecond=0).isoformat().replace("+00:00", "Z")

    applied = 0
    for index, op in enumerate(edits, start=1):
        typ = op.get("type")
        last_error: Exception | None = None
        for part in target_parts(files, op):
            root = roots.get(part)
            if root is None:
                continue
            try:
                if typ in {"replace", "delete"}:
                    cid = apply_replace_or_delete(root, op, cid, author, when)
                elif typ in {"insert_after", "insert_before"}:
                    cid = apply_insert(root, op, cid, author, when)
                elif typ == "comment":
                    if comments_root is None:
                        comments_root = ensure_comments(files)
                    cid = apply_comment(root, comments_root, op, cid, author, when)
                else:
                    raise PatchError(f"Unsupported operation type: {typ}")
                applied += 1
                last_error = None
                break
            except PatchError as exc:
                last_error = exc
        if last_error is not None:
            raise PatchError(f"Edit {index} failed: {last_error}") from last_error

    for name, root in roots.items():
        files[name] = serialize(root)
    files["word/settings.xml"] = serialize(settings_root)
    if comments_root is not None:
        files["word/comments.xml"] = serialize(comments_root)
    write_zip(out_docx, files, order)
    print(f"[OK] wrote {out_docx} (applied={applied})")


def main() -> int:
    parser = argparse.ArgumentParser(description="Apply true tracked edits/comments to a DOCX.")
    parser.add_argument("input_docx", type=Path)
    parser.add_argument("manifest_json", type=Path)
    parser.add_argument("--out", required=True, type=Path)
    parser.add_argument("--author", default="Moss")
    args = parser.parse_args()

    try:
        apply_manifest(args.input_docx, args.manifest_json, args.out, args.author)
        return 0
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
