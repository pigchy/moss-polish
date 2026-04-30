#!/usr/bin/env python3
"""Validate basic DOCX package integrity and summarize review markup."""

from __future__ import annotations

import argparse
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def w(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


def parse_part(zf: zipfile.ZipFile, name: str) -> ET.Element:
    try:
        return ET.fromstring(zf.read(name))
    except KeyError as exc:
        raise RuntimeError(f"Missing part: {name}") from exc
    except ET.ParseError as exc:
        raise RuntimeError(f"Invalid XML in {name}: {exc}") from exc


def story_names(names: list[str]) -> list[str]:
    parts = ["word/document.xml"]
    for name in sorted(names):
        if name.startswith(("word/header", "word/footer")) and name.endswith(".xml"):
            parts.append(name)
    for name in ["word/footnotes.xml", "word/endnotes.xml"]:
        if name in names:
            parts.append(name)
    return [name for name in parts if name in names]


def validate_docx(path: Path) -> dict[str, int | bool]:
    if not path.exists():
        raise RuntimeError(f"File not found: {path}")
    with zipfile.ZipFile(path, "r") as zf:
        bad = zf.testzip()
        if bad:
            raise RuntimeError(f"Corrupt ZIP member: {bad}")
        names = zf.namelist()
        for required in ["[Content_Types].xml", "word/document.xml"]:
            if required not in names:
                raise RuntimeError(f"Missing required part: {required}")
        parse_part(zf, "[Content_Types].xml")
        settings_has_track = False
        if "word/settings.xml" in names:
            settings_has_track = parse_part(zf, "word/settings.xml").find(w("trackRevisions")) is not None

        insertions = deletions = del_text = comments = comment_refs = 0
        for name in story_names(names):
            root = parse_part(zf, name)
            insertions += sum(1 for _ in root.iter(w("ins")))
            deletions += sum(1 for _ in root.iter(w("del")))
            del_text += sum(1 for _ in root.iter(w("delText")))
            comment_refs += sum(1 for _ in root.iter(w("commentReference")))
        if "word/comments.xml" in names:
            comments_root = parse_part(zf, "word/comments.xml")
            comments = sum(1 for _ in comments_root.iter(w("comment")))

    if deletions and del_text == 0:
        raise RuntimeError("Found tracked deletions but no w:delText nodes")
    if (insertions or deletions) and not settings_has_track:
        raise RuntimeError("Found revisions but word/settings.xml lacks w:trackRevisions")
    return {
        "track_revisions": settings_has_track,
        "insertions": insertions,
        "deletions": deletions,
        "comments": comments,
        "comment_references": comment_refs,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Validate a DOCX and summarize review markup.")
    parser.add_argument("docx", type=Path)
    args = parser.parse_args()
    try:
        summary = validate_docx(args.docx)
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 1
    print("[OK] DOCX validates")
    for key, value in summary.items():
        print(f"{key}: {value}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
