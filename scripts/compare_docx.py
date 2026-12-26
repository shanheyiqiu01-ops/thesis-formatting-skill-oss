#!/usr/bin/env python3
"""Read-only before/after DOCX integrity comparison; no manuscript text in reports."""
from __future__ import annotations

import argparse
import hashlib
import json
from pathlib import Path
import re
from zipfile import ZipFile, BadZipFile
from lxml import etree
from audit_academic_docx import W, M, NS, qn, field_instructions


def digest(items):
    return hashlib.sha256(json.dumps(items, ensure_ascii=False, sort_keys=True).encode("utf-8")).hexdigest()


def math_semantic(element):
    """Retain math structure, values and math attributes, not run typography."""
    if element.tag == qn(W, "rPr"):
        return None
    children = [item for child in element if (item := math_semantic(child)) is not None]
    return [element.tag, sorted(element.attrib.items()), element.text or "", children]


def snapshot(path):
    values = {}
    parser = etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False)
    with ZipFile(path) as package:
        names = package.namelist()
        if "word/document.xml" not in names:
            raise ValueError("word/document.xml is missing")
        parts = sorted(name for name in names if re.fullmatch(r"word/(?:document|header\d+|footer\d+|footnotes|endnotes)\.xml", name))
        for name in parts:
            root = etree.fromstring(package.read(name), parser=parser)
            paragraphs = [
                "".join(p.xpath(".//w:t[not(ancestor::m:oMath)]/text()", namespaces=NS))
                for p in root.xpath(".//w:p", namespaces=NS)
            ]
            equations = [math_semantic(node) for node in root.xpath(".//m:oMath", namespaces=NS)]
            bookmarks = [
                (n.tag, n.get(qn(W, "name")), n.get(qn(W, "id")))
                for n in root.xpath(".//w:bookmarkStart | .//w:bookmarkEnd", namespaces=NS)
            ]
            values[name] = {
                "paragraph_text": digest(paragraphs),
                "paragraph_count": len(paragraphs),
                "math": digest(equations),
                "math_count": len(equations),
                "fields": digest(field_instructions(root)),
                "bookmarks": digest(bookmarks),
            }
        for name in sorted(names):
            if name.startswith(("word/media/", "word/embeddings/")) and not name.endswith("/"):
                values[name] = {"payload": hashlib.sha256(package.read(name)).hexdigest()}
    return values


def compare(before, after):
    a, b = snapshot(before), snapshot(after)
    changes = []
    for key in sorted(a.keys() | b.keys()):
        if key not in a:
            changes.append({"part": key, "status": "added"})
        elif key not in b:
            changes.append({"part": key, "status": "removed"})
        else:
            changes.extend({"part": key, "component": k, "status": "changed"}
                           for k in sorted(a[key].keys() | b[key].keys())
                           if a[key].get(k) != b[key].get(k))
    return {"equal_for_selected_checks": not changes, "changes": changes}


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("before", type=Path)
    p.add_argument("after", type=Path)
    args = p.parse_args()
    try:
        result = compare(args.before, args.after)
    except (OSError, BadZipFile, KeyError, ValueError, RuntimeError, etree.XMLSyntaxError):
        print(json.dumps({"error": "An input DOCX could not be read."}))
        return 2
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0 if result["equal_for_selected_checks"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
