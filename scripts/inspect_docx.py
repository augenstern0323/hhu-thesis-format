#!/usr/bin/env python3
"""Summarize a DOCX's section settings and fields without modifying it."""

import argparse
from collections import Counter
import json
from pathlib import Path
import re
import xml.etree.ElementTree as ET
from zipfile import BadZipFile, ZipFile

WORD = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"w": WORD}


def word(name):
    return f"{{{WORD}}}{name}"


def attr(element, name):
    return element.get(word(name)) if element is not None else None


def enabled(element):
    return element is not None and attr(element, "val") not in {"0", "false", "off"}


def dimensions(element, keys):
    return {
        key: round(int(value) * 25.4 / 1440, 2)
        for key in keys
        if (value := attr(element, key)) is not None
    }


def section_settings(section):
    numerals = section.find("w:pgNumType", NS)
    links = {}
    for kind in ("header", "footer"):
        links[kind] = {
            attr(ref, "type"): ref.get(f"{{{REL}}}id")
            for ref in section.findall(f"w:{kind}Reference", NS)
        }
    return {
        "break": attr(section.find("w:type", NS), "val") or "nextPage",
        "page_mm": dimensions(section.find("w:pgSz", NS), ("w", "h")),
        "margins_mm": dimensions(
            section.find("w:pgMar", NS),
            ("top", "left", "bottom", "right", "header", "footer", "gutter"),
        ),
        "page_number": {"format": attr(numerals, "fmt"), "start": attr(numerals, "start")},
        "different_first_page": enabled(section.find("w:titlePg", NS)),
        "direct_references": links,
    }


def field_types(root):
    pending = []
    for element in root.iter():
        if element.tag == word("fldSimple"):
            words = (attr(element, "instr") or "").split()
            if words:
                yield words[0].upper()
        elif element.tag == word("fldChar"):
            kind = attr(element, "fldCharType")
            if kind == "begin":
                pending.append([])
            elif pending and kind in ("separate", "end"):
                words = "".join(pending[-1] or []).split()
                if words:
                    yield words[0].upper()
                if kind == "end":
                    pending.pop()
                else:
                    pending[-1] = None
        elif element.tag == word("instrText") and pending and pending[-1] is not None:
            pending[-1].append(element.text or "")


def read_report(path):
    with ZipFile(path) as archive:
        document = ET.fromstring(archive.read("word/document.xml"))
        settings_path = "word/settings.xml"
        settings = (
            ET.fromstring(archive.read(settings_path))
            if settings_path in archive.namelist()
            else ET.Element("settings")
        )
        body = document.find("w:body", NS)
        if body is None:
            raise ValueError("找不到 DOCX 的正文部件")
        sections = body.findall(".//w:p/w:pPr/w:sectPr", NS) + body.findall("w:sectPr", NS)
        styles = Counter(attr(item, "val") for item in body.findall(".//w:p/w:pPr/w:pStyle", NS))
        styles.pop(None, None)
        fields = {"word/document.xml": dict(Counter(field_types(document)))}
        for name in sorted(set(archive.namelist())):
            if re.fullmatch(r"word/(?:header[^/]*|footer[^/]*|footnotes|endnotes)\.xml", name):
                result = Counter(field_types(ET.fromstring(archive.read(name))))
                if result:
                    fields[name] = dict(result)
        return {
            "different_odd_even_headers_footers": enabled(settings.find("w:evenAndOddHeaders", NS)),
            "mirror_margins": enabled(settings.find("w:mirrorMargins", NS)),
            "sections": [section_settings(section) for section in sections],
            "explicit_paragraph_styles": dict(styles),
            "fields_by_part": fields,
        }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("docx", type=Path)
    args = parser.parse_args()
    try:
        report = read_report(args.docx)
    except (OSError, ValueError, KeyError, ET.ParseError, BadZipFile) as error:
        parser.exit(2, f"无法读取 DOCX：{error}\n")
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
