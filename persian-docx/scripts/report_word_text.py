"""Compare the logical body and footnote text of two Word files."""

from itertools import zip_longest
import re
import unicodedata
from xml.etree import ElementTree as ET
from zipfile import ZipFile


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
IGNORED = {"del", "moveFrom", "drawing", "pict", "txbxContent"}
DIRECTION = str.maketrans("", "", "\u200e\u200f\u061c\u2066\u2067\u2068\u2069")


def normalize(text):
    return " ".join(unicodedata.normalize("NFC", text.translate(DIRECTION)).split())


def paragraphs(element):
    fields = []

    def read(node, parts):
        tag = node.tag.removeprefix(W)
        if tag in IGNORED:
            return
        if tag == "fldSimple" and re.match(r"\s*TOC\b", node.get(W + "instr", "")):
            return
        if tag == "fldChar":
            kind = node.get(W + "fldCharType")
            if kind == "begin":
                fields.append("")
            elif kind == "end" and fields:
                fields.pop()
        elif tag == "instrText" and fields:
            fields[-1] += node.text or ""
        elif tag in {"t", "tab", "br"} and not any(re.match(r"\s*TOC\b", field) for field in fields):
            parts.append((node.text or "") if tag == "t" else " ")
        else:
            for item in node:
                read(item, parts)

    def walk(node):
        tag = node.tag.removeprefix(W)
        if tag in IGNORED:
            return
        if tag == "p":
            parts = []
            read(node, parts)
            text = normalize("".join(parts))
            if text:
                yield text
        else:
            for item in node:
                yield from walk(item)

    return list(walk(element))


def content(source):
    with ZipFile(source) as archive:
        root = ET.fromstring(archive.read("word/document.xml"))
        body = root.find(W + "body")
        if body is None:
            raise ValueError("بدنهٔ Word یافت نشد.")
        text = paragraphs(body)
        instructions = "".join(node.text or "" for node in body.iter(W + "instrText"))
        if re.search(r"\bTOC\b", instructions) or any(
            re.match(r"\s*TOC\b", node.get(W + "instr", "")) for node in body.iter(W + "fldSimple")
        ):
            if "فهرست مطالب" in text:
                text.remove("فهرست مطالب")
        if "word/footnotes.xml" not in archive.namelist():
            return text, []
        notes = ET.fromstring(archive.read("word/footnotes.xml"))
        by_id = {note.get(W + "id"): paragraphs(note) for note in notes}
        return text, [
            by_id[ref.get(W + "id")] for ref in body.iter(W + "footnoteReference")
        ]


def compare(expected, candidate):
    try:
        expected_parts = content(expected)
        candidate_parts = content(candidate)
    except ET.ParseError as exc:
        raise ValueError("ساختار XML فایل Word معتبر نیست.") from exc
    for label, planned, actual in zip(("بند یا سلول", "پانویس"), expected_parts, candidate_parts):
        for index, (left, right) in enumerate(zip_longest(planned, actual), 1):
            if left != right:
                return (
                    f"{label} {index} با نسخهٔ بازخوانی‌شده یکسان نیست. "
                    f"انتظار: {str(left)[:100]!r}؛ Word: {str(right)[:100]!r}"
                )
    return None
