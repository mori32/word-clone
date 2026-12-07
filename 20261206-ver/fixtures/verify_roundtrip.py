"""Compare the A7 save against the source package using Python's ZIP and XML readers."""
from __future__ import annotations

import argparse
from hashlib import file_digest
import json
from pathlib import Path
from urllib.parse import unquote
from xml.etree import ElementTree as ET
from zipfile import ZipFile

WORD_NS = {
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "http://purl.oclc.org/ooxml/wordprocessingml/main",
}
PACKAGE_RELS = "http://schemas.openxmlformats.org/package/2006/relationships"
OFFICE_DOCUMENT = {
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
    "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument",
}
EDIT_AT = "試運転を終えた"
INSERTION = "本日の"


def main_part(archive: ZipFile) -> str:
    rels = ET.fromstring(archive.read("_rels/.rels"))
    targets = [
        unquote(rel.get("Target", "")).lstrip("/")
        for rel in rels.findall(f"{{{PACKAGE_RELS}}}Relationship")
        if rel.get("Type") in OFFICE_DOCUMENT and rel.get("TargetMode") != "External"
    ]
    if len(targets) != 1 or not targets[0]:
        raise ValueError("Expected one internal main document part")
    return targets[0]


def parse_body(xml: bytes) -> tuple[ET.Element, ET.Element, str]:
    parser = ET.XMLParser(target=ET.TreeBuilder(insert_comments=True, insert_pis=True))
    root = ET.fromstring(xml, parser=parser)
    namespace = root.tag.removeprefix("{").partition("}")[0]
    body = root.find(f"{{{namespace}}}body")
    if namespace not in WORD_NS or body is None:
        raise ValueError("Missing Word document body")
    return root, body, namespace


def canonical(element: ET.Element) -> str:
    return ET.canonicalize(
        xml_data=ET.tostring(element, encoding="unicode"), with_comments=True, rewrite_prefixes=True,
    )


def apply_expected_insertion(xml: bytes) -> ET.Element:
    root, body, namespace = parse_body(xml)
    candidates = []
    for paragraph in body.findall(f"{{{namespace}}}p"):
        runs = list(paragraph.iter(f"{{{namespace}}}t"))
        text = "".join(run.text or "" for run in runs)
        if EDIT_AT in text:
            if text.count(EDIT_AT) != 1 or INSERTION + EDIT_AT in text:
                raise ValueError("The original edit marker must occur once without the insertion")
            candidates.append((runs, text.index(EDIT_AT)))
    if len(candidates) != 1:
        raise ValueError("The original edit marker must occur in exactly one body paragraph")

    runs, offset = candidates[0]
    for run in runs:
        text = run.text or ""
        if offset < len(text):
            run.text = text[:offset] + INSERTION + text[offset:]
            if run.text[:1].isspace() or run.text[-1:].isspace():
                run.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            return root
        offset -= len(text)
    raise ValueError("Cannot map the edit marker back to a text element")


def sha256(path: Path) -> str:
    with path.open("rb") as stream:
        return file_digest(stream, "sha256").hexdigest()


def verify(source: Path, output: Path) -> dict:
    with ZipFile(source) as original, ZipFile(output) as saved:
        original_names = original.namelist()
        saved_names = saved.namelist()
        if set(original_names) != set(saved_names) or len(set(original_names)) != len(original_names) or len(set(saved_names)) != len(saved_names):
            raise ValueError("The set of DOCX entries changed or contains duplicate entries")

        part = main_part(original)
        for name in original_names:
            if name != part and original.read(name) != saved.read(name):
                raise ValueError(f"Unexpected change outside the main document part: {name}")

        expected = apply_expected_insertion(original.read(part))
        actual, _, _ = parse_body(saved.read(part))
        if canonical(expected) != canonical(actual):
            raise ValueError("The main document XML differs beyond the expected insertion")

    return {
        "sourceSha256": sha256(source),
        "outputSha256": sha256(output),
        "expectedEdit": INSERTION + EDIT_AT,
        "onlyEditedTextChanged": True,
        "unchangedPackageEntries": len(original_names) - 1,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--report", type=Path)
    args = parser.parse_args()
    report = json.dumps(verify(args.source, args.output), ensure_ascii=False, indent=2)
    if args.report:
        with args.report.open("x", encoding="utf-8") as stream:
            stream.write(report + "\n")
    print(report)


if __name__ == "__main__":
    main()
