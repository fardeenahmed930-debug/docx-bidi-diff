"""Compare direct paragraph and run direction settings in Word documents."""
import argparse
import json
import sys
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
MAX_XML_BYTES = 16 * 1024 * 1024


def tag(name):
    return W + name


def direct_flag(element, property_group, name):
    flag = element.find(f"{tag(property_group)}/{tag(name)}")
    if flag is None:
        return None
    value = flag.get(tag("val"), "true").lower()
    if value in {"true", "on", "1"}:
        return True
    if value in {"false", "off", "0"}:
        return False
    raise ValueError(f"Invalid {name} boolean value: {value!r}")


def text_of(element):
    return "".join(part.text or "" for part in element.iter(tag("t")))


def snapshot(path):
    with ZipFile(path) as package:
        member = package.getinfo("word/document.xml")
        if member.file_size > MAX_XML_BYTES:
            raise ValueError("word/document.xml exceeds the 16 MiB limit")
        xml = package.read(member)
    # OOXML parts do not need a DTD. Check parsed text even for UTF-16 XML.
    if b"<!DOCTYPE" in xml.replace(b"\x00", b""):
        raise ValueError("DTD declarations are not supported")
    root = ET.fromstring(xml)
    body = root.find(tag("body"))
    if root.tag != tag("document") or body is None:
        raise ValueError("Expected a Transitional WordprocessingML document body")
    paragraphs = []
    for paragraph in body.iter(tag("p")):
        # Compare immediate runs only. Runs in hyperlinks and revision wrappers
        # need an explicit alignment policy before they can be compared reliably.
        runs = [(text_of(run), direct_flag(run, "rPr", "rtl"))
                for run in paragraph.findall(tag("r"))]
        paragraphs.append((text_of(paragraph), direct_flag(paragraph, "pPr", "bidi"), runs))
    return paragraphs


def compare(before, after):
    if [p[0] for p in before] != [p[0] for p in after]:
        raise ValueError("Paragraph text differs. Compare documents with identical paragraph text.")
    changes = []
    skipped = []
    for index, ((_, old_bidi, old_runs), (_, new_bidi, new_runs)) in enumerate(
        zip(before, after), start=1
    ):
        if old_bidi != new_bidi:
            changes.append({"paragraph": index, "setting": "w:bidi",
                            "before": old_bidi, "after": new_bidi})
        if [r[0] for r in old_runs] != [r[0] for r in new_runs]:
            skipped.append(index)
            continue
        for run, ((_, old_rtl), (_, new_rtl)) in enumerate(zip(old_runs, new_runs), start=1):
            if old_rtl != new_rtl:
                changes.append({"paragraph": index, "run": run, "setting": "w:rtl",
                                "before": old_rtl, "after": new_rtl})
    return {"changes": changes, "skipped_run_alignment": skipped}


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("before")
    parser.add_argument("after")
    args = parser.parse_args(argv)
    try:
        report = compare(snapshot(args.before), snapshot(args.after))
    except (OSError, ValueError, KeyError, RuntimeError, BadZipFile, ET.ParseError) as error:
        parser.exit(2, f"error: {error}\n")
    print(json.dumps(report, indent=2))
    return int(any(report.values()))


if __name__ == "__main__":
    sys.exit(main())
