"""Read-only inspection of trusted, local WPS practice files. Python 3.9+."""
import argparse
import json
import posixpath as path
import re
from collections import Counter
from xml.etree import ElementTree as ET
from zipfile import ZipFile, BadZipFile


def xml(z, name):
    return ET.fromstring(z.read(name))


def links(z, name):
    base, leaf = path.split(name)
    rel = path.join(base, "_rels", leaf + ".rels")
    return {r.get("Id"): (r.get("Type").split("/")[-1],
            path.normpath(path.join(base, r.get("Target"))).lstrip("/"))
            for r in xml(z, rel) if r.get("TargetMode") != "External"}


def target(z, name, kind):
    return next(v for t, v in links(z, name).values() if t == kind)


def deck(z):
    doc = "ppt/presentation.xml"
    refs = links(z, doc)
    masters = {v: [] for t, v in refs.values() if t == "slideMaster"}
    fades, fonts = [], Counter()
    slides = xml(z, doc).findall("./{*}sldIdLst/{*}sldId")
    for num, slide in enumerate(slides, 1):
        rid = next(x for k, x in slide.attrib.items() if k.endswith("}id"))
        name = refs[rid][1]
        master = target(z, target(z, name, "slideLayout"), "slideMaster")
        masters.setdefault(master, []).append(num)
        root = xml(z, name)
        if root.find(".//{*}transition/{*}fade") is not None:
            fades.append(num)
        for run in root.findall(".//{*}r"):
            ea = run.find("./{*}rPr/{*}ea")
            fonts[ea.get("typeface") if ea is not None else "(inherited)"] += 1
    report = []
    for m, pages in masters.items():
        scheme = xml(z, target(z, m, "theme")).find(".//{*}fontScheme")
        item = dict(master=m, pages=pages, scheme=scheme.get("name"))
        for key in ("majorFont", "minorFont"):
            group = scheme.find("{*}" + key)
            item[key] = {k: el.get("typeface") if el is not None else None
                         for k, el in (("ea", group.find("{*}ea")),
                         ("Hans", group.find("{*}font[@script='Hans']")))}
        report.append(item)
    return dict(slides=len(slides), fade_pages=fades, masters=report, run_ea=fonts)


def sheet(z):
    styles = xml(z, "xl/styles.xml").findall("./{*}dxfs/{*}dxf")
    out = {}
    for name in sorted(z.namelist()):
        if not re.fullmatch(r"xl/worksheets/sheet\d+\.xml", name):
            continue
        rows = []
        for cf in xml(z, name).findall(".//{*}conditionalFormatting"):
            area = cf.get("sqref") or cf.findtext("{*}sqref")
            for rule in cf.findall("{*}cfRule"):
                idx = rule.get("dxfId")
                style = styles[int(idx)] if idx is not None else rule.find("{*}dxf")
                colors = {}
                if style is not None:
                    for tag in ("fgColor", "bgColor", "color"):
                        colors[tag] = [el.attrib for el in style.findall(".//{*}" + tag)]
                rows.append(dict(area=area, rule=rule.attrib, colors=colors,
                                 formulas=[el.text for el in rule
                                           if el.tag.split("}")[-1] in ("f", "formula")]))
        out[name] = rows
    return out


def paragraphs(z, headings):
    body = xml(z, "word/document.xml")
    texts = ["".join(t.text or "" for t in p.iter()
                     if t.tag.endswith("}t")).strip()
             for p in body.findall(".//{*}p")]
    return dict(paragraphs=len(texts), standalone={h: texts.count(h) for h in headings})


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("file")
    cli.add_argument("--heading", action="append", default=[])
    args = cli.parse_args()
    kind = path.splitext(args.file)[1].lower()
    readers = {".pptx": deck, ".xlsx": sheet,
               ".docx": lambda z: paragraphs(z, args.heading)}
    if kind not in readers:
        cli.error("Use .pptx, .xlsx or .docx")
    try:
        with ZipFile(args.file) as z:
            result = readers[kind](z)
    except (BadZipFile, ET.ParseError, KeyError, StopIteration, OSError,
            ValueError, IndexError, AttributeError) as err:
        cli.error("Unreadable or unsupported OOXML structure: " + type(err).__name__)
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
