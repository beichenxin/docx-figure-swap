"""Plan and verify targeted replacements of inline PNG figures in a DOCX file."""

import argparse
import hashlib
import io
import json
import posixpath
import zipfile
from collections import Counter, defaultdict
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import unquote, urlsplit

from lxml import etree
from PIL import Image

DOC = "word/document.xml"
RELS = "word/_rels/document.xml.rels"
NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
MAX_UNPACKED = 256 * 1024 * 1024


def check(ok, message):
    if not ok:
        raise ValueError(message)


def sha(data):
    return hashlib.sha256(data).hexdigest()


def xml(data):
    parser = etree.XMLParser(resolve_entities=False, load_dtd=False, no_network=True)
    root = etree.fromstring(data, parser)
    check(not root.getroottree().docinfo.doctype, "Unsupported XML document type")
    return root


def query(node, expression):
    return node.xpath(expression, namespaces=NS)


def read_package(data):
    with zipfile.ZipFile(io.BytesIO(data)) as source:
        names = source.namelist()
        check(len(names) == len(set(names)), "Duplicate ZIP entries")
        check(DOC in names and RELS in names, "Missing Word document or relationships")
        check(
            not any(n.lower().startswith("_xmlsignatures/") for n in names),
            "Signed documents are unsupported",
        )
        check(
            sum(e.file_size for e in source.infolist()) <= MAX_UNPACKED,
            "Uncompressed package exceeds 256 MiB",
        )
        return {name: source.read(name) for name in names}


def relationships(entries):
    """Index references across the package, including headers and footers."""
    references = defaultdict(list)
    for name, payload in entries.items():
        if not name.endswith(".rels"):
            continue
        base = posixpath.dirname(posixpath.dirname(name))
        for rel in xml(payload):
            if rel.get("TargetMode") == "External" or not rel.get("Target"):
                continue
            target = unquote(urlsplit(rel.get("Target")).path)
            part = posixpath.normpath(posixpath.join("/", base, target)).lstrip("/")
            references[part].append((name, rel.get("Id"), rel.get("Type", "")))
    return references


@dataclass
class Figure:
    part: str
    caption: str
    outer: etree._Element
    inner: etree._Element

    def resize(self, size):
        width = int(self.outer.get("cx"))
        height = round(width * size[1] / size[0])
        check(0 < height <= 2147483647, "Invalid display height")
        for node in (self.outer, self.inner):
            node.set("cy", str(height))
        return {"width_emu": width, "height_emu": height}


def identify(blip, part, refs, uses):
    rid = blip.get(etree.QName(NS["r"], "embed"))
    check(len(refs) == 1 and uses[rid] == 1, "Shared image")
    check(refs[0][2].endswith("/image"), "Unexpected relationship type")
    check(not query(blip, "@r:link"), "Linked image")
    # Word commonly records the DPI policy as an extension on ordinary PNGs.
    dpi = "{http://schemas.microsoft.com/office/drawing/2010/main}useLocalDpi"
    for extension in query(blip, "a:extLst/*"):
        check(
            len(extension) == 1 and extension[0].tag == dpi,
            "Alternate image or unsupported extension",
        )
    frames = query(blip, "ancestor::wp:inline")
    check(len(frames) == 1, "Floating or nested image")
    frame = frames[0]
    check(
        len(query(frame, ".//pic:pic")) == len(query(frame, ".//a:blip")) == 1,
        "Composite image",
    )
    for crop in query(frame, ".//a:srcRect | .//a:fillRect"):
        check(all(value == "0" for value in crop.attrib.values()), "Cropped image")
    transform = query(frame, ".//pic:spPr/a:xfrm")
    check(len(transform) == 1, "Missing or ambiguous transform")
    t = transform[0]
    check(
        t.get("rot", "0") == "0"
        and all(t.get(k, "0") in ("0", "false") for k in ("flipH", "flipV")),
        "Rotated or mirrored image",
    )
    outer, inner = query(frame, "wp:extent"), query(t, "a:ext")
    check(len(outer) == len(inner) == 1, "Missing or ambiguous image size")
    for axis in ("cx", "cy"):
        value = outer[0].get(axis, "")
        check(
            value.isdecimal() and int(value) > 0 and inner[0].get(axis) == value,
            "Invalid or mismatched image dimensions",
        )
    paragraphs = query(frame, "ancestor::w:p")
    check(
        len(paragraphs) == 1 and query(paragraphs[0], "parent::w:body"),
        "Picture outside a top-level body paragraph",
    )
    paragraph = paragraphs[0]
    check(
        len(query(paragraph, ".//w:drawing | .//w:pict")) == 1,
        "Multiple pictures in one paragraph",
    )
    following = query(paragraph, "following-sibling::*[1][self::w:p]")
    check(
        following and not query(following[0], ".//w:drawing | .//w:pict"),
        "Missing caption paragraph",
    )
    caption = "".join(query(following[0], ".//w:t/text()"))
    check(caption.strip(), "Empty caption")
    return Figure(part, caption, outer[0], inner[0])


def inventory(entries, root):
    refs = relationships(entries)
    uses = Counter(query(root, ".//@r:*"))
    by_id = {}
    for part, links in refs.items():
        for owner, rid, _ in links:
            if owner == RELS:
                check(rid and rid not in by_id, "Invalid relationship ID")
                by_id[rid] = part
    figures, skipped = {}, []
    for blip in query(root, ".//a:blip"):
        part = by_id.get(blip.get(etree.QName(NS["r"], "embed")))
        try:
            check(
                part
                and part.startswith("word/media/")
                and part.lower().endswith(".png")
                and entries.get(part, b"").startswith(b"\x89PNG\r\n\x1a\n"),
                "Expected embedded PNG",
            )
            figures[part] = identify(blip, part, refs[part], uses)
        except ValueError as error:
            skipped.append({"part": part, "reason": str(error)})
    return figures, skipped


def write_new(path, data):
    with path.open("xb") as stream:
        try:
            stream.write(data)
            stream.flush()
        except OSError:
            stream.close()
            path.unlink(missing_ok=True)
            raise


def encode_json(obj):
    return (json.dumps(obj, indent=2, ensure_ascii=False) + "\n").encode()


def plan(source, manifest):
    source, manifest = source.absolute(), manifest.absolute()
    check(source.parent == manifest.parent, "Save the plan beside the source")
    check(
        source.suffix.lower() == ".docx" and manifest.suffix.lower() == ".json",
        "Expected a DOCX source and a JSON plan",
    )
    data = source.read_bytes()
    entries = read_package(data)
    figures, skipped = inventory(entries, xml(entries[DOC]))
    rows = [
        {"part": f.part, "caption": f.caption, "image": None} for f in figures.values()
    ]
    write_new(
        manifest,
        encode_json(
            {
                "source": source.name,
                "source_sha256": sha(data),
                "output": source.stem + ".revised.docx",
                "replacements": rows,
                "skipped": skipped,
            }
        ),
    )
    print(f"Eligible figures: {len(rows)}. Skipped images: {len(skipped)}.")


def sibling(folder, name, suffix):
    check(
        isinstance(name, str)
        and name
        and "/" not in name
        and "\\" not in name
        and Path(name).name == name
        and Path(name).suffix.lower() == suffix,
        f"Use a local {suffix} filename without a directory",
    )
    return folder / name


def png_size(data):
    with Image.open(io.BytesIO(data), formats=["PNG"]) as image:
        check(not getattr(image, "is_animated", False), "Animated PNGs are unsupported")
        image.verify()
    with Image.open(io.BytesIO(data), formats=["PNG"]) as image:
        image.load()
        return image.size


def apply(manifest, dry_run=False):
    spec = json.loads(manifest.read_text(encoding="utf-8"))
    source = sibling(manifest.parent, spec["source"], ".docx")
    output = sibling(manifest.parent, spec["output"], ".docx")
    audit = output.with_suffix(".audit.json")
    check(not output.exists() and not audit.exists(), "Output or audit already exists")
    data = source.read_bytes()
    check(sha(data) == spec["source_sha256"], "Source changed. Generate a new plan.")
    before = read_package(data)
    root = xml(before[DOC])
    figures, _ = inventory(before, root)
    jobs = spec["replacements"]
    check(len({job["part"] for job in jobs}) == len(jobs), "Duplicate figure")
    after = before.copy()
    records = []
    for job in jobs:
        if job["image"] is None:
            continue
        part = job["part"]
        check(part in figures, "Image missing, shared, or unsupported")
        figure = figures[part]
        check(job["caption"] == figure.caption, "Caption mismatch")
        replacement = sibling(manifest.parent, job["image"], ".png").read_bytes()
        size = png_size(replacement)
        records.append(
            {
                "index": list(figures).index(part) + 1,
                "image_sha256": sha(replacement),
                "pixels": size,
                **figure.resize(size),
            }
        )
        after[part] = replacement
    check(records, "Choose at least one image in the plan")

    # Keep the original XML byte-for-byte if no display dimensions changed.
    after_xml = etree.tostring(
        root, encoding="UTF-8", xml_declaration=True, standalone=True
    )
    original_root = xml(before[DOC])
    if etree.tostring(root) != etree.tostring(original_root):
        after[DOC] = after_xml
        # Undo just the approved height edits in a fresh parse, then compare trees.
        restored = xml(after_xml)
        targets, _ = inventory(after, restored)
        originals, _ = inventory(before, original_root)
        for job in jobs:
            if job["image"] is not None:
                key = job["part"]
                for node in (targets[key].inner, targets[key].outer):
                    node.set("cy", originals[key].outer.get("cy"))
        check(
            etree.tostring(restored, method="c14n")
            == etree.tostring(original_root, method="c14n"),
            "Unexpected XML change",
        )

    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", compression=zipfile.ZIP_DEFLATED) as package:
        for name, content in after.items():
            package.writestr(name, content)
    result = buffer.getvalue()
    check(read_package(result) == after, "Package verification failed")
    check(
        sha(source.read_bytes()) == spec["source_sha256"],
        "Source changed during processing",
    )
    if dry_run:
        print(f"Verified {len(records)} replacements in memory. No files written.")
        return
    report = {
        "source_sha256": sha(data),
        "output_sha256": sha(result),
        "changed_parts": [k for k in before if before[k] != after[k]],
        "figures": records,
        "rendered": False,
    }
    write_new(output, result)
    try:
        write_new(audit, encode_json(report))
    except Exception:
        output.unlink(missing_ok=True)
        raise
    print(f"Updated {len(records)} figures. Inspect the revised layout before sharing.")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    create = sub.add_parser("plan", help="List eligible figures and their captions")
    create.add_argument("source", type=Path)
    create.add_argument("manifest", type=Path)
    run = sub.add_parser("apply", help="Verify and apply the selected replacements")
    run.add_argument("manifest", type=Path)
    run.add_argument(
        "--dry-run", action="store_true", help="Verify without writing output"
    )
    args = parser.parse_args()
    try:
        if args.command == "plan":
            plan(args.source, args.manifest)
        else:
            apply(args.manifest, args.dry_run)
    except (
        ValueError,
        OSError,
        KeyError,
        TypeError,
        RuntimeError,
        SyntaxError,
        zipfile.BadZipFile,
        etree.LxmlError,
        Image.DecompressionBombError,
    ) as error:
        parser.exit(1, f"Error: {error}\n")


if __name__ == "__main__":
    main()
