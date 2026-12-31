# DOCX Figure Swap

Replace selected PNG figures in a Word document while keeping their display widths. The tool identifies each picture by its embedded file and the text immediately below it. It checks the source version before writing a new document and a separate verification report.

| Original figure | Replacement with a wider aspect ratio |
| :---: | :---: |
| ![Blue bars above the original caption and table](before.png) | ![Green bars at the same width with the caption and table shifted up](after.png) |

Both panels show the same region of a synthetic report rendered with LibreOffice. The figure stays 120 mm wide. Its height drops from 60 mm to 40 mm, so the caption and table move up. Check page breaks in your target editor after any change in aspect ratio.

## Quick start

Use Python 3.10 or later. From the extracted project directory, run the following commands with a trusted document named `report.docx` and a replacement named `chart.png`.

```sh
python3 -m venv .venv
. .venv/bin/activate
python -m pip install -r requirements.txt
python docx_figure_swap.py plan report.docx plan.json
```

Open `plan.json`. Find the matching entry under `replacements` and set its `image` field to the replacement filename. Leave every other `image` set to `null` unless you want to replace more figures in the same run. Keep the generated part name, caption, and source hash intact.

```json
{
  "part": "word/media/image1.png",
  "caption": "Figure 1. Quarterly totals",
  "image": "chart.png"
}
```

Check the proposed changes in memory, then apply them.

```sh
python docx_figure_swap.py apply plan.json --dry-run
python docx_figure_swap.py apply plan.json
```

The default outputs are `report.revised.docx` and `report.revised.audit.json`. Existing plans, outputs, and audit files are protected against overwrites. Keep the source, plan, and images together. Use plain filenames in the plan.

## What gets checked

- A SHA-256 digest ties the plan to a specific source document. Generate a fresh plan if the source changes.
- Each selected image must have a unique reference. The picture's inner and outer dimensions must agree. Both heights are recalculated from the replacement's pixel aspect ratio.
- Each replacement must decode as a static PNG. The tool reopens the finished package in memory and checks every entry against its expected content.
- The report lists changed package entries, hashes, pixel dimensions, and display sizes in English Metric Units (36,000 EMU per millimeter). The `rendered` flag stays false because the CLI does not run a layout engine.

## Supported documents

Use an ordinary, unsigned DOCX with one embedded inline PNG per top-level body paragraph and a separate caption paragraph immediately below. The next paragraph supplies the caption text, even if it uses a custom style. **Review the detected captions before assigning images.**

The plan lists skipped images and reasons for unsupported main-document drawings. Shared, floating, cropped, mirrored, rotated, and linked pictures are outside the supported set. Headers, footers, text boxes, and tables are outside the replacement scope. The uncompressed package size limit is 256 MiB.

## Privacy

Processing is local. The plan contains document filenames and caption text. The revised file retains original content, embedded metadata, and the complete replacement PNG. Review the document, plan, images, and report before sharing them. This tool does not anonymize documents.

## Run the tests

```sh
python -m pip install 'python-docx>=1.1.2'
python -m unittest -v
```

The tests create temporary documents and images. They exercise batch replacements, shared image references, changed captions, invalid files, and output protection.
