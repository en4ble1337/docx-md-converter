#!/usr/bin/env python3
"""
docx2md - Convert Word documents (.docx) to Markdown (.md)
100% local. No cloud. No API calls. Just your files, your machine.

Usage:
    python docx2md.py document.docx
    python docx2md.py document.docx -o output.md
    python docx2md.py document.docx --extract-images
"""

import argparse
import os
import re
import sys
from pathlib import Path

try:
    from docx import Document
    from docx.oxml.ns import qn
    from docx.enum.text import WD_ALIGN_PARAGRAPH
except ImportError:
    print("\n[ERROR] python-docx is not installed.")
    print("Run this command to install it:\n")
    print("    pip install python-docx\n")
    sys.exit(1)


def extract_hyperlink_url(paragraph, rel_part):
    """Pull hyperlink URLs from the paragraph's relationship XML."""
    urls = {}
    for hyperlink in paragraph._element.findall(qn("w:hyperlink")):
        r_id = hyperlink.get(qn("r:id"))
        if r_id and rel_part:
            try:
                rel = rel_part.rels.get(r_id)
                if rel:
                    text_parts = []
                    for run_elem in hyperlink.findall(qn("w:r")):
                        t = run_elem.find(qn("w:t"))
                        if t is not None and t.text:
                            text_parts.append(t.text)
                    link_text = "".join(text_parts)
                    urls[link_text] = rel.target_ref
            except Exception:
                pass
    return urls


def get_run_text(run):
    """Extract text from a run, applying bold and italic formatting."""
    text = run.text or ""
    if not text.strip():
        return text

    if run.bold and run.italic:
        return f"***{text}***"
    elif run.bold:
        return f"**{text}**"
    elif run.italic:
        return f"*{text}*"
    return text


def process_paragraph(paragraph, rel_part, list_state):
    """Convert a single paragraph to its Markdown equivalent."""
    style_name = paragraph.style.name if paragraph.style else ""
    style_lower = style_name.lower()

    # Headings
    if style_lower.startswith("heading"):
        try:
            level = int(style_name.split()[-1])
            level = min(level, 6)
        except (ValueError, IndexError):
            level = 1
        text = paragraph.text.strip()
        if not text:
            return ""
        return f"{'#' * level} {text}"

    # Title
    if style_lower == "title":
        text = paragraph.text.strip()
        return f"# {text}" if text else ""

    # Subtitle
    if style_lower == "subtitle":
        text = paragraph.text.strip()
        return f"## {text}" if text else ""

    # Gather hyperlinks for this paragraph
    hyperlinks = extract_hyperlink_url(paragraph, rel_part)

    # Build paragraph text from runs
    parts = []
    for run in paragraph.runs:
        parts.append(get_run_text(run))
    text = "".join(parts)

    # Inject markdown links where hyperlink text appears
    for link_text, url in hyperlinks.items():
        if link_text in text:
            text = text.replace(link_text, f"[{link_text}]({url})", 1)

    # Style based list detection (catches lists that don't have numPr XML)
    if "list bullet" in style_lower or "list paragraph" in style_lower:
        if "number" not in style_lower:
            return f"- {text.strip()}"
    if "list number" in style_lower:
        key = f"style_{style_lower}"
        list_state[key] = list_state.get(key, 0) + 1
        return f"{list_state[key]}. {text.strip()}"

    # List items via numPr XML (handles docs from real Word with numbering definitions)
    numPr = paragraph._element.find(qn("w:pPr"))
    is_list = False
    if numPr is not None:
        numPr_elem = numPr.find(qn("w:numPr"))
        if numPr_elem is not None:
            is_list = True
            ilvl_elem = numPr_elem.find(qn("w:ilvl"))
            indent_level = int(ilvl_elem.get(qn("w:val"), "0")) if ilvl_elem is not None else 0
            indent = "    " * indent_level

            numId_elem = numPr_elem.find(qn("w:numId"))
            num_id = numId_elem.get(qn("w:val"), "0") if numId_elem is not None else "0"

            # Detect ordered vs unordered from style name
            if "list number" in style_lower or "numbered" in style_lower:
                key = f"{num_id}_{indent_level}"
                list_state[key] = list_state.get(key, 0) + 1
                return f"{indent}{list_state[key]}. {text.strip()}"
            else:
                return f"{indent}- {text.strip()}"

    # Quote / block quote
    if "quote" in style_lower:
        lines = text.strip().split("\n")
        return "\n".join(f"> {line}" for line in lines)

    # Horizontal rule hint (common in templates)
    if not text.strip() and paragraph.runs:
        return ""

    return text.strip()


def process_table(table):
    """Convert a Word table to a Markdown table."""
    rows = table.rows
    if not rows:
        return ""

    md_rows = []
    for i, row in enumerate(rows):
        cells = [cell.text.strip().replace("|", "\\|") for cell in row.cells]
        md_rows.append("| " + " | ".join(cells) + " |")

        # Add separator after header row
        if i == 0:
            sep = "| " + " | ".join(["---"] * len(cells)) + " |"
            md_rows.append(sep)

    return "\n".join(md_rows)


def extract_images(doc, output_dir):
    """Extract embedded images from the DOCX and save them."""
    images_dir = os.path.join(output_dir, "images")
    os.makedirs(images_dir, exist_ok=True)

    image_count = 0
    for rel in doc.part.rels.values():
        if "image" in rel.reltype:
            image_count += 1
            ext = os.path.splitext(rel.target_ref)[-1] or ".png"
            filename = f"image_{image_count:03d}{ext}"
            filepath = os.path.join(images_dir, filename)
            with open(filepath, "wb") as f:
                f.write(rel.target_part.blob)

    return image_count


def convert(docx_path, output_path=None, do_extract_images=False):
    """Main conversion: DOCX file in, Markdown file out."""
    docx_path = Path(docx_path)
    if not docx_path.exists():
        print(f"[ERROR] File not found: {docx_path}")
        sys.exit(1)

    if not docx_path.suffix.lower() == ".docx":
        print(f"[ERROR] Not a .docx file: {docx_path}")
        sys.exit(1)

    doc = Document(str(docx_path))
    rel_part = doc.part

    if output_path is None:
        output_path = docx_path.with_suffix(".md")
    else:
        output_path = Path(output_path)

    output_dir = str(output_path.parent)

    # Extract images if requested
    if do_extract_images:
        count = extract_images(doc, output_dir)
        if count > 0:
            print(f"Extracted {count} image(s) to {os.path.join(output_dir, 'images')}/")
        else:
            print("No embedded images found.")

    md_lines = []
    list_state = {}
    prev_was_empty = False

    for element in doc.element.body:
        tag = element.tag.split("}")[-1] if "}" in element.tag else element.tag

        if tag == "p":
            from docx.text.paragraph import Paragraph
            para = Paragraph(element, doc)
            line = process_paragraph(para, rel_part, list_state)

            # Collapse multiple blank lines
            if not line:
                if not prev_was_empty:
                    md_lines.append("")
                    prev_was_empty = True
                continue

            md_lines.append(line)
            prev_was_empty = False

            # Reset list counters if not a list item
            if not line.lstrip().startswith(("-", "1.", "2.", "3.", "4.", "5.", "6.", "7.", "8.", "9.")):
                list_state.clear()

        elif tag == "tbl":
            from docx.table import Table as DocxTable
            tbl = DocxTable(element, doc)
            table_md = process_table(tbl)
            if table_md:
                md_lines.append("")
                md_lines.append(table_md)
                md_lines.append("")
                prev_was_empty = True

    # Clean up trailing whitespace
    markdown = "\n".join(md_lines).strip() + "\n"

    # Write output
    with open(str(output_path), "w", encoding="utf-8") as f:
        f.write(markdown)

    print(f"Converted: {docx_path.name} -> {output_path.name}")
    print(f"Output:    {output_path.resolve()}")


def main():
    parser = argparse.ArgumentParser(
        description="Convert .docx files to Markdown. 100%% local, no cloud dependencies.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python docx2md.py report.docx                   Convert to report.md (same folder)
  python docx2md.py report.docx -o ~/notes.md     Convert to specific output path
  python docx2md.py report.docx --extract-images   Also extract embedded images
        """,
    )
    parser.add_argument("input", help="Path to the .docx file")
    parser.add_argument("-o", "--output", help="Output .md file path (default: same name, .md extension)")
    parser.add_argument(
        "--extract-images",
        action="store_true",
        help="Extract embedded images to an 'images' folder next to the output",
    )

    args = parser.parse_args()
    convert(args.input, args.output, args.extract_images)


if __name__ == "__main__":
    main()
