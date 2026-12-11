#!/usr/bin/env python3
"""
PDF -> Word / Excel converter with two fidelity modes.

  editable : text stays real, editable text (fonts, colours, images, tables, layout
             are rebuilt as closely as Word/Excel allow). Uses pdf2docx.
  exact    : every page is rendered at high DPI and placed on a page of identical size.
             Looks 100% identical (colours, watermark, fonts, images) and exports back
             to PDF identically, but the content is a picture (not editable).

Usage:
  python convert.py input.pdf word  [--mode editable|exact] [-o out.docx]
  python convert.py input.pdf excel [--mode editable|exact] [-o out.xlsx]
  python convert.py input.pdf word  --mode exact --dpi 300
"""
import argparse
import io
import sys
from pathlib import Path

import fitz  # PyMuPDF


# ----------------------------------------------------------------------------
# WORD
# ----------------------------------------------------------------------------
def pdf_to_word_editable(pdf_path: Path, out_path: Path) -> None:
    from pdf2docx import Converter

    cv = Converter(str(pdf_path))
    try:
        cv.convert(str(out_path), start=0, end=None)
    finally:
        cv.close()



def _make_floating_behind_text(shape) -> None:
    """Turn an inline picture into a page-anchored picture behind text at (0,0)."""
    from lxml import etree
    inline = shape._inline
    ns = {"wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"}
    WP = "{%s}" % ns["wp"]
    anchor = etree.SubElement(inline.getparent(), WP + "anchor", attrib={
        "distT": "0", "distB": "0", "distL": "0", "distR": "0", "simplePos": "0",
        "relativeHeight": "0", "behindDoc": "1", "locked": "1",
        "layoutInCell": "1", "allowOverlap": "1"})
    sp = etree.SubElement(anchor, WP + "simplePos", x="0", y="0")
    ph = etree.SubElement(anchor, WP + "positionH", relativeFrom="page")
    etree.SubElement(ph, WP + "posOffset").text = "0"
    pv = etree.SubElement(anchor, WP + "positionV", relativeFrom="page")
    etree.SubElement(pv, WP + "posOffset").text = "0"
    anchor.append(inline.find(WP + "extent"))
    etree.SubElement(anchor, WP + "effectExtent", l="0", t="0", r="0", b="0")
    etree.SubElement(anchor, WP + "wrapNone")
    anchor.append(inline.find(WP + "docPr"))
    anchor.append(inline.find(WP + "cNvGraphicFramePr")) if inline.find(WP + "cNvGraphicFramePr") is not None else None
    for child in list(inline):
        if child.tag.endswith("graphic"):
            anchor.append(child)
    inline.getparent().remove(inline)

def pdf_to_word_exact(pdf_path: Path, out_path: Path, dpi: int = 300) -> None:
    from docx import Document
    from docx.enum.section import WD_SECTION
    from docx.shared import Pt, Emu

    src = fitz.open(str(pdf_path))
    doc = Document()
    zoom = dpi / 72.0

    for i, page in enumerate(src):
        w_pt, h_pt = page.rect.width, page.rect.height
        if i == 0:
            section = doc.sections[0]
        else:
            section = doc.add_section(WD_SECTION.NEW_PAGE)

        section.page_width = Pt(w_pt)
        section.page_height = Pt(h_pt)
        for side in ("left_margin", "right_margin", "top_margin", "bottom_margin",
                     "header_distance", "footer_distance"):
            setattr(section, side, Emu(0))

        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
        png = io.BytesIO(pix.tobytes("png"))

        para = doc.paragraphs[-1] if i == 0 and doc.paragraphs else doc.add_paragraph()
        pf = para.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.line_spacing = 1
        run = para.add_run()
        shape = run.add_picture(png, width=Pt(w_pt), height=Pt(h_pt))
        _make_floating_behind_text(shape)  # exact page-sized, pinned at (0,0)
        para.paragraph_format.line_spacing = Pt(1)  # tiny paragraph -> no blank pages
    doc.save(str(out_path))


# ----------------------------------------------------------------------------
# EXCEL
# ----------------------------------------------------------------------------
def _rgb_hex(color_int: int) -> str:
    return f"{(color_int >> 16) & 255:02X}{(color_int >> 8) & 255:02X}{color_int & 255:02X}"


def pdf_to_excel_editable(pdf_path: Path, out_path: Path) -> None:
    """One sheet per page. Tables become real cells; other text keeps font/size/colour."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    src = fitz.open(str(pdf_path))
    wb = Workbook()
    wb.remove(wb.active)
    thin = Side(style="thin", color="000000")

    for pno, page in enumerate(src, start=1):
        ws = wb.create_sheet(f"Page {pno}")
        row = 1
        table_rects = []

        # 1) tables -> real cells
        try:
            finder = page.find_tables()
            tables = finder.tables
        except Exception:
            tables = []
        for t in tables:
            table_rects.append(fitz.Rect(t.bbox))
        # collect spans with positions
        spans = []
        for block in page.get_text("dict")["blocks"]:
            for line in block.get("lines", []):
                for sp in line["spans"]:
                    if sp["text"].strip():
                        spans.append(sp)

        def span_in_tables(sp):
            r = fitz.Rect(sp["bbox"])
            return any(r.intersects(tr) for tr in table_rects)

        # 2) free text above/between/below tables, sorted by y
        items = []
        for sp in spans:
            if not span_in_tables(sp):
                items.append(("text", sp["bbox"][1], sp))
        for t in tables:
            items.append(("table", t.bbox[1], t))
        items.sort(key=lambda x: x[1])

        # group text spans of same line
        i = 0
        while i < len(items):
            kind, y, obj = items[i]
            if kind == "text":
                line_spans = [obj]
                j = i + 1
                while j < len(items) and items[j][0] == "text" and abs(items[j][1] - y) < 3:
                    line_spans.append(items[j][2])
                    j += 1
                line_spans.sort(key=lambda s: s["bbox"][0])
                col = 1
                for sp in line_spans:
                    c = ws.cell(row=row, column=col, value=sp["text"])
                    flags = sp["flags"]
                    c.font = Font(name=sp["font"].split("+")[-1].split("-")[0],
                                  size=round(sp["size"], 1),
                                  bold=bool(flags & 16),
                                  italic=bool(flags & 2),
                                  color=_rgb_hex(sp["color"]))
                    col += 1
                row += 1
                i = j
            else:
                data = obj.extract()
                for r_i, rec in enumerate(data):
                    for c_i, val in enumerate(rec):
                        c = ws.cell(row=row + r_i, column=c_i + 1, value=val)
                        c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
                        c.alignment = Alignment(wrap_text=True, vertical="top")
                        if r_i == 0:
                            c.font = Font(bold=True)
                row += len(data) + 1
                i += 1

        # 3) images
        from openpyxl.drawing.image import Image as XLImage
        for img in page.get_images(full=True):
            try:
                base = src.extract_image(img[0])
                xi = XLImage(io.BytesIO(base["image"]))
                ws.add_image(xi, f"H{max(1, row)}")
                row += 20
            except Exception:
                pass

        for col_cells in ws.columns:
            width = max((len(str(c.value)) for c in col_cells if c.value), default=8)
            ws.column_dimensions[col_cells[0].column_letter].width = min(60, width + 2)

        # print setup so exporting to PDF keeps the page size
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth = 1
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    wb.save(str(out_path))


def pdf_to_excel_exact(pdf_path: Path, out_path: Path, dpi: int = 200) -> None:
    """Each page rendered as an image on its own sheet, sized to the PDF page."""
    from openpyxl import Workbook
    from openpyxl.drawing.image import Image as XLImage

    src = fitz.open(str(pdf_path))
    wb = Workbook()
    wb.remove(wb.active)
    zoom = dpi / 72.0
    for pno, page in enumerate(src, start=1):
        ws = wb.create_sheet(f"Page {pno}")
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
        img = XLImage(io.BytesIO(pix.tobytes("png")))
        img.width = page.rect.width * 96 / 72   # points -> pixels at 96 dpi
        img.height = page.rect.height * 96 / 72
        ws.add_image(img, "A1")
        ws.page_margins.left = ws.page_margins.right = 0
        ws.page_margins.top = ws.page_margins.bottom = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1
        ws.page_setup.orientation = "landscape" if page.rect.width > page.rect.height else "portrait"
    wb.save(str(out_path))


# ----------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description="PDF -> Word/Excel")
    ap.add_argument("pdf", type=Path)
    ap.add_argument("target", choices=["word", "excel"])
    ap.add_argument("--mode", choices=["editable", "exact"], default="editable")
    ap.add_argument("--dpi", type=int, default=300, help="render DPI for exact mode")
    ap.add_argument("-o", "--output", type=Path)
    a = ap.parse_args()

    if not a.pdf.exists():
        sys.exit(f"File not found: {a.pdf}")
    ext = ".docx" if a.target == "word" else ".xlsx"
    out = a.output or a.pdf.with_name(a.pdf.stem + ("_exact" if a.mode == "exact" else "") + ext)

    if a.target == "word":
        (pdf_to_word_exact(a.pdf, out, a.dpi) if a.mode == "exact"
         else pdf_to_word_editable(a.pdf, out))
    else:
        (pdf_to_excel_exact(a.pdf, out, a.dpi) if a.mode == "exact"
         else pdf_to_excel_editable(a.pdf, out))
    print(f"Created: {out}")


if __name__ == "__main__":
    main()
