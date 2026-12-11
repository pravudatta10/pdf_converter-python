# PDF -> Word / Excel converter

## Install
    pip install -r requirements.txt

## Use
    python convert.py file.pdf word  --mode exact      # looks identical, not editable
    python convert.py file.pdf word  --mode editable   # editable text, layout rebuilt
    python convert.py file.pdf excel --mode exact
    python convert.py file.pdf excel --mode editable
    python convert.py file.pdf word --mode exact --dpi 400 -o result.docx

## Which mode?
| Need | Mode |
|------|------|
| Output must look 100% like the PDF (colours, watermark, fonts, images) and export back to the same PDF | exact |
| You must edit the text/tables | editable |

Exact mode: each page becomes a page-sized picture pinned at (0,0) behind the text layer,
page size and zero margins match the PDF. Higher --dpi = sharper (bigger file).

Editable mode cannot be 100% identical: Word/Excel have no equivalent for every PDF feature,
and fonts that are not installed on the machine get substituted. Install the PDF's fonts
before opening/exporting for the closest result.

## Tip: best of both
Keep the exact .docx as the master for printing/exporting, and the editable .docx for changes.
