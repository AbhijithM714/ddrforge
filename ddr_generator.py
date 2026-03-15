"""
DDR Generator -- AI-Powered Detailed Diagnostic Report Builder
============================================================
Reads an Inspection Report PDF + a Thermal Images PDF,
calls Claude claude-sonnet-4-20250514 to extract & synthesise findings,
then generates a structured Word (.docx) report.

Usage:
    python ddr_generator.py \
        --inspection "Sample_Report.pdf" \
        --thermal    "Thermal_Images.pdf" \
        --output     "DDR_Output.docx"

Requirements:
    pip install anthropic pymupdf python-docx pillow
"""

import argparse
import base64
import json
import re
import sys
from io import BytesIO
from pathlib import Path

try:
    import fitz                              # PyMuPDF
    from anthropic import Anthropic
    from docx import Document as DocxDoc
    from docx.shared import Pt, RGBColor, Inches, Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    from PIL import Image
except ImportError as e:
    sys.exit(
        f"\n[ERROR] Missing dependency: {e}\n"
        "Run:  pip install anthropic pymupdf python-docx pillow\n"
    )

#  STEP 1 - Extract pages from PDFs as base-64 PNG

def pdf_to_b64_images(pdf_path: str, max_pages: int = 30, dpi: int = 150) -> list[str]:
    """
    Convert each page of a PDF to a base-64 PNG string.
    Returns a list of base-64 strings (one per page, up to max_pages).
    """
    doc = fitz.open(pdf_path)
    images = []
    for page_num in range(min(len(doc), max_pages)):
        page = doc[page_num]
        mat = fitz.Matrix(dpi / 72, dpi / 72)
        pix = page.get_pixmap(matrix=mat)
        img_bytes = pix.tobytes("png")
        images.append(base64.standard_b64encode(img_bytes).decode("utf-8"))
    doc.close()
    return images


#  STEP 2 - Send pages to Claude and extract structured DDR data

EXTRACTION_PROMPT = """
You are a building inspection analyst. You have been given pages from:
1. An Inspection Report (visual observations, checklist, site photos)
2. A Thermal Imaging Report (IR camera images with temperature readings)

Your task is to extract and combine the information into a structured DDR
(Detailed Diagnostic Report) JSON object. Be factual — only report what
is present in the documents. If something is not available, set its value
to "Not Available".

Return ONLY a valid JSON object (no markdown fences, no extra text) with
this exact structure:

{
  "property_details": {
    "client_name": "",
    "address": "",
    "property_type": "",
    "floors": "",
    "age": "",
    "inspection_date": "",
    "inspected_by": "",
    "previous_audit": "",
    "previous_repairs": "",
    "inspection_score": ""
  },
  "issue_summary": "One paragraph summary of the main issues found.",
  "areas": [
    {
      "area_name": "e.g. Hall – Skirting Level",
      "negative_observations": ["list of problems found here"],
      "positive_observations": ["list of source/cause areas identified"],
      "thermal_findings": {
        "hotspot": "e.g. 28.8°C or Not Available",
        "coldspot": "e.g. 23.4°C or Not Available",
        "interpretation": "What the thermal pattern indicates"
      },
      "image_refs": "Photo numbers or image file names referenced"
    }
  ],
  "root_causes": [
    { "cause": "Name", "explanation": "Details" }
  ],
  "severity": [
    { "area": "", "level": "HIGH|MODERATE|LOW", "reasoning": "" }
  ],
  "recommended_actions": [
    { "title": "", "priority": "HIGH|MODERATE|LOW", "steps": ["step1", "step2"] }
  ],
  "additional_notes": ["note1", "note2"],
  "missing_info": ["item1", "item2"],
  "observation_summary": [
    { "point_no": "1", "negative": "Impacted area description", "ref_no": "1.1", "positive": "Source/exposed area" }
  ]
}
"""


def extract_ddr_data(
    inspection_images: list[str],
    thermal_images: list[str],
    client: Anthropic,
    model: str = "claude-sonnet-4-20250514"
) -> dict:
    """
    Send both document sets to Claude and get structured DDR JSON back.
    Processes in batches to stay within context limits.
    """
    # Build content array: first all inspection pages, then thermal pages
    content = [{"type": "text", "text": "=== INSPECTION REPORT PAGES ==="}]
    for i, b64 in enumerate(inspection_images[:15]):       # cap at 15 pages each
        content.append({"type": "text", "text": f"Inspection page {i+1}:"})
        content.append({"type": "image", "source": {"type": "base64", "media_type": "image/png", "data": b64}})

    content.append({"type": "text", "text": "\n=== THERMAL IMAGES REPORT PAGES ==="})
    for i, b64 in enumerate(thermal_images[:15]):
        content.append({"type": "text", "text": f"Thermal page {i+1}:"})
        content.append({"type": "image", "source": {"type": "base64", "media_type": "image/png", "data": b64}})

    content.append({"type": "text", "text": "\n\n" + EXTRACTION_PROMPT})

    print("[INFO] Sending documents to Claude for analysis...")
    response = client.messages.create(
        model=model,
        max_tokens=4096,
        messages=[{"role": "user", "content": content}]
    )
    raw = response.content[0].text

    # Parse JSON – strip accidental markdown fences if Claude adds them
    raw = re.sub(r"^```(?:json)?\s*", "", raw.strip(), flags=re.IGNORECASE)
    raw = re.sub(r"\s*```$", "", raw.strip())
    try:
        return json.loads(raw)
    except json.JSONDecodeError:
        print("[WARN] Could not parse Claude response as JSON. Dumping raw text.")
        print(raw[:2000])
        raise


#  STEP 3 - Build the Word Document from extracted data

# colour constants (RGB tuples)
C_DARK   = RGBColor(0x2E, 0x2E, 0x2E)
C_AMBER  = RGBColor(0xE8, 0xA0, 0x20)
C_WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
C_RED    = RGBColor(0xC0, 0x00, 0x00)
C_GREY   = RGBColor(0x66, 0x66, 0x66)

# severity colours
SEVERITY_FILLS = {
    "HIGH":        "FDECEA",
    "MODERATE-HIGH":"FFF3CD",
    "MODERATE":    "E9F5E9",
    "LOW":         "D5E8F0",
}


def _set_cell_bg(cell, hex_colour: str):
    """Set Word table cell background colour."""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_colour)
    tcPr.append(shd)


def _para_with_run(doc_or_cell, text: str, bold=False, italic=False,
                   size=11, color=None, align=WD_ALIGN_PARAGRAPH.LEFT) -> None:
    """Add a paragraph with a single formatted run."""
    para = doc_or_cell.add_paragraph()
    para.alignment = align
    run = para.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    run.font.name = "Arial"
    if color:
        run.font.color.rgb = color


def _section_heading(doc, text: str, level: int = 1) -> None:
    """Add a styled heading."""
    para = doc.add_heading(text, level=level)
    for run in para.runs:
        run.font.name = "Arial"
        run.font.color.rgb = C_DARK
    para.paragraph_format.space_before = Pt(14)
    para.paragraph_format.space_after  = Pt(6)


def _two_col_table(doc, rows: list[tuple[str, str]]) -> None:
    """Render a 2-column key/value table."""
    tbl = doc.add_table(rows=len(rows), cols=2)
    tbl.style = "Table Grid"
    tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    for r_idx, (key, val) in enumerate(rows):
        cells = tbl.rows[r_idx].cells
        _set_cell_bg(cells[0], "2E2E2E" if r_idx == 0 else "D5E8F0")
        _set_cell_bg(cells[1], "2E2E2E" if r_idx == 0 else "FFFFFF")
        p0 = cells[0].paragraphs[0]
        p1 = cells[1].paragraphs[0]
        r0 = p0.add_run(key)
        r1 = p1.add_run(val)
        for r in [r0, r1]:
            r.bold = r_idx == 0
            r.font.name = "Arial"
            r.font.size = Pt(10)
            r.font.color.rgb = C_WHITE if r_idx == 0 else C_DARK


def build_docx(data: dict, output_path: str) -> None:
    doc = DocxDoc()

    # Default style
    style = doc.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(11)

    # -- Cover --
    doc.add_paragraph()
    title = doc.add_heading("DETAILED DIAGNOSTIC REPORT", 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in title.runs:
        run.font.name = "Arial"
        run.font.size = Pt(24)

    sub = doc.add_paragraph("AI-Generated Property Health Assessment")
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub.runs[0].italic = True
    sub.runs[0].font.name = "Arial"

    doc.add_paragraph()
    pd = data.get("property_details", {})
    _two_col_table(doc, [
        ("Field", "Value"),
        ("Client / Property", pd.get("client_name", "Not Available") + "  |  " + pd.get("address", "Not Available")),
        ("Property Type",     pd.get("property_type", "Not Available")),
        ("Floors",            pd.get("floors", "Not Available")),
        ("Inspection Date",   pd.get("inspection_date", "Not Available")),
        ("Inspected By",      pd.get("inspected_by", "Not Available")),
        ("Previous Audit",    pd.get("previous_audit", "Not Available")),
        ("Previous Repairs",  pd.get("previous_repairs", "Not Available")),
        ("Inspection Score",  pd.get("inspection_score", "Not Available")),
    ])
    doc.add_page_break()

    # -- 1. Property Issue Summary --
    _section_heading(doc, "1. PROPERTY ISSUE SUMMARY")
    doc.add_paragraph(data.get("issue_summary", "Not Available"))

    # -- 2. Area-wise Observations --
    doc.add_page_break()
    _section_heading(doc, "2. AREA-WISE OBSERVATIONS")
    for idx, area in enumerate(data.get("areas", []), 1):
        _section_heading(doc, f"2.{idx}  {area.get('area_name', 'Area')}", level=2)

        doc.add_paragraph("Visual Observations (Problems):").runs[0].bold = True
        for obs in area.get("negative_observations", []):
            p = doc.add_paragraph(obs, style="List Bullet")
            p.runs[0].font.name = "Arial"
            p.runs[0].font.size = Pt(10)

        doc.add_paragraph("Source / Positive-Side (Root Location):").runs[0].bold = True
        for obs in area.get("positive_observations", []):
            p = doc.add_paragraph(obs, style="List Bullet")
            p.runs[0].font.name = "Arial"
            p.runs[0].font.size = Pt(10)

        tf = area.get("thermal_findings", {})
        doc.add_paragraph("Thermal Findings:").runs[0].bold = True
        _two_col_table(doc, [
            ("Thermal Metric", "Value"),
            ("Hotspot",        tf.get("hotspot", "Not Available")),
            ("Coldspot",       tf.get("coldspot", "Not Available")),
            ("Interpretation", tf.get("interpretation", "Not Available")),
        ])
        doc.add_paragraph()

        refs = area.get("image_refs", "Not Available")
        p_ref = doc.add_paragraph(f"Image References: {refs}")
        p_ref.runs[0].italic = True
        p_ref.runs[0].font.size = Pt(10)
        p_ref.runs[0].font.color.rgb = C_GREY

    # -- 3. Probable Root Cause --
    doc.add_page_break()
    _section_heading(doc, "3. PROBABLE ROOT CAUSE")
    for i, rc in enumerate(data.get("root_causes", []), 1):
        _section_heading(doc, f"3.{i}  {rc.get('cause', '')}", level=2)
        doc.add_paragraph(rc.get("explanation", "Not Available"))

    # --- 4. Severity Assessment --
    doc.add_page_break()
    _section_heading(doc, "4. SEVERITY ASSESSMENT")
    severity_rows = data.get("severity", [])
    if severity_rows:
        tbl = doc.add_table(rows=len(severity_rows) + 1, cols=3)
        tbl.style = "Table Grid"
        headers = ["Issue Area", "Severity", "Reasoning"]
        for ci, h_text in enumerate(headers):
            cell = tbl.rows[0].cells[ci]
            _set_cell_bg(cell, "2E2E2E")
            run = cell.paragraphs[0].add_run(h_text)
            run.bold = True; run.font.name = "Arial"; run.font.size = Pt(10)
            run.font.color.rgb = C_WHITE
        for ri, sv in enumerate(severity_rows, 1):
            lvl = sv.get("level", "LOW").upper()
            fill = SEVERITY_FILLS.get(lvl, "FFFFFF")
            cells = tbl.rows[ri].cells
            _set_cell_bg(cells[0], fill)
            _set_cell_bg(cells[1], fill)
            _set_cell_bg(cells[2], "FFFFFF")
            for ci, txt in enumerate([sv.get("area",""), lvl, sv.get("reasoning","")]):
                run = cells[ci].paragraphs[0].add_run(txt)
                run.bold = ci == 1
                run.font.name = "Arial"
                run.font.size = Pt(10)
    doc.add_paragraph()

    # -- 5. Recommended Actions --
    doc.add_page_break()
    _section_heading(doc, "5. RECOMMENDED ACTIONS")
    for i, action in enumerate(data.get("recommended_actions", []), 1):
        _section_heading(doc, f"Action {i} – {action.get('title','')} (Priority: {action.get('priority','')})", level=2)
        for step in action.get("steps", []):
            p = doc.add_paragraph(step, style="List Bullet")
            p.runs[0].font.name = "Arial"
            p.runs[0].font.size = Pt(10)

    # -- 6. Additional Notes --
    doc.add_page_break()
    _section_heading(doc, "6. ADDITIONAL NOTES")
    for note in data.get("additional_notes", []):
        p = doc.add_paragraph(note, style="List Bullet")
        p.runs[0].font.name = "Arial"
        p.runs[0].font.size = Pt(10)

    # -- 7. Missing / Unclear Information --
    _section_heading(doc, "7. MISSING OR UNCLEAR INFORMATION")
    missing = data.get("missing_info", [])
    if missing:
        _two_col_table(doc, [("Missing Item", "Status")] + [(m, "Not Available") for m in missing])
    else:
        doc.add_paragraph("All required information was available in the source documents.")

    # -- Summary Table --
    doc.add_page_break()
    _section_heading(doc, "OBSERVATION SUMMARY TABLE")
    obs_rows = data.get("observation_summary", [])
    if obs_rows:
        tbl = doc.add_table(rows=len(obs_rows) + 1, cols=4)
        tbl.style = "Table Grid"
        col_headers = ["Point No.", "Impacted Area (–ve)", "Ref No.", "Source/Exposed Area (+ve)"]
        for ci, h_txt in enumerate(col_headers):
            cell = tbl.rows[0].cells[ci]
            _set_cell_bg(cell, "2E2E2E")
            run = cell.paragraphs[0].add_run(h_txt)
            run.bold = True; run.font.name = "Arial"; run.font.size = Pt(10)
            run.font.color.rgb = C_WHITE
        for ri, row in enumerate(obs_rows, 1):
            vals = [row.get("point_no",""), row.get("negative",""), row.get("ref_no",""), row.get("positive","")]
            fills = ["FFF3CD", "FFF3CD", "D5E8F0", "D5E8F0"]
            for ci, (txt, fill) in enumerate(zip(vals, fills)):
                cell = tbl.rows[ri].cells[ci]
                _set_cell_bg(cell, fill)
                run = cell.paragraphs[0].add_run(txt)
                run.font.name = "Arial"; run.font.size = Pt(10)

    doc.save(output_path)
    print(f"[SUCCESS] DDR saved to: {output_path}")


#  MAIN

def main():
    parser = argparse.ArgumentParser(description="AI DDR Generator – converts inspection PDFs to a Word report")
    parser.add_argument("--inspection", required=True, help="Path to inspection report PDF")
    parser.add_argument("--thermal",    required=True, help="Path to thermal images PDF")
    parser.add_argument("--output",     default="DDR_Report.docx", help="Output .docx path")
    parser.add_argument("--api-key",    default=None, help="Anthropic API key (or set ANTHROPIC_API_KEY env var)")
    args = parser.parse_args()

    # Check files exist
    for f, label in [(args.inspection, "Inspection Report"), (args.thermal, "Thermal Images")]:
        if not Path(f).is_file():
            sys.exit(f"[ERROR] {label} file not found: {f}")

    # Set up Anthropic client
    import os
    api_key = args.api_key or os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        sys.exit(
            "[ERROR] No API key provided.\n"
            "Either pass --api-key YOUR_KEY  or  export ANTHROPIC_API_KEY=YOUR_KEY"
        )
    client = Anthropic(api_key=api_key)

    # Step 1 - Convert PDFs to images
    print(f"[INFO] Reading inspection PDF: {args.inspection}")
    insp_images = pdf_to_b64_images(args.inspection)
    print(f"  -> {len(insp_images)} pages extracted")

    print(f"[INFO] Reading thermal PDF: {args.thermal}")
    therm_images = pdf_to_b64_images(args.thermal)
    print(f"  -> {len(therm_images)} pages extracted")

    # Step 2 - Extract DDR data via Claude
    ddr_data = extract_ddr_data(insp_images, therm_images, client)

    # (Optional) save the raw JSON for debugging
    json_path = Path(args.output).stem + "_raw.json"
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(ddr_data, f, indent=2, ensure_ascii=False)
    print(f"[INFO] Raw extracted data saved to: {json_path}")

    # Step 3 - Build Word document
    print("[INFO] Building Word document...")
    build_docx(ddr_data, args.output)


if __name__ == "__main__":
    main()
