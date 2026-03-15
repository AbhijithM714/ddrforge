# DDR Generator – AI-Powered Detailed Diagnostic Report

## What This System Does

Reads two PDF documents:
- **Inspection Report** – visual observations, checklist, site photos
- **Thermal Images** – IR camera readings with hotspot/coldspot temperatures

Calls **Claude claude-sonnet-4-20250514** to extract and merge the data, then
generates a structured, client-ready **Word (.docx) DDR** with all 7 required sections.

---

## Quick Start (5 minutes)

### 1. Install Python dependencies

```bash
pip install anthropic pymupdf python-docx pillow
```

### 2. Get your Anthropic API key

Sign up at https://console.anthropic.com and create an API key.

### 3. Set your API key

**Linux / Mac:**
```bash
export ANTHROPIC_API_KEY="sk-ant-..."
```

**Windows (PowerShell):**
```powershell
$env:ANTHROPIC_API_KEY = "sk-ant-..."
```

### 4. Run the generator

```bash
python ddr_generator.py \
    --inspection "Sample_Report.pdf" \
    --thermal    "Thermal_Images.pdf" \
    --output     "DDR_Output.docx"
```

Or pass the key directly:
```bash
python ddr_generator.py \
    --inspection "Sample_Report.pdf" \
    --thermal    "Thermal_Images.pdf" \
    --output     "DDR_Output.docx" \
    --api-key    "sk-ant-..."
```

---

## Output Files

| File | Description |
|------|-------------|
| `DDR_Output.docx` | Final Word document – client-ready DDR |
| `DDR_Output_raw.json` | Extracted data in JSON format (for debugging/auditing) |

---

## DDR Structure Generated

1. **Property Issue Summary** – one-paragraph overview
2. **Area-wise Observations** – per-room visual + thermal findings
3. **Probable Root Cause** – categorised root causes with explanation
4. **Severity Assessment** – HIGH / MODERATE / LOW table with reasoning
5. **Recommended Actions** – step-by-step repair instructions with priority
6. **Additional Notes** – warnings, repair sequence, methodology
7. **Missing or Unclear Information** – explicitly flags "Not Available" items

---

## How It Works (Architecture)

```
PDF Inspection Report  ──┐
                          ├──► pdf_to_b64_images()
PDF Thermal Report     ──┘         │
                                   ▼
                         Claude claude-sonnet-4-20250514
                         (vision + text understanding)
                                   │
                                   ▼
                         Structured JSON (ddr_data)
                                   │
                                   ▼
                         build_docx() → DDR_Output.docx
```

**Key design decisions:**
- PDFs are converted to PNG images (150 DPI) so Claude can read both text AND visual content (photos, thermal images, checkboxes)
- Claude returns a strict JSON schema that is validated before Word generation
- The Word generator uses `python-docx` directly for full formatting control
- Missing information is never invented – always written as "Not Available"

---

## Generalisation

The system works on **any similar inspection + thermal report** (not just the sample files) because:
- Claude understands natural language and visual content, not rigid templates
- The extraction prompt asks for semantic meaning, not specific page numbers
- The JSON schema is flexible — areas, root causes, and actions are lists of any length

---

## Troubleshooting

| Problem | Solution |
|---------|----------|
| `No matching distribution found for anthropic` | Check your internet connection and Python version (≥3.9) |
| `Could not parse Claude response as JSON` | The raw response is printed – usually means the PDFs were too large. Try reducing `max_pages` in `pdf_to_b64_images()` |
| `API key error` | Ensure the key starts with `sk-ant-` and has sufficient credits |
| Word doc opens with formatting issues | Ensure `python-docx >= 1.1.0` |

---

## Files Included

```
ddr_generator.py          ← Main AI script (run this)
requirements.txt          ← Python dependencies
DDR_Generated_Report.docx ← Sample DDR generated from the provided documents
README.md                 ← This file
```
