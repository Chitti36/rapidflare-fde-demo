# NVIDIA Marketplace — Datasheet Ingestion Pipeline & Product Catalog

A deterministic, zero-LLM Python ingestion pipeline that transforms 20 NVIDIA Jetson/IGX and partner industrial edge datasheets into a structured, source-cited Excel product catalog (`output/nvidia_marketplace_catalog.xlsx`).

## 1. How to Run

### Prerequisites
- Python 3.9+
- The 20 datasheet PDFs placed inside `./datasheets/`

### Install & Execute (Single Run)
```bash
pip install -r requirements.txt
python ingest.py --input ./datasheets --output ./output/nvidia_marketplace_catalog.xlsx
```

This processes all 20 PDFs in a single run and outputs `output/nvidia_marketplace_catalog.xlsx` (20 products, 486 sourced attribute values).

---

## 2. End-to-End Workflow

```text
[20 Datasheet PDFs]
         │
         ▼
[1. PDF Parser (pdfplumber)] ──► Extracts Page 1 header/summary + 3-column spec tables per page
         │
         ▼
[2. Deterministic Cleaner]   ──► Normalizes whitespace, skips repeated page headers, fixes OCR/PDF artifacts (e.g., "1/0" -> "I/O")
         │
         ▼
[3. Lineage Tracker]         ──► Records exact (Source_PDF, Page_Number) for every extracted value
         │
         ▼
[4. Excel Writer (openpyxl)] ──► Generates formatted 3-sheet workbook: Catalog_Master, Sources_Audit, Attribute_Coverage
         │
         ▼
[5. Pre-Sales Demo Agent]    ──► Answers spec lookups, comparisons, filters, and recommendations with [PDF, p. X] citations
```

---

## 3. Catalog Format & Design Rationale

The output workbook (`output/nvidia_marketplace_catalog.xlsx`) uses a **3-sheet architecture**:

1. **`Catalog_Master` (Wide Format — 1 row per product):**
   - Designed for fast parametric filtering, side-by-side product comparisons, and direct consumption by Sales/FAEs and AI agents.
   - Prioritizes high-signal identity and compute columns (`Product_Name`, `Manufacturer`, `Device Type`, `Lifecycle Status`, `Max AI Performance (TOPS)`, `Memory`, `Power Envelope`, `Cooling`, `Operating Temp`) followed by specialized I/O, mechanical, and compliance attributes.
   - Retains the Page 1 executive `Summary` column because critical context (such as the `$249` dev kit price or `10-year lifecycle`) often appears in the header prose rather than the spec table.
   - Uses explicit `N/A` values for attributes that do not apply to a given tier (e.g., bare System-on-Modules do not have IP ratings, PoE ports, or DIN-rail mounting, whereas partner edge systems do).

2. **`Sources_Audit` (Long Format — 486 rows):**
   - Satisfies strict traceability ("a source on every line") without cluttering `Catalog_Master` with 50+ extra citation columns.
   - Maps every `(Product_Name, Spec_Type, Attribute, Value)` tuple to its exact `Source_PDF` and `Page_Number`.

3. **`Attribute_Coverage` (QA Summary):**
   - Automatically calculates fill rates across all extracted columns so engineers can immediately see which specs are universal vs. product-line specific.

---

## 4. Extraction Limitations, Fragility & Where an LLM Would Help

- **Where deterministic extraction fell short:**
  - **Unstructured header details:** Key facts like price (`$249` on Jetson Orin Nano Super Dev Kit), part numbers (`P/N 900-23834-0080-000`), and lifecycle notes (`10-year lifecycle until 2033`) sit inside the Page 1 summary paragraph rather than structured table rows.
  - **Units embedded in strings:** Values like `64 GB`, `40-70 W`, or `-20°C` remain string values rather than split numeric min/max columns (`Power_Min_W`, `Power_Max_W`), which limits pure numeric range filtering in Excel.
- **What would break on different layouts:**
  - This pipeline relies on the consistent `Spec type | Attribute | Value` table structure. Real-world OEM datasheets often use multi-column prose, nested/merged cells, footnoted exceptions, or scanned images—all of which would break `pdfplumber`'s default table extraction.
- **Where an LLM / Vision Model would help in production:**
  - **Schema normalization:** Mapping synonymous OEM labels (e.g., `"Thermal Design Power"`, `"TDP"`, and `"Power Envelope"`) to a single canonical ontology.
  - **Prose-to-attribute extraction:** Pulling structured fields (pricing, pin compatibility, safety certifications) out of unstructured marketing paragraphs and footnotes.
  - **Layout-agnostic parsing:** Using a vision-language model on complex multi-column tables with confidence scoring, routing low-confidence cells to human-in-the-loop QA.

---

## 5. Self-Review & Future Improvements

After auditing the generated `nvidia_marketplace_catalog.xlsx`:
- **Sparse wide table across product tiers:** Because bare Jetson modules and full partner industrial computers share one master sheet, partner-specific columns (e.g., `PoE Port Count`, `GMSL Camera Inputs`, `Shock Rating`) are `N/A` for modules. In a larger catalog, I would add a `Product_Tier` column (`Module`, `Dev_Kit`, `Partner_System`) and optionally split into tier-specific views.
- **Numeric normalization:** I would add a deterministic post-processing regex pass to split range strings (e.g., `40-70 W` $\rightarrow$ `Power_Min_W: 40`, `Power_Max_W: 70`) and normalize temperature/TOPS units into pure floats for strict SQL/Pandas filtering.