# AIS & TIS Summary Generator

Automatically discovers and processes ALL Income Tax AIS (Annual Information Statement) and TIS (Taxpayer Information Summary) PDF pairs in the input folder, generating structured Excel reports for each taxpayer.

## Directory Structure

```
.
├── input/                    # Source PDF files
│   ├── AIS John Doe.pdf               # Auto-detected
│   ├── TIS John Doe.pdf               # Matching pair
│   ├── AIS RAJANGAM MANIKANDAN.pdf    # Auto-detected
│   ├── TIS RAJANGAM MANIKANDAN.pdf    # Matching pair
│   └── FORM26AS ASMPM3495K-2025.pdf   # Form 26AS files
├── output/                   # Generated Excel reports (one per taxpayer)
│   ├── AIS_TIS_Summary_John Doe.xlsx
│   ├── AIS_TIS_Summary_RAJANGAM MANIKANDAN.xlsx
│   └── TDS_Summary_Generated.xlsx
├── templates/                # Reference templates
│   ├── TIS AND AIS SUMMARY.xlsx
│   └── TDS SUMMARY GENERATION.xlsx
├── generate_ais_tis_summary.py   # Auto-processing AIS/TIS processor
├── generate_tds_summary.py       # Form 26AS TDS Summary generator
├── extractor.py                  # Comprehensive AIS/TIS/Form26AS processor
├── process_tax_documents.py      # Modular parser CLI
├── tax_parser/                   # Modular parser package
│   ├── core/
│   │   ├── __init__.py
│   │   └── pdf_extractor.py
│   ├── parsers/
│   │   ├── __init__.py
│   │   ├── base_parser.py
│   │   ├── ais_parser.py
│   │   ├── tis_parser.py
│   │   └── form26as_parser.py
│   ├── services/
│   │   ├── __init__.py
│   │   └── excel_generator.py
│   ├── __init__.py
│   └── processor.py
├── requirements.txt
└── README.md
```

## Installation

```bash
pip install -r requirements.txt
```

## Usage

### Option 1: Auto-Processing AIS/TIS Pairs (Recommended for validation)
```bash
python generate_ais_tis_summary.py
```
**Automatically discovers and processes ALL matching AIS/TIS PDF pairs in the input folder.**

Expected file naming: `AIS <name>.pdf` and `TIS <name>.pdf`

Example:
- `AIS John Doe.pdf` + `TIS John Doe.pdf` → `AIS_TIS_Summary_John Doe.xlsx`
- `AIS RAJANGAM MANIKANDAN.pdf` + `TIS RAJANGAM MANIKANDAN.pdf` → `AIS_TIS_Summary_RAJANGAM MANIKANDAN.xlsx`

### Option 2: Form 26AS TDS Summary (Quarterly & Section-wise)
```bash
python generate_tds_summary.py
```

### Option 3: Comprehensive Processing (All documents)
```bash
python extractor.py
```

### Option 4: Modular Tax Parser (Recommended for development)
```bash
python process_tax_documents.py
```

## Scripts Comparison

| Script | Purpose | Output | Best For |
|--------|---------|--------|----------|
| `generate_ais_tis_summary.py` | **Auto-processes ALL AIS/TIS pairs** | Multiple Excel files (one per taxpayer) | **Batch processing, compliance validation** |
| `generate_tds_summary.py` | Form 26AS TDS extraction | 3-sheet TDS summary (Quarterly, Section-wise, Master) | TDS reporting, Form 26AS analysis |
| `extractor.py` | Complete tax data extraction | Multi-sheet comprehensive report | Full analysis, all documents |
| `process_tax_documents.py` | Modular processing pipeline | Customizable reports using modular parsers | Development, extensibility |

## Output Excel Sheets

### AIS/TIS Summary Output

1. **GST TURNOVER AS PER AIS** - Month-wise GST turnover (Apr-Mar)
2. **GST PURCHASES AS PER AIS** - Vendor-wise purchases with GSTIN
3. **BUSINESS RECEIPTS AS PER AIS** - Customer-wise receipts (Active status only)
4. **FINANCIAL STATEMENT SUMMARY** - Totals with TIS validation

### Form 26AS TDS Summary Output

1. **MASTER TDS SECTION** - Complete list of TDS sections with descriptions
2. **TDS SUMMARY - QUARTERLY WISE** - Deductor-wise quarterly TDS breakdown (Q1-Q4)
3. **TDS SUMMARY - SECTION WISE** - Section-wise totals with amounts and TDS

## Input Files & Naming Requirements

### AIS/TIS Auto-Discovery
The system automatically finds matching AIS/TIS pairs using this naming convention:

| File Type | Naming Pattern | Example |
|-----------|---------------|---------|
| AIS PDF | `AIS <taxpayer_name>.pdf` | `AIS John Doe.pdf` |
| TIS PDF | `TIS <taxpayer_name>.pdf` | `TIS John Doe.pdf` |
| Form 26AS | `FORM26AS <details>.pdf` | `FORM26AS ASMPM3495K-2025.pdf` |

### File Descriptions

| File | Description |
|------|-------------|
| AIS (Annual Information Statement) | Contains GST turnover, purchases, and business receipts |
| TIS (Taxpayer Information Summary) | Contains summary totals for validation |
| Form 26AS | TDS statement with tax deduction details |

**Note:** The taxpayer name part must match exactly between AIS and TIS files for auto-pairing.

## Architecture

### Modular Design (`tax_parser/`)

The modular tax parser provides a clean, extensible architecture:

- **Core**: PDF extraction utilities
- **Parsers**: Individual document parsers (AIS, TIS, Form26AS)
- **Services**: Excel generation and formatting
- **Processor**: Main orchestration pipeline

This design allows for:
- Easy testing of individual components
- Extensibility for new document types
- Reusable parsing logic
- Clear separation of concerns

## Features

### Auto-Processing & Discovery
- **Automatically discovers ALL AIS/TIS PDF pairs** in input folder
- **Batch processes multiple taxpayers** in a single run
- **Auto-detects taxpayer GSTIN, PAN, and name** from PDFs
- **Dynamic output file naming** based on taxpayer names
- No manual configuration or hardcoded values needed

### Data Extraction & Processing
- Extracts GST turnover, purchases, and business receipts from AIS PDFs
- Processes TDS data from Form 26AS PDFs
- Cross-validates totals against TIS values
- Handles Indian number format (lakhs)
- Generates formatted Excel with multiple sheets
- Supports GSTIN and TAN pattern extraction
- Section-wise TDS analysis (194C, 194J, etc.)
- Quarterly TDS summaries

## Processing Output Example

```
============================================================
AIS & TIS SUMMARY GENERATOR
============================================================

Found 2 AIS/TIS pair(s) to process:
   - John Doe
   - RAJANGAM MANIKANDAN

------------------------------------------------------------
Processing: John Doe
------------------------------------------------------------

Extracting data from AIS PDF...
   Taxpayer: John Doe (PAN: ABCDE1234F)
   GSTIN: 12ABCDE1234F1Z5
   GST Turnover entries: 12
   GST Purchases entries: 8
   Business Receipts entries: 25

Extracting TIS totals for validation...
   TIS GST Turnover: 1,500,000
   TIS GST Purchases: 750,000
   TIS Business Receipts: 2,100,000

Generating Excel report...
Excel report saved to: output/AIS_TIS_Summary_John Doe.xlsx

============================================================
SUMMARY FOR John Doe
============================================================
   AIS GST Turnover:              1,500,000
   AIS GST Purchases:                750,000
   AIS Business Receipts:          2,100,000

============================================================
COMPLETED: Processed 2 AIS/TIS pair(s)
============================================================
```

## Validation

The script automatically validates extracted totals against TIS values and reports discrepancies in the Financial Statement Summary sheet.
