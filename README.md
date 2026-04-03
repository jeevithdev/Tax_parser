# AIS & TIS Summary Generator

Parses Income Tax AIS (Annual Information Statement) and TIS (Taxpayer Information Summary) PDFs and generates a structured Excel report.

## Directory Structure

```
.
├── input/                    # Source PDF files
│   ├── AIS RAJANGAM MANIKANDAN.pdf
│   ├── TIS RAJANGAM MANIKANDAN.pdf
│   └── FORM26AS ASMPM3495K-2025.pdf
├── output/                   # Generated Excel reports
│   └── AIS_TIS_Summary_Generated.xlsx
├── templates/                # Reference templates
│   └── TIS AND AIS SUMMARY.xlsx
├── generate_ais_tis_summary.py   # Focused AIS/TIS processor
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

### Option 1: AIS/TIS Focus (Recommended for validation)
```bash
python generate_ais_tis_summary.py
```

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
| `generate_ais_tis_summary.py` | AIS/TIS validation | 4-sheet Excel matching template format | Cross-validation, compliance |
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

## Input Files

| File | Description |
|------|-------------|
| AIS (Annual Information Statement) | Contains GST turnover, purchases, and business receipts |
| TIS (Taxpayer Information Summary) | Contains summary totals for validation |
| Form 26AS | TDS statement with tax deduction details |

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

- Extracts GST turnover, purchases, and business receipts from AIS PDFs
- Processes TDS data from Form 26AS PDFs
- Cross-validates totals against TIS values
- Handles Indian number format (lakhs)
- Generates formatted Excel with multiple sheets
- Supports GSTIN and TAN pattern extraction
- Section-wise TDS analysis (194C, 194J, etc.)
- Quarterly TDS summaries

## Validation

The script automatically validates extracted totals against TIS values and reports discrepancies in the Financial Statement Summary sheet.
