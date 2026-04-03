#!/usr/bin/env python3
"""
Form 26AS TDS Summary Generator
Extracts data from Form 26AS PDF and generates Excel matching TDS SUMMARY GENERATION template format
"""

import re
import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from pathlib import Path
from typing import Dict, List, Any
from collections import defaultdict

# Section name mappings
SECTION_NAMES = {
    "192": "Salary",
    "192A": "PF Withdrawal",
    "193": "Interest on Securities",
    "194": "Dividends",
    "194A": "Interest (Other than Securities)",
    "194B": "Lottery / Winnings",
    "194BA": "Online Game Winnings",
    "194BB": "Horse Race Winnings",
    "194C": "Contractor Payments",
    "194D": "Insurance Commission",
    "194DA": "Life Insurance Payout",
    "194E": "Non-resident Sports Payments",
    "194EE": "NSS Withdrawal",
    "194F": "Mutual Fund Repurchase",
    "194G": "Commission on Sale of Lottery Tickets",
    "194H": "Commission / Brokerage",
    "194I": "Rent",
    "194IA": "Transfer of Immovable Property",
    "194IB": "Payment of Rent by Individual",
    "194IC": "Payment under specified agreement",
    "194J": "Professional / Technical Services",
    "194JA": "Technical Services",
    "194JB": "Professional Services",
    "194K": "Dividend Income",
    "194LA": "Compensation for Immovable Property",
    "194M": "Contractor/Professional (Individual)",
    "194N": "Cash Withdrawal",
    "194O": "E-commerce Operator",
    "194S": "Virtual Digital Asset",
    "206A": "Royalty",
    "206C": "TCS - Sale of Goods"
}


def parse_amount(amount_str):
    """Parse amount string to float"""
    if not amount_str:
        return 0
    cleaned = re.sub(r'[^\d,.\-]', '', str(amount_str))
    if not cleaned:
        return 0
    cleaned = cleaned.replace(',', '')
    try:
        return float(cleaned)
    except:
        return 0


def determine_quarter(trans_date):
    """Determine quarter from transaction date"""
    try:
        # Parse date formats like "14-Dec-2024" or "31-Mar-2025"
        parts = trans_date.split("-")
        day = int(parts[0])
        month = parts[1].upper()
        year = int(parts[2])

        month_num = {
            "JAN": 1, "FEB": 2, "MAR": 3, "APR": 4, "MAY": 5, "JUN": 6,
            "JUL": 7, "AUG": 8, "SEP": 9, "OCT": 10, "NOV": 11, "DEC": 12
        }.get(month, 1)

        # Financial year quarters (Apr-Mar)
        if month_num >= 4 and month_num <= 6:
            return f"Q1 (Apr-Jun {year})"
        elif month_num >= 7 and month_num <= 9:
            return f"Q2 (Jul-Sep {year})"
        elif month_num >= 10 and month_num <= 12:
            return f"Q3 (Oct-Dec {year})"
        else:  # Jan-Mar
            return f"Q4 (Jan-Mar {year})"

    except:
        return "Unknown"


def extract_form26as_data(pdf_path):
    """Extract all data from Form 26AS PDF"""

    all_text = ""
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if text:
                all_text += "\n" + text

    # Data structures
    deductors = []
    transactions = []
    current_deductor = None

    lines = all_text.split('\n')

    for i, line in enumerate(lines):
        line = line.strip()

        # Detect deductor block: "Name of Deductor" followed by TAN
        if "Name of Deductor" in line and "TAN of Deductor" in line:
            # Next lines should have the deductor details
            continue

        # Match deductor summary line pattern
        # Example: "1 PARTHA SENGUPTA CALP09313D 2900.00 290.00 290.00"
        deductor_match = re.match(
            r"^\s*(\d+)\s+([A-Z][A-Z\s\.\-\(\)&,]{5,60}?)\s+([A-Z]{4}\d{5}[A-Z])\s+([\d,\.]+)\s+([\d,\.]+)\s+([\d,\.]+)\s*$",
            line
        )

        if deductor_match:
            sr_no = deductor_match.group(1)
            name = deductor_match.group(2).strip()
            tan = deductor_match.group(3)
            total_amount = parse_amount(deductor_match.group(4))
            total_tds = parse_amount(deductor_match.group(5))
            total_deposited = parse_amount(deductor_match.group(6))

            current_deductor = {
                'sr_no': sr_no,
                'name': name,
                'tan': tan,
                'total_amount': total_amount,
                'total_tds': total_tds,
                'total_deposited': total_deposited,
                'transactions': [],
                'sections': set()
            }
            deductors.append(current_deductor)
            continue

        # Match transaction line pattern
        # Example: "1 194JB 14-Dec-2024 F 28-Jan-2025 - 2900.00 290.00 290.00"
        # Example with reversal: "3 194A 31-Mar-2025 F 23-Apr-2025 G -18055.00 -1805.00 -1805.00"
        txn_match = re.match(
            r"^\s*(\d+)\s+(194\w+)\s+(\d{2}-\w{3}-\d{4})\s+([A-Z])\s+(\d{2}-\w{3}-\d{4})\s+(-|[A-Z]?)\s+([-]?[\d,]+\.?\d*)\s+([-]?[\d,]+\.?\d*)\s+([-]?[\d,]+\.?\d*)",
            line
        )

        if txn_match and current_deductor:
            txn_sr = txn_match.group(1)
            section = txn_match.group(2)
            trans_date = txn_match.group(3)
            status = txn_match.group(4)
            booking_date = txn_match.group(5)
            remarks = txn_match.group(6) if txn_match.group(6) else '-'  # Can be '-', 'G', or other markers
            amount = parse_amount(txn_match.group(7))
            tds = parse_amount(txn_match.group(8))
            deposited = parse_amount(txn_match.group(9))

            quarter = determine_quarter(trans_date)
            is_reversal = (remarks == 'G') or (amount < 0 or tds < 0)

            transaction = {
                'deductor_name': current_deductor['name'],
                'tan': current_deductor['tan'],
                'section': section,
                'trans_date': trans_date,
                'booking_date': booking_date,
                'status': status,
                'remarks': remarks,
                'amount': amount,
                'tds': tds,
                'deposited': deposited,
                'quarter': quarter,
                'is_reversal': is_reversal
            }

            current_deductor['transactions'].append(transaction)
            current_deductor['sections'].add(section)
            transactions.append(transaction)

    return {
        'deductors': deductors,
        'transactions': transactions
    }


def create_quarterly_summary(deductors):
    """Create quarterly summary grouped by deductor and section (no Mixed)"""
    """Shows reversals as separate rows and follows PDF order"""

    result = []
    seen_reversals = set()

    for deductor in deductors:
        # Group transactions by section within this deductor
        section_txns = defaultdict(list)
        for txn in deductor['transactions']:
            section_txns[txn['section']].append(txn)

        # Create separate row for each section
        for section, txns in section_txns.items():
            nature = SECTION_NAMES.get(section, section)

            # Separate regular and reversal transactions
            regular_txns = [t for t in txns if not t['is_reversal']]
            reversal_txns = [t for t in txns if t['is_reversal']]

            # Group TDS by quarter for regular transactions
            quarterly_tds = {'Q1': 0, 'Q2': 0, 'Q3': 0, 'Q4': 0}

            for txn in regular_txns:
                quarter = txn['quarter']
                if 'Q1' in quarter or 'Apr' in quarter:
                    quarterly_tds['Q1'] += txn['tds']
                elif 'Q2' in quarter or 'Jul' in quarter:
                    quarterly_tds['Q2'] += txn['tds']
                elif 'Q3' in quarter or 'Oct' in quarter:
                    quarterly_tds['Q3'] += txn['tds']
                elif 'Q4' in quarter or 'Jan' in quarter:
                    quarterly_tds['Q4'] += txn['tds']

            result.append({
                'name': deductor['name'],
                'tan': deductor['tan'],
                'section': section,
                'nature': nature,
                'q1': quarterly_tds['Q1'],
                'q2': quarterly_tds['Q2'],
                'q3': quarterly_tds['Q3'],
                'q4': quarterly_tds['Q4'],
                'is_reversal_row': False
            })

            # Add reversal transactions as separate rows (grouped together)
            if reversal_txns:
                for r_txn in reversal_txns:
                    r_quarter = r_txn['quarter']
                    r_q1 = r_q2 = r_q3 = r_q4 = 0
                    if 'Q1' in r_quarter or 'Apr' in r_quarter:
                        r_q1 = r_txn['tds']
                    elif 'Q2' in r_quarter or 'Jul' in r_quarter:
                        r_q2 = r_txn['tds']
                    elif 'Q3' in r_quarter or 'Oct' in r_quarter:
                        r_q3 = r_txn['tds']
                    elif 'Q4' in r_quarter or 'Jan' in r_quarter:
                        r_q4 = r_txn['tds']

                    result.append({
                        'name': f"     ↳ REVERSAL - {r_txn['trans_date']}",
                        'tan': deductor['tan'],
                        'section': section,
                        'nature': f"Remark: {r_txn['remarks']} ({'Rectification' if r_txn['remarks'] == 'B' else 'Reprocessing'})",
                        'q1': r_q1,
                        'q2': r_q2,
                        'q3': r_q3,
                        'q4': r_q4,
                        'is_reversal_row': True,
                        'amount': r_txn['amount'],
                        'trans_date': r_txn['trans_date']
                    })

    return result


def create_section_summary(transactions):
    """Create section-wise summary with gross and net calculations"""

    section_data = defaultdict(lambda: {'gross_amount': 0, 'gross_tds': 0, 'reversal_amount': 0, 'reversal_tds': 0})

    for txn in transactions:
        section = txn['section']
        if txn.get('is_reversal', False):
            section_data[section]['reversal_amount'] += abs(txn['amount'])
            section_data[section]['reversal_tds'] += abs(txn['tds'])
        else:
            section_data[section]['gross_amount'] += txn['amount']
            section_data[section]['gross_tds'] += txn['tds']

    summary = []
    for section, data in sorted(section_data.items()):
        summary.append({
            'section': section,
            'section_name': SECTION_NAMES.get(section, section),
            'gross_amount': data['gross_amount'],
            'gross_tds': data['gross_tds'],
            'reversal_amount': data['reversal_amount'],
            'reversal_tds': data['reversal_tds'],
            'net_amount': data['gross_amount'] - data['reversal_amount'],
            'net_tds': data['gross_tds'] - data['reversal_tds']
        })

    return summary


def generate_tds_excel(data, output_path, taxpayer_info):
    """Generate TDS Summary Excel matching template format"""

    wb = Workbook()
    wb.remove(wb.active)

    # Styles
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    title_font = Font(bold=True, size=14)
    bold_font = Font(bold=True)
    red_font = Font(color="FF0000")  # Red for negative values
    red_bold_font = Font(bold=True, color="FF0000")
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

    # Sheet 1: TDS SUMMARY - QUARTERLY WISE
    ws1 = wb.create_sheet("TDS SUMMARY - QUARTERLY WISE")

    # Title
    ws1.merge_cells('B1:I1')
    ws1['B1'] = "TDS SUMMARY - QUARTERLY WISE"
    ws1['B1'].font = title_font
    ws1['B1'].alignment = Alignment(horizontal='center')

    # Taxpayer info
    ws1['B2'] = f"PAN: {taxpayer_info.get('pan', 'N/A')} | FY: {taxpayer_info.get('fy', '2024-25')} | AY: {taxpayer_info.get('ay', '2025-26')}"

    # Headers
    headers = ['SL', 'NAME OF DEDUCTOR', 'SECTION', 'NATURE',
               'Q1 (APR-JUN)', 'Q2 (JUL-SEP)', 'Q3 (OCT-DEC)', 'Q4 (JAN-MAR)', 'TOTAL TDS']

    for col_idx, header in enumerate(headers, 2):  # Start from column B
        cell = ws1.cell(row=3, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    # Data rows
    quarterly_summary = create_quarterly_summary(data['deductors'])

    row = 4
    serial = 0
    for item in quarterly_summary:
        is_reversal = item.get('is_reversal_row', False)
        
        if not is_reversal:
            serial += 1
            ws1[f'B{row}'] = serial
        
        ws1[f'C{row}'] = item['name']
        ws1[f'D{row}'] = item['section']
        ws1[f'E{row}'] = item['nature']

        # Display quarterly TDS
        ws1[f'F{row}'] = item['q1'] if item['q1'] != 0 else "-"
        ws1[f'G{row}'] = item['q2'] if item['q2'] != 0 else "-"
        ws1[f'H{row}'] = item['q3'] if item['q3'] != 0 else "-"
        ws1[f'I{row}'] = item['q4'] if item['q4'] != 0 else "-"

        # Total TDS
        total_tds = item['q1'] + item['q2'] + item['q3'] + item['q4']
        ws1[f'J{row}'] = total_tds if total_tds != 0 else "-"

        # Format amounts and color
        for col in ['F', 'G', 'H', 'I', 'J']:
            cell_value = ws1[f'{col}{row}'].value
            if cell_value not in ["-", None]:
                ws1[f'{col}{row}'].number_format = '#,##0'
                if isinstance(cell_value, (int, float)) and cell_value < 0:
                    ws1[f'{col}{row}'].font = red_font

        # Different styling for reversal rows
        if is_reversal:
            for col in range(2, 11):
                ws1.cell(row=row, column=col).font = red_font
                ws1.cell(row=row, column=col).border = thin_border
                ws1.cell(row=row, column=col).fill = PatternFill(start_color="FFE6E6", end_color="FFE6E6", fill_type="solid")
        else:
            for col in range(2, 11):
                ws1.cell(row=row, column=col).border = thin_border

        row += 1

    # Calculate proper totals
    regular_items = [item for item in quarterly_summary if not item.get('is_reversal_row', False)]
    reversal_items = [item for item in quarterly_summary if item.get('is_reversal_row', False)]
    
    # Gross = sum of regular transactions only
    gross_q1 = sum(item['q1'] for item in regular_items)
    gross_q2 = sum(item['q2'] for item in regular_items)
    gross_q3 = sum(item['q3'] for item in regular_items)
    gross_q4 = sum(item['q4'] for item in regular_items)
    gross_total = gross_q1 + gross_q2 + gross_q3 + gross_q4
    
    # Reversals total
    rev_q1 = sum(item['q1'] for item in reversal_items)
    rev_q2 = sum(item['q2'] for item in reversal_items)
    rev_q3 = sum(item['q3'] for item in reversal_items)
    rev_q4 = sum(item['q4'] for item in reversal_items)
    rev_total = rev_q1 + rev_q2 + rev_q3 + rev_q4
    
    # Net = Gross + Reversals (reversals are negative)
    net_q1 = gross_q1 + rev_q1
    net_q2 = gross_q2 + rev_q2
    net_q3 = gross_q3 + rev_q3
    net_q4 = gross_q4 + rev_q4
    net_total = gross_total + rev_total

    # GROSS TOTAL row (before reversals)
    ws1[f'C{row}'] = "GROSS TDS (Before Reversals)"
    ws1[f'C{row}'].font = bold_font
    ws1[f'F{row}'] = gross_q1
    ws1[f'G{row}'] = gross_q2
    ws1[f'H{row}'] = gross_q3
    ws1[f'I{row}'] = gross_q4
    ws1[f'J{row}'] = gross_total

    for col in ['F', 'G', 'H', 'I', 'J']:
        ws1[f'{col}{row}'].font = bold_font
        ws1[f'{col}{row}'].number_format = '#,##0'
        ws1[f'{col}{row}'].border = thin_border

    # Reversals total row
    row += 1
    ws1[f'C{row}'] = f"LESS: REVERSALS ({len(reversal_items)} entries)"
    ws1[f'C{row}'].font = red_bold_font
    ws1[f'F{row}'] = rev_q1 if rev_q1 != 0 else "-"
    ws1[f'G{row}'] = rev_q2 if rev_q2 != 0 else "-"
    ws1[f'H{row}'] = rev_q3 if rev_q3 != 0 else "-"
    ws1[f'I{row}'] = rev_q4 if rev_q4 != 0 else "-"
    ws1[f'J{row}'] = rev_total if rev_total != 0 else "-"

    for col in ['F', 'G', 'H', 'I', 'J']:
        ws1[f'{col}{row}'].font = red_bold_font
        if ws1[f'{col}{row}'].value != "-":
            ws1[f'{col}{row}'].number_format = '#,##0'
        ws1[f'{col}{row}'].border = thin_border
        ws1[f'{col}{row}'].fill = PatternFill(start_color="FFE6E6", end_color="FFE6E6", fill_type="solid")

    # NET TDS row
    row += 1
    ws1[f'C{row}'] = "NET TDS (After Reversals)"
    ws1[f'C{row}'].font = Font(bold=True, size=12, color="006400")
    ws1[f'F{row}'] = net_q1
    ws1[f'G{row}'] = net_q2
    ws1[f'H{row}'] = net_q3
    ws1[f'I{row}'] = net_q4
    ws1[f'J{row}'] = net_total

    for col in ['F', 'G', 'H', 'I', 'J']:
        ws1[f'{col}{row}'].font = Font(bold=True, size=12, color="006400")
        ws1[f'{col}{row}'].number_format = '#,##0'
        ws1[f'{col}{row}'].border = thin_border
        ws1[f'{col}{row}'].fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")

    # Sheet 2: TDS SUMMARY - SECTION WISE
    ws2 = wb.create_sheet("TDS SUMMARY - SECTION WISE")

    # Title
    ws2.merge_cells('C2:H2')
    ws2['C2'] = "TDS SUMMARY - SECTION WISE"
    ws2['C2'].font = title_font
    ws2['C2'].alignment = Alignment(horizontal='center')

    # Taxpayer info
    ws2['C3'] = f"PAN: {taxpayer_info.get('pan', 'N/A')} | FY: {taxpayer_info.get('fy', '2024-25')} | AY: {taxpayer_info.get('ay', '2025-26')}"

    # Headers
    section_headers = ['SECTION', 'SECTION NAME', 'GROSS AMOUNT', 'GROSS TDS', 'REVERSAL', 'NET TDS']
    for col_idx, header in enumerate(section_headers, 3):  # Start from column C
        cell = ws2.cell(row=4, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center', vertical='center')

    # Data rows
    section_summary = create_section_summary(data['transactions'])

    row = 5
    total_gross_amount = 0
    total_gross_tds = 0
    total_reversal = 0
    total_net_tds = 0

    for item in section_summary:
        ws2[f'C{row}'] = item['section']
        ws2[f'D{row}'] = item['section_name']
        ws2[f'E{row}'] = item['gross_amount']
        ws2[f'F{row}'] = item['gross_tds']
        ws2[f'G{row}'] = -item['reversal_tds'] if item['reversal_tds'] > 0 else "-"
        ws2[f'H{row}'] = item['net_tds']

        # Number formatting
        ws2[f'E{row}'].number_format = '#,##0'
        ws2[f'F{row}'].number_format = '#,##0'
        if ws2[f'G{row}'].value != "-":
            ws2[f'G{row}'].number_format = '#,##0'
            ws2[f'G{row}'].font = red_font
        ws2[f'H{row}'].number_format = '#,##0'

        # Borders
        for col in ['C', 'D', 'E', 'F', 'G', 'H']:
            ws2[f'{col}{row}'].border = thin_border

        total_gross_amount += item['gross_amount']
        total_gross_tds += item['gross_tds']
        total_reversal += item['reversal_tds']
        total_net_tds += item['net_tds']
        row += 1

    # Total row
    row += 1
    ws2[f'D{row}'] = "TOTAL"
    ws2[f'D{row}'].font = bold_font
    ws2[f'E{row}'] = total_gross_amount
    ws2[f'F{row}'] = total_gross_tds
    ws2[f'G{row}'] = -total_reversal
    ws2[f'H{row}'] = total_net_tds

    for col in ['D', 'E', 'F', 'G', 'H']:
        ws2[f'{col}{row}'].font = bold_font
        ws2[f'{col}{row}'].border = thin_border

    ws2[f'E{row}'].number_format = '#,##0'
    ws2[f'F{row}'].number_format = '#,##0'
    ws2[f'G{row}'].number_format = '#,##0'
    ws2[f'G{row}'].font = red_bold_font
    ws2[f'H{row}'].number_format = '#,##0'
    ws2[f'H{row}'].font = Font(bold=True, size=12, color="006400")

    # Add notes about reversals
    row += 3
    ws2[f'C{row}'] = "NOTES:"
    ws2[f'C{row}'].font = Font(bold=True, size=11)

    row += 1
    ws2[f'C{row}'] = "• 'G' remark = Reprocessing of Statement"
    ws2[f'C{row}'].font = red_font

    row += 1
    ws2[f'C{row}'] = "• 'B' remark = Rectification of error"
    ws2[f'C{row}'].font = red_font

    # Adjust column widths
    from openpyxl.utils import get_column_letter

    for ws in [ws1, ws2]:
        for col_idx in range(1, ws.max_column + 1):
            max_length = 0
            column_letter = get_column_letter(col_idx)

            for row_idx in range(1, ws.max_row + 1):
                try:
                    cell = ws.cell(row=row_idx, column=col_idx)
                    if cell.value and not isinstance(cell, type(ws.cell(row=1, column=1)).__class__):
                        max_length = max(max_length, len(str(cell.value)))
                except:
                    pass

            adjusted_width = min(max(max_length + 2, 10), 50)
            ws.column_dimensions[column_letter].width = adjusted_width

    # Save workbook
    wb.save(output_path)
    print(f"\nTDS Summary Excel saved to: {output_path}")

    return {
        'total_deductors': len(data['deductors']),
        'total_transactions': len(data['transactions']),
        'reversal_transactions': sum(1 for txn in data['transactions'] if txn.get('is_reversal', False)),
        'total_amount': total_gross_amount,
        'gross_tds': total_gross_tds,
        'reversal_tds': total_reversal,
        'net_tds': total_net_tds
    }


def main():
    """Main function"""

    script_dir = Path(__file__).parent
    input_path = script_dir / "input" / "FORM26AS ASMPM3495K-2025.pdf"
    output_path = script_dir / "output" / "TDS_Summary_Generated.xlsx"

    print("=" * 60)
    print("FORM 26AS TDS SUMMARY GENERATOR")
    print("=" * 60)

    print(f"\nExtracting data from Form 26AS...")
    data = extract_form26as_data(input_path)

    print(f"  ✓ Deductors found: {len(data['deductors'])}")
    print(f"  ✓ Transactions found: {len(data['transactions'])}")

    # Taxpayer info
    taxpayer_info = {
        'name': 'RAJANGAM MANIKANDAN',
        'pan': 'ASMPM3495K',
        'fy': '2024-25',
        'ay': '2025-26'
    }

    print(f"\nGenerating TDS Summary Excel...")
    totals = generate_tds_excel(data, output_path, taxpayer_info)

    print("\n" + "=" * 60)
    print("SUMMARY")
    print("=" * 60)
    print(f"  Total Deductors:         {totals['total_deductors']:>10}")
    print(f"  Total Transactions:      {totals['total_transactions']:>10}")
    print(f"    - Regular:             {totals['total_transactions'] - totals['reversal_transactions']:>10}")
    print(f"    - Reversals:           {totals['reversal_transactions']:>10}")
    print(f"  Total Amount Paid:       ₹{totals['total_amount']:>10,.0f}")
    print(f"  Regular TDS:             ₹{totals['gross_tds']:>10,.0f}")
    print(f"  Less: Reversals:        (₹{totals['reversal_tds']:>10,.0f})")
    print(f"  NET TDS (As per Form26AS): ₹{totals['net_tds']:>10,.0f}")
    print("=" * 60)
    print(f"\nReport saved: {output_path}")


if __name__ == "__main__":
    main()
