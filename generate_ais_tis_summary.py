#!/usr/bin/env python3
"""
Enhanced AIS and TIS Summary Excel Generator
Extracts data from AIS and TIS PDFs and generates a summary Excel report
"""

import re
import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
import os


def extract_all_text_and_tables(pdf_path):
    """Extract all text and tables from PDF"""
    all_text = ""
    all_tables = []

    with pdfplumber.open(pdf_path) as pdf:
        for page_num, page in enumerate(pdf.pages):
            text = page.extract_text()
            if text:
                all_text += f"\n--- PAGE {page_num + 1} ---\n"
                all_text += text

            tables = page.extract_tables()
            for table in tables:
                all_tables.append({'page': page_num + 1, 'data': table})

    return all_text, all_tables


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


def extract_gst_turnover_from_ais(text, tables):
    """Extract GST Turnover (Outward Supplies) from AIS

    AIS Format:
    GST turnover
    SR. NO. GSTIN RETURN PERIOD TOTAL TURNOVER TAXABLE TURNOVER STATUS
    1 33ASMPM3495K1Z7 FEB-2025 4,38,177 4,38,177 Active
    """
    turnover_data = []
    seen_periods = set()

    months_fy = ['APR-2024', 'MAY-2024', 'JUN-2024', 'JUL-2024', 'AUG-2024', 'SEP-2024',
                 'OCT-2024', 'NOV-2024', 'DEC-2024', 'JAN-2025', 'FEB-2025', 'MAR-2025']

    lines = text.split('\n')
    in_turnover_section = False

    for i, line in enumerate(lines):
        line_lower = line.lower()

        # Start of GST turnover section
        if 'gst turnover' in line_lower and 'gst purchases' not in line_lower:
            in_turnover_section = True
            continue

        # End of section
        if 'gst purchases' in line_lower:
            in_turnover_section = False

        if in_turnover_section:
            # Pattern: SL_NO GSTIN MONTH-YEAR AMOUNT AMOUNT STATUS
            # Example: 1 33ASMPM3495K1Z7 FEB-2025 4,38,177 4,38,177 Active
            month_match = re.search(r'(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)[-]?(2024|2025)', line, re.IGNORECASE)

            if month_match:
                period = f"{month_match.group(1).upper()}-{month_match.group(2)}"

                # Skip if already processed this period
                if period in seen_periods:
                    continue

                # Get the part of line AFTER the month-year
                month_pos = line.upper().find(f"{month_match.group(1).upper()}-{month_match.group(2)}")
                if month_pos >= 0:
                    after_month = line[month_pos + len(f"{month_match.group(1)}-{month_match.group(2)}"):]

                    # Extract amounts from after the month
                    # Pattern handles Indian format: 4,38,177 (lakhs), 38,177, etc.
                    amounts = re.findall(r'(\d{1,2},\d{2},\d{3}|\d{1,3},\d{3}|\d{1,6})', after_month)

                    # Determine status
                    status = 'Active' if 'active' in line_lower else 'Inactive'

                    if amounts:
                        # First amount is TOTAL TURNOVER
                        amt = float(amounts[0].replace(',', ''))
                        seen_periods.add(period)
                        turnover_data.append({
                            'RETURN PERIOD': period,
                            'TURNOVER REPORTED': amt,
                            'STATUS': status
                        })
                    else:
                        # Month with 0 turnover (pattern: month 0 0 Status)
                        if ' 0 ' in after_month or after_month.strip().startswith('0'):
                            seen_periods.add(period)
                            turnover_data.append({
                                'RETURN PERIOD': period,
                                'TURNOVER REPORTED': 0,
                                'STATUS': status
                            })

    # Add any missing months with 0 turnover
    for month in months_fy:
        if month not in seen_periods:
            turnover_data.append({
                'RETURN PERIOD': month,
                'TURNOVER REPORTED': 0,
                'STATUS': 'Active'
            })

    # Sort by month order (Apr to Mar)
    month_order = {m: i for i, m in enumerate(months_fy)}
    turnover_data.sort(key=lambda x: month_order.get(x['RETURN PERIOD'], 99))

    return turnover_data


def extract_taxpayer_gstin_from_ais(text):
    """Extract taxpayer's GSTIN from AIS text"""
    # GSTIN format: 2 digits + 5 uppercase + 4 digits + 1 uppercase + 1 digit + 2 alphanumeric
    gstin_pattern = r'(\d{2}[A-Z]{5}\d{4}[A-Z]\d[A-Z\d]{2})'

    # First, look in GST turnover/purchases sections for the taxpayer's GSTIN
    # It appears as: "1 33ASMPM3495K1Z7 ..." in the data rows
    lines = text.split('\n')
    in_gst_section = False

    for line in lines:
        line_lower = line.lower()
        if 'gst turnover' in line_lower or 'gst purchases' in line_lower:
            in_gst_section = True
            continue

        if in_gst_section:
            # Look for data rows starting with a number followed by GSTIN
            match = re.search(r'^\s*\d+\s+(' + gstin_pattern[1:-1] + r')', line)
            if match:
                return match.group(1)

    # Fallback: find the most common GSTIN in GST sections
    all_gstins = re.findall(gstin_pattern, text)
    if all_gstins:
        from collections import Counter
        gstin_counts = Counter(all_gstins)
        return gstin_counts.most_common(1)[0][0]

    return None


def extract_gst_purchases_from_ais(text, tables, taxpayer_gstin=None):
    """Extract GST Purchases (Inward Supplies) from AIS

    AIS Format:
    SR. NO. GSTIN SUPPLIER NAME (GSTIN) RETURN PERIOD PURCHASE FROM SUPPLIER STATUS
    1 33ASMPM3495K1Z7 A.K.THANGAMALIGAI (33ABWFA6789M1ZE) JAN-2025 19,806 Active

    Note: GSTIN column always contains taxpayer's GSTIN, not supplier's GSTIN
    """
    purchases_data = []
    seen_entries = set()

    # Auto-detect taxpayer GSTIN if not provided
    if not taxpayer_gstin:
        taxpayer_gstin = extract_taxpayer_gstin_from_ais(text)

    if not taxpayer_gstin:
        print("   Warning: Could not detect taxpayer GSTIN")
        return purchases_data

    lines = text.split('\n')
    in_purchase_section = False
    current_supplier_name = ''

    # Month order for sorting (FY 2024-25: Apr 2024 to Mar 2025)
    month_order = {
        'APR-2024': 1, 'MAY-2024': 2, 'JUN-2024': 3, 'JUL-2024': 4,
        'AUG-2024': 5, 'SEP-2024': 6, 'OCT-2024': 7, 'NOV-2024': 8,
        'DEC-2024': 9, 'JAN-2025': 10, 'FEB-2025': 11, 'MAR-2025': 12
    }

    i = 0
    while i < len(lines):
        line = lines[i]
        line_lower = line.lower()

        # Start of GST purchases section
        if 'gst purchases' in line_lower:
            in_purchase_section = True
            i += 1
            continue

        # End of section (next major section)
        if in_purchase_section and ('business receipts' in line_lower or 'tds' in line_lower):
            in_purchase_section = False
            break

        if in_purchase_section:
            # Look for data lines with taxpayer GSTIN (these are the actual purchase records)
            if taxpayer_gstin in line and re.search(r'(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)[-]?(2024|2025)', line, re.IGNORECASE):
                # Extract return period
                month_match = re.search(r'(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)[-]?(2024|2025)', line, re.IGNORECASE)

                if month_match:
                    period = f"{month_match.group(1).upper()}-{month_match.group(2)}"

                    # Extract supplier name and amount from the line
                    # Pattern: SL_NO TAXPAYER_GSTIN SUPPLIER_NAME (SUPPLIER_GSTIN) PERIOD AMOUNT STATUS
                    # Extract part between taxpayer GSTIN and period
                    gstin_pos = line.find(taxpayer_gstin)
                    period_pos = line.find(period)

                    if gstin_pos >= 0 and period_pos > gstin_pos:
                        # Extract supplier name part
                        supplier_part = line[gstin_pos + len(taxpayer_gstin):period_pos].strip()

                        # Check if supplier GSTIN is embedded in name like "NAME (GSTIN)"
                        gstin_pattern = r'([A-Z][A-Z\s\.\,\-\']+?)\s*\((\d{2}[A-Z]{5}\d{4}[A-Z]\d[A-Z\d]{2})\)'
                        supplier_match = re.search(gstin_pattern, supplier_part)

                        if supplier_match:
                            supplier_name = supplier_match.group(1).strip()
                            supplier_gstin = supplier_match.group(2)
                            supplier_display = f"{supplier_name} ({supplier_gstin})"
                        else:
                            # No GSTIN in current line - check next line for GSTIN in parentheses
                            supplier_name = supplier_part.strip()
                            supplier_gstin = ''

                            if i + 1 < len(lines):
                                next_line = lines[i + 1]
                                gstin_only = re.search(r'\((\d{2}[A-Z]{5}\d{4}[A-Z]\d[A-Z\d]{2})\)', next_line)
                                if gstin_only:
                                    supplier_gstin = gstin_only.group(1)

                            supplier_display = f"{supplier_name} ({supplier_gstin})" if supplier_gstin else supplier_name

                        # Extract amount (after the period)
                        after_period = line[period_pos + len(period):].strip()

                        # Find amounts in Indian format (1,23,456 or 12,345 or 123)
                        amounts = re.findall(r'(\d{1,2},\d{2},\d{3}|\d{1,3},\d{3}|\d{1,6})', after_period)

                        # Get first meaningful amount
                        for amt_str in amounts:
                            amt = float(amt_str.replace(',', ''))
                            if amt >= 1:  # Include all valid purchases
                                # Create unique key to avoid duplicates
                                entry_key = f"{supplier_name}_{period}_{amt}"

                                if entry_key not in seen_entries:
                                    seen_entries.add(entry_key)
                                    purchases_data.append({
                                        'TAXPAYER GSTIN': taxpayer_gstin,  # Always taxpayer's GSTIN
                                        'SUPPLIER NAME (GSTIN)': supplier_display,
                                        'RETURN PERIOD': period,
                                        'PURCHASE REPORTED BY SELLER': amt,
                                        'SORT_ORDER': month_order.get(period, 99)  # For sorting
                                    })
                                break
        i += 1

    # Sort by supplier name first, then by month order
    purchases_data.sort(key=lambda x: (
        x['SUPPLIER NAME (GSTIN)'],
        x['SORT_ORDER']
    ))

    # Remove sort order field before returning
    for entry in purchases_data:
        entry.pop('SORT_ORDER', None)

    return purchases_data


def extract_business_receipts_from_ais(text, tables):
    """Extract Business Receipts from AIS

    AIS Format:
    2 TDS-194C Receipts from contract (Section 194C) CLIENT_NAME (TAN) 3 3,73,700
    SR. NO. QUARTER DATE OF PAYMENT/CREDIT AMOUNT PAID/CREDITED TDS DEDUCTED TDS DEPOSITED STATUS
    1 Q4(Jan-Mar) 15/03/2025 51,600 516 516 Active
    """
    receipts_data = []

    tan_pattern = r'([A-Z]{4}\d{5}[A-Z])'

    lines = text.split('\n')
    in_receipts_section = False
    current_client_name = ''
    current_client_tan = ''
    current_section = ''

    for i, line in enumerate(lines):
        line_lower = line.lower()

        # Start of business receipts section
        if 'business receipts' in line_lower:
            in_receipts_section = True
            continue

        # End of section
        if in_receipts_section and ('interest on deposit' in line_lower or 'gst turnover' in line_lower):
            in_receipts_section = False

        if in_receipts_section:
            # Check for client header line
            # Format: 2 TDS-194C Receipts from contract (Section 194C) CLIENT_NAME (TAN) COUNT AMOUNT
            if 'tds-194' in line_lower or 'receipts from' in line_lower:
                # Extract section type
                if '194c' in line_lower:
                    current_section = '194C'
                elif '194h' in line_lower:
                    current_section = '194H'
                elif '194j' in line_lower:
                    current_section = '194J'

                # Extract client name and TAN
                tan_match = re.search(tan_pattern, line)
                if tan_match:
                    current_client_tan = tan_match.group(1)
                    # Extract name before TAN - get everything after section pattern
                    name_match = re.search(r'(?:Section\s+194[A-Z]?\)?\s*)([A-Z][A-Z\s\.\,\-\']+?)\s*\(' + current_client_tan, line)
                    if name_match:
                        current_client_name = name_match.group(1).strip()
                    else:
                        # Try alternative patterns
                        name_match = re.search(r'(?:194[CHJ]\))\s*([A-Z][A-Z\s\.]+?)\s*\(', line)
                        if name_match:
                            current_client_name = name_match.group(1).strip()
                continue

            # Skip header lines like "SR. NO. QUARTER DATE..."
            if line_lower.startswith('sr.') or 'date of payment' in line_lower:
                continue

            # Check for data lines with quarter format
            # Format: SL Q1(Apr-Jun) DD/MM/YYYY AMOUNT TDS TDS STATUS
            quarter_match = re.search(r'(Q[1-4]\([A-Za-z\-]+\))', line)
            date_match = re.search(r'(\d{2}/\d{2}/\d{4})', line)

            if quarter_match and date_match:
                quarter = quarter_match.group(1)
                date_str = date_match.group(1)

                # Check status - check for Inactive FIRST (since "Inactive" contains "active")
                status = 'INACTIVE' if 'inactive' in line_lower else ('ACTIVE' if 'active' in line_lower else 'UNKNOWN')

                if status == 'ACTIVE':
                    # Get the part of line after the date to find amount
                    date_pos = line.find(date_str)
                    after_date = line[date_pos + len(date_str):]

                    # Extract amount - try comma-separated first, then plain numbers
                    amounts = re.findall(r'(\d{1,2},\d{2},\d{3}|\d{1,2},\d{3})', after_date)

                    if amounts:
                        # First comma-formatted amount is AMOUNT PAID/CREDITED
                        amt = float(amounts[0].replace(',', ''))
                    else:
                        # No comma format - look for plain numbers (like 900, 1100)
                        plain_nums = re.findall(r'\b(\d{3,6})\b', after_date)
                        amt = float(plain_nums[0]) if plain_nums else 0

                    if amt >= 100:  # Filter tiny amounts
                        client_display = f"{current_client_name} ({current_client_tan})" if current_client_name else f"({current_client_tan})"

                        # Don't deduplicate - allow multiple entries with same details
                        # (legitimate cases like two payments of same amount on same date)
                        receipts_data.append({
                            'QUARTER': quarter,
                            'SECTION': current_section,
                            'NATURE OF SECTION': 'TDS on Contract' if current_section == '194C' else 'TDS on Professional Services' if current_section == '194J' else '',
                            'NAME OF THE CLIENT': client_display,
                            'DATE OF PAYMENT/CREDIT': date_str,
                            'AMOUNT PAID/CREDITED': amt,
                            'STATUS': status
                        })

    return receipts_data


def extract_tis_totals(tis_text):
    """Extract summary totals from TIS"""
    totals = {
        'gst_turnover': 0,
        'gst_purchases': 0,
        'business_receipts': 0
    }

    lines = tis_text.split('\n')

    for line in lines:
        line_lower = line.lower()

        if 'outward supplies' in line_lower or 'gst turnover' in line_lower:
            amounts = re.findall(r'(\d{1,2},\d{2},\d{2},\d{3}|\d{1,2},\d{2},\d{3}|\d{6,10})', line)
            if amounts:
                max_amt = max([parse_amount(a) for a in amounts])
                if max_amt > totals['gst_turnover']:
                    totals['gst_turnover'] = max_amt

        if 'inward supplies' in line_lower or 'gst purchases' in line_lower:
            amounts = re.findall(r'(\d{1,2},\d{2},\d{2},\d{3}|\d{1,2},\d{2},\d{3}|\d{6,10})', line)
            if amounts:
                max_amt = max([parse_amount(a) for a in amounts])
                if max_amt > totals['gst_purchases']:
                    totals['gst_purchases'] = max_amt

        if 'receipt from business' in line_lower or 'business receipt' in line_lower:
            amounts = re.findall(r'(\d{1,2},\d{2},\d{2},\d{3}|\d{1,2},\d{2},\d{3}|\d{6,10})', line)
            if amounts:
                max_amt = max([parse_amount(a) for a in amounts])
                if max_amt > totals['business_receipts']:
                    totals['business_receipts'] = max_amt

    return totals


def create_excel_report(gst_turnover, gst_purchases, business_receipts, tis_totals, output_path, taxpayer_info, taxpayer_gstin=None):
    """Create the formatted Excel report"""
    wb = Workbook()

    # Style definitions matching the template
    light_green_fill = PatternFill(start_color="C5E0B3", end_color="C5E0B3", fill_type="solid")
    light_blue_fill = PatternFill(start_color="DEEAF6", end_color="DEEAF6", fill_type="solid")
    header_font = Font(bold=True, color="000000", size=11)
    title_font = Font(bold=True, size=14)
    bold_font = Font(bold=True, size=11)
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    center_align = Alignment(horizontal='center', vertical='center')
    red_font = Font(bold=True, color="FF0000")
    green_font = Font(bold=True, color="008000")

    # Sheet 1: GST TURNOVER
    ws1 = wb.active
    ws1.title = "GST TURNOVER AS PER AIS"

    ws1['B3'] = "Desired Output:  1"
    ws1['B3'].font = bold_font
    ws1['B5'] = "Once AIS is uploaded the system shall extract GST Turnover details from AIS and Generate a Monthly Summary Report"
    ws1['B6'] = "Also Validate the Grand Total with GST Turnover as per TIS ( Two way matching)"
    ws1['B8'] = "GST Turnover - As per AIS Report"
    ws1['B8'].font = bold_font

    headers = ['SL #', 'RETURN PERIOD', 'TURNOVER REPORTED', 'STATUS']
    for col_idx, header in enumerate(headers, start=2):
        cell = ws1.cell(row=10, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = light_green_fill
        cell.border = thin_border
        cell.alignment = center_align

    row = 11
    total_turnover = 0
    for i, entry in enumerate(gst_turnover, 1):
        cell = ws1.cell(row=row, column=2, value=i)
        cell.border = thin_border
        cell.fill = light_blue_fill
        cell = ws1.cell(row=row, column=3, value=entry['RETURN PERIOD'])
        cell.border = thin_border
        cell.fill = light_blue_fill
        cell = ws1.cell(row=row, column=4, value=entry['TURNOVER REPORTED'])
        cell.border = thin_border
        cell.fill = light_blue_fill
        cell.number_format = '#,##0'
        cell = ws1.cell(row=row, column=5, value=entry['STATUS'])
        cell.border = thin_border
        cell.fill = light_blue_fill
        total_turnover += entry['TURNOVER REPORTED']
        row += 1

    row += 1
    ws1.cell(row=row, column=3, value="TOTAL (AIS)").font = bold_font
    cell = ws1.cell(row=row, column=4, value=total_turnover)
    cell.font = bold_font
    cell.number_format = '#,##0'

    row += 1
    ws1.cell(row=row, column=3, value="TOTAL (TIS)").font = bold_font
    cell = ws1.cell(row=row, column=4, value=tis_totals['gst_turnover'])
    cell.font = bold_font
    cell.number_format = '#,##0'

    row += 1
    diff = total_turnover - tis_totals['gst_turnover']
    ws1.cell(row=row, column=3, value="DIFFERENCE").font = bold_font
    cell = ws1.cell(row=row, column=4, value=diff)
    cell.font = green_font if abs(diff) < 100 else red_font
    cell.number_format = '#,##0'

    row += 2
    all_months = ['APR-2024', 'MAY-2024', 'JUN-2024', 'JUL-2024', 'AUG-2024', 'SEP-2024',
                  'OCT-2024', 'NOV-2024', 'DEC-2024', 'JAN-2025', 'FEB-2025', 'MAR-2025']
    reported_months = [e['RETURN PERIOD'] for e in gst_turnover]
    missing_months = [m for m in all_months if m not in reported_months]

    if missing_months:
        ws1.cell(row=row, column=2, value="MISSING MONTHS:").font = red_font
        ws1.cell(row=row, column=3, value=', '.join(missing_months)).font = red_font

    ws1.column_dimensions['B'].width = 10
    ws1.column_dimensions['C'].width = 18
    ws1.column_dimensions['D'].width = 22
    ws1.column_dimensions['E'].width = 12

    # Sheet 2: GST PURCHASES
    ws2 = wb.create_sheet("GST PURCHASES AS PER AIS")

    ws2['B3'] = "Desired Output:  2"
    ws2['B3'].font = bold_font
    ws2['B5'] = "Once AIS is uploaded the system shall extract GST Purchases details from AIS and Generate a Vendor Wise Summary Report"
    ws2['B6'] = "Also Validate the Grand Total with GST Purchases as per TIS ( Two way matching)"
    ws2['B8'] = "GST purchases - As per AIS Report"
    ws2['B8'].font = bold_font

    headers2 = ['SL #', 'GSTIN', 'SUPPLIER NAME (GSTIN)', 'RETURN PERIOD', 'PURCHASE REPORTED BY SELLER']

    # Group by supplier (similar to client grouping in business receipts)
    supplier_groups = {}
    for entry in gst_purchases:
        supplier_key = entry.get('SUPPLIER NAME (GSTIN)', 'Unknown')
        if supplier_key not in supplier_groups:
            supplier_groups[supplier_key] = []
        supplier_groups[supplier_key].append(entry)

    row = 10
    total_purchases = 0

    for supplier_name, entries in sorted(supplier_groups.items()):
        # Add header row for each supplier group
        for col_idx, header in enumerate(headers2, start=2):
            cell = ws2.cell(row=row, column=col_idx, value=header)
            cell.font = header_font
            cell.fill = light_green_fill
            cell.border = thin_border
            cell.alignment = center_align
        row += 1

        # Sort entries within group by return period
        sorted_entries = sorted(entries, key=lambda x: x.get('RETURN PERIOD', ''))

        # Reset serial number for each supplier group
        sl_num = 1
        for entry in sorted_entries:
            cell = ws2.cell(row=row, column=2, value=sl_num)
            cell.border = thin_border
            cell.fill = light_blue_fill

            # Use taxpayer GSTIN (consistent for all rows as per AIS format)
            cell = ws2.cell(row=row, column=3, value=taxpayer_gstin or '33ASMPM3495K1Z7')
            cell.border = thin_border
            cell.fill = light_blue_fill

            cell = ws2.cell(row=row, column=4, value=entry.get('SUPPLIER NAME (GSTIN)', ''))
            cell.border = thin_border
            cell.fill = light_blue_fill

            cell = ws2.cell(row=row, column=5, value=entry.get('RETURN PERIOD', ''))
            cell.border = thin_border
            cell.fill = light_blue_fill

            cell = ws2.cell(row=row, column=6, value=entry.get('PURCHASE REPORTED BY SELLER', 0))
            cell.border = thin_border
            cell.fill = light_blue_fill
            cell.number_format = '#,##0'

            total_purchases += entry.get('PURCHASE REPORTED BY SELLER', 0)
            sl_num += 1
            row += 1

        row += 1  # Empty row between supplier groups

    ws2.cell(row=row, column=5, value="TOTAL (AIS)").font = bold_font
    cell = ws2.cell(row=row, column=6, value=total_purchases)
    cell.font = bold_font
    cell.number_format = '#,##0'

    row += 1
    ws2.cell(row=row, column=5, value="TOTAL (TIS)").font = bold_font
    cell = ws2.cell(row=row, column=6, value=tis_totals['gst_purchases'])
    cell.font = bold_font
    cell.number_format = '#,##0'

    row += 1
    diff = total_purchases - tis_totals['gst_purchases']
    ws2.cell(row=row, column=5, value="DIFFERENCE").font = bold_font
    cell = ws2.cell(row=row, column=6, value=diff)
    cell.font = green_font if abs(diff) < 100 else red_font
    cell.number_format = '#,##0'

    ws2.column_dimensions['B'].width = 8
    ws2.column_dimensions['C'].width = 20
    ws2.column_dimensions['D'].width = 50
    ws2.column_dimensions['E'].width = 16
    ws2.column_dimensions['F'].width = 28

    # Sheet 3: BUSINESS RECEIPTS
    ws3 = wb.create_sheet("BUSINESS RECEIPTS AS PER AIS")

    ws3.merge_cells('B2:I2')
    ws3['B2'] = "Source File: AIS / Annual Information Summary"
    ws3['B3'] = "Business Receipts - Customer Wise Summary (Active Status Only)"

    headers3 = ['SL #', 'QUARTER', 'SECTION', 'NATURE OF SECTION', 'NAME OF THE CLIENT',
                'DATE OF PAYMENT/CREDIT', 'AMOUNT PAID/CREDITED', 'STATUS']

    active_receipts = [r for r in business_receipts if r.get('STATUS', '').upper() == 'ACTIVE']

    # Group by client (similar to vendor grouping in GST purchases)
    client_groups = {}
    for entry in active_receipts:
        key = entry.get('NAME OF THE CLIENT', 'Unknown')
        if key not in client_groups:
            client_groups[key] = []
        client_groups[key].append(entry)

    row = 5
    total_receipts = 0

    for client_name, entries in sorted(client_groups.items()):
        # Add header row for each client group
        for col_idx, header in enumerate(headers3, start=2):
            cell = ws3.cell(row=row, column=col_idx, value=header)
            cell.font = header_font
            cell.fill = light_green_fill
            cell.border = thin_border
            cell.alignment = center_align
        row += 1

        # Reset serial number for each client group
        sl_num = 1
        for entry in entries:
            cell = ws3.cell(row=row, column=2, value=sl_num)
            cell.border = thin_border
            cell.fill = light_blue_fill
            cell = ws3.cell(row=row, column=3, value=entry.get('QUARTER', ''))
            cell.border = thin_border
            cell.fill = light_blue_fill
            cell = ws3.cell(row=row, column=4, value=entry.get('SECTION', ''))
            cell.border = thin_border
            cell.fill = light_blue_fill
            cell = ws3.cell(row=row, column=5, value=entry.get('NATURE OF SECTION', ''))
            cell.border = thin_border
            cell.fill = light_blue_fill
            cell = ws3.cell(row=row, column=6, value=entry.get('NAME OF THE CLIENT', ''))
            cell.border = thin_border
            cell.fill = light_blue_fill
            cell = ws3.cell(row=row, column=7, value=entry.get('DATE OF PAYMENT/CREDIT', ''))
            cell.border = thin_border
            cell.fill = light_blue_fill
            cell = ws3.cell(row=row, column=8, value=entry.get('AMOUNT PAID/CREDITED', 0))
            cell.border = thin_border
            cell.fill = light_blue_fill
            cell.number_format = '#,##0'
            cell = ws3.cell(row=row, column=9, value=entry.get('STATUS', 'ACTIVE'))
            cell.border = thin_border
            cell.fill = light_blue_fill
            total_receipts += entry.get('AMOUNT PAID/CREDITED', 0)
            sl_num += 1
            row += 1
        row += 1  # Empty row between client groups
    ws3.cell(row=row, column=7, value="TOTAL (AIS)").font = bold_font
    cell = ws3.cell(row=row, column=8, value=total_receipts)
    cell.font = bold_font
    cell.number_format = '#,##0'

    row += 1
    ws3.cell(row=row, column=7, value="TOTAL (TIS)").font = bold_font
    cell = ws3.cell(row=row, column=8, value=tis_totals['business_receipts'])
    cell.font = bold_font
    cell.number_format = '#,##0'

    row += 1
    diff = total_receipts - tis_totals['business_receipts']
    ws3.cell(row=row, column=7, value="DIFFERENCE").font = bold_font
    cell = ws3.cell(row=row, column=8, value=diff)
    cell.font = green_font if abs(diff) < 100 else red_font
    cell.number_format = '#,##0'

    ws3.column_dimensions['B'].width = 8
    ws3.column_dimensions['C'].width = 14
    ws3.column_dimensions['D'].width = 10
    ws3.column_dimensions['E'].width = 20
    ws3.column_dimensions['F'].width = 55
    ws3.column_dimensions['G'].width = 22
    ws3.column_dimensions['H'].width = 22
    ws3.column_dimensions['I'].width = 10

    # Sheet 4: FINANCIAL SUMMARY
    ws4 = wb.create_sheet("FINANCIAL STATEMENT SUMMARY")

    ws4.merge_cells('C2:F2')
    ws4['C2'] = f"FINANCIAL STATEMENT SUMMARY FOR AY 2025-26 (FY 2024-25)"
    ws4['C2'].font = title_font
    ws4['C2'].alignment = center_align

    ws4['C3'] = f"PAN: {taxpayer_info.get('pan', '')}"
    ws4['C4'] = f"Name: {taxpayer_info.get('name', '')}"

    headers4 = ['PARTICULARS', 'AMOUNT (Rs)', 'REMARKS']
    for col_idx, header in enumerate(headers4, start=3):
        cell = ws4.cell(row=6, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = light_blue_fill
        cell.border = thin_border
        cell.alignment = center_align

    summary_data = [
        ("GST TURNOVER AS PER AIS", total_turnover, "See 'GST TURNOVER AS PER AIS' sheet"),
        ("GST PURCHASES AS PER AIS", total_purchases, "See 'GST PURCHASES AS PER AIS' sheet"),
        ("BUSINESS RECEIPTS AS PER AIS", total_receipts, "See 'BUSINESS RECEIPTS AS PER AIS' sheet"),
        ("Add: Any Other Income (Manual)", 0, "To be manually added by auditor"),
        ("TURNOVER AS PER BANK STATEMENTS", 0, "Bank analysis required"),
    ]

    row = 7
    for item, amount, remark in summary_data:
        ws4.cell(row=row, column=3, value=item).border = thin_border
        cell = ws4.cell(row=row, column=4, value=amount)
        cell.border = thin_border
        cell.number_format = '#,##0'
        ws4.cell(row=row, column=5, value=remark).border = thin_border
        row += 1

    row += 2
    ws4.cell(row=row, column=3, value="TIS COMPARISON").font = title_font
    row += 1

    ws4.cell(row=row, column=3, value="PARTICULARS").font = bold_font
    ws4.cell(row=row, column=4, value="TIS VALUE").font = bold_font
    ws4.cell(row=row, column=5, value="DIFFERENCE (AIS-TIS)").font = bold_font
    row += 1

    tis_comparison = [
        ("GST Turnover (TIS)", tis_totals['gst_turnover'], total_turnover - tis_totals['gst_turnover']),
        ("GST Purchases (TIS)", tis_totals['gst_purchases'], total_purchases - tis_totals['gst_purchases']),
        ("Business Receipts (TIS)", tis_totals['business_receipts'], total_receipts - tis_totals['business_receipts']),
    ]

    for item, tis_val, diff in tis_comparison:
        ws4.cell(row=row, column=3, value=item).border = thin_border
        cell = ws4.cell(row=row, column=4, value=tis_val)
        cell.border = thin_border
        cell.number_format = '#,##0'
        cell = ws4.cell(row=row, column=5, value=diff)
        cell.border = thin_border
        cell.number_format = '#,##0'
        cell.font = green_font if abs(diff) < 100 else red_font
        row += 1

    ws4.column_dimensions['C'].width = 40
    ws4.column_dimensions['D'].width = 20
    ws4.column_dimensions['E'].width = 45

    wb.save(output_path)
    print(f"\nExcel report saved to: {output_path}")

    return total_turnover, total_purchases, total_receipts


def extract_taxpayer_info_from_pdf(text, fallback_name=''):
    """Extract taxpayer info (PAN, name) from AIS/TIS PDF"""
    taxpayer_info = {
        'pan': '',
        'name': fallback_name,  # Use fallback from filename
        'fy': '2024-25'
    }

    # Extract PAN - format: 5 letters + 4 digits + 1 letter
    pan_pattern = r'\b([A-Z]{5}\d{4}[A-Z])\b'
    pan_matches = re.findall(pan_pattern, text[:3000])  # Check first part
    if pan_matches:
        from collections import Counter
        pan_counts = Counter(pan_matches)
        taxpayer_info['pan'] = pan_counts.most_common(1)[0][0]

    # Extract financial year
    fy_match = re.search(r'(20\d{2})[-\s]?(20\d{2}|2\d)', text[:2000])
    if fy_match:
        taxpayer_info['fy'] = f"{fy_match.group(1)}-{fy_match.group(2)}"

    return taxpayer_info


def find_ais_tis_pairs(input_dir):
    """Find matching AIS and TIS PDF pairs in the input directory"""
    pairs = []

    # Get all PDF files
    pdf_files = [f for f in os.listdir(input_dir) if f.lower().endswith('.pdf')]

    ais_files = [f for f in pdf_files if f.upper().startswith('AIS')]
    tis_files = [f for f in pdf_files if f.upper().startswith('TIS')]

    # Try to match by name (removing AIS/TIS prefix)
    for ais_file in ais_files:
        # Extract name part (everything after "AIS " or "AIS_")
        ais_name = re.sub(r'^AIS[\s_\-]*', '', ais_file, flags=re.IGNORECASE)
        ais_name = os.path.splitext(ais_name)[0].strip()

        # Find matching TIS file
        matching_tis = None
        for tis_file in tis_files:
            tis_name = re.sub(r'^TIS[\s_\-]*', '', tis_file, flags=re.IGNORECASE)
            tis_name = os.path.splitext(tis_name)[0].strip()

            if ais_name.lower() == tis_name.lower():
                matching_tis = tis_file
                break

        if matching_tis:
            pairs.append({
                'ais': os.path.join(input_dir, ais_file),
                'tis': os.path.join(input_dir, matching_tis),
                'name': ais_name
            })
        else:
            print(f"   Warning: No matching TIS found for {ais_file}")

    return pairs


def main():
    # Use paths relative to script location
    script_dir = os.path.dirname(os.path.abspath(__file__))
    input_dir = os.path.join(script_dir, "input")
    output_dir = os.path.join(script_dir, "output")

    print("=" * 60)
    print("AIS & TIS SUMMARY GENERATOR")
    print("=" * 60)

    # Find all AIS/TIS pairs
    pairs = find_ais_tis_pairs(input_dir)

    if not pairs:
        print("\nNo matching AIS/TIS PDF pairs found in input folder.")
        print("Expected format: 'AIS <name>.pdf' and 'TIS <name>.pdf'")
        return

    print(f"\nFound {len(pairs)} AIS/TIS pair(s) to process:")
    for pair in pairs:
        print(f"   - {pair['name']}")

    # Process each pair
    for pair in pairs:
        print("\n" + "-" * 60)
        print(f"Processing: {pair['name']}")
        print("-" * 60)

        ais_pdf = pair['ais']
        tis_pdf = pair['tis']

        # Generate output filename based on the person's name
        safe_name = re.sub(r'[^\w\s\-]', '', pair['name']).strip()
        output_path = os.path.join(output_dir, f"AIS_TIS_Summary_{safe_name}.xlsx")

        print("\nExtracting data from AIS PDF...")
        ais_text, ais_tables = extract_all_text_and_tables(ais_pdf)

        # Extract taxpayer info from the PDF
        taxpayer_info = extract_taxpayer_info_from_pdf(ais_text, fallback_name=pair['name'])
        print(f"   Taxpayer: {taxpayer_info['name']} (PAN: {taxpayer_info['pan']})")

        # Extract taxpayer GSTIN for purchases
        taxpayer_gstin = extract_taxpayer_gstin_from_ais(ais_text)
        if taxpayer_gstin:
            print(f"   GSTIN: {taxpayer_gstin}")

        gst_turnover = extract_gst_turnover_from_ais(ais_text, ais_tables)
        print(f"   GST Turnover entries: {len(gst_turnover)}")

        gst_purchases = extract_gst_purchases_from_ais(ais_text, ais_tables, taxpayer_gstin)
        print(f"   GST Purchases entries: {len(gst_purchases)}")

        business_receipts = extract_business_receipts_from_ais(ais_text, ais_tables)
        print(f"   Business Receipts entries: {len(business_receipts)}")

        print("\nExtracting TIS totals for validation...")
        tis_text, _ = extract_all_text_and_tables(tis_pdf)
        tis_totals = extract_tis_totals(tis_text)

        print(f"   TIS GST Turnover: {tis_totals['gst_turnover']:,.0f}")
        print(f"   TIS GST Purchases: {tis_totals['gst_purchases']:,.0f}")
        print(f"   TIS Business Receipts: {tis_totals['business_receipts']:,.0f}")

        print("\nGenerating Excel report...")
        total_turn, total_purch, total_recv = create_excel_report(
            gst_turnover, gst_purchases, business_receipts,
            tis_totals, output_path, taxpayer_info, taxpayer_gstin
        )

        print("\n" + "=" * 60)
        print(f"SUMMARY FOR {taxpayer_info['name']}")
        print("=" * 60)
        print(f"   AIS GST Turnover:        {total_turn:>15,.0f}")
        print(f"   AIS GST Purchases:       {total_purch:>15,.0f}")
        print(f"   AIS Business Receipts:   {total_recv:>15,.0f}")

    print("\n" + "=" * 60)
    print(f"COMPLETED: Processed {len(pairs)} AIS/TIS pair(s)")
    print("=" * 60)


if __name__ == "__main__":
    main()
