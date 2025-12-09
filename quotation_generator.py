import os
import shutil
from datetime import datetime
from decimal import Decimal, InvalidOperation
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib import colors


TEMPLATE_PATH = "attached_assets/TEMPLATE_-Quotation_CapAPP_FDN-3Yr_-TEMPLATE-Oct'25_1765280145406.xlsx"
OUTPUT_DIR = "generated_files"


def parse_monetary_value(value):
    if not value:
        return None
    try:
        cleaned = str(value).replace(',', '').replace(' ', '').replace('R', '')
        return Decimal(cleaned)
    except (InvalidOperation, ValueError):
        return None


def format_currency(value):
    if value is None:
        return ''
    try:
        decimal_val = Decimal(str(value))
        return f"R {decimal_val:,.2f}"
    except (InvalidOperation, ValueError):
        return str(value)


def ensure_output_dir():
    if not os.path.exists(OUTPUT_DIR):
        os.makedirs(OUTPUT_DIR)


def get_source_of_funds(form_data):
    sources = []
    if form_data.get('source_savings'): sources.append('Savings')
    if form_data.get('source_bonus'): sources.append('Bonus')
    if form_data.get('source_inheritance'): sources.append('Inheritance')
    if form_data.get('source_salary'): sources.append('Salary')
    if form_data.get('source_other'):
        other_details = form_data.get('source_other_details', 'Other')
        sources.append(f'Other: {other_details}' if other_details else 'Other')
    return ', '.join(sources) if sources else 'Not specified'


def generate_excel_quotation(form_data):
    ensure_output_dir()
    
    client_name = f"{form_data.get('title', '')} {form_data.get('first_name', '')} {form_data.get('surname', '')}".strip()
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    safe_name = "".join(c for c in client_name if c.isalnum() or c in (' ', '-', '_')).replace(' ', '_')
    output_filename = f"Quotation_{safe_name}_{timestamp}.xlsx"
    output_path = os.path.join(OUTPUT_DIR, output_filename)
    
    create_quotation_from_scratch(output_path, form_data, client_name)
    
    return output_filename


def create_quotation_from_scratch(output_path, form_data, client_name):
    wb = Workbook()
    ws = wb.active
    ws.title = "Investment Application"
    
    header_font = Font(name='Arial', size=16, bold=True, color='1E3A8A')
    section_font = Font(name='Arial', size=12, bold=True, color='1E40AF')
    label_font = Font(name='Arial', size=10, bold=True)
    value_font = Font(name='Arial', size=10)
    
    header_fill = PatternFill(start_color='E0E7FF', end_color='E0E7FF', fill_type='solid')
    section_fill = PatternFill(start_color='F1F5F9', end_color='F1F5F9', fill_type='solid')
    
    thin_border = Border(
        left=Side(style='thin', color='CBD5E1'),
        right=Side(style='thin', color='CBD5E1'),
        top=Side(style='thin', color='CBD5E1'),
        bottom=Side(style='thin', color='CBD5E1')
    )
    
    ws.column_dimensions['A'].width = 25
    ws.column_dimensions['B'].width = 35
    ws.column_dimensions['C'].width = 25
    ws.column_dimensions['D'].width = 35
    
    ws.merge_cells('A1:D1')
    ws['A1'] = "OPIAN INVESTMENT APPLICATION"
    ws['A1'].font = header_font
    ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
    ws['A1'].fill = header_fill
    ws.row_dimensions[1].height = 35
    
    ws['A2'] = f"Generated: {datetime.now().strftime('%d %B %Y at %H:%M')}"
    ws['A2'].font = Font(size=9, italic=True, color='64748B')
    
    row = 4
    
    ws.merge_cells(f'A{row}:D{row}')
    ws[f'A{row}'] = "SECTION 1: INVESTOR DETAILS"
    ws[f'A{row}'].font = section_font
    ws[f'A{row}'].fill = section_fill
    row += 1
    
    investor_fields = [
        ('Full Name:', client_name, 'ID/Passport:', form_data.get('id_passport', '')),
        ('Date of Birth:', form_data.get('date_of_birth', ''), 'Email:', form_data.get('email', '')),
        ('Physical Address:', form_data.get('physical_address', ''), 'Postal Address:', form_data.get('postal_address', '')),
        ('Postal Code:', form_data.get('postal_code', ''), '', ''),
        ('Tel (Home):', form_data.get('tel_home', ''), 'Tel (Mobile):', form_data.get('tel_mobile', '')),
        ('Tel (Work):', form_data.get('tel_work', ''), '', ''),
        ('Entity Registered in SA:', form_data.get('entity_registered_sa', ''), 'SA Income Tax No:', form_data.get('sa_income_tax_no', '')),
        ('Dividend Tax Exempt:', form_data.get('dividend_tax_exempt', ''), 'Tax Obligations Outside SA:', form_data.get('tax_obligations_outside_sa', '')),
    ]
    
    for label1, value1, label2, value2 in investor_fields:
        ws[f'A{row}'] = label1
        ws[f'A{row}'].font = label_font
        ws[f'A{row}'].border = thin_border
        ws[f'B{row}'] = value1
        ws[f'B{row}'].font = value_font
        ws[f'B{row}'].border = thin_border
        if label2:
            ws[f'C{row}'] = label2
            ws[f'C{row}'].font = label_font
            ws[f'C{row}'].border = thin_border
            ws[f'D{row}'] = value2
            ws[f'D{row}'].font = value_font
            ws[f'D{row}'].border = thin_border
        row += 1
    
    row += 1
    
    ws.merge_cells(f'A{row}:D{row}')
    ws[f'A{row}'] = "SECTION 2: PERSON ACTING ON BEHALF OF INVESTOR"
    ws[f'A{row}'].font = section_font
    ws[f'A{row}'].fill = section_fill
    row += 1
    
    capacities = []
    if form_data.get('capacity_curator'): capacities.append('Curator')
    if form_data.get('capacity_guardian'): capacities.append('Guardian')
    if form_data.get('capacity_executor'): capacities.append('Executor')
    if form_data.get('capacity_poa'): capacities.append('Power of Attorney')
    if form_data.get('capacity_discretionary_advisor'): capacities.append('Discretionary Advisor')
    capacity_str = ', '.join(capacities) if capacities else 'None'
    
    rep_name = f"{form_data.get('rep_title', '')} {form_data.get('rep_first_name', '')} {form_data.get('rep_surname', '')}".strip()
    
    rep_fields = [
        ('Capacity:', capacity_str, '', ''),
        ('Representative Name:', rep_name, 'ID/Passport:', form_data.get('rep_id_passport', '')),
        ('Physical Address:', form_data.get('rep_physical_address', ''), '', ''),
        ('Tel (Home):', form_data.get('rep_tel_home', ''), 'Tel (Mobile):', form_data.get('rep_tel_mobile', '')),
        ('Tel (Work):', form_data.get('rep_tel_work', ''), 'Email:', form_data.get('rep_email', '')),
    ]
    
    for label1, value1, label2, value2 in rep_fields:
        ws[f'A{row}'] = label1
        ws[f'A{row}'].font = label_font
        ws[f'A{row}'].border = thin_border
        ws[f'B{row}'] = value1
        ws[f'B{row}'].font = value_font
        ws[f'B{row}'].border = thin_border
        if label2:
            ws[f'C{row}'] = label2
            ws[f'C{row}'].font = label_font
            ws[f'C{row}'].border = thin_border
            ws[f'D{row}'] = value2
            ws[f'D{row}'].font = value_font
            ws[f'D{row}'].border = thin_border
        row += 1
    
    row += 1
    
    ws.merge_cells(f'A{row}:D{row}')
    ws[f'A{row}'] = "SECTION 3: INVESTMENT DETAILS"
    ws[f'A{row}'].font = section_font
    ws[f'A{row}'].fill = section_fill
    row += 1
    
    source_of_funds = get_source_of_funds(form_data)
    investment_amt = parse_monetary_value(form_data.get('investment_amount', ''))
    debit_amt = parse_monetary_value(form_data.get('debit_order_amount', ''))
    
    investment_fields = [
        ('Source of Funds:', source_of_funds, '', ''),
        ('Investment Amount:', format_currency(investment_amt) if investment_amt else '', 'Debit Order Amount:', format_currency(debit_amt) if debit_amt else ''),
    ]
    
    for label1, value1, label2, value2 in investment_fields:
        ws[f'A{row}'] = label1
        ws[f'A{row}'].font = label_font
        ws[f'A{row}'].border = thin_border
        ws[f'B{row}'] = value1
        ws[f'B{row}'].font = value_font
        ws[f'B{row}'].border = thin_border
        if label2:
            ws[f'C{row}'] = label2
            ws[f'C{row}'].font = label_font
            ws[f'C{row}'].border = thin_border
            ws[f'D{row}'] = value2
            ws[f'D{row}'].font = value_font
            ws[f'D{row}'].border = thin_border
        row += 1
    
    row += 1
    ws[f'A{row}'] = "Portfolio Choices:"
    ws[f'A{row}'].font = label_font
    row += 1
    
    ws[f'A{row}'] = "Portfolio Name"
    ws[f'A{row}'].font = label_font
    ws[f'A{row}'].fill = section_fill
    ws[f'B{row}'] = "Once-off"
    ws[f'B{row}'].font = label_font
    ws[f'B{row}'].fill = section_fill
    ws[f'C{row}'] = "Recurring"
    ws[f'C{row}'].font = label_font
    ws[f'C{row}'].fill = section_fill
    row += 1
    
    for i in range(1, 5):
        name = form_data.get(f'portfolio_{i}_name', '')
        once_off = form_data.get(f'portfolio_{i}_once_off', '')
        recurring = form_data.get(f'portfolio_{i}_recurring', '')
        if name or once_off or recurring:
            ws[f'A{row}'] = name
            ws[f'A{row}'].font = value_font
            ws[f'A{row}'].border = thin_border
            ws[f'B{row}'] = once_off
            ws[f'B{row}'].font = value_font
            ws[f'B{row}'].border = thin_border
            ws[f'C{row}'] = recurring
            ws[f'C{row}'].font = value_font
            ws[f'C{row}'].border = thin_border
            row += 1
    
    row += 1
    
    if form_data.get('require_phase_in') == 'Yes':
        phase_in_amt = parse_monetary_value(form_data.get('phase_in_amount', ''))
        ws[f'A{row}'] = "Phase-in Details:"
        ws[f'A{row}'].font = label_font
        row += 1
        phase_fields = [
            ('Source Portfolio:', form_data.get('phase_in_source_portfolio', ''), 'Portfolio Class:', form_data.get('phase_in_portfolio_class', '')),
            ('Amount:', format_currency(phase_in_amt) if phase_in_amt else '', 'Period:', form_data.get('phase_in_period', '')),
        ]
        for label1, value1, label2, value2 in phase_fields:
            ws[f'A{row}'] = label1
            ws[f'A{row}'].font = label_font
            ws[f'A{row}'].border = thin_border
            ws[f'B{row}'] = value1
            ws[f'B{row}'].font = value_font
            ws[f'B{row}'].border = thin_border
            ws[f'C{row}'] = label2
            ws[f'C{row}'].font = label_font
            ws[f'C{row}'].border = thin_border
            ws[f'D{row}'] = value2
            ws[f'D{row}'].font = value_font
            ws[f'D{row}'].border = thin_border
            row += 1
        row += 1
    
    sip_amount = parse_monetary_value(form_data.get('sip_amount_paid', ''))
    withdrawal_amt = parse_monetary_value(form_data.get('initial_withdrawal_amount', ''))
    if form_data.get('sip_shares_purchased') or form_data.get('sip_term'):
        ws[f'A{row}'] = "Shareholder Income Plan:"
        ws[f'A{row}'].font = label_font
        row += 1
        sip_fields = [
            ('Shares Purchased:', form_data.get('sip_shares_purchased', ''), 'Amount Paid:', format_currency(sip_amount) if sip_amount else ''),
            ('Term:', form_data.get('sip_term', ''), 'Regular Withdrawals:', form_data.get('require_regular_withdrawals', '')),
            ('CPI Increases:', form_data.get('require_cpi_increases', ''), 'Initial Withdrawal:', format_currency(withdrawal_amt) if withdrawal_amt else ''),
        ]
        for label1, value1, label2, value2 in sip_fields:
            ws[f'A{row}'] = label1
            ws[f'A{row}'].font = label_font
            ws[f'A{row}'].border = thin_border
            ws[f'B{row}'] = value1
            ws[f'B{row}'].font = value_font
            ws[f'B{row}'].border = thin_border
            ws[f'C{row}'] = label2
            ws[f'C{row}'].font = label_font
            ws[f'C{row}'].border = thin_border
            ws[f'D{row}'] = value2
            ws[f'D{row}'].font = value_font
            ws[f'D{row}'].border = thin_border
            row += 1
        row += 1
    
    row += 1
    ws.merge_cells(f'A{row}:D{row}')
    ws[f'A{row}'] = "SECTION 4: BANK AUTHORITY (DEBIT ORDER)"
    ws[f'A{row}'].font = section_font
    ws[f'A{row}'].fill = section_fill
    row += 1
    
    debit_fields = [
        ('Commencement Date:', form_data.get('debit_commencement_date', ''), 'Payment Date:', form_data.get('preferred_payment_date', '')),
        ('Annual Escalation:', form_data.get('annual_escalation', ''), 'Frequency:', form_data.get('collection_frequency', '')),
        ('Account Name:', form_data.get('debit_account_name', ''), 'Account No:', form_data.get('debit_account_no', '')),
        ('Bank:', form_data.get('debit_bank', ''), 'Branch:', form_data.get('debit_branch', '')),
        ('Branch Code:', form_data.get('debit_branch_code', ''), 'Account Type:', form_data.get('debit_account_type', '')),
        ('Account is Investor:', form_data.get('debit_account_is_investor', ''), '', ''),
    ]
    
    for label1, value1, label2, value2 in debit_fields:
        ws[f'A{row}'] = label1
        ws[f'A{row}'].font = label_font
        ws[f'A{row}'].border = thin_border
        ws[f'B{row}'] = value1
        ws[f'B{row}'].font = value_font
        ws[f'B{row}'].border = thin_border
        if label2:
            ws[f'C{row}'] = label2
            ws[f'C{row}'].font = label_font
            ws[f'C{row}'].border = thin_border
            ws[f'D{row}'] = value2
            ws[f'D{row}'].font = value_font
            ws[f'D{row}'].border = thin_border
        row += 1
    
    row += 1
    ws.merge_cells(f'A{row}:D{row}')
    ws[f'A{row}'] = "SECTION 5: INVESTOR'S BANKING DETAILS"
    ws[f'A{row}'].font = section_font
    ws[f'A{row}'].fill = section_fill
    row += 1
    
    investor_bank_fields = [
        ('Account Name:', form_data.get('investor_account_name', ''), 'Account No:', form_data.get('investor_account_no', '')),
        ('Bank:', form_data.get('investor_bank', ''), 'Branch:', form_data.get('investor_branch', '')),
        ('Branch Code:', form_data.get('investor_branch_code', ''), 'Account Type:', form_data.get('investor_account_type', '')),
    ]
    
    for label1, value1, label2, value2 in investor_bank_fields:
        ws[f'A{row}'] = label1
        ws[f'A{row}'].font = label_font
        ws[f'A{row}'].border = thin_border
        ws[f'B{row}'] = value1
        ws[f'B{row}'].font = value_font
        ws[f'B{row}'].border = thin_border
        ws[f'C{row}'] = label2
        ws[f'C{row}'].font = label_font
        ws[f'C{row}'].border = thin_border
        ws[f'D{row}'] = value2
        ws[f'D{row}'].font = value_font
        ws[f'D{row}'].border = thin_border
        row += 1
    
    row += 1
    ws.merge_cells(f'A{row}:D{row}')
    ws[f'A{row}'] = "SECTION 6: FEES"
    ws[f'A{row}'].font = section_font
    ws[f'A{row}'].fill = section_fill
    row += 1
    
    fee_fields = [
        ('Initial Fee (Lump Sum):', form_data.get('initial_fee_lump_sum', ''), 'Initial Fee (Debit Order):', form_data.get('initial_fee_debit_order', '')),
        ('Annual Advisor Fee:', form_data.get('annual_advisor_fee', ''), '', ''),
    ]
    
    for label1, value1, label2, value2 in fee_fields:
        ws[f'A{row}'] = label1
        ws[f'A{row}'].font = label_font
        ws[f'A{row}'].border = thin_border
        ws[f'B{row}'] = value1
        ws[f'B{row}'].font = value_font
        ws[f'B{row}'].border = thin_border
        if label2:
            ws[f'C{row}'] = label2
            ws[f'C{row}'].font = label_font
            ws[f'C{row}'].border = thin_border
            ws[f'D{row}'] = value2
            ws[f'D{row}'].font = value_font
            ws[f'D{row}'].border = thin_border
        row += 1
    
    row += 1
    ws.merge_cells(f'A{row}:D{row}')
    ws[f'A{row}'] = "SECTION 7: FINANCIAL ADVISOR DETAILS"
    ws[f'A{row}'].font = section_font
    ws[f'A{row}'].fill = section_fill
    row += 1
    
    advisor_fields = [
        ('FSP Discretion:', form_data.get('fsp_discretion', ''), '', ''),
        ('Advisor Name:', form_data.get('advisor_name', ''), 'Advisor Code:', form_data.get('advisor_code', '')),
        ('Mobile:', form_data.get('advisor_mobile', ''), 'Work:', form_data.get('advisor_work', '')),
        ('Email:', form_data.get('advisor_email', ''), '', ''),
    ]
    
    for label1, value1, label2, value2 in advisor_fields:
        ws[f'A{row}'] = label1
        ws[f'A{row}'].font = label_font
        ws[f'A{row}'].border = thin_border
        ws[f'B{row}'] = value1
        ws[f'B{row}'].font = value_font
        ws[f'B{row}'].border = thin_border
        if label2:
            ws[f'C{row}'] = label2
            ws[f'C{row}'].font = label_font
            ws[f'C{row}'].border = thin_border
            ws[f'D{row}'] = value2
            ws[f'D{row}'].font = value_font
            ws[f'D{row}'].border = thin_border
        row += 1
    
    wb.save(output_path)


def generate_pdf_quotation(form_data):
    ensure_output_dir()
    
    client_name = f"{form_data.get('title', '')} {form_data.get('first_name', '')} {form_data.get('surname', '')}".strip()
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    safe_name = "".join(c for c in client_name if c.isalnum() or c in (' ', '-', '_')).replace(' ', '_')
    output_filename = f"Quotation_{safe_name}_{timestamp}.pdf"
    output_path = os.path.join(OUTPUT_DIR, output_filename)
    
    doc = SimpleDocTemplate(
        output_path,
        pagesize=A4,
        rightMargin=1.5*cm,
        leftMargin=1.5*cm,
        topMargin=1.5*cm,
        bottomMargin=1.5*cm
    )
    
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        'CustomTitle',
        parent=styles['Heading1'],
        fontSize=18,
        spaceAfter=20,
        textColor=colors.HexColor('#1e40af'),
        alignment=1
    )
    heading_style = ParagraphStyle(
        'CustomHeading',
        parent=styles['Heading2'],
        fontSize=12,
        spaceAfter=8,
        textColor=colors.HexColor('#1e3a8a'),
        spaceBefore=15
    )
    normal_style = styles['Normal']
    
    elements = []
    
    elements.append(Paragraph("OPIAN Investment Application", title_style))
    elements.append(Paragraph(f"Generated: {datetime.now().strftime('%d %B %Y')}", normal_style))
    elements.append(Spacer(1, 15))
    
    table_style = TableStyle([
        ('BACKGROUND', (0, 0), (0, -1), colors.HexColor('#f1f5f9')),
        ('TEXTCOLOR', (0, 0), (-1, -1), colors.HexColor('#1e293b')),
        ('FONTNAME', (0, 0), (0, -1), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 9),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
        ('TOPPADDING', (0, 0), (-1, -1), 6),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#e2e8f0'))
    ])
    
    elements.append(Paragraph("Section 1: Investor Details", heading_style))
    investor_data = [
        ["Full Name:", client_name],
        ["ID/Passport:", form_data.get('id_passport', '')],
        ["Date of Birth:", form_data.get('date_of_birth', '')],
        ["Email:", form_data.get('email', '')],
        ["Physical Address:", form_data.get('physical_address', '')],
        ["Postal Address:", form_data.get('postal_address', '')],
        ["Postal Code:", form_data.get('postal_code', '')],
        ["Tel (Home):", form_data.get('tel_home', '')],
        ["Tel (Mobile):", form_data.get('tel_mobile', '')],
        ["Tel (Work):", form_data.get('tel_work', '')],
        ["Entity Registered in SA:", form_data.get('entity_registered_sa', '')],
        ["SA Income Tax No:", form_data.get('sa_income_tax_no', '')],
        ["Dividend Tax Exempt:", form_data.get('dividend_tax_exempt', '')],
        ["Tax Obligations Outside SA:", form_data.get('tax_obligations_outside_sa', '')],
    ]
    investor_table = Table(investor_data, colWidths=[5*cm, 12*cm])
    investor_table.setStyle(table_style)
    elements.append(investor_table)
    
    capacities = []
    if form_data.get('capacity_curator'): capacities.append('Curator')
    if form_data.get('capacity_guardian'): capacities.append('Guardian')
    if form_data.get('capacity_executor'): capacities.append('Executor')
    if form_data.get('capacity_poa'): capacities.append('Power of Attorney')
    if form_data.get('capacity_discretionary_advisor'): capacities.append('Discretionary Advisor')
    capacity_str = ', '.join(capacities) if capacities else 'None'
    rep_name = f"{form_data.get('rep_title', '')} {form_data.get('rep_first_name', '')} {form_data.get('rep_surname', '')}".strip()
    
    elements.append(Paragraph("Section 2: Person Acting on Behalf of Investor", heading_style))
    rep_data = [
        ["Capacity:", capacity_str],
        ["Representative Name:", rep_name],
        ["ID/Passport:", form_data.get('rep_id_passport', '')],
        ["Physical Address:", form_data.get('rep_physical_address', '')],
        ["Tel (Home):", form_data.get('rep_tel_home', '')],
        ["Tel (Mobile):", form_data.get('rep_tel_mobile', '')],
        ["Tel (Work):", form_data.get('rep_tel_work', '')],
        ["Email:", form_data.get('rep_email', '')],
    ]
    rep_table = Table(rep_data, colWidths=[5*cm, 12*cm])
    rep_table.setStyle(table_style)
    elements.append(rep_table)
    
    source_of_funds = get_source_of_funds(form_data)
    investment_amt = parse_monetary_value(form_data.get('investment_amount', ''))
    debit_amt = parse_monetary_value(form_data.get('debit_order_amount', ''))
    
    elements.append(Paragraph("Section 3: Investment Details", heading_style))
    investment_data = [
        ["Source of Funds:", source_of_funds],
        ["Investment Amount:", format_currency(investment_amt) if investment_amt else ''],
        ["Debit Order Amount:", format_currency(debit_amt) if debit_amt else ''],
    ]
    investment_table = Table(investment_data, colWidths=[5*cm, 12*cm])
    investment_table.setStyle(table_style)
    elements.append(investment_table)
    
    elements.append(Spacer(1, 8))
    elements.append(Paragraph("Portfolio Choices:", normal_style))
    portfolio_data = [["Portfolio Name", "Once-off", "Recurring"]]
    for i in range(1, 5):
        name = form_data.get(f'portfolio_{i}_name', '')
        once_off = form_data.get(f'portfolio_{i}_once_off', '')
        recurring = form_data.get(f'portfolio_{i}_recurring', '')
        if name or once_off or recurring:
            portfolio_data.append([name, once_off, recurring])
    
    if len(portfolio_data) > 1:
        portfolio_table = Table(portfolio_data, colWidths=[7*cm, 5*cm, 5*cm])
        portfolio_table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#f1f5f9')),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, -1), 9),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
            ('TOPPADDING', (0, 0), (-1, -1), 6),
            ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#e2e8f0'))
        ]))
        elements.append(portfolio_table)
    
    if form_data.get('require_phase_in') == 'Yes':
        elements.append(Spacer(1, 8))
        elements.append(Paragraph("Phase-in Details:", normal_style))
        phase_in_amt = parse_monetary_value(form_data.get('phase_in_amount', ''))
        phase_data = [
            ["Source Portfolio:", form_data.get('phase_in_source_portfolio', '')],
            ["Portfolio Class:", form_data.get('phase_in_portfolio_class', '')],
            ["Amount:", format_currency(phase_in_amt) if phase_in_amt else ''],
            ["Period:", form_data.get('phase_in_period', '')],
        ]
        phase_table = Table(phase_data, colWidths=[5*cm, 12*cm])
        phase_table.setStyle(table_style)
        elements.append(phase_table)
    
    if form_data.get('sip_shares_purchased') or form_data.get('sip_term'):
        elements.append(Spacer(1, 8))
        elements.append(Paragraph("Shareholder Income Plan:", normal_style))
        sip_amount = parse_monetary_value(form_data.get('sip_amount_paid', ''))
        withdrawal_amt = parse_monetary_value(form_data.get('initial_withdrawal_amount', ''))
        sip_data = [
            ["Shares Purchased:", form_data.get('sip_shares_purchased', '')],
            ["Amount Paid:", format_currency(sip_amount) if sip_amount else ''],
            ["Term:", form_data.get('sip_term', '')],
            ["Regular Withdrawals:", form_data.get('require_regular_withdrawals', '')],
            ["CPI Increases:", form_data.get('require_cpi_increases', '')],
            ["Initial Withdrawal:", format_currency(withdrawal_amt) if withdrawal_amt else ''],
        ]
        sip_table = Table(sip_data, colWidths=[5*cm, 12*cm])
        sip_table.setStyle(table_style)
        elements.append(sip_table)
    
    elements.append(Paragraph("Section 4: Bank Authority (Debit Order)", heading_style))
    debit_data = [
        ["Commencement Date:", form_data.get('debit_commencement_date', '')],
        ["Preferred Payment Date:", form_data.get('preferred_payment_date', '')],
        ["Annual Escalation:", form_data.get('annual_escalation', '')],
        ["Collection Frequency:", form_data.get('collection_frequency', '')],
        ["Account Name:", form_data.get('debit_account_name', '')],
        ["Account No:", form_data.get('debit_account_no', '')],
        ["Bank:", form_data.get('debit_bank', '')],
        ["Branch:", form_data.get('debit_branch', '')],
        ["Branch Code:", form_data.get('debit_branch_code', '')],
        ["Account Type:", form_data.get('debit_account_type', '')],
        ["Account is Investor:", form_data.get('debit_account_is_investor', '')],
    ]
    debit_table = Table(debit_data, colWidths=[5*cm, 12*cm])
    debit_table.setStyle(table_style)
    elements.append(debit_table)
    
    elements.append(Paragraph("Section 5: Investor's Banking Details", heading_style))
    investor_bank_data = [
        ["Account Name:", form_data.get('investor_account_name', '')],
        ["Account No:", form_data.get('investor_account_no', '')],
        ["Bank:", form_data.get('investor_bank', '')],
        ["Branch:", form_data.get('investor_branch', '')],
        ["Branch Code:", form_data.get('investor_branch_code', '')],
        ["Account Type:", form_data.get('investor_account_type', '')],
    ]
    investor_bank_table = Table(investor_bank_data, colWidths=[5*cm, 12*cm])
    investor_bank_table.setStyle(table_style)
    elements.append(investor_bank_table)
    
    elements.append(Paragraph("Section 6: Fees", heading_style))
    fee_data = [
        ["Initial Fee (Lump Sum):", form_data.get('initial_fee_lump_sum', '')],
        ["Initial Fee (Debit Order):", form_data.get('initial_fee_debit_order', '')],
        ["Annual Advisor Fee:", form_data.get('annual_advisor_fee', '')],
    ]
    fee_table = Table(fee_data, colWidths=[5*cm, 12*cm])
    fee_table.setStyle(table_style)
    elements.append(fee_table)
    
    elements.append(Paragraph("Section 7: Financial Advisor Details", heading_style))
    advisor_data = [
        ["FSP Discretion:", form_data.get('fsp_discretion', '')],
        ["Advisor Name:", form_data.get('advisor_name', '')],
        ["Advisor Code:", form_data.get('advisor_code', '')],
        ["Mobile:", form_data.get('advisor_mobile', '')],
        ["Work:", form_data.get('advisor_work', '')],
        ["Email:", form_data.get('advisor_email', '')],
    ]
    advisor_table = Table(advisor_data, colWidths=[5*cm, 12*cm])
    advisor_table.setStyle(table_style)
    elements.append(advisor_table)
    
    doc.build(elements)
    
    return output_filename
