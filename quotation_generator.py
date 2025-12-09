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

CELL_MAPPING = {
    'client_name': 'B4',
    'id_passport': 'B6',
    'date_of_birth': 'B8',
    'email': 'B10',
    'contact_number': 'B12',
    'investment_amount': 'E4',
    'product_type': 'E6',
    'portfolio_choice': 'E8',
    'source_of_funds': 'E10',
    'debit_order_amount': 'E12',
    'debit_order_start_date': 'E14',
    'advisor_name': 'D18',
    'advisor_code': 'D20',
    'advisor_email': 'D22',
    'advisor_mobile': 'D24',
}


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


def generate_excel_quotation(form_data):
    ensure_output_dir()
    
    client_name = f"{form_data.get('title', '')} {form_data.get('first_name', '')} {form_data.get('surname', '')}".strip()
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    safe_name = "".join(c for c in client_name if c.isalnum() or c in (' ', '-', '_')).replace(' ', '_')
    output_filename = f"Quotation_{safe_name}_{timestamp}.xlsx"
    output_path = os.path.join(OUTPUT_DIR, output_filename)
    
    if os.path.exists(TEMPLATE_PATH):
        try:
            shutil.copy(TEMPLATE_PATH, output_path)
            wb = load_workbook(output_path)
            ws = wb.active
            
            ws[CELL_MAPPING['client_name']] = client_name
            ws[CELL_MAPPING['id_passport']] = form_data.get('id_passport', '')
            ws[CELL_MAPPING['date_of_birth']] = form_data.get('date_of_birth', '')
            ws[CELL_MAPPING['email']] = form_data.get('email', '')
            ws[CELL_MAPPING['contact_number']] = form_data.get('contact_number', '')
            
            investment_amt = parse_monetary_value(form_data.get('investment_amount', ''))
            ws[CELL_MAPPING['investment_amount']] = format_currency(investment_amt) if investment_amt else ''
            ws[CELL_MAPPING['product_type']] = form_data.get('product_type', '')
            ws[CELL_MAPPING['portfolio_choice']] = form_data.get('portfolio_choice', '')
            ws[CELL_MAPPING['source_of_funds']] = form_data.get('source_of_funds', '')
            
            debit_amt = parse_monetary_value(form_data.get('debit_order_amount', ''))
            ws[CELL_MAPPING['debit_order_amount']] = format_currency(debit_amt) if debit_amt else ''
            ws[CELL_MAPPING['debit_order_start_date']] = form_data.get('debit_order_start_date', '')
            
            ws[CELL_MAPPING['advisor_name']] = form_data.get('advisor_name', '')
            ws[CELL_MAPPING['advisor_code']] = form_data.get('advisor_code', '')
            ws[CELL_MAPPING['advisor_email']] = form_data.get('advisor_email', '')
            ws[CELL_MAPPING['advisor_mobile']] = form_data.get('advisor_mobile', '')
            
            wb.save(output_path)
        except Exception:
            create_quotation_from_scratch(output_path, form_data, client_name)
    else:
        create_quotation_from_scratch(output_path, form_data, client_name)
    
    return output_filename


def create_quotation_from_scratch(output_path, form_data, client_name):
    wb = Workbook()
    ws = wb.active
    ws.title = "Quotation"
    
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
    
    ws.merge_cells('A1:D1')
    ws['A1'] = "INVESTMENT QUOTATION"
    ws['A1'].font = header_font
    ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
    ws['A1'].fill = header_fill
    ws.row_dimensions[1].height = 30
    
    ws['A2'] = f"Generated: {datetime.now().strftime('%d %B %Y at %H:%M')}"
    ws['A2'].font = Font(size=9, italic=True, color='64748B')
    
    ws.merge_cells('A4:D4')
    ws['A4'] = "CLIENT INFORMATION"
    ws['A4'].font = section_font
    ws['A4'].fill = section_fill
    
    client_fields = [
        ('A5', 'Client Name:', 'B5', client_name),
        ('A6', 'ID/Passport:', 'B6', form_data.get('id_passport', '')),
        ('A7', 'Date of Birth:', 'B7', form_data.get('date_of_birth', '')),
        ('A8', 'Email:', 'B8', form_data.get('email', '')),
        ('A9', 'Contact Number:', 'B9', form_data.get('contact_number', '')),
    ]
    
    for label_cell, label, value_cell, value in client_fields:
        ws[label_cell] = label
        ws[label_cell].font = label_font
        ws[label_cell].border = thin_border
        ws[value_cell] = value
        ws[value_cell].font = value_font
        ws[value_cell].border = thin_border
    
    ws.merge_cells('A11:D11')
    ws['A11'] = "INVESTMENT DETAILS"
    ws['A11'].font = section_font
    ws['A11'].fill = section_fill
    
    investment_amt = parse_monetary_value(form_data.get('investment_amount', ''))
    debit_amt = parse_monetary_value(form_data.get('debit_order_amount', ''))
    
    investment_fields = [
        ('A12', 'Investment Amount:', 'B12', format_currency(investment_amt) if investment_amt else ''),
        ('A13', 'Product Type:', 'B13', form_data.get('product_type', '')),
        ('A14', 'Portfolio Choice:', 'B14', form_data.get('portfolio_choice', '')),
        ('A15', 'Source of Funds:', 'B15', form_data.get('source_of_funds', '')),
        ('A16', 'Debit Order Amount:', 'B16', format_currency(debit_amt) if debit_amt else 'N/A'),
        ('A17', 'Debit Order Start Date:', 'B17', form_data.get('debit_order_start_date', '') or 'N/A'),
    ]
    
    for label_cell, label, value_cell, value in investment_fields:
        ws[label_cell] = label
        ws[label_cell].font = label_font
        ws[label_cell].border = thin_border
        ws[value_cell] = value
        ws[value_cell].font = value_font
        ws[value_cell].border = thin_border
    
    ws.merge_cells('A19:D19')
    ws['A19'] = "FINANCIAL ADVISOR DETAILS"
    ws['A19'].font = section_font
    ws['A19'].fill = section_fill
    
    advisor_fields = [
        ('A20', 'Advisor Name:', 'B20', form_data.get('advisor_name', '')),
        ('A21', 'Advisor Code:', 'B21', form_data.get('advisor_code', '')),
        ('A22', 'Advisor Email:', 'B22', form_data.get('advisor_email', '')),
        ('A23', 'Advisor Mobile:', 'B23', form_data.get('advisor_mobile', '')),
    ]
    
    for label_cell, label, value_cell, value in advisor_fields:
        ws[label_cell] = label
        ws[label_cell].font = label_font
        ws[label_cell].border = thin_border
        ws[value_cell] = value
        ws[value_cell].font = value_font
        ws[value_cell].border = thin_border
    
    ws.column_dimensions['A'].width = 25
    ws.column_dimensions['B'].width = 45
    ws.column_dimensions['C'].width = 20
    ws.column_dimensions['D'].width = 30
    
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
        rightMargin=2*cm,
        leftMargin=2*cm,
        topMargin=2*cm,
        bottomMargin=2*cm
    )
    
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        'CustomTitle',
        parent=styles['Heading1'],
        fontSize=20,
        spaceAfter=30,
        textColor=colors.HexColor('#1e40af'),
        alignment=1
    )
    heading_style = ParagraphStyle(
        'CustomHeading',
        parent=styles['Heading2'],
        fontSize=14,
        spaceAfter=12,
        textColor=colors.HexColor('#1e3a8a'),
        spaceBefore=20
    )
    normal_style = styles['Normal']
    
    elements = []
    
    elements.append(Paragraph("Investment Quotation", title_style))
    elements.append(Paragraph(f"Generated: {datetime.now().strftime('%d %B %Y')}", normal_style))
    elements.append(Spacer(1, 20))
    
    elements.append(Paragraph("Client Information", heading_style))
    client_data = [
        ["Client Name:", client_name],
        ["ID/Passport Number:", form_data.get('id_passport', '')],
        ["Date of Birth:", form_data.get('date_of_birth', '')],
        ["Email:", form_data.get('email', '')],
        ["Contact Number:", form_data.get('contact_number', '')]
    ]
    client_table = Table(client_data, colWidths=[5*cm, 10*cm])
    client_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (0, -1), colors.HexColor('#f1f5f9')),
        ('TEXTCOLOR', (0, 0), (-1, -1), colors.HexColor('#1e293b')),
        ('FONTNAME', (0, 0), (0, -1), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 10),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
        ('TOPPADDING', (0, 0), (-1, -1), 8),
        ('GRID', (0, 0), (-1, -1), 1, colors.HexColor('#e2e8f0'))
    ]))
    elements.append(client_table)
    
    elements.append(Paragraph("Investment Details", heading_style))
    investment_amount = form_data.get('investment_amount', '')
    debit_order_amount = form_data.get('debit_order_amount', '')
    investment_data = [
        ["Investment Amount:", f"R {investment_amount}" if investment_amount else ""],
        ["Product Type:", form_data.get('product_type', '')],
        ["Portfolio Choice:", form_data.get('portfolio_choice', '')],
        ["Source of Funds:", form_data.get('source_of_funds', '')],
        ["Debit Order Amount:", f"R {debit_order_amount}" if debit_order_amount else "N/A"],
        ["Debit Order Start Date:", form_data.get('debit_order_start_date', '') or "N/A"]
    ]
    investment_table = Table(investment_data, colWidths=[5*cm, 10*cm])
    investment_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (0, -1), colors.HexColor('#f1f5f9')),
        ('TEXTCOLOR', (0, 0), (-1, -1), colors.HexColor('#1e293b')),
        ('FONTNAME', (0, 0), (0, -1), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 10),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
        ('TOPPADDING', (0, 0), (-1, -1), 8),
        ('GRID', (0, 0), (-1, -1), 1, colors.HexColor('#e2e8f0'))
    ]))
    elements.append(investment_table)
    
    elements.append(Paragraph("Financial Advisor Details", heading_style))
    advisor_data = [
        ["Advisor Name:", form_data.get('advisor_name', '')],
        ["Advisor Code:", form_data.get('advisor_code', '')],
        ["Advisor Email:", form_data.get('advisor_email', '')],
        ["Advisor Mobile:", form_data.get('advisor_mobile', '')]
    ]
    advisor_table = Table(advisor_data, colWidths=[5*cm, 10*cm])
    advisor_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (0, -1), colors.HexColor('#f1f5f9')),
        ('TEXTCOLOR', (0, 0), (-1, -1), colors.HexColor('#1e293b')),
        ('FONTNAME', (0, 0), (0, -1), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 10),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
        ('TOPPADDING', (0, 0), (-1, -1), 8),
        ('GRID', (0, 0), (-1, -1), 1, colors.HexColor('#e2e8f0'))
    ]))
    elements.append(advisor_table)
    
    doc.build(elements)
    
    return output_filename
