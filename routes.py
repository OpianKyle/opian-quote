import os
from datetime import datetime
from decimal import Decimal, InvalidOperation
from flask import render_template, request, redirect, url_for, flash, send_file
from app import app, db
from models import Quotation
from quotation_generator import generate_excel_quotation, generate_pdf_quotation, OUTPUT_DIR


def parse_decimal(value):
    if not value:
        return None
    try:
        cleaned = str(value).replace(',', '').replace(' ', '').replace('R', '')
        return Decimal(cleaned)
    except (InvalidOperation, ValueError):
        return None


@app.route('/')
def index():
    return render_template('form.html')


@app.route('/generate', methods=['POST'])
def generate():
    try:
        form_data = {
            'title': request.form.get('title', ''),
            'first_name': request.form.get('first_name', ''),
            'surname': request.form.get('surname', ''),
            'id_passport': request.form.get('id_passport', ''),
            'date_of_birth': request.form.get('date_of_birth', ''),
            'email': request.form.get('email', ''),
            'contact_number': request.form.get('contact_number', ''),
            'investment_amount': request.form.get('investment_amount', ''),
            'product_type': request.form.get('product_type', ''),
            'portfolio_choice': request.form.get('portfolio_choice', ''),
            'source_of_funds': request.form.get('source_of_funds', ''),
            'debit_order_amount': request.form.get('debit_order_amount', ''),
            'debit_order_start_date': request.form.get('debit_order_start_date', ''),
            'advisor_name': request.form.get('advisor_name', ''),
            'advisor_code': request.form.get('advisor_code', ''),
            'advisor_email': request.form.get('advisor_email', ''),
            'advisor_mobile': request.form.get('advisor_mobile', '')
        }
        
        excel_filename = generate_excel_quotation(form_data)
        pdf_filename = generate_pdf_quotation(form_data)
        
        dob = None
        if form_data['date_of_birth']:
            try:
                dob = datetime.strptime(form_data['date_of_birth'], '%Y-%m-%d').date()
            except ValueError:
                pass
        
        debit_start = None
        if form_data['debit_order_start_date']:
            try:
                debit_start = datetime.strptime(form_data['debit_order_start_date'], '%Y-%m-%d').date()
            except ValueError:
                pass
        
        investment_amt = parse_decimal(form_data['investment_amount'])
        debit_amt = parse_decimal(form_data['debit_order_amount'])
        
        quotation = Quotation(
            title=form_data['title'],
            first_name=form_data['first_name'],
            surname=form_data['surname'],
            id_passport=form_data['id_passport'],
            date_of_birth=dob,
            email=form_data['email'],
            contact_number=form_data['contact_number'],
            investment_amount=investment_amt,
            product_type=form_data['product_type'],
            portfolio_choice=form_data['portfolio_choice'],
            source_of_funds=form_data['source_of_funds'],
            debit_order_amount=debit_amt,
            debit_order_start_date=debit_start,
            advisor_name=form_data['advisor_name'],
            advisor_code=form_data['advisor_code'],
            advisor_email=form_data['advisor_email'],
            advisor_mobile=form_data['advisor_mobile'],
            excel_filename=excel_filename,
            pdf_filename=pdf_filename
        )
        db.session.add(quotation)
        db.session.commit()
        
        client_name = f"{form_data['title']} {form_data['first_name']} {form_data['surname']}".strip()
        
        return render_template('success.html',
                             client_name=client_name,
                             investment_amount=form_data['investment_amount'],
                             excel_filename=excel_filename,
                             pdf_filename=pdf_filename)
    
    except Exception as e:
        flash(f'An error occurred: {str(e)}', 'error')
        return redirect(url_for('index'))


@app.route('/download/<filename>')
def download(filename):
    file_path = os.path.join(OUTPUT_DIR, filename)
    if os.path.exists(file_path):
        return send_file(file_path, as_attachment=True)
    else:
        flash('File not found', 'error')
        return redirect(url_for('index'))
