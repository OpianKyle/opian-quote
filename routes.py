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
        cleaned = str(value).replace(',', '').replace(' ', '').replace('R', '').replace('%', '')
        return Decimal(cleaned)
    except (InvalidOperation, ValueError):
        return None


def parse_date(value):
    if not value:
        return None
    try:
        return datetime.strptime(value, '%Y-%m-%d').date()
    except ValueError:
        return None


def checkbox_to_bool(value):
    return value == 'Yes'


@app.route('/')
def index():
    return render_template('form.html')


@app.route('/generate', methods=['POST'])
def generate():
    try:
        form_data = {
            # Section 1: Investor Details
            'title': request.form.get('title', ''),
            'first_name': request.form.get('first_name', ''),
            'surname': request.form.get('surname', ''),
            'date_of_birth': request.form.get('date_of_birth', ''),
            'id_passport': request.form.get('id_passport', ''),
            'physical_address': request.form.get('physical_address', ''),
            'postal_address': request.form.get('postal_address', ''),
            'postal_code': request.form.get('postal_code', ''),
            'tel_home': request.form.get('tel_home', ''),
            'tel_mobile': request.form.get('tel_mobile', ''),
            'tel_work': request.form.get('tel_work', ''),
            'email': request.form.get('email', ''),
            'entity_registered_sa': request.form.get('entity_registered_sa', ''),
            'sa_income_tax_no': request.form.get('sa_income_tax_no', ''),
            'dividend_tax_exempt': request.form.get('dividend_tax_exempt', ''),
            'tax_obligations_outside_sa': request.form.get('tax_obligations_outside_sa', ''),
            
            # Section 2: Person Acting on Behalf
            'capacity_curator': request.form.get('capacity_curator', ''),
            'capacity_guardian': request.form.get('capacity_guardian', ''),
            'capacity_executor': request.form.get('capacity_executor', ''),
            'capacity_poa': request.form.get('capacity_poa', ''),
            'capacity_discretionary_advisor': request.form.get('capacity_discretionary_advisor', ''),
            'rep_title': request.form.get('rep_title', ''),
            'rep_first_name': request.form.get('rep_first_name', ''),
            'rep_surname': request.form.get('rep_surname', ''),
            'rep_id_passport': request.form.get('rep_id_passport', ''),
            'rep_physical_address': request.form.get('rep_physical_address', ''),
            'rep_tel_home': request.form.get('rep_tel_home', ''),
            'rep_tel_mobile': request.form.get('rep_tel_mobile', ''),
            'rep_tel_work': request.form.get('rep_tel_work', ''),
            'rep_email': request.form.get('rep_email', ''),
            
            # Section 3: Investment Details
            'source_savings': request.form.get('source_savings', ''),
            'source_bonus': request.form.get('source_bonus', ''),
            'source_inheritance': request.form.get('source_inheritance', ''),
            'source_salary': request.form.get('source_salary', ''),
            'source_other': request.form.get('source_other', ''),
            'source_other_details': request.form.get('source_other_details', ''),
            'investment_amount': request.form.get('investment_amount', ''),
            'debit_order_amount': request.form.get('debit_order_amount', ''),
            
            # Portfolio choices
            'portfolio_1_name': request.form.get('portfolio_1_name', ''),
            'portfolio_1_once_off': request.form.get('portfolio_1_once_off', ''),
            'portfolio_1_recurring': request.form.get('portfolio_1_recurring', ''),
            'portfolio_2_name': request.form.get('portfolio_2_name', ''),
            'portfolio_2_once_off': request.form.get('portfolio_2_once_off', ''),
            'portfolio_2_recurring': request.form.get('portfolio_2_recurring', ''),
            'portfolio_3_name': request.form.get('portfolio_3_name', ''),
            'portfolio_3_once_off': request.form.get('portfolio_3_once_off', ''),
            'portfolio_3_recurring': request.form.get('portfolio_3_recurring', ''),
            'portfolio_4_name': request.form.get('portfolio_4_name', ''),
            'portfolio_4_once_off': request.form.get('portfolio_4_once_off', ''),
            'portfolio_4_recurring': request.form.get('portfolio_4_recurring', ''),
            
            # Phase-ins
            'require_phase_in': request.form.get('require_phase_in', ''),
            'phase_in_source_portfolio': request.form.get('phase_in_source_portfolio', ''),
            'phase_in_portfolio_class': request.form.get('phase_in_portfolio_class', ''),
            'phase_in_amount': request.form.get('phase_in_amount', ''),
            'phase_in_period': request.form.get('phase_in_period', ''),
            
            # Shareholder Income Plan
            'sip_shares_purchased': request.form.get('sip_shares_purchased', ''),
            'sip_amount_paid': request.form.get('sip_amount_paid', ''),
            'sip_term': request.form.get('sip_term', ''),
            'require_regular_withdrawals': request.form.get('require_regular_withdrawals', ''),
            'require_cpi_increases': request.form.get('require_cpi_increases', ''),
            'initial_withdrawal_amount': request.form.get('initial_withdrawal_amount', ''),
            
            # Section 4: Bank Authority
            'debit_commencement_date': request.form.get('debit_commencement_date', ''),
            'preferred_payment_date': request.form.get('preferred_payment_date', ''),
            'annual_escalation': request.form.get('annual_escalation', ''),
            'collection_frequency': request.form.get('collection_frequency', ''),
            'debit_account_name': request.form.get('debit_account_name', ''),
            'debit_account_no': request.form.get('debit_account_no', ''),
            'debit_bank': request.form.get('debit_bank', ''),
            'debit_branch': request.form.get('debit_branch', ''),
            'debit_branch_code': request.form.get('debit_branch_code', ''),
            'debit_account_type': request.form.get('debit_account_type', ''),
            'debit_account_is_investor': request.form.get('debit_account_is_investor', ''),
            
            # Section 5: Investor's Banking Details
            'investor_account_name': request.form.get('investor_account_name', ''),
            'investor_account_no': request.form.get('investor_account_no', ''),
            'investor_bank': request.form.get('investor_bank', ''),
            'investor_branch': request.form.get('investor_branch', ''),
            'investor_branch_code': request.form.get('investor_branch_code', ''),
            'investor_account_type': request.form.get('investor_account_type', ''),
            
            # Section 6: Fees
            'initial_fee_lump_sum': request.form.get('initial_fee_lump_sum', ''),
            'initial_fee_debit_order': request.form.get('initial_fee_debit_order', ''),
            'annual_advisor_fee': request.form.get('annual_advisor_fee', ''),
            
            # Section 7: Financial Advisor Details
            'fsp_discretion': request.form.get('fsp_discretion', ''),
            'advisor_name': request.form.get('advisor_name', ''),
            'advisor_code': request.form.get('advisor_code', ''),
            'advisor_mobile': request.form.get('advisor_mobile', ''),
            'advisor_work': request.form.get('advisor_work', ''),
            'advisor_email': request.form.get('advisor_email', ''),
        }
        
        excel_filename = generate_excel_quotation(form_data)
        pdf_filename = generate_pdf_quotation(form_data)
        
        # Build source of funds string for backward compatibility
        sources = []
        if form_data['source_savings']: sources.append('Savings')
        if form_data['source_bonus']: sources.append('Bonus')
        if form_data['source_inheritance']: sources.append('Inheritance')
        if form_data['source_salary']: sources.append('Salary')
        if form_data['source_other']: sources.append('Other')
        source_of_funds_str = ', '.join(sources)
        
        quotation = Quotation(
            # Section 1
            title=form_data['title'],
            first_name=form_data['first_name'],
            surname=form_data['surname'],
            date_of_birth=parse_date(form_data['date_of_birth']),
            id_passport=form_data['id_passport'],
            physical_address=form_data['physical_address'],
            postal_address=form_data['postal_address'],
            postal_code=form_data['postal_code'],
            tel_home=form_data['tel_home'],
            tel_mobile=form_data['tel_mobile'],
            tel_work=form_data['tel_work'],
            email=form_data['email'],
            entity_registered_sa=form_data['entity_registered_sa'],
            sa_income_tax_no=form_data['sa_income_tax_no'],
            dividend_tax_exempt=form_data['dividend_tax_exempt'],
            tax_obligations_outside_sa=form_data['tax_obligations_outside_sa'],
            
            # Section 2
            capacity_curator=checkbox_to_bool(form_data['capacity_curator']),
            capacity_guardian=checkbox_to_bool(form_data['capacity_guardian']),
            capacity_executor=checkbox_to_bool(form_data['capacity_executor']),
            capacity_poa=checkbox_to_bool(form_data['capacity_poa']),
            capacity_discretionary_advisor=checkbox_to_bool(form_data['capacity_discretionary_advisor']),
            rep_title=form_data['rep_title'],
            rep_first_name=form_data['rep_first_name'],
            rep_surname=form_data['rep_surname'],
            rep_id_passport=form_data['rep_id_passport'],
            rep_physical_address=form_data['rep_physical_address'],
            rep_tel_home=form_data['rep_tel_home'],
            rep_tel_mobile=form_data['rep_tel_mobile'],
            rep_tel_work=form_data['rep_tel_work'],
            rep_email=form_data['rep_email'],
            
            # Section 3
            source_savings=checkbox_to_bool(form_data['source_savings']),
            source_bonus=checkbox_to_bool(form_data['source_bonus']),
            source_inheritance=checkbox_to_bool(form_data['source_inheritance']),
            source_salary=checkbox_to_bool(form_data['source_salary']),
            source_other=checkbox_to_bool(form_data['source_other']),
            source_other_details=form_data['source_other_details'],
            investment_amount=parse_decimal(form_data['investment_amount']),
            debit_order_amount=parse_decimal(form_data['debit_order_amount']),
            
            # Portfolio choices
            portfolio_1_name=form_data['portfolio_1_name'],
            portfolio_1_once_off=form_data['portfolio_1_once_off'],
            portfolio_1_recurring=form_data['portfolio_1_recurring'],
            portfolio_2_name=form_data['portfolio_2_name'],
            portfolio_2_once_off=form_data['portfolio_2_once_off'],
            portfolio_2_recurring=form_data['portfolio_2_recurring'],
            portfolio_3_name=form_data['portfolio_3_name'],
            portfolio_3_once_off=form_data['portfolio_3_once_off'],
            portfolio_3_recurring=form_data['portfolio_3_recurring'],
            portfolio_4_name=form_data['portfolio_4_name'],
            portfolio_4_once_off=form_data['portfolio_4_once_off'],
            portfolio_4_recurring=form_data['portfolio_4_recurring'],
            
            # Phase-ins
            require_phase_in=form_data['require_phase_in'],
            phase_in_source_portfolio=form_data['phase_in_source_portfolio'],
            phase_in_portfolio_class=form_data['phase_in_portfolio_class'],
            phase_in_amount=parse_decimal(form_data['phase_in_amount']),
            phase_in_period=form_data['phase_in_period'],
            
            # Shareholder Income Plan
            sip_shares_purchased=form_data['sip_shares_purchased'],
            sip_amount_paid=parse_decimal(form_data['sip_amount_paid']),
            sip_term=form_data['sip_term'],
            require_regular_withdrawals=form_data['require_regular_withdrawals'],
            require_cpi_increases=form_data['require_cpi_increases'],
            initial_withdrawal_amount=parse_decimal(form_data['initial_withdrawal_amount']),
            
            # Section 4
            debit_commencement_date=parse_date(form_data['debit_commencement_date']),
            preferred_payment_date=form_data['preferred_payment_date'],
            annual_escalation=form_data['annual_escalation'],
            collection_frequency=form_data['collection_frequency'],
            debit_account_name=form_data['debit_account_name'],
            debit_account_no=form_data['debit_account_no'],
            debit_bank=form_data['debit_bank'],
            debit_branch=form_data['debit_branch'],
            debit_branch_code=form_data['debit_branch_code'],
            debit_account_type=form_data['debit_account_type'],
            debit_account_is_investor=form_data['debit_account_is_investor'],
            
            # Section 5
            investor_account_name=form_data['investor_account_name'],
            investor_account_no=form_data['investor_account_no'],
            investor_bank=form_data['investor_bank'],
            investor_branch=form_data['investor_branch'],
            investor_branch_code=form_data['investor_branch_code'],
            investor_account_type=form_data['investor_account_type'],
            
            # Section 6
            initial_fee_lump_sum=form_data['initial_fee_lump_sum'],
            initial_fee_debit_order=form_data['initial_fee_debit_order'],
            annual_advisor_fee=form_data['annual_advisor_fee'],
            
            # Section 7
            fsp_discretion=form_data['fsp_discretion'],
            advisor_name=form_data['advisor_name'],
            advisor_code=form_data['advisor_code'],
            advisor_mobile=form_data['advisor_mobile'],
            advisor_work=form_data['advisor_work'],
            advisor_email=form_data['advisor_email'],
            
            # Legacy fields for backward compatibility
            contact_number=form_data['tel_mobile'],
            source_of_funds=source_of_funds_str,
            portfolio_choice=form_data['portfolio_1_name'],
            
            # Metadata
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
