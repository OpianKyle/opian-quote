from datetime import datetime
from app import db


class Quotation(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    
    # Section 1: Investor Details
    title = db.Column(db.String(20))
    first_name = db.Column(db.String(100), nullable=False)
    surname = db.Column(db.String(100), nullable=False)
    date_of_birth = db.Column(db.Date)
    id_passport = db.Column(db.String(50), nullable=False)
    physical_address = db.Column(db.Text)
    postal_address = db.Column(db.Text)
    postal_code = db.Column(db.String(20))
    tel_home = db.Column(db.String(50))
    tel_mobile = db.Column(db.String(50))
    tel_work = db.Column(db.String(50))
    email = db.Column(db.String(200), nullable=False)
    entity_registered_sa = db.Column(db.String(10))
    sa_income_tax_no = db.Column(db.String(50))
    dividend_tax_exempt = db.Column(db.String(10))
    tax_obligations_outside_sa = db.Column(db.String(10))
    
    # Section 2: Person Acting on Behalf
    capacity_curator = db.Column(db.Boolean, default=False)
    capacity_guardian = db.Column(db.Boolean, default=False)
    capacity_executor = db.Column(db.Boolean, default=False)
    capacity_poa = db.Column(db.Boolean, default=False)
    capacity_discretionary_advisor = db.Column(db.Boolean, default=False)
    rep_title = db.Column(db.String(20))
    rep_first_name = db.Column(db.String(100))
    rep_surname = db.Column(db.String(100))
    rep_id_passport = db.Column(db.String(50))
    rep_physical_address = db.Column(db.Text)
    rep_tel_home = db.Column(db.String(50))
    rep_tel_mobile = db.Column(db.String(50))
    rep_tel_work = db.Column(db.String(50))
    rep_email = db.Column(db.String(200))
    
    # Section 3: Investment Details
    source_savings = db.Column(db.Boolean, default=False)
    source_bonus = db.Column(db.Boolean, default=False)
    source_inheritance = db.Column(db.Boolean, default=False)
    source_salary = db.Column(db.Boolean, default=False)
    source_other = db.Column(db.Boolean, default=False)
    source_other_details = db.Column(db.Text)
    investment_amount = db.Column(db.Numeric(15, 2))
    debit_order_amount = db.Column(db.Numeric(15, 2))
    
    # Portfolio choices
    portfolio_1_name = db.Column(db.String(200))
    portfolio_1_once_off = db.Column(db.String(20))
    portfolio_1_recurring = db.Column(db.String(20))
    portfolio_2_name = db.Column(db.String(200))
    portfolio_2_once_off = db.Column(db.String(20))
    portfolio_2_recurring = db.Column(db.String(20))
    portfolio_3_name = db.Column(db.String(200))
    portfolio_3_once_off = db.Column(db.String(20))
    portfolio_3_recurring = db.Column(db.String(20))
    portfolio_4_name = db.Column(db.String(200))
    portfolio_4_once_off = db.Column(db.String(20))
    portfolio_4_recurring = db.Column(db.String(20))
    
    # Phase-ins
    require_phase_in = db.Column(db.String(10))
    phase_in_source_portfolio = db.Column(db.String(200))
    phase_in_portfolio_class = db.Column(db.String(100))
    phase_in_amount = db.Column(db.Numeric(15, 2))
    phase_in_period = db.Column(db.String(20))
    
    # Shareholder Income Plan
    sip_shares_purchased = db.Column(db.String(100))
    sip_amount_paid = db.Column(db.Numeric(15, 2))
    sip_term = db.Column(db.String(50))
    require_regular_withdrawals = db.Column(db.String(10))
    require_cpi_increases = db.Column(db.String(10))
    initial_withdrawal_amount = db.Column(db.Numeric(15, 2))
    
    # Section 4: Bank Authority (Debit Order)
    debit_commencement_date = db.Column(db.Date)
    preferred_payment_date = db.Column(db.String(20))
    annual_escalation = db.Column(db.String(10))
    collection_frequency = db.Column(db.String(20))
    debit_account_name = db.Column(db.String(200))
    debit_account_no = db.Column(db.String(50))
    debit_bank = db.Column(db.String(100))
    debit_branch = db.Column(db.String(100))
    debit_branch_code = db.Column(db.String(20))
    debit_account_type = db.Column(db.String(20))
    debit_account_is_investor = db.Column(db.String(10))
    
    # Section 5: Investor's Banking Details
    investor_account_name = db.Column(db.String(200))
    investor_account_no = db.Column(db.String(50))
    investor_bank = db.Column(db.String(100))
    investor_branch = db.Column(db.String(100))
    investor_branch_code = db.Column(db.String(20))
    investor_account_type = db.Column(db.String(20))
    
    # Section 6: Fees
    initial_fee_lump_sum = db.Column(db.String(20))
    initial_fee_debit_order = db.Column(db.String(20))
    annual_advisor_fee = db.Column(db.String(20))
    
    # Section 7: Financial Advisor Details
    fsp_discretion = db.Column(db.String(20))
    advisor_name = db.Column(db.String(200))
    advisor_code = db.Column(db.String(50))
    advisor_mobile = db.Column(db.String(50))
    advisor_work = db.Column(db.String(50))
    advisor_email = db.Column(db.String(200))
    
    # Legacy fields for backward compatibility
    contact_number = db.Column(db.String(50))
    product_type = db.Column(db.String(100))
    portfolio_choice = db.Column(db.String(200))
    source_of_funds = db.Column(db.String(100))
    debit_order_start_date = db.Column(db.Date)
    
    # Metadata
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    excel_filename = db.Column(db.String(255))
    pdf_filename = db.Column(db.String(255))
