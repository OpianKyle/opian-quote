from datetime import datetime
from app import db


class Quotation(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    
    title = db.Column(db.String(20))
    first_name = db.Column(db.String(100), nullable=False)
    surname = db.Column(db.String(100), nullable=False)
    id_passport = db.Column(db.String(50), nullable=False)
    date_of_birth = db.Column(db.Date)
    email = db.Column(db.String(200), nullable=False)
    contact_number = db.Column(db.String(50))
    
    investment_amount = db.Column(db.Numeric(15, 2))
    product_type = db.Column(db.String(100))
    portfolio_choice = db.Column(db.String(200))
    source_of_funds = db.Column(db.String(100))
    debit_order_amount = db.Column(db.Numeric(15, 2))
    debit_order_start_date = db.Column(db.Date)
    
    advisor_name = db.Column(db.String(200))
    advisor_code = db.Column(db.String(50))
    advisor_email = db.Column(db.String(200))
    advisor_mobile = db.Column(db.String(50))
    
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    excel_filename = db.Column(db.String(255))
    pdf_filename = db.Column(db.String(255))
