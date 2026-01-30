# Standard Library Imports
import json
import os
import random
from datetime import datetime
from decimal import Decimal, InvalidOperation, getcontext, ROUND_HALF_UP
from collections import defaultdict
from werkzeug.utils import secure_filename
import re
from sqlalchemy import cast, Integer, func
import uuid

# Third-Party Imports
import pandas as pd
from docx import Document
from dotenv import load_dotenv
from flask import Flask, render_template, request, redirect, url_for, jsonify, flash, session, Response, render_template_string, abort, send_from_directory, g, make_response
from werkzeug.security import generate_password_hash, check_password_hash
from flask_sqlalchemy import SQLAlchemy
from flask_cors import CORS
from sqlalchemy.exc import SQLAlchemyError
from sqlalchemy.orm.attributes import flag_modified
from sendgrid import SendGridAPIClient
from sendgrid.helpers.mail import Mail, Attachment, FileContent, FileName, FileType, Disposition
from docx import Document  # Make sure python-docx is installed
from unidecode import unidecode  # pip install unidecode
import base64
from num2words import num2words  # pip install num2words
import openai
from twilio.twiml.messaging_response import MessagingResponse
import random
import string
import calendar
import traceback
import weasyprint
from dateutil.relativedelta import relativedelta

from celery import Celery, shared_task
from celery.schedules import crontab
from datetime import datetime, timedelta
from bs4 import BeautifulSoup
import requests
import math

from twilio.rest import Client

# Create a Celery instance named "celery_app"
celery_app = Celery('loan_app', broker='redis://localhost:6379/0', backend='redis://localhost:6379/0')

celery_app.conf.beat_schedule = {
    'check-late-payments-every-minute': {
        'task': 'app.check_late_payments',  # adjust module path as needed
        'schedule': 60.0,  # run every 60 seconds
    },
}

app = Flask(__name__)
load_dotenv()

app.secret_key = os.getenv('SECRET_KEY')
openai.api_key = os.getenv("OPENAI_API_KEY")
TWILIO_ACCOUNT_SID = os.getenv("TWILIO_ACCOUNT_SID")
TWILIO_AUTH_TOKEN = os.getenv("TWILIO_AUTH_TOKEN")
TWILIO_WHATSAPP_FROM = os.getenv(  # e.g. "whatsapp:+14155238886"
    "TWILIO_WHATSAPP_FROM",
    "whatsapp:+15166146044"
)
twilio_client = Client(TWILIO_ACCOUNT_SID, TWILIO_AUTH_TOKEN)

app.config['MAX_CONTENT_LENGTH'] = 25 * 1024 * 1024  # 25 MB limit

# Database Configuration
app.config['SQLALCHEMY_DATABASE_URI'] = 'mysql+pymysql://loan_app_db_user:KKKKK6ehej!!!!@localhost/loan_app_db'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
db = SQLAlchemy(app)

CORS(app)

class User(db.Model):
    __tablename__ = 'users'

    id = db.Column(db.Integer, primary_key=True)

    # Existing fields (example)
    name = db.Column(db.String(255), nullable=False)
    company_id = db.Column(db.Integer, nullable=True)       # New company_id column
    last_name = db.Column(db.String(255), nullable=False)
    firm_name = db.Column(db.String(255), nullable=True)  # Added firm_name here
    password = db.Column(db.String(255), nullable=True)
    client_type = db.Column(db.String(20), nullable=False, default="individual")  # Options: 'individual', 'business'
    address = db.Column(db.String(255))
    city = db.Column(db.String(255))
    province_state = db.Column(db.String(255))
    zip_postal = db.Column(db.String(20))
    mobile = db.Column(db.String(20))
    phone = db.Column(db.String(20))
    phone_2 = db.Column(db.String(20))
    email = db.Column(db.String(255), unique=True)
    id_number = db.Column(db.String(50))
    address = db.Column(db.String(255))
    amount = db.Column(db.Numeric(10, 2))
    months = db.Column(db.Integer)
    interest_rate = db.Column(db.Numeric(5, 2))
    statement_of_accounts = db.Column(db.JSON)
    contract_date = db.Column(db.DateTime)
    payment_day = db.Column(db.Integer)
    late_fee = db.Column(db.Numeric(10, 2))
    late_fee_grace_days = db.Column(db.Integer)
    balance = db.Column(db.Numeric(10, 2), default=0.00)
    monthly_payment_amount = db.Column(db.Numeric(10, 2))
    type = db.Column(db.String(50))
    status = db.Column(db.JSON)
    copy_of_id = db.Column(db.JSON)
    other_documents = db.Column(db.JSON)
    created_at = db.Column(db.DateTime, default=db.func.current_timestamp())
    updated_at = db.Column(db.DateTime, default=db.func.current_timestamp(), onupdate=db.func.current_timestamp())
    unit_numbers = db.Column(db.JSON, nullable=True)
    separation_date = db.Column(db.DateTime, nullable=True)
    separation_amount = db.Column(db.Numeric(10, 2), nullable=True)
    separation_grace_days = db.Column(db.Integer, nullable=True)
    initial_amount = db.Column(db.Numeric(10, 2), nullable=True)
    initial_date = db.Column(db.DateTime, nullable=True)

    # Flags (note: rename existing columns if needed)
    kyc_received = db.Column(db.Boolean, default=False)
    kyc_pre = db.Column(db.Boolean, default=False)  # <-- add this line
    offer_approved = db.Column(db.Boolean, default=False)
    offer_sent = db.Column(db.Boolean, default=False)
    notifications = db.Column(db.JSON, nullable=True)
    access_permissions = db.Column(db.JSON, nullable=True)
    menu_permissions = db.Column(db.JSON, default={})

    # KYC Fields (all prefixed kyc_)
    kyc_lugar_constitucion_pais_ciudadania = db.Column(db.String(255), nullable=True)
    kyc_cantidad_empleados = db.Column(db.Integer, nullable=True)
    kyc_tiempo_operacion = db.Column(db.String(255), nullable=True)
    kyc_rnc_cedula = db.Column(db.String(50), nullable=True)
    kyc_registro_mercantil = db.Column(db.String(255), nullable=True)
    kyc_fecha_constitucion_nacimiento = db.Column(db.Date, nullable=True)
    kyc_razon_social_nombre_completo = db.Column(db.String(255), nullable=True)
    kyc_nombre_comercial = db.Column(db.String(255), nullable=True)
    kyc_calle = db.Column(db.String(255), nullable=True)
    kyc_numero = db.Column(db.String(50), nullable=True)
    kyc_edificio = db.Column(db.String(255), nullable=True)
    kyc_sector = db.Column(db.String(255), nullable=True)
    kyc_ciudad = db.Column(db.String(255), nullable=True)
    kyc_provincia = db.Column(db.String(255), nullable=True)
    kyc_pais = db.Column(db.String(255), nullable=True)
    kyc_descripcion_negocio = db.Column(db.Text, nullable=True)
    kyc_actividad_economica_trabajo = db.Column(db.String(255), nullable=True)
    kyc_sector_economico_posicion = db.Column(db.String(255), nullable=True)
    kyc_ventas_ingresos_salario = db.Column(db.Numeric(10,2), nullable=True)
    kyc_capital_pagado_otros_ingresos = db.Column(db.Numeric(10,2), nullable=True)
    kyc_total_activo = db.Column(db.Numeric(10,2), nullable=True)
    kyc_total_pasivo = db.Column(db.Numeric(10,2), nullable=True)
    kyc_productos_servicios_venden = db.Column(db.Text, nullable=True)
    kyc_porcentaje_efectivo = db.Column(db.String(50), nullable=True)
    kyc_telefono1 = db.Column(db.String(20), nullable=True)
    kyc_extension = db.Column(db.String(20), nullable=True)
    kyc_correo_electronico = db.Column(db.String(255), nullable=True)
    kyc_pagina_web = db.Column(db.String(255), nullable=True)
    kyc_proveedores_referencias = db.Column(db.JSON, nullable=True)
    kyc_principales_clientes = db.Column(db.JSON, nullable=True)
    kyc_referencias_comerciales = db.Column(db.JSON, nullable=True)
    kyc_beneficiario_final = db.Column(db.JSON, nullable=True)
    kyc_declaraciones = db.Column(db.JSON, nullable=True)
    kyc_accionistas_propietarios = db.Column(db.JSON, nullable=True)
    kyc_directores = db.Column(db.JSON, nullable=True)
    kyc_intermediario_operaciones = db.Column(db.JSON, nullable=True)
    kyc_referencias_bancarias = db.Column(db.JSON, nullable=True)
    
    kyc_approved = db.Column(db.Boolean, default=False)
    kyc_url = db.Column(db.String(255), nullable=True)

    pin = db.Column(db.String(10), nullable=True)
    broker_id = db.Column(db.Integer, db.ForeignKey('users.id'), nullable=True)
    broker_type = db.Column(db.String(255), nullable=True)
    document_pending = db.Column(db.JSON, nullable=True)
    broker_commissions = db.Column(db.JSON, nullable=True)
    contract_url = db.Column(db.String(255), nullable=True)
    contract_draft = db.Column(db.String(255), nullable=True)  # New column added for contract draft URL
    
    mora_amount = db.Column(db.Numeric(10, 2), nullable=True)
    mora_dias = db.Column(db.Integer, nullable=True)

    inquiry_asset_ids = db.Column(db.Text, default="")  # e.g. "12,45,91"

    conyugue_id = db.Column(
        db.Integer,
        db.ForeignKey('users.id', name='fk_users_conyugue', ondelete='SET NULL'),
        nullable=True
    )
    partner_ids = db.Column(db.JSON, nullable=True, default=list)  
    lugar_kyc_pre = db.Column(db.Text, nullable=True)   # where the KYC pre form was filled
    kyc_gender    = db.Column(db.Text, nullable=True)   # gender from KYC pre
    marital_status = db.Column(db.Text, nullable=True)  # marital status from KYC pre


    def __repr__(self):
        return f"<User {self.name} {self.last_name}>"

    def to_dict(self):
        return {
            "id": self.id,
            "name": self.name,
            "last_name": self.last_name,
            "firm_name": self.firm_name,  # Added here
            "password": self.password,  # <-- Include the password here
            "client_type": self.client_type,  # Include client type
            "address": self.address,
            "city": self.city,
            "province_state": self.province_state,
            "zip_postal": self.zip_postal,
            "mobile": self.mobile,
            "phone": self.phone,
            "phone_2": self.phone_2,
            "email": self.email,
            "id_number": self.id_number,
            "amount": float(self.amount) if self.amount else None,
            "months": self.months,
            "interest_rate": float(self.interest_rate) if self.interest_rate else None,
            "statement_of_accounts": self.statement_of_accounts,
            "contract_date": self.contract_date.isoformat() if self.contract_date else None,
            "payment_day": self.payment_day,
            "late_fee": float(self.late_fee) if self.late_fee else None,
            "late_fee_grace_days": self.late_fee_grace_days,
            "balance": float(self.balance) if self.balance else None,
            "monthly_payment_amount": float(self.monthly_payment_amount) if self.monthly_payment_amount else None,
            "type": self.type,
            "status": self.status,
            "copy_of_id": self.copy_of_id,
            "other_documents": self.other_documents,
            "unit_numbers": self.unit_numbers,
            "separation_date": self.separation_date.isoformat() if self.separation_date else None,
            "separation_amount": float(self.separation_amount) if self.separation_amount else None,
            "separation_grace_days": self.separation_grace_days,
            "initial_amount": float(self.initial_amount) if self.initial_amount else None,
            "initial_date": self.initial_date.isoformat() if self.initial_date else None,
            "kyc_received": self.kyc_received,
            "kyc_pre": self.kyc_pre,  # <-- add this line
            "offer_approved": self.offer_approved,
            "offer_sent": self.offer_sent,
            "created_at": self.created_at.isoformat() if self.created_at else None,
            "updated_at": self.updated_at.isoformat() if self.updated_at else None,

            "kyc_lugar_constitucion_pais_ciudadania": self.kyc_lugar_constitucion_pais_ciudadania,
            "kyc_cantidad_empleados": self.kyc_cantidad_empleados,
            "kyc_tiempo_operacion": self.kyc_tiempo_operacion,
            "kyc_rnc_cedula": self.kyc_rnc_cedula,
            "kyc_registro_mercantil": self.kyc_registro_mercantil,
            "kyc_fecha_constitucion_nacimiento": (
                self.kyc_fecha_constitucion_nacimiento.isoformat()
                if self.kyc_fecha_constitucion_nacimiento
                else None
            ),
            "kyc_razon_social_nombre_completo": self.kyc_razon_social_nombre_completo,
            "kyc_nombre_comercial": self.kyc_nombre_comercial,
            "kyc_calle": self.kyc_calle,
            "kyc_numero": self.kyc_numero,
            "kyc_edificio": self.kyc_edificio,
            "kyc_sector": self.kyc_sector,
            "kyc_ciudad": self.kyc_ciudad,
            "kyc_provincia": self.kyc_provincia,
            "kyc_pais": self.kyc_pais,
            "kyc_descripcion_negocio": self.kyc_descripcion_negocio,
            "kyc_actividad_economica_trabajo": self.kyc_actividad_economica_trabajo,
            "kyc_sector_economico_posicion": self.kyc_sector_economico_posicion,
            "kyc_ventas_ingresos_salario": float(self.kyc_ventas_ingresos_salario) if self.kyc_ventas_ingresos_salario else None,
            "kyc_capital_pagado_otros_ingresos": float(self.kyc_capital_pagado_otros_ingresos) if self.kyc_capital_pagado_otros_ingresos else None,
            "kyc_total_activo": float(self.kyc_total_activo) if self.kyc_total_activo else None,
            "kyc_total_pasivo": float(self.kyc_total_pasivo) if self.kyc_total_pasivo else None,
            "kyc_productos_servicios_venden": self.kyc_productos_servicios_venden,
            "kyc_porcentaje_efectivo": self.kyc_porcentaje_efectivo,
            "kyc_telefono1": self.kyc_telefono1,
            "kyc_extension": self.kyc_extension,
            "kyc_correo_electronico": self.kyc_correo_electronico,
            "kyc_pagina_web": self.kyc_pagina_web,
            "kyc_proveedores_referencias": self.kyc_proveedores_referencias,
            "kyc_principales_clientes": self.kyc_principales_clientes,
            "kyc_referencias_comerciales": self.kyc_referencias_comerciales,
            "kyc_beneficiario_final": self.kyc_beneficiario_final,
            "kyc_declaraciones": self.kyc_declaraciones,
            "kyc_accionistas_propietarios": self.kyc_accionistas_propietarios,
            "kyc_directores": self.kyc_directores,
            "kyc_intermediario_operaciones": self.kyc_intermediario_operaciones,
            "kyc_referencias_bancarias": self.kyc_referencias_bancarias,
            
            "kyc_approved": self.kyc_approved,
            
            "pin": self.pin,
            "broker_id": self.broker_id,
            "broker_type": self.broker_type,
            "document_pending": self.document_pending,  # Added here
            "broker_commissions": self.broker_commissions,  # new line
            "company_id": self.company_id,  # Added here
            
            "kyc_url": self.kyc_url,  # <-- Add this line
            "contract_url": self.contract_url,
            "contract_draft": self.contract_draft,
            
            "mora_amount": float(self.mora_amount) if self.mora_amount else None,
            "mora_dias": self.mora_dias,
            "access_permissions": self.access_permissions,
            "notifications": self.notifications,
            "menu_permissions": self.menu_permissions,
            
            "inquiry_asset_ids": self.inquiry_asset_ids or "",
            "conyugue_id": self.conyugue_id,  # <-- add this
            "partner_ids": self.partner_ids or [],
            "lugar_kyc_pre": self.lugar_kyc_pre,
            "kyc_gender": self.kyc_gender,
            "marital_status": self.marital_status,

        }

class BrokerCompany(db.Model):
    __tablename__ = 'broker_companies'

    id = db.Column(db.Integer, primary_key=True)
    company_name = db.Column(db.String(255), nullable=False)
    company_tax_id = db.Column(db.String(255), nullable=True)
    company_reg_number = db.Column(db.String(255), nullable=True)
    company_phone = db.Column(db.String(20), nullable=True)
    company_address = db.Column(db.String(255), nullable=True)
    company_city = db.Column(db.String(255), nullable=True)
    company_state = db.Column(db.String(255), nullable=True)
    company_zip = db.Column(db.String(20), nullable=True)
    company_country = db.Column(db.String(255), nullable=True)
    company_email = db.Column(db.String(255), nullable=True)
    company_contact_name = db.Column(db.String(255), nullable=True)
    company_contact_phone = db.Column(db.String(20), nullable=True)
    company_contact_mobile = db.Column(db.String(20), nullable=True)
    company_contact_email = db.Column(db.String(255), nullable=True)
    commission_rate = db.Column(db.Numeric(5, 2), nullable=True) 
    assets_to_increase = db.Column(db.Integer, nullable=True)
    commission_rate_after_increase = db.Column(db.Numeric(5, 2), nullable=True)  
    contract_url = db.Column(db.String(255), nullable=True)
    registro_url = db.Column(db.String(255), nullable=True)
    acta_url = db.Column(db.String(255), nullable=True)
    cedula_url = db.Column(db.String(255), nullable=True)
    is_active = db.Column(db.Boolean, default=False, nullable=False)
    forma        = db.Column(db.String(20))          
    created_at = db.Column(db.DateTime, default=db.func.current_timestamp())

    def __repr__(self):
        return f"<BrokerCompany {self.company_name}>"

    def to_dict(self):
        return {
            "id": self.id,
            "company_name": self.company_name,
            "company_tax_id": self.company_tax_id,
            "company_reg_number": self.company_reg_number,
            "company_phone": self.company_phone,
            "company_address": self.company_address,
            "company_city": self.company_city,
            "company_state": self.company_state,
            "company_zip": self.company_zip,
            "company_country": self.company_country,
            "company_email": self.company_email,
            "company_contact_name": self.company_contact_name,
            "company_contact_phone": self.company_contact_phone,
            "company_contact_mobile": self.company_contact_mobile,
            "company_contact_email": self.company_contact_email,
            "commission_rate": float(self.commission_rate) if self.commission_rate is not None else None,
            "assets_to_increase": self.assets_to_increase,
            "commission_rate_after_increase": float(self.commission_rate_after_increase) if self.commission_rate_after_increase is not None else None,
            "contract_url": self.contract_url,
            "registro_url": self.registro_url,
            "acta_url": self.acta_url,
            "cedula_url": self.cedula_url,
            "is_active": self.is_active,
            "forma": self.forma,        
            "created_at": self.created_at.isoformat() if self.created_at else None,
        }

class Asset(db.Model):
    __tablename__ = "assets"

    id               = db.Column(db.Integer, primary_key=True)
    category         = db.Column(db.String(255), nullable=False)   # project
    sub_category     = db.Column(db.String(255), nullable=False)   # block
    sub_sub_category = db.Column(db.String(255), nullable=False)   # street
    address          = db.Column(db.String(255), nullable=False)   # lot
    area             = db.Column(db.Float,          nullable=False)
    price_per_meter  = db.Column(db.Numeric(10, 2), nullable=False)
    plus_valia       = db.Column(db.Numeric(10, 2), nullable=False)
    plus_valia_sales = db.Column(db.Integer,        nullable=False)

    interest_rate       = db.Column(db.Numeric(5, 2))
    interest_free_offer = db.Column(db.Boolean, default=False)
    offer_months        = db.Column(db.Integer)

    separation_amount       = db.Column(db.Numeric(10,2), nullable=True)
    separation_grace_days   = db.Column(db.Integer,     nullable=True)
    separation_date         = db.Column(db.DateTime,    nullable=True)

    initial_amount          = db.Column(db.Numeric(12,2), nullable=True)
    loan_amount             = db.Column(db.Numeric(12,2), nullable=True)
    months                  = db.Column(db.Integer,      nullable=True)
    monthly_payment_amount  = db.Column(db.Numeric(12,2), nullable=True)
    offer_sent              = db.Column(db.Boolean,      default=False)
    offer_approved      = db.Column(db.Boolean,  default=False)
    
    contract_status = db.Column(db.String(40))          
    status = db.Column(db.JSON)                        

    payment_day       = db.Column(db.Integer)             
    balance           = db.Column(db.Numeric(12, 2))     

    statement_of_accounts = db.Column(db.JSON, nullable=True)

    late_fee            = db.Column(db.Numeric(10, 2))  # per-day fee
    late_fee_grace_days = db.Column(db.Integer)         # free days before fee

    owner_id   = db.Column(db.Integer, db.ForeignKey("users.id"))
    contract_draft_url       = db.Column(db.String(255), nullable=True)
    contract_url             = db.Column(db.String(255), nullable=True)
    created_at = db.Column(db.DateTime, default=db.func.current_timestamp())
    updated_at = db.Column(
        db.DateTime,
        default=db.func.current_timestamp(),
        onupdate=db.func.current_timestamp(),
    )

    has_contract_objection     = db.Column(db.Boolean, default=False)
    contract_objection_details = db.Column(db.JSON)

    owner = db.relationship("User", backref="assets")
    inquiry_ids = db.Column(db.Text, default="")  # e.g. "12,45,91"
    inquiry_details = db.Column(db.JSON, default=dict)  # { "<user_id>": [ {offer1}, {offer2}, ... ] }

    def __repr__(self):
        return (
            f"<Asset {self.category} - {self.sub_category} - "
            f"{self.sub_sub_category} - {self.address}>"
        )

    def to_dict(self):
        return {
            "id": self.id,
            "category": self.category,
            "sub_category": self.sub_category,
            "sub_sub_category": self.sub_sub_category,
            "address": self.address,
            "area": self.area,
            "price_per_meter": float(self.price_per_meter)
            if self.price_per_meter
            else None,
            "plus_valia": float(self.plus_valia) if self.plus_valia else None,
            "plus_valia_sales": self.plus_valia_sales,
            "interest_rate": float(self.interest_rate)
            if self.interest_rate
            else None,
            "interest_free_offer": self.interest_free_offer,
            "offer_months": self.offer_months,
            
            "separation_amount":      float(self.separation_amount or 0),
            "separation_grace_days":  self.separation_grace_days or 0,
            "separation_date":        (self.separation_date.isoformat()
                                       if self.separation_date else None),
            "initial_amount":         float(self.initial_amount or 0),
            "loan_amount":            float(self.loan_amount or 0),
            "months":                 self.months or 0,
            "monthly_payment_amount": float(self.monthly_payment_amount or 0),
            "offer_sent":             self.offer_sent,
            "offer_approved":             self.offer_approved,
            "contract_draft_url": self.contract_draft_url,
            "contract_url": self.contract_url,
            
            "contract_status":   self.contract_status,
            "status":            self.status,

            "payment_day"    : self.payment_day,
            "balance"        : float(self.balance or 0),

            "statement_of_accounts": self.statement_of_accounts,

            "late_fee": float(self.late_fee) if self.late_fee else None,
            "late_fee_grace_days": self.late_fee_grace_days,
            "owner_id": self.owner_id,
            "created_at": self.created_at.isoformat() if self.created_at else None,
            "updated_at": self.updated_at.isoformat() if self.updated_at else None,
            "has_contract_objection": self.has_contract_objection,
            "contract_objection_details": self.contract_objection_details,
            
            "inquiry_ids": self.inquiry_ids or "",
            "inquiry_details": self.inquiry_details or {},

        }

class UserPayment(db.Model):
    __tablename__ = "user_payments"

    id                = db.Column(db.Integer, primary_key=True)
    user_id           = db.Column(db.Integer, db.ForeignKey("users.id"), nullable=False)
    payment_date_time = db.Column(db.DateTime, nullable=False)
    currency          = db.Column(db.String(10), nullable=False)
    amount            = db.Column(db.Numeric(12, 2), nullable=False)

    payment_method    = db.Column(db.String(50), nullable=False, default="")

    status            = db.Column(db.String(20), nullable=False, default="pending")
    receipt_url       = db.Column(db.String(1024), nullable=True)
    use_of_funds      = db.Column(db.JSON, nullable=True)

    memo = db.Column(db.Text, nullable=True)         

    asset_id           = db.Column(db.Integer, db.ForeignKey("assets.id"), nullable=False)  # new FK

    created_at = db.Column(db.DateTime, default=db.func.current_timestamp())
    updated_at = db.Column(
        db.DateTime,
        default=db.func.current_timestamp(),
        onupdate=db.func.current_timestamp(),
    )

    user = db.relationship("User", backref="user_payments")
    asset     = db.relationship("Asset", backref="user_payments")                 

    def __repr__(self):
        return f"<UserPayment id={self.id} user_id={self.user_id}>"

    def to_dict(self):
        return {
            "id": self.id,
            "user_id": self.user_id,
            "payment_date_time": (
                self.payment_date_time.isoformat()
                if self.payment_date_time else None
            ),
            "currency": self.currency,
            "amount": float(self.amount) if self.amount else None,
            "payment_method": self.payment_method,
            "status": self.status,
            "receipt_url": self.receipt_url,
            "use_of_funds": self.use_of_funds,
            "memo": self.memo,                        
            "asset_id": self.asset_id,
            "created_at": self.created_at.isoformat() if self.created_at else None,
            "updated_at": self.updated_at.isoformat() if self.updated_at else None,
        }


class BotMessage(db.Model):
    __tablename__ = 'bot_messages'

    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey('users.id'), nullable=False)
    incoming_msg = db.Column(db.Text, nullable=False)
    response = db.Column(db.Text, nullable=True)
    timestamp = db.Column(db.DateTime, default=db.func.current_timestamp())

    # Optional: Define a relationship to the User model.
    user = db.relationship('User', backref='bot_messages')

    def __repr__(self):
        return f"<BotMessage id={self.id} user_id={self.user_id}>"

    def to_dict(self):
        return {
            "id": self.id,
            "user_id": self.user_id,
            "incoming_msg": self.incoming_msg,
            "response": self.response,
            "timestamp": self.timestamp.isoformat() if self.timestamp else None,
        }

@app.route('/admin_legal_users', methods=['GET', 'POST'])
def admin_legal_users():
    try:
        # For POST request: handle form submission
        if request.method == 'POST':
            user_id = request.form['user_id']
            print(f"[DEBUG] User ID received: {user_id}")  # Log user ID

            user = User.query.get(user_id)  # Query user by ID
            print(f"[DEBUG] Fetched User: {user}")  # Log user object

            if user:
                print(f"[DEBUG] User {user.name} found in database.")
                
                # Clear existing permissions and notifications (delete the old ones)
                print("[DEBUG] Deleting existing permissions and notifications...")
                user.access_permissions = {}  # Clear the access_permissions field
                user.notifications = {}  # Clear the notifications field
                user.menu_permissions = {}  # Clear the menu_permissions field

                # Updated permissions list including new permissions
                permissions = [
                    'Create Brokers', 'Create Agents', 'Create Users', 'Edit Users', 'Delete Users',
                    'Upload Payments', 'Approve Payments', 'Delete/Reject Receipts', 
                    'Apply Payments', 'Exempt Late Fees', 'Approve KYC', 
                    'Modify Contract Draft', 'Confirm Contract Signature', 
                    'Apply Broker Commissions', 'Add Inventory'
                ]

                # Process and update permissions for each user
                for permission in permissions:
                    permission_value = request.form.get(f'permissions_{permission}')
                    print(f"[DEBUG] Permission: {permission}, Value: {permission_value}")  # Log each permission
                    user.access_permissions[permission] = permission_value or 'NO'

                # New menu permissions to update
                menu_permissions = [
                    'View Dashboard', 'View Customers', 'View System Users',
                    'View Legal', 'View Payments', 'View Commissions',
                    'View Inventory', 'View Calculator'
                ]

                menu_permissions_dict = {}

                # Process and update menu_permissions
                for menu_permission in menu_permissions:
                    menu_permission_value = request.form.get(f'menu_permissions_{menu_permission}', 'NO')
                    print(f"[DEBUG] Menu Permission: {menu_permission}, Value: {menu_permission_value}")  # Log menu permission value
                    menu_permissions_dict[menu_permission] = menu_permission_value

                # Update user's menu_permissions
                user.menu_permissions = menu_permissions_dict

                # Notifications to update
                notifications = [
                    'Inventory Added', 'Inventory Removed',
                    'New System User', 'New Broker Company', 'New Broker Contract Upload',
                    'New Broker Contract Approved',
                    'New Unit Separada', 'New Payment Plan Set',
                    'New KYC Form Uploaded', 'New Unit Contract Sent', 'User Contract Approved',
                    'User Contract Signed', 'New User Loan Active', 'New Receipt Uploaded',
                    'New Receipt Applied', 'User Has Late Payments', 'Fees Exempted',
                    'Capital Payment Applied', 'Contract Objections Submitted', 
                    'Contract Objection Answered', 'Contract Objection Draft Approved',
                ]

                notifications_dict = {}

                # Process and update notifications
                for notification in notifications:
                    email_value = request.form.get(f'notifications_email_{notification}', 'NO')
                    whatsapp_value = request.form.get(f'notifications_whatsapp_{notification}', 'NO')
                    print(f"[DEBUG] Notification: {notification}, Email: {email_value}, WhatsApp: {whatsapp_value}")  # Log notification values
                    notifications_dict[notification] = {
                        'email': email_value,
                        'whatsapp': whatsapp_value
                    }

                # Update user's notifications
                user.notifications = notifications_dict

                # Log the changes before committing
                print("[DEBUG] Updating user's permissions, menu permissions, and notifications:")
                print(f"[DEBUG] Updated permissions: {user.access_permissions}")
                print(f"[DEBUG] Updated menu permissions: {user.menu_permissions}")
                print(f"[DEBUG] Updated notifications: {user.notifications}")

                # Commit the changes to the database
                db.session.commit()

                print("[DEBUG] Changes committed to the database.")

                return redirect(url_for('admin_legal_users'))  # Redirect back after update

            else:
                print("[ERROR] User not found.")
                return "User not found", 404

        # For GET request: render the form with users data
        users = User.query.filter(User.type.in_(['Admin', 'Legal'])).all()  # Fetch users
        print(f"[DEBUG] Fetched {len(users)} users.")  # Log number of users fetched
        permissions = [
            'Create Brokers', 'Create Agents', 'Create Users', 'Edit Users', 'Delete Users',
            'Upload Payments', 'Approve Payments', 'Delete/Reject Receipts', 
            'Apply Payments', 'Exempt Late Fees', 'Approve KYC', 
            'Modify Contract Draft', 'Confirm Contract Signature', 
            'Apply Broker Commissions', 'Add Inventory'
        ]
        menu_permissions = [
            'View Dashboard', 'View Customers', 'View System Users',
            'View Legal', 'View Payments', 'View Commissions',
            'View Inventory', 'View Calculator'
        ]
        notifications = [
            'Inventory Added', 'Inventory Removed',
            'New System User', 'New Broker Company', 'New Broker Contract Upload',
            'New Broker Contract Approved',
            'New Unit Separada', 'New Payment Plan Set',
            'New KYC Form Uploaded', 'New Unit Contract Sent', 'User Contract Approved',
            'User Contract Signed', 'New User Loan Active', 'New Receipt Uploaded',
            'New Receipt Applied', 'User Has Late Payments', 'Fees Exempted',
            'Capital Payment Applied', 'Contract Objections Submitted', 
            'Contract Objection Answered', 'Contract Objection Draft Approved'
        ]

        # Prepare users data for the template
        for user in users:
            # Ensure access_permissions, menu_permissions, and notifications are initialized if not present
            if user.access_permissions is None:
                user.access_permissions = {perm: 'NO' for perm in permissions}
                print(f"[DEBUG] Initialized access_permissions for {user.name}.")

            if user.menu_permissions is None:
                user.menu_permissions = {menu_perm: 'NO' for menu_perm in menu_permissions}
                print(f"[DEBUG] Initialized menu_permissions for {user.name}.")

            if user.notifications is None:
                user.notifications = {notif: {'email': 'NO', 'whatsapp': 'NO'} for notif in notifications}
                print(f"[DEBUG] Initialized notifications for {user.name}.")

        # Render template with user data, permissions, and notifications
        return render_template(
            'admin_legal_users.html', 
            users=users, 
            permissions=permissions, 
            menu_permissions=menu_permissions,
            notifications=notifications,
            active_page='system_users'
        )

    except Exception as e:
        app.logger.error(f"Error in admin_legal_users: {e}")
        print(f"[ERROR] Exception occurred: {e}")  # Log the exception
        return "Error occurred while fetching Admin and Legal users.", 500

from sqlalchemy import func
from sendgrid import SendGridAPIClient
from sendgrid.helpers.mail import Mail
import json, os

LATE_PMT_SID = "HX2b1984264aad9362ae6963fffc45d030"

def notify_admins_users_late_payments(rows: list[dict]) -> None:

    if not rows:
        return

    # opt-in flags
    email_yes = func.json_unquote(
        func.json_extract(User.notifications,
                          '$."User Has Late Payments"."email"')
    )
    wa_yes = func.json_unquote(
        func.json_extract(User.notifications,
                          '$."User Has Late Payments"."whatsapp"')
    )

    admins = (
        User.query
        .filter(User.type.ilike("Admin"))
        .filter((email_yes == "YES") | (wa_yes == "YES"))
        .all()
    )
    if not admins:
        return

    # build {{1}}
    summary = "   ".join(
        f"{r['name']} | ID {r['id']} | {r['amt']}" for r in rows
    )

    sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))

    body_html = (
        "<p>Hola Administrador, los clientes siguientes tienen pagos atrasados:</p>"
        f"<p>{summary}</p>"
    )

    for adm in admins:
        flags = (adm.notifications or {}).get("User Has Late Payments", {})
        do_email = flags.get("email") == "YES" and adm.email
        do_wa    = flags.get("whatsapp") == "YES" and adm.mobile and adm.mobile.startswith("+")

        if do_email:
            try:
                sg.send(Mail(
                    from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                    to_emails=[adm.email],
                    subject="Clientes con pagos atrasados",
                    html_content=body_html,
                ))
            except Exception as exc:
                app.logger.error("UHLPmail %s", exc)

        # ---- WhatsApp (template) ----
        if do_wa:
            try:
                twilio_client.messages.create(
                    content_sid=LATE_PMT_SID,
                    content_variables=json.dumps({"1": summary}),
                    from_=TWILIO_WHATSAPP_FROM,
                    to="whatsapp:" + adm.mobile.lstrip("whatsapp:")
                )
            except Exception as exc:
                app.logger.error("UHLPwa %s", exc)

@shared_task(bind=True)
def check_late_payments(self):
    """
    Daily: accrues mora.
    At the configured UTC time (testing): always sends
      - 15-day notice (only if there are late PMTs)
      - 5-day reminder (always, with mora note if any)
      - Invoice-day notice (always) WITH a PDF invoice attached

    All email bodies are ASCII-safe (HTML entities).
    PDF uses unaccented text only.
    """

    from sqlalchemy.orm.attributes import flag_modified
    from sendgrid import SendGridAPIClient
    from sendgrid.helpers.mail import Mail, Attachment, FileContent, FileName, FileType, Disposition
    from calendar import monthrange
    from reportlab.lib.pagesizes import LETTER
    from reportlab.pdfgen import canvas
    from reportlab.lib.units import inch
    import base64
    import os
    from datetime import datetime, timedelta, date
    from decimal import Decimal, ROUND_HALF_UP

    # ---------- CONFIG (testing gate) ----------
    SEND_AT_UTC_HOUR = 17  # testing hour
    SEND_AT_UTC_MIN  = 33   # testing minute

    SKIP_NUMBERS = {"INI-001", "SEP-001"}  # never accrue mora for these

    BRAND_FROM = ("sistema@farallonpc.com", "Farallon Punta Cana")
    PORTAL_URL = "https://app.farallonpc.com"

    # ---------- helpers ----------
    def money(n) -> str:
        q = Decimal(str(n or 0)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        return f"{q:,.2f}"

    def d2(n) -> Decimal:
        return Decimal(str(n or 0)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    def clamp_dom(y: int, m: int, d: int) -> date:
        last = monthrange(y, m)[1]
        return date(y, m, min(max(int(d or 20), 1), last))

    def next_billing_day(today: date, payment_day: int) -> date:
        this_month = clamp_dom(today.year, today.month, payment_day)
        if today <= this_month:
            return this_month
        next_month_first = (today.replace(day=1) + timedelta(days=32)).replace(day=1)
        return clamp_dom(next_month_first.year, next_month_first.month, payment_day)

    def should_send_now(now_utc: datetime) -> bool:
        return (now_utc.hour == SEND_AT_UTC_HOUR and now_utc.minute == SEND_AT_UTC_MIN)

    def any_late_and_mora_totals(schedule, grace_days: int, today: date):
        """
        Returns (has_late: bool, total_mora: Decimal, total_past_due_total: Decimal).
        """
        total_mora = Decimal("0.00")
        total_past_due = Decimal("0.00")
        has_late = False
        for q in schedule:
            if q.get("payment_status"):
                continue
            if q.get("payment_number") in SKIP_NUMBERS:
                continue
            ds = q.get("due_payment_date")
            if not ds:
                continue
            try:
                due = datetime.strptime(ds, "%Y-%m-%d").date()
            except Exception:
                continue
            eff_due = due + timedelta(days=int(grace_days or 0))
            if today > eff_due:
                has_late = True
                total_past_due += Decimal(str(
                    q.get("payment_amount") or q.get("due_payment_amount") or 0
                ))
                for d in (q.get("late_fee_days") or []):
                    try:
                        if d.get("exempto", "no") == "no":
                            total_mora += Decimal(str(d.get("fee") or 0))
                    except Exception:
                        pass
        return has_late, total_mora, total_past_due

    # ---------- email HTML (ASCII via entities) ----------
    def email_shell_html(title_h2: str, body_html: str) -> str:
        return f"""<!DOCTYPE html><html lang="es"><head>
<meta charset="UTF-8"><title>{title_h2}</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
</head>
<body style="margin:0;padding:0;background:#f4f6f8;color:#333;font-family:Segoe UI,Tahoma,Arial,sans-serif;">
  <div style="max-width:680px;margin:0 auto;padding:24px;">
    <div style="background:#0e2e45;color:#fff;border-radius:10px 10px 0 0;padding:18px 22px;">
      <table role="presentation" width="100%" style="border-collapse:collapse;">
        <tr>
          <td style="font-size:18px;font-weight:700;letter-spacing:.3px;">Farallon Punta Cana</td>
          <td style="text-align:right;font-size:12px;opacity:.85;">Notificaci&oacute;n del sistema</td>
        </tr>
      </table>
    </div>
    <div style="background:#ffffff;border:1px solid #e5e9ef;border-top:0;border-radius:0 0 10px 10px;padding:24px;">
      <h2 style="margin:0 0 10px 0;color:#133a55;font-size:20px;line-height:1.3;">{title_h2}</h2>
      {body_html}
      <div style="margin-top:22px;">
        <a href="{PORTAL_URL}"
           style="display:inline-block;padding:12px 18px;border-radius:8px;text-decoration:none;
                  background:#133a55;color:#fff;font-weight:600;">Ir a mi portal</a>
      </div>
      <p style="margin-top:24px;font-size:12px;color:#6b7280;">Si el bot&oacute;n no funciona, copie y pegue: {PORTAL_URL}</p>
      <hr style="border:none;border-top:1px solid #e5e9ef;margin:18px 0;">
      <p style="margin:0;font-size:12px;color:#6b7280;">Este mensaje se envi&oacute; autom&aacute;ticamente. No responda a este correo.</p>
    </div>
  </div>
</body></html>"""

    def send_email(owner_email: str, subject: str, html_body: str, attachments=None):
        try:
            sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))
            msg = Mail(
                from_email=BRAND_FROM,
                to_emails=owner_email,
                subject=subject,
                html_content=html_body,
            )
            if attachments:
                for a in attachments:
                    msg.add_attachment(a)
            sg.send(msg)
        except Exception as e:
            print("Email send error:", e)

    def ensure_dir(path: str):
        os.makedirs(path, exist_ok=True)

    # ---------- PDF generation (ASCII-only text) ----------
    from reportlab.lib.units import inch
    from reportlab.lib.utils import ImageReader
    from io import BytesIO
    from decimal import Decimal
    import base64, os, urllib.request
    from datetime import datetime
    
    def _load_logo_image():
        b64 = os.getenv("FARALLON_LOGO_BASE64")
        if b64:
            try: return ImageReader(BytesIO(base64.b64decode(b64)))
            except Exception: pass
        for p in ("static/img/logo.png", "static/logo.png", "logo.png"):
            if os.path.exists(p):
                try:
                    with open(p, "rb") as f: return ImageReader(BytesIO(f.read()))
                except Exception: pass
        try:
            with urllib.request.urlopen("https://app.farallonpc.com/static/img/logo.png", timeout=5) as r:
                return ImageReader(BytesIO(r.read()))
        except Exception:
            return None
    
    def generate_invoice_pdf(asset: "Asset", owner: "User", quota: dict,
                             total_mora: Decimal, out_path: str):
        ensure_dir(os.path.dirname(out_path))
        c = canvas.Canvas(out_path, pagesize=LETTER)
        w, h = LETTER
    
        BLUE  = (0.07, 0.18, 0.27)
        PANEL = (0.93, 0.96, 0.99)
        TEXT  = (0, 0, 0)
        RULEC = (0.85, 0.89, 0.93)
    
        left, right = 50, w - 50
        RULE_INSET = 8
        def set_rgb(rgb): c.setFillColorRGB(*rgb)
        def hline(y, lw=0.5):
            c.setStrokeColorRGB(*RULEC); c.setLineWidth(lw)
            c.line(left + RULE_INSET, y, right - RULE_INSET, y)
            c.setStrokeColorRGB(0,0,0)
        def text(x, y, s, size=10, bold=False):
            c.setFont("Helvetica-Bold" if bold else "Helvetica", size); c.drawString(x, y, s)
        def rtext(x_right, y, s, size=10, bold=False):
            c.setFont("Helvetica-Bold" if bold else "Helvetica", size); c.drawRightString(x_right, y, s)
        def money_fmt(n: Decimal) -> str: return f"{n:,.2f}"
    
        # ===== HEADER (logo left / title right) =====
        set_rgb(BLUE); c.rect(0, h - 86, w, 86, stroke=0, fill=1)
        logo = _load_logo_image()
        if logo:
            c.drawImage(logo, left, h - 82, width=180, height=48,
                        preserveAspectRatio=True, mask='auto', anchor='nw')
        c.setFillColorRGB(1,1,1)
        c.setFont("Helvetica-Bold", 18); rtext(right, h - 54, "FARALLON PUNTA CANA")
        c.setFont("Helvetica", 10);      rtext(right, h - 70, "Cuota del mes")
        set_rgb(TEXT)
    
        # ===== PARTIES =====
        y = h - 112
        panel_h = 84
        set_rgb(PANEL); c.roundRect(left, y - panel_h, (w - 100)/2 - 6, panel_h, 10, 0, 1)
        c.roundRect(left + (w - 100)/2 + 6, y - panel_h, (w - 100)/2 - 6, panel_h, 10, 0, 1)
        set_rgb(TEXT)
    
        sx = left + 10
        text(sx, y - 16, "Vendedor", bold=True)
        text(sx, y - 30, "Farallon Punta Cana")
        text(sx, y - 44, "sistema@farallonpc.com")
        text(sx, y - 58, "Portal: app.farallonpc.com")
        text(sx, y - 72, "Este documento es generado por el sistema.")
    
        bx = left + (w - 100)/2 + 16
        buyer_name = f"{(owner.name or '').strip()} {(getattr(owner, 'last_name', '') or '').strip()}".strip() or "Cliente"
        unit_line  = f"{(asset.sub_category or '').strip()} / {(asset.sub_sub_category or '').strip()} - Lote {(asset.address or '').strip()} (ID {asset.id})"
        text(bx, y - 16, "Nombre Deudor", bold=True)
        text(bx, y - 30, buyer_name)
        text(bx, y - 44, f"Email: {(owner.email or '').strip()}")
        text(bx, y - 58, unit_line[:68])
        if len(unit_line) > 68: text(bx, y - 72, unit_line[68:136])
    
        # ===== META =====
        y = y - panel_h - 26
        hline(y + 22)
        today_str = datetime.utcnow().strftime("%Y-%m-%d")
        pmt_no = quota.get("payment_number") or "PMT-???"
        due_dt  = quota.get("due_payment_date") or ""
        inv_no  = f"{pmt_no}"
    
        lab_w, val_gap, line_h = 110, 10, 15
        x_lab, x_val = left, left + lab_w + val_gap
        text(x_lab, y + 6, "No. de Cuota:",       bold=True); text(x_val, y + 6, inv_no)
        y -= line_h
        text(x_lab, y + 6, "Fecha de Cuota:",     bold=True); text(x_val, y + 6, today_str)
        y -= line_h
        text(x_lab, y + 6, "Fecha de Vencimiento:", bold=True); text(x_val, y + 6, due_dt)
        y -= 10; hline(y); y -= 20
    
        # ===== ITEMS TABLE (NO Cantidad column) =====
        # Columns: Description | Unit Price | Line Total
        col_total = right
        col_unit  = col_total - 120     # a bit wider for currency
        col_desc  = left
    
        text(col_desc, y, "Descripcion", bold=True)
        rtext(col_unit,  y, "Monto", bold=True)
        rtext(col_total, y, "Total", bold=True)
        y -= 12; hline(y); y -= 10
    
        def draw_desc_line(x, y, s, max_width):
            c.setFont("Helvetica", 10)
            est_chars = max(12, int(max_width / 5.2))
            lines = []
            while s:
                lines.append(s[:est_chars]); s = s[est_chars:]
                if len(lines) == 2 and s:
                    lines[-1] = (lines[-1][:-3] + "...") if len(lines[-1]) > 3 else lines[-1]
                    break
            for i, ln in enumerate(lines):
                c.drawString(x, y - i*13, ln)
            return y - (len(lines) - 1)*13
    
        amt = Decimal(str(quota.get("payment_amount") or quota.get("due_payment_amount") or 0))
        desc = f"Cuota mensual {pmt_no} - Unidad {asset.id}"
        y = draw_desc_line(col_desc, y, desc, max_width=col_unit - col_desc - 18)
        rtext(col_unit,  y, f"USD {money_fmt(amt)}")
        rtext(col_total, y, f"USD {money_fmt(amt)}")
        y -= 16
    
        tm = Decimal(str(total_mora or 0))
        if tm > 0:
            y = draw_desc_line(col_desc, y, "Mora acumulada (si aplica)", max_width=col_unit - col_desc - 18)
            rtext(col_unit,  y, f"USD {money_fmt(tm)}")
            rtext(col_total, y, f"USD {money_fmt(tm)}")
            y -= 16
    
        hline(y - 4); y -= 24
    
        # ===== TOTALES =====
        subtotal = amt + (tm if tm > 0 else Decimal("0"))
        total_pagar = subtotal
        panel_w = 220; panel_h2 = 82; px = right - panel_w
        set_rgb(PANEL); c.roundRect(px, y - panel_h2, panel_w, panel_h2, 10, 0, 1)
        set_rgb(TEXT)
        text(px + 10, y - 18, "Subtotal");      rtext(right - 12, y - 18, f"USD {money_fmt(subtotal)}")
        text(px + 10, y - 34, "Mora");          rtext(right - 12, y - 34, f"USD {money_fmt(tm)}")
        text(px + 10, y - 54, "Total a pagar", bold=True, size=11)
        c.setFont("Helvetica-Bold", 12); rtext(right - 12, y - 54, f"USD {money_fmt(total_pagar)}")
        y -= panel_h2 + 12
    
        # ===== INSTRUCCIONES =====
        set_rgb(PANEL); c.roundRect(left, y - 60, right - left, 60, 10, 0, 1)
        set_rgb(TEXT)
        text(left + 12, y - 18, "Instrucciones de pago", bold=True)
        text(left + 12, y - 34, "Pague en su portal: https://app.farallonpc.com")
        text(left + 12, y - 50, "Gracias por su pago.")
    
        c.showPage(); c.save()

    # ---------- main ----------
    with app.app_context():
        now_utc = datetime.utcnow()
        today = now_utc.date()

        assets = Asset.query.filter(
            Asset.statement_of_accounts.isnot(None),
            Asset.statement_of_accounts != "[]"
        ).all()

        late_rows = []

        for asset in assets:
            schedule = asset.statement_of_accounts or []
            if not schedule:
                continue

            # 1) Accrue mora DAILY (no emails here)
            grace = int(asset.late_fee_grace_days or 0)
            daily_fee = Decimal(str(asset.late_fee or 0))
            updated = False

            for quota in schedule:
                if quota.get("payment_status"):
                    continue
                if quota.get("payment_number") in SKIP_NUMBERS:
                    continue

                due_str = quota.get("due_payment_date")
                if not due_str:
                    continue
                try:
                    due_date = datetime.strptime(due_str, "%Y-%m-%d").date()
                except Exception:
                    continue

                eff_due = due_date + timedelta(days=grace)
                if today <= eff_due:
                    continue  # within grace

                fees = quota.setdefault("late_fee_days", [])
                start_day = eff_due
                if fees:
                    try:
                        last = datetime.strptime(fees[-1]["date"], "%Y-%m-%d").date()
                        start_day = last + timedelta(days=1)
                    except Exception:
                        start_day = eff_due

                days_to_add = (today - start_day).days + 1
                if days_to_add <= 0:
                    continue

                for i in range(days_to_add):
                    day = start_day + timedelta(days=i)
                    fees.append({
                        "date": day.strftime("%Y-%m-%d"),
                        "fee": str(daily_fee),
                        "exempto": "no"
                    })

                updated = True
                late_rows.append((asset.id, quota.get("payment_number"), days_to_add))

            if updated:
                flag_modified(asset, "statement_of_accounts")
                db.session.add(asset)

            # 2) Time-gated notifications (ALWAYS send at the gate; ignore markers)
            if not should_send_now(now_utc):
                continue

            owner = asset.owner
            if not owner:
                continue

            # Next billing date from asset.payment_day
            try:
                pday = int(asset.payment_day or 20)
            except Exception:
                pday = 20
            next_bill = next_billing_day(today, pday)
            next_bill_str = next_bill.strftime("%Y-%m-%d")

            # Find this month's invoice quota
            target_quota = None
            for q in schedule:
                if q.get("due_payment_date") == next_bill_str:
                    target_quota = q
                    break
            if not target_quota:
                continue

            has_late, total_mora, total_past_due = any_late_and_mora_totals(schedule, grace, today)

            # 15 days before billing day (ONLY IF late exists)
            d15 = (next_bill - timedelta(days=15))
            if today == d15 and has_late:
                body_html = f"""
<p style="margin:0 0 10px 0;">Estimado/a {owner.name} {owner.last_name},</p>
<p style="margin:0 0 10px 0;">En {(next_bill - today).days} d&iacute;as vence su pr&oacute;xima cuota para la unidad
   <strong>{asset.sub_category} / {asset.sub_sub_category} {asset.address} (ID {asset.id})</strong>.</p>
<div style="background:#f7fbff;border:1px solid #dfeaf5;border-radius:8px;padding:12px 14px;margin:12px 0;">
  <div style="font-weight:600;margin-bottom:6px;">Resumen</div>
  <ul style="margin:0 0 0 18px;padding:0;">
    <li>Fecha de vencimiento: <strong>{next_bill_str}</strong></li>
    <li>Saldo(s) vencido(s) detectado(s). Mora acumulada a la fecha: <strong>USD {money(total_mora)}</strong></li>
  </ul>
</div>
<p style="margin:10px 0 0 0;">Le invitamos a regularizar sus pagos desde el portal.</p>
<p style="margin:18px 0 0 0;">Gracias,<br>Equipo Farallon Punta Cana</p>
"""
                html = email_shell_html("Aviso de mora (15 d&iacute;as antes)", body_html)
                send_email(owner.email, "Aviso de mora - 15 d\u00edas antes", html)

            # 5 days before billing day (ALWAYS)
            d5 = (next_bill - timedelta(days=5))
            if today == d5:
                mora_line = (f"<li>Mora acumulada a la fecha: <strong>USD {money(total_mora)}</strong></li>"
                             if has_late else "")
                body_html = f"""
<p style="margin:0 0 10px 0;">Estimado/a {owner.name} {owner.last_name},</p>
<p style="margin:0 0 10px 0;">Su pr&oacute;ximo pago vence en 5 d&iacute;as (<strong>{next_bill_str}</strong>) para la unidad
   <strong>{asset.sub_category} / {asset.sub_sub_category} {asset.address} (ID {asset.id})</strong>.</p>
<div style="background:#f7fbff;border:1px solid #dfeaf5;border-radius:8px;padding:12px 14px;margin:12px 0;">
  <div style="font-weight:600;margin-bottom:6px;">Resumen</div>
  <ul style="margin:0 0 0 18px;padding:0;">
    <li>Fecha de vencimiento: <strong>{next_bill_str}</strong></li>
    {mora_line}
  </ul>
</div>
<p style="margin:10px 0 0 0;">Puede gestionar sus pagos desde su portal.</p>
<p style="margin:18px 0 0 0;">Gracias,<br>Equipo Farallon Punta Cana</p>
"""
                html = email_shell_html("Recordatorio de pago (5 d&iacute;as antes)", body_html)
                send_email(owner.email, "Recordatorio de pago - 5 d\u00edas antes", html)

            # Invoice day (ALWAYS) + PDF attachment
            if today == next_bill:
                quota_amt = d2(target_quota.get("payment_amount") or target_quota.get("due_payment_amount") or 0)

                # Generate PDF
                invoices_dir = os.path.join("uploads", "invoices")
                pdf_name = f"invoice_asset{asset.id}_{target_quota.get('payment_number','PMT')}_{today.isoformat()}.pdf"
                pdf_path = os.path.join(invoices_dir, pdf_name)
                generate_invoice_pdf(asset, owner, target_quota, total_mora, pdf_path)

                # Attach PDF
                att = None
                try:
                    with open(pdf_path, "rb") as f:
                        b64 = base64.b64encode(f.read()).decode()
                    att = Attachment(
                        FileContent(b64),
                        FileName(pdf_name),
                        FileType("application/pdf"),
                        Disposition("attachment"),
                    )
                except Exception as e:
                    print("Error preparing PDF attachment:", e)

                body_html = f"""
<p style="margin:0 0 10px 0;">Estimado/a {owner.name} {owner.last_name},</p>
<p style="margin:0 0 10px 0;">Hoy corresponde su pago mensual para la unidad
   <strong>{asset.sub_category} / {asset.sub_sub_category} {asset.address} (ID {asset.id})</strong>.</p>
<div style="background:#f7fbff;border:1px solid #dfeaf5;border-radius:8px;padding:12px 14px;margin:12px 0;">
  <div style="font-weight:600;margin-bottom:6px;">Factura del mes</div>
  <ul style="margin:0 0 0 18px;padding:0;">
    <li>Monto de la cuota: <strong>USD {money(quota_amt)}</strong></li>
    <li>Mora acumulada (si aplica): <strong>USD {money(total_mora)}</strong></li>
  </ul>
</div>
<p style="margin:10px 0 0 0;">Se adjunta su factura en formato PDF.</p>
<p style="margin:18px 0 0 0;">Gracias,<br>Equipo Farallon Punta Cana</p>
"""
                html = email_shell_html("Factura del mes", body_html)
                send_email(owner.email, "Factura del mes", html, attachments=[att] if att else None)

        # Commit mora accruals & ping admins
        try:
            db.session.commit()
            notify_admins_users_late_payments(late_rows)
        except Exception as exc:
            db.session.rollback()
            print("Error committing late-fee updates:", exc)

from flask import Flask, render_template, request
import pandas as pd

def _broker_company_counts_for_asset(asset):
    """
    Returns { company_name: count_of_inquiries_from_that_company } for this asset.
    Logic:
      asset.inquiry_ids -> inquirer users -> each inquirer's broker_id (a User) ->
      that broker's company_id -> BrokerCompany.company_name -> count.
    """
    raw = (asset.inquiry_ids or "").replace(" ", "").strip(",")
    if not raw:
        return {}

    # inquirer IDs
    try:
        inquirer_ids = [int(x) for x in raw.split(",") if x.isdigit()]
    except Exception:
        inquirer_ids = []
    if not inquirer_ids:
        return {}

    # fetch inquirer users (who filled the form)
    inquirers = User.query.filter(User.id.in_(inquirer_ids)).all()
    broker_ids = {u.broker_id for u in inquirers if getattr(u, "broker_id", None)}
    if not broker_ids:
        return {}

    # fetch broker users (agents) to get their company_id
    brokers = User.query.filter(User.id.in_(broker_ids)).all()
    broker_to_company = {
        b.id: b.company_id for b in brokers if getattr(b, "company_id", None)
    }
    company_ids = {cid for cid in broker_to_company.values() if cid}
    if not company_ids:
        return {}

    # fetch company names
    companies = BrokerCompany.query.filter(BrokerCompany.id.in_(company_ids)).all()
    company_name_by_id = {c.id: (c.company_name or "").strip() for c in companies}

    # count per company_name **per inquirer** (not per broker)
    counts = {}
    for u in inquirers:
        b_id = getattr(u, "broker_id", None)
        if not b_id:
            continue
        c_id = broker_to_company.get(b_id)
        if not c_id:
            continue
        name = company_name_by_id.get(c_id, "").strip()
        if not name:
            continue
        counts[name] = counts.get(name, 0) + 1

    return counts


@app.route('/calc', methods=['GET', 'POST'])
def calc():
    # Only show unlocked assets
    assets = Asset.query.filter_by(owner_id=None).all()

    # Precompute inquiry counts per broker company for each asset
    broker_company_counts_by_asset = {a.id: _broker_company_counts_for_asset(a) for a in assets}

    # NEW: broker's existing customers for the modal dropdown
    current_broker_id = session.get("user_id")
    broker_users = User.query.filter_by(broker_id=current_broker_id).order_by(User.name, User.last_name).all()

    if request.method == 'POST':
        try:
            asset_id = int(request.form['asset_id'])
            initial_payment = float(request.form['initial_payment'])
            months = int(request.form['months'])
            plan_type = request.form.get('plan_type', 'interest').strip()  # 'interest' or 'interest_free'

            asset = Asset.query.get(asset_id)
            if asset is None or asset.owner_id is not None:
                return render_template(
                    'form.html',
                    error="Asset not found or no longer available.",
                    assets=assets,
                    broker_company_counts_by_asset=broker_company_counts_by_asset,
                    broker_users=broker_users,
                    active_page='calculator'
                )

            property_value = float(asset.area) * float(asset.price_per_meter)

            if initial_payment < 0:
                return render_template(
                    'form.html',
                    error="Initial payment cannot be negative.",
                    assets=assets,
                    broker_company_counts_by_asset=broker_company_counts_by_asset,
                    broker_users=broker_users,
                    active_page='calculator'
                )
            if initial_payment >= property_value:
                return render_template(
                    'form.html',
                    error="Initial payment must be less than property value.",
                    assets=assets,
                    broker_company_counts_by_asset=broker_company_counts_by_asset,
                    broker_users=broker_users,
                    active_page='calculator'
                )

            loan_amount = property_value - initial_payment
            if months <= 0:
                return render_template(
                    'form.html',
                    error="Months must be a positive integer.",
                    assets=assets,
                    broker_company_counts_by_asset=broker_company_counts_by_asset,
                    broker_users=broker_users,
                    active_page='calculator'
                )

            amortization_table = []

            if plan_type == 'interest_free':
                if not asset.interest_free_offer:
                    return render_template(
                        'form.html',
                        error="This asset does not allow an interest-free plan.",
                        assets=assets,
                        broker_company_counts_by_asset=broker_company_counts_by_asset,
                        broker_users=broker_users,
                        active_page='calculator'
                    )
                allowed = int(asset.offer_months or 0)
                if allowed <= 0:
                    return render_template(
                        'form.html',
                        error="This asset has no configured months for interest-free plans.",
                        assets=assets,
                        broker_company_counts_by_asset=broker_company_counts_by_asset,
                        broker_users=broker_users,
                        active_page='calculator'
                    )
                if months > allowed:
                    return render_template(
                        'form.html',
                        error=f"Interest-free months cannot exceed {allowed}.",
                        assets=assets,
                        broker_company_counts_by_asset=broker_company_counts_by_asset,
                        broker_users=broker_users,
                        active_page='calculator'
                    )

                equal_payment = loan_amount / months
                balance = loan_amount
                for quota in range(1, months + 1):
                    interest = 0.0
                    if quota < months:
                        principal = equal_payment
                        new_balance = balance - principal
                    else:
                        principal = balance
                        new_balance = 0.0

                    amortization_table.append([
                        quota,
                        round(balance, 2),
                        round(interest, 2),
                        round(principal, 2),
                        round(principal, 2),
                    ])
                    balance = new_balance

                monthly_payment = loan_amount / months

            else:
                interest_rate = float(asset.interest_rate or 0) / 100.0
                monthly_rate = interest_rate / 12.0
                if monthly_rate <= 0:
                    return render_template(
                        'form.html',
                        error="Asset interest rate must be greater than 0 for interest plans.",
                        assets=assets,
                        broker_company_counts_by_asset=broker_company_counts_by_asset,
                        broker_users=broker_users,
                        active_page='calculator'
                    )

                monthly_payment = (
                    (loan_amount * monthly_rate * (1 + monthly_rate) ** months) /
                    ((1 + monthly_rate) ** months - 1)
                )

                balance = loan_amount
                for quota in range(1, months + 1):
                    interest = balance * monthly_rate
                    principal = monthly_payment - interest
                    new_balance = balance - principal
                    amortization_table.append([
                        quota,
                        round(balance, 2),
                        round(interest, 2),
                        round(principal, 2),
                        round(monthly_payment, 2)
                    ])
                    balance = new_balance if new_balance > 0 else 0.0

            # Build table HTML
            import pandas as pd
            df = pd.DataFrame(
                amortization_table,
                columns=["Quota", "Balance", "Interest", "Principal", "Monthly Payment"]
            )
            for col in ["Balance", "Interest", "Principal", "Monthly Payment"]:
                df[col] = df[col].apply(lambda x: "US${:,.2f}".format(x))
            table_html = df.to_html(index=False, classes='table table-bordered', justify='center')

            recap = {
                "asset_id": asset.id,
                "property_value": round(property_value, 2),
                "initial_payment": round(initial_payment, 2),
                "loan_amount": round(loan_amount, 2),
                "months": months,
                "monthly_payment": round(monthly_payment, 2),
                "sub_category": asset.sub_category,
                "sub_sub_category": asset.sub_sub_category,
                "address": asset.address,
                "area": asset.area,
                "price_per_meter": float(asset.price_per_meter),
                "plan_type": plan_type,
                "interest_free_offer": bool(asset.interest_free_offer),
                "offer_months": int(asset.offer_months or 0),
                "asset_interest_rate": float(asset.interest_rate or 0.0),
            }

            return render_template(
                'form.html',
                table=table_html,
                recap=recap,
                assets=assets,
                broker_company_counts_by_asset=broker_company_counts_by_asset,
                broker_users=broker_users,
                active_page='calculator'
            )

        except ValueError:
            return render_template(
                'form.html',
                error="Invalid input. Please enter valid numbers.",
                assets=assets,
                broker_company_counts_by_asset=broker_company_counts_by_asset,
                broker_users=broker_users,
                active_page='calculator'
            )

    # GET
    return render_template(
        'form.html',
        assets=assets,
        broker_company_counts_by_asset=broker_company_counts_by_asset,
        broker_users=broker_users,
        active_page='calculator'
    )

from sqlalchemy import func
from sqlalchemy.exc import IntegrityError

@app.route('/send_inquiry', methods=['POST'])
def send_inquiry():
    try:
        # ----------------------------------------------------
        # Inputs (normalize email if provided)
        # ----------------------------------------------------
        existing_user_id = (request.form.get('existing_user_id') or '').strip()

        # Only used when creating a NEW contact
        name = (request.form.get('name') or '').strip()
        last_name = (request.form.get('last_name') or '').strip()
        email_input = (request.form.get('email') or '').strip()
        mobile = (request.form.get('mobile') or '').strip()
        email_norm = email_input.lower() if email_input else ''

        asset_id = int(request.form.get('asset_id'))
        initial_payment = float(request.form.get('initial_payment'))
        months = int(request.form.get('months'))
        plan_type = (request.form.get('plan_type') or 'interest').strip()

        broker_user_id = session.get("user_id")  # broker/agent sending

        # ----------------------------------------------------
        # Load asset + basic validation
        # ----------------------------------------------------
        asset = Asset.query.get(asset_id)
        if not asset:
            flash("Asset no encontrado.", "danger")
            return redirect(url_for('calc'))

        property_value = float(asset.area) * float(asset.price_per_meter)
        if initial_payment < 0 or initial_payment >= property_value:
            flash("Initial payment debe ser >= 0 y menor que el valor de la propiedad.", "danger")
            return redirect(url_for('calc'))

        if months <= 0:
            flash("Months debe ser un entero positivo.", "danger")
            return redirect(url_for('calc'))

        loan_amount = property_value - initial_payment

        # ----------------------------------------------------
        # Resolve user: existing selection OR new contact
        # ----------------------------------------------------
        if existing_user_id:
            # Use an existing user (must belong to this broker)
            user = User.query.get(int(existing_user_id))
            if not user:
                flash("Usuario seleccionado no existe.", "danger")
                return redirect(url_for('calc'))
            if user.broker_id != broker_user_id:
                flash("Este cliente pertenece a otro corredor. Operacion bloqueada.", "danger")
                return redirect(url_for('calc'))

            email_norm = (user.email or '').lower()
            if not email_norm:
                flash("El usuario seleccionado no tiene email configurado.", "danger")
                return redirect(url_for('calc'))
        else:
            # NEW CONTACT FLOW (same as before)
            if not email_input:
                flash("Email es requerido para nuevo contacto.", "danger")
                return redirect(url_for('calc'))

            user = User.query.filter(func.lower(User.email) == email_norm).first()
            if user is None:
                user = User(
                    name=name,
                    last_name=last_name,
                    email=email_norm,
                    mobile=mobile,
                    type="Inquiry",
                    broker_id=broker_user_id
                )
                db.session.add(user)
                try:
                    db.session.commit()  # need id
                except IntegrityError:
                    db.session.rollback()
                    user = User.query.filter(func.lower(User.email) == email_norm).first()
                    if not user:
                        flash("No se pudo crear ni encontrar el usuario por email.", "danger")
                        return redirect(url_for('calc'))
            else:
                # Soft-fix to lowercase
                if user.email != email_norm:
                    user.email = email_norm
                    db.session.add(user)
                    db.session.commit()

            # Enforce one-broker-per-customer
            if user.broker_id is None:
                user.broker_id = broker_user_id
                db.session.add(user)
                db.session.commit()
            elif user.broker_id != broker_user_id:
                flash("Este cliente ya pertenece a otro corredor. Operacion bloqueada.", "danger")
                return redirect(url_for('calc'))

        # ----------------------------------------------------
        # Monthly payment calculation (same rules as calc)
        # ----------------------------------------------------
        if plan_type == 'interest_free':
            allowed = int(asset.offer_months or 0)
            if not asset.interest_free_offer or allowed <= 0 or months > allowed:
                flash("Seleccion de plan sin interes invalida para este asset.", "danger")
                return redirect(url_for('calc'))
            monthly_payment = loan_amount / months
        else:
            interest_rate = float(asset.interest_rate or 0.0) / 100.0
            monthly_rate = interest_rate / 12.0
            if monthly_rate <= 0:
                flash("El asset debe tener interest_rate > 0 para planes con interes.", "danger")
                return redirect(url_for('calc'))
            monthly_payment = (
                (loan_amount * monthly_rate * (1 + monthly_rate) ** months) /
                ((1 + monthly_rate) ** months - 1)
            )

        # ----------------------------------------------------
        # Wire relationships (dedup) + details
        # ----------------------------------------------------
        # users.inquiry_asset_ids (CSV string)
        current_list = (user.inquiry_asset_ids or "").strip()
        ids = [s for s in current_list.split(",") if s.strip()] if current_list else []
        if str(asset.id) not in ids:
            ids.append(str(asset.id))
        user.inquiry_asset_ids = ",".join(ids)

        # assets.inquiry_ids (CSV string)
        current_inq = (asset.inquiry_ids or "").strip()
        uid_list = [s for s in current_inq.split(",") if s.strip()] if current_inq else []
        if str(user.id) not in uid_list:
            uid_list.append(str(user.id))
        asset.inquiry_ids = ",".join(uid_list)

        # assets.inquiry_details (append a new snapshot marked "sent")
        details = asset.inquiry_details or {}
        key = str(user.id)
        if key not in details or not isinstance(details[key], list):
            details[key] = []
        details[key].append({
            "user_id": user.id,
            "interest": (plan_type != 'interest_free'),
            "months": int(months),
            "initial_payment": round(float(initial_payment), 2),
            "plan_status": "sent",
        })
        asset.inquiry_details = details
        flag_modified(asset, "inquiry_details")

        db.session.add_all([user, asset])
        db.session.commit()

        # ----------------------------------------------------
        # Notify (uses approve link with user_id & asset_id in your updated helper)
        # ----------------------------------------------------
        send_inquiry_payment_plan_email(
            user, asset, initial_payment, loan_amount, monthly_payment, months
        )

        flash("El correo con el plan de pago informativo ha sido enviado con exito.", "success")
        return redirect(url_for('calc'))

    except Exception as e:
        db.session.rollback()
        flash(f"Ocurrio un error: {e}", "danger")
        return redirect(url_for('calc'))

from datetime import datetime
from sqlalchemy import func

from sqlalchemy import func

from sqlalchemy import func

from sqlalchemy import func

@app.route('/approve_plan_pre', methods=['GET', 'POST'])
def approve_plan_pre():
    try:
        # Identify user and asset from GET/POST
        if request.method == 'GET':
            user_id  = request.args.get('user_id', type=int)
            asset_id = request.args.get('asset_id', type=int)
        else:
            user_id  = request.form.get('user_id', type=int)
            asset_id = request.form.get('asset_id', type=int)

        if not user_id or not asset_id:
            return "Faltan parametros: user_id y asset_id son requeridos.", 400

        # Load specific asset
        asset = Asset.query.get(asset_id)
        if not asset:
            return f"No se encontro propiedad asset_id={asset_id}.", 404

        # Verify the asset actually has an inquiry for this user
        if not asset.inquiry_ids:
            return f"La propiedad {asset_id} no tiene inquiries.", 404
        inquiry_id_list = [s for s in (asset.inquiry_ids or "").split(",") if s.strip()]
        if str(user_id) not in inquiry_id_list:
            return f"Esta propiedad no tiene inquiry para el user_id={user_id}.", 404

        # Latest snapshot for THIS asset+user
        details = asset.inquiry_details or {}
        key = str(user_id)
        if key not in details or not isinstance(details[key], list) or len(details[key]) == 0:
            return f"No hay una oferta registrada para user_id={user_id} en asset_id={asset_id}.", 404
        latest = details[key][-1]

        # Numbers for preview
        is_interest_plan = bool(latest.get("interest", False))
        months = int(latest.get("months", 0) or 0)
        initial_payment = float(latest.get("initial_payment", 0) or 0.0)

        inquiry_user = User.query.get(user_id)
        if not inquiry_user:
            return f"No existe el usuario de inquiry user_id={user_id}.", 404

        property_value = float(asset.area) * float(asset.price_per_meter)
        loan_amount = property_value - initial_payment
        if months <= 0:
            return "La configuracion del plan (meses) no es valida.", 400

        if is_interest_plan:
            rate_annual  = float(asset.interest_rate or 0.0) / 100.0
            monthly_rate = rate_annual / 12.0
            if monthly_rate <= 0:
                return "La tasa de interes del activo es 0; no se puede calcular un plan con interes.", 400
            monthly_payment = (loan_amount * monthly_rate * (1 + monthly_rate) ** months) / ((1 + monthly_rate) ** months - 1)
            display_rate    = f"{(rate_annual*100):.2f}%"
            interest_option = "Interes"
        else:
            monthly_payment = loan_amount / months
            display_rate    = "0%"
            interest_option = "Sin Interes"

        if request.method == 'POST':
            # ---- DO NOT CHANGE WHAT WE LOG (only update these keys) ----
            latest["plan_status"] = "approved"

            if bool(inquiry_user.kyc_pre):
                # If user already completed KYC pre, reflect it explicitly
                latest["pre_kyc"] = "complete"
            else:
                # If we will send the email now, mark as 'sent'
                latest["pre_kyc"] = "sent"

            # Persist JSON
            details[key][-1] = latest
            asset.inquiry_details = details
            flag_modified(asset, "inquiry_details")
            db.session.add(asset)
            db.session.commit()

            # Email + success page behavior
            if bool(inquiry_user.kyc_pre):
                # KYC pre already filled -> no email, success without link
                return render_template(
                    "approve_plan_pre_thanks.html",
                    user=inquiry_user,
                    asset=asset,
                    kyc_link=None,
                    # if your template shows the pills:
                    property_value=property_value,
                    initial_payment=initial_payment,
                    remaining_amount=loan_amount,
                    monthly_payment=monthly_payment,
                    number_of_months=months,
                    display_rate=display_rate
                )
            else:
                # Not filled -> send email and show link (includes both IDs)
                send_kyc_pre_email(inquiry_user, asset)
                return render_template(
                    "approve_plan_pre_thanks.html",
                    user=inquiry_user,
                    asset=asset,
                    kyc_link=url_for("kyc_pre", asset_id=asset.id, user_id=inquiry_user.id, _external=True),
                    property_value=property_value,
                    initial_payment=initial_payment,
                    remaining_amount=loan_amount,
                    monthly_payment=monthly_payment,
                    number_of_months=months,
                    display_rate=display_rate
                )

        # GET: preview
        return render_template(
            "approve_plan_pre.html",
            user=inquiry_user,
            asset=asset,
            property_value=property_value,
            initial_payment=initial_payment,
            remaining_amount=loan_amount,
            monthly_payment=monthly_payment,
            number_of_months=months,
            display_rate=display_rate,
            interest_option=interest_option,
        )

    except Exception as e:
        db.session.rollback()
        return f"Error en approve_plan_pre: {e}", 500


def send_kyc_pre_email(user, asset):
    """ASCII-only Spanish email with a CTA to /kyc_pre?asset_id=..&user_id=.."""
    link = f"https://app.farallonpc.com/kyc_pre?asset_id={asset.id}&user_id={user.id}"
    email_html = f"""
<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8">
  <title>Confirmacion de Plan - Siguiente Paso</title>
  <style>
    body {{ margin:0; padding:0; font-family: Arial, Helvetica, sans-serif; background:#f8f9fa; color:#333; }}
    .wrap {{ max-width:650px; margin:auto; background:#fff; border-radius:8px; overflow:hidden; box-shadow:0 4px 12px rgba(0,0,0,.15); }}
    .hdr {{ background:#133a55; padding:20px; text-align:center; }}
    .hdr img {{ max-height:60px; }}
    .bd {{ padding:26px 20px; }}
    h1 {{ font-size:20px; color:#133a55; border-bottom:3px solid #335f7f; padding-bottom:10px; }}
    p {{ line-height:1.6; }}
    .cta {{ display:inline-block; background:#133a55; color:#fff !important; text-decoration:none; padding:10px 18px; border-radius:6px; font-weight:bold; }}
    .cta:hover {{ background:#335f7f; }}
    .ftr {{ background:#f1f1f1; padding:18px; font-size:12px; color:#777; text-align:center; }}
    a {{ color:#333; }}
  </style>
</head>
<body>
  <div class="wrap">
    <div class="hdr">
      <img src="https://app.farallonpc.com/static/img/logo.png" alt="Farallon Punta Cana">
    </div>
    <div class="bd">
      <h1>Gracias por confirmar su plan de pago</h1>
      <p>Por favor complete el siguiente formulario con su informacion basica para iniciar el proceso de reserva.</p>
      <p style="text-align:center; margin: 24px 0 10px;">
        <a class="cta" href="{link}">Ir al formulario de reserva (KYC)</a>
      </p>
      <p>Si el boton no funciona copie y pegue este enlace en su navegador:</p>
      <p><a href="{link}">{link}</a></p>
    </div>
    <div class="ftr">
      <p>
        Residencial Farallon Punta Cana, Edificio de Ventas, no. 1, Punta Cana, Republica Dominicana 23000<br>
        Tel/Whatsapp: <a href="https://wa.me/18495150111">+1 (849) 515-0111</a>
      </p>
      <p>2023 Farallon Punta Cana. Todos los derechos reservados.</p>
    </div>
  </div>
</body>
</html>
"""
    try:
        sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))
        message = Mail(
            from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
            to_emails=user.email,
            subject="Siguiente paso: Formulario de reserva (KYC)",
            html_content=email_html
        )
        sg.send(message)
    except Exception as e:
        print("Error sending KYC pre email:", e)


def _split_name_words(full_name: str):
    """
    Split a full name into first-half (goes to 'name') and second-half (goes to 'last_name').
    If there is only one word, put it in 'name' and leave 'last_name' empty.
    """
    full_name = (full_name or "").strip()
    if not full_name:
        return "", ""
    parts = [p for p in full_name.split() if p]
    if len(parts) == 1:
        return parts[0], ""
    mid = len(parts) // 2
    return " ".join(parts[:mid]), " ".join(parts[mid:])

# -*- coding: utf-8 -*-
import os, json, threading, requests, hmac, hashlib
from datetime import datetime
from flask import request, redirect, url_for, render_template

# ---------------- ContractCentral constants ----------------
CONTRACTCENTRAL_BASE_URL = os.environ.get("CONTRACTCENTRAL_BASE_URL", "https://app.contractcentral.us").rstrip("/")
CONTRACTCENTRAL_TEMPLATE_NAME = "Farallon - KYC Pre (auto)"
# Hard-coded skin + logo as requested
CONTRACTCENTRAL_SKIN = "farallon-v1"
CONTRACTCENTRAL_LOGO_URL = "/img/logofarallon.png"
CONTRACTCENTRAL_TEMPLATE_ID_V1 = os.environ.get("CONTRACTCENTRAL_TEMPLATE_ID_V1", "").strip() or None

# Optional: verify webhooks (set same secret on the sender if you enable)
WEBHOOK_SECRET = (os.environ.get("WEBHOOK_SECRET") or "").encode("utf-8")

# ---------------- Helpers ----------------
def _fmt(x):
    return (x or "").strip()

def build_kyc_pre_delta(include_spouse: bool, logo_url: str = ""):
    BLUE = "#0B5CAB"; GRAPHITE = "#374151"; MUTED = "#6B7280"; SHADE = "#F2F4F7"
    HR = {"insert": "------------------------------------------------------------\n", "attributes": {"color": "#9CA3AF"}}
    def band(title): return {"insert": f"{title}\n", "attributes": {"bold": True, "background": SHADE, "color": BLUE}}
    def h1(text):   return {"insert": f"{text}\n", "attributes": {"bold": True, "header": 2, "color": BLUE, "align": "center"}}
    def small(t):   return {"insert": f"{t}\n", "attributes": {"color": MUTED, "italic": True, "align": "center"}}
    def lbl(text):  return {"insert": text, "attributes": {"bold": True, "color": GRAPHITE}}
    ops = []
    if logo_url: ops += [{"insert": {"image": logo_url}, "attributes": {"align": "center"}}, {"insert": "\n"}]
    ops += [
        h1("PLANILLA DE RESERVAS / Reservation form"),
        small("Farallon Punta Cana"),
        HR,
        band("ENCABEZADO / HEADER"),
        lbl("Fecha / Date: "), {"insert": {"parameter": {"key": "date"}}}, {"insert": "   "},
        lbl("Lugar / Place: "), {"insert": {"parameter": {"key": "place"}}}, {"insert": "\n\n"},
        HR,
        band("DATOS DEL COMPRADOR / BUYER'S DATA"),
        lbl("Titular / Holder: "), {"insert": {"parameter": {"key": "holder"}}}, {"insert": "\n"},
        lbl("Cedula o Pasaporte / ID or Passport: "), {"insert": {"parameter": {"key": "id_passport"}}}, {"insert": "\n"},
        lbl("Genero / Gender: "), {"insert": {"parameter": {"key": "gender"}}}, {"insert": "   "},
        lbl("Fecha de Nacimiento / Birthdate: "), {"insert": {"parameter": {"key": "birthdate"}}}, {"insert": "\n"},
        lbl("Nacionalidad / Nationality: "), {"insert": {"parameter": {"key": "nationality"}}}, {"insert": "   "},
        lbl("Ocupacion / Occupation: "), {"insert": {"parameter": {"key": "occupation"}}}, {"insert": "\n"},
        lbl("Tel. Movil / Mobile Phone: "), {"insert": {"parameter": {"key": "mobile"}}}, {"insert": "   "},
        lbl("Correo / Email: "), {"insert": {"parameter": {"key": "email"}}}, {"insert": "\n"},
        lbl("Estado Civil / Marital status: "), {"insert": {"parameter": {"key": "marital_status"}}}, {"insert": "   "},
        lbl("Tel. Oficina / Office Phone: "), {"insert": {"parameter": {"key": "office_phone"}}}, {"insert": "\n"},
        lbl("Direccion / Address: "), {"insert": {"parameter": {"key": "addr_street"}}}, {"insert": "  "},
        lbl("No. "), {"insert": {"parameter": {"key": "addr_number"}}}, {"insert": ",  "},
        lbl("Bldg. "), {"insert": {"parameter": {"key": "addr_building"}}}, {"insert": ",  "},
        lbl("Sector "), {"insert": {"parameter": {"key": "addr_sector"}}}, {"insert": ",  "},
        lbl("City "), {"insert": {"parameter": {"key": "addr_city"}}}, {"insert": ",  "},
        lbl("Province "), {"insert": {"parameter": {"key": "addr_province"}}}, {"insert": ",  "},
        lbl("Country "), {"insert": {"parameter": {"key": "addr_country"}}}, {"insert": "\n\n"},
    ]
    if include_spouse:
        ops += [
            HR, band("DATOS DEL CONYUGE / SPOUSE'S INFORMATION"),
            lbl("Titular / Holder: "), {"insert": {"parameter": {"key": "sp_holder"}}}, {"insert": "\n"},
            lbl("Cedula o Pasaporte / ID or Passport: "), {"insert": {"parameter": {"key": "sp_id_passport"}}}, {"insert": "\n"},
            lbl("Genero / Gender: "), {"insert": {"parameter": {"key": "sp_gender"}}}, {"insert": "   "},
            lbl("Fecha de Nacimiento / Birthdate: "), {"insert": {"parameter": {"key": "sp_birthdate"}}}, {"insert": "\n"},
            lbl("Nacionalidad / Nationality: "), {"insert": {"parameter": {"key": "sp_nationality"}}}, {"insert": "   "},
            lbl("Ocupacion / Occupation: "), {"insert": {"parameter": {"key": "sp_occupation"}}}, {"insert": "\n"},
            lbl("Tel. Movil / Mobile Phone: "), {"insert": {"parameter": {"key": "sp_mobile"}}}, {"insert": "   "},
            lbl("Correo / Email: "), {"insert": {"parameter": {"key": "sp_email"}}}, {"insert": "\n"},
            lbl("Estado Civil / Marital status: "), {"insert": {"parameter": {"key": "sp_marital_status"}}}, {"insert": "   "},
            lbl("Tel. Oficina / Office Phone: "), {"insert": {"parameter": {"key": "sp_office_phone"}}}, {"insert": "\n"},
            lbl("Direccion / Address: "), {"insert": {"parameter": {"key": "sp_addr_street"}}}, {"insert": "  "},
            lbl("No. "), {"insert": {"parameter": {"key": "sp_addr_number"}}}, {"insert": ",  "},
            lbl("Bldg. "), {"insert": {"parameter": {"key": "sp_addr_building"}}}, {"insert": ",  "},
            lbl("Sector "), {"insert": {"parameter": {"key": "sp_addr_sector"}}}, {"insert": ",  "},
            lbl("City "), {"insert": {"parameter": {"key": "sp_addr_city"}}}, {"insert": ",  "},
            lbl("Province "), {"insert": {"parameter": {"key": "sp_addr_province"}}}, {"insert": ",  "},
            lbl("Country "), {"insert": {"parameter": {"key": "sp_addr_country"}}}, {"insert": "\n\n"},
        ]
    ops += [
        HR, band("REPRESENTANTE LEGAL / LEGAL REPRESENTATIVE"),
        lbl("Representante / Representative: "), {"insert": {"parameter": {"key": "rep_name"}}}, {"insert": "\n"},
        lbl("Tel. Movil / Mobile Phone: "), {"insert": {"parameter": {"key": "rep_mobile"}}}, {"insert": "   "},
        lbl("Correo / Email: "), {"insert": {"parameter": {"key": "rep_email"}}}, {"insert": "   "},
        lbl("Tel. Oficina / Office Phone: "), {"insert": {"parameter": {"key": "rep_office_phone"}}}, {"insert": "\n"},
        lbl("Nombre de la Empresa / Company Name: "), {"insert": {"parameter": {"key": "company_name"}}}, {"insert": "   "},
        lbl("Pais / Country: "), {"insert": {"parameter": {"key": "company_country"}}}, {"insert": "\n\n"},
        HR,
        band("INFORMACION DE LA UNIDAD RESERVADA / RESERVED UNIT INFORMATION"),
        lbl("Proyecto / Manzana / Project / Block: "), {"insert": {"parameter": {"key": "asset_project"}}}, {"insert": "\n"},
        lbl("Calle / Street: "), {"insert": {"parameter": {"key": "asset_street"}}}, {"insert": "   "},
        lbl("No. / Address: "), {"insert": {"parameter": {"key": "asset_address"}}}, {"insert": "\n\n"},
        HR,
        band("PLANES DE PAGO / PAYMENT PLANS"),
        lbl("Valor del inmueble / Property Value: $"), {"insert": {"parameter": {"key": "property_value"}}}, {"insert": "\n"},
        lbl("Inicial / Initial Payment: $"), {"insert": {"parameter": {"key": "plan_initial"}}}, {"insert": "   "},
        lbl("Cantidad de meses / Months: "), {"insert": {"parameter": {"key": "plan_months"}}}, {"insert": "\n"},
        lbl("Interes / Interest: "), {"insert": {"parameter": {"key": "interest_label"}}}, {"insert": " ("},
        {"insert": {"parameter": {"key": "display_rate"}}}, {"insert": ")\n"},
        lbl("Cuota mensual / Monthly Payment: $"), {"insert": {"parameter": {"key": "monthly_payment"}}}, {"insert": "\n\n"},
        HR,
        band("INFORMACION IMPORTANTE / IMPORTANT INFORMATION"),
        {"insert": "1. El monto de la reserva no es reembolsable.\n", "attributes": {"list": "ordered"}},
        {"insert": "2. Los gastos legales equivalen a US$100.\n", "attributes": {"list": "ordered"}},
        {"insert": "3. La reserva del lote tiene un plazo de vigencia de 25 dias para completar las documentaciones correspondientes.\n", "attributes": {"list": "ordered"}},
        {"insert": "1. The reservation fee is non-refundable.\n", "attributes": {"list": "ordered"}},
        {"insert": "2. Legal fees are equivalent to US$100.\n", "attributes": {"list": "ordered"}},
        {"insert": "3. The lot reservation period is valid for 25 days to complete the corresponding documentation.\n", "attributes": {"list": "ordered"}},
        {"insert": "\n"},
        HR,
        band("DOCUMENTACION SOPORTE / SUPPORTING DOCUMENTATION"),
        {"insert": "Favor adjuntar a este formulario la siguiente documentacion:\n"},
        {"insert": "1. Copia de documento de identificacion valido y vigente (cedula o pasaporte).\n", "attributes": {"list": "ordered"}},
        {"insert": "2. Copia de factura o recibo de servicios publicos a su nombre en la que conste su direccion fisica.\n", "attributes": {"list": "ordered"}},
        {"insert": "Importante: esta informacion se mantendra bajo estricta confidencialidad y sera suministrada unicamente a requerimiento de la autoridad competente en caso de investigacion, previo cumplimiento de un procedimiento legal.\n"},
        {"insert": "Please attach the following documentation to this form:\n"},
        {"insert": "1. Copy of a valid and current identification document (ID or passport).\n", "attributes": {"list": "ordered"}},
        {"insert": "2. Copy of a utility bill or receipt in your name showing your physical address.\n", "attributes": {"list": "ordered"}},
        {"insert": "Important: This information will be kept strictly confidential and will only be provided upon request by the competent authority in the event of an investigation, following compliance with a legal procedure.\n"},
        {"insert": "\n"},
        HR,
        {"insert": {"signatureBlock": {
            "dateKey": "date_signed",
            "columns": 2,
            "signers": [
                {"role": "Comprador o Titular de la Reserva/ Buyer or Reservation Holder", "name": "{buyer_name}", "email": "{buyer_email}", "sigKey": "sig_buyer_name"},
                {"role": "Representante / Representative of Farallon Punta Cana SRL", "name": "{rep_name}", "email": "{rep_email}", "sigKey": "sig_rep_name"}
            ]
        }}},
        {"insert": "\n"}
    ]
    return {"ops": ops}

def _cc_login_session(email: str, password: str = "whatever") -> requests.Session:
    s = requests.Session()
    s.headers.update({"User-Agent": "loan_app/kyc_pre"})
    s.post(
        f"{CONTRACTCENTRAL_BASE_URL}/login",
        headers={"Content-Type": "application/x-www-form-urlencoded"},
        data={"email": _fmt(email), "password": password},
        timeout=25, allow_redirects=True,
    )
    return s

def _cc_create_template(s: requests.Session, name: str, delta: dict) -> str:
    r = s.post(
        f"{CONTRACTCENTRAL_BASE_URL}/api/templates",
        headers={"Content-Type": "application/json"},
        data=json.dumps({"name": name, "kind": "manual", "delta": delta}),
        timeout=30, allow_redirects=False,
    )
    if r.is_redirect or r.status_code in (301, 302, 303, 307, 308):
        loc = r.headers.get("Location")
        raise RuntimeError(f"CC /api/templates redirected to {loc}. Not authenticated.")
    if r.status_code >= 300:
        raise RuntimeError(f"CC /api/templates {r.status_code}: {r.text[:400]}")
    if "json" not in (r.headers.get("Content-Type") or "").lower():
        raise RuntimeError(f"CC /api/templates non-JSON: {r.text[:400]}")
    data = r.json()
    tid = data.get("id") or data.get("templateId") or (data.get("template") or {}).get("id")
    if not tid: raise RuntimeError(f"CC /api/templates missing id: {data}")
    return tid

def _cc_send(s: requests.Session, template_id: str, sender_name: str, sender_email: str,
             subject: str, message: str, params: dict, signers: list, return_webhook: str = None):
    payload = {
        "subject": subject, "message": message,
        "senderName": sender_name, "senderEmail": sender_email,
        "params": params or {}, "signers": signers or [],
    }
    if return_webhook:
        payload["returnWebhook"] = return_webhook
    r = s.post(
        f"{CONTRACTCENTRAL_BASE_URL}/api/templates/{template_id}/send",
        headers={"Content-Type": "application/json"},
        data=json.dumps(payload),
        timeout=30, allow_redirects=False,
    )
    if r.is_redirect or r.status_code in (301, 302, 303, 307, 308):
        loc = r.headers.get("Location")
        raise RuntimeError(f"CC send redirected to {loc}. Not authenticated.")
    if r.status_code >= 300:
        raise RuntimeError(f"CC send {r.status_code}: {r.text[:400]}")
    if "json" in (r.headers.get("Content-Type") or "").lower():
        return r.json()
    return {"raw": r.text}

def _snap_user(u):
    if not u: return None
    return {
        "id": u.id,
        "name": _fmt(getattr(u, "name", "")),
        "last_name": _fmt(getattr(u, "last_name", "")),
        "email": _fmt(getattr(u, "email", "") or getattr(u, "kyc_correo_electronico", "")),
        "mobile": _fmt(getattr(u, "mobile", "")),
        "office_phone": _fmt(getattr(u, "kyc_telefono1", "")),
        "broker_id": getattr(u, "broker_id", None),
    }

def _cc_create_and_send_kyc_pre_from_snapshots(buyer, broker, params):
    if not broker or not broker.get("email"):
        raise RuntimeError("Broker email required for CC login")

    s = _cc_login_session(email=broker["email"], password="whatever")

    buyer_full = f"{_fmt(buyer.get('name'))} {_fmt(buyer.get('last_name'))}".strip() or "Comprador"
    buyer_email = _fmt(buyer.get("email"))
    rep_full    = f"{_fmt(broker.get('name'))} {_fmt(broker.get('last_name'))}".strip() or "Representante"
    rep_email   = _fmt(broker.get("email"))

    signers = [
        {"role": "Comprador o Titular de la Reserva/ Buyer or Reservation Holder", "name": buyer_full, "email": buyer_email},
        {"role": "Representante / Representative of Farallon Punta Cana SRL",     "name": rep_full,   "email": rep_email},
    ]

    # Base params (copy + normalize)
    p = dict(params or {})
    p.update({
        "buyer_name": buyer_full, "buyer_email": buyer_email,
        "rep_name":   rep_full,   "rep_email":   rep_email,
        "date_signed": datetime.utcnow().strftime("%Y-%m-%d"),
        "__skin": CONTRACTCENTRAL_SKIN,
        "__kind": "kyc_pre_v1",
        "logo_url": p.get("logo_url") or CONTRACTCENTRAL_LOGO_URL,
    })

    subject = f"Reserva - KYC Pre - {buyer_full or 'Cliente'}"
    message = "Por favor revise y firme la reserva (KYC Pre).\nPlease review and sign."

    # Per-envelope webhook (same as before)
    asset_id = str(params.get("asset_id", "")).strip()
    user_id  = str(params.get("user_id", "")).strip()
    return_webhook = f"https://app.farallonpc.com/api/webhook_env?asset_id={asset_id}&user_id={user_id}" if (asset_id and user_id) else None

    if p.get("__skin") == CONTRACTCENTRAL_SKIN and CONTRACTCENTRAL_TEMPLATE_ID_V1:
        send_resp = _cc_send(
            s,
            CONTRACTCENTRAL_TEMPLATE_ID_V1,
            rep_full, rep_email,
            subject, message,
            p, signers,
            return_webhook=return_webhook
        )
        return {"template_id": CONTRACTCENTRAL_TEMPLATE_ID_V1, "send": send_resp}

    # ---- Fallback: create an ad-hoc delta like before ----
    delta = build_kyc_pre_delta(include_spouse=bool(p.get("sp_holder")), logo_url=p.get("logo_url", ""))
    template_id = _cc_create_template(s, CONTRACTCENTRAL_TEMPLATE_NAME, delta)
    send_resp = _cc_send(s, template_id, rep_full, rep_email, subject, message, p, signers, return_webhook=return_webhook)
    return {"template_id": template_id, "send": send_resp}

def _fire_cc_after_commit(buyer_snapshot, broker_snapshot, params):
    try:
        out = _cc_create_and_send_kyc_pre_from_snapshots(buyer_snapshot, broker_snapshot, params)
        try:
            app.logger.info("ContractCentral KYC-Pre sent: %s", str(out)[:600])
        except Exception:
            pass
    except Exception as e:
        try:
            app.logger.exception("ContractCentral KYC-Pre flow failed: %s", e)
        except Exception:
            pass

# ----------------------------- ROUTES -----------------------------

@app.route("/kyc_pre", methods=["GET", "POST"])
def kyc_pre():
    try:
        # Parse IDs
        if request.method == "GET":
            asset_id = request.args.get("asset_id", type=int)
            user_id  = request.args.get("user_id",  type=int)
        else:
            asset_id = request.form.get("asset_id")
            user_id  = request.form.get("user_id")
            asset_id = int(asset_id) if asset_id and str(asset_id).isdigit() else None
            user_id  = int(user_id)  if user_id  and str(user_id).isdigit()  else None

        if not asset_id or not user_id:
            return "asset_id and user_id are required", 400

        asset = Asset.query.get(asset_id)
        user  = User.query.get(user_id)
        if not asset or not user:
            return "Asset or User not found", 404

        # Latest inquiry -> plan recap
        details = asset.inquiry_details or {}
        k = str(user_id)
        latest_list = details.get(k) if isinstance(details.get(k), list) else None
        latest = latest_list[-1] if latest_list else None

        property_value = float(asset.area) * float(asset.price_per_meter)
        plan_initial   = float(latest.get("initial_payment", 0.0)) if latest else 0.0
        plan_months    = int(latest.get("months", 0)) if latest else 0
        plan_interest  = bool(latest.get("interest", False)) if latest else False

        loan_amount = max(property_value - plan_initial, 0.0)
        if plan_months > 0 and plan_interest and float(getattr(asset, "interest_rate", 0.0)) > 0:
            rate_annual  = float(asset.interest_rate) / 100.0
            monthly_rate = rate_annual / 12.0
            if monthly_rate > 0:
                monthly_payment = (loan_amount * monthly_rate * (1 + monthly_rate) ** plan_months) / (((1 + monthly_rate) ** plan_months) - 1)
                display_rate    = f"{(rate_annual*100):.2f}%"
                interest_label  = "Con Financiamiento / With Financing"
            else:
                monthly_payment = loan_amount / plan_months
                display_rate    = "0%"
                interest_label  = "Sin Financiamiento / Without Financing"
        else:
            monthly_payment = loan_amount / plan_months if plan_months > 0 else 0.0
            display_rate    = "0%"
            interest_label  = "Sin Financiamiento / Without Financing"

        # Broker (must exist; he is sender + Representative)
        if not user.broker_id:
            return "KYC user has no broker_id; cannot send", 400
        broker = User.query.get(user.broker_id)
        if not broker:
            return "Broker not found", 404

        # Optional company info
        company_name, company_country = "-", "-"
        try:
            if getattr(broker, "company_id", None):
                company = BrokerCompany.query.get(broker.company_id)
                if company:
                    company_name = _fmt(getattr(company, "company_name", "") or "-")
                    company_country = _fmt(getattr(company, "company_country", "") or "-")
        except Exception:
            pass
        office_phone = _fmt(getattr(broker, "kyc_telefono1", ""))

        # Spouse (if any)
        spouse = User.query.get(user.conyugue_id) if getattr(user, "conyugue_id", None) else None

        if request.method == "POST":
            # Helper: split "Holder" into name/last_name
            def split_holder(fullname: str):
                if not fullname: return ("", "")
                parts = fullname.strip().split()
                if len(parts) == 1: return (parts[0], "-")
                cut = max(1, len(parts)//2)
                return (" ".join(parts[:cut]).strip(), " ".join(parts[cut:]).strip())

            # Update buyer from form
            buyer_holder = _fmt(request.form.get("buyer_holder"))
            buyer_name, buyer_last = split_holder(buyer_holder)
            if buyer_name: user.name = buyer_name
            if buyer_last: user.last_name = buyer_last

            date_val = _fmt(request.form.get("date"))
            if date_val:
                try: user.created_at = datetime.strptime(date_val, "%Y-%m-%d")
                except Exception: pass

            user.lugar_kyc_pre = _fmt(request.form.get("place"))
            user.kyc_rnc_cedula = _fmt(request.form.get("buyer_id_passport"))
            user.kyc_gender = _fmt(request.form.get("buyer_gender"))

            bdate = _fmt(request.form.get("buyer_birthdate"))
            if bdate:
                try: user.kyc_fecha_constitucion_nacimiento = datetime.strptime(bdate, "%Y-%m-%d").date()
                except Exception: pass

            user.kyc_lugar_constitucion_pais_ciudadania = _fmt(request.form.get("buyer_nationality"))
            user.kyc_actividad_economica_trabajo        = _fmt(request.form.get("buyer_occupation"))
            user.mobile = _fmt(request.form.get("buyer_mobile"))
            buyer_email = _fmt(request.form.get("buyer_email"))
            if buyer_email:
                user.email = buyer_email
                user.kyc_correo_electronico = buyer_email
            user.marital_status = _fmt(request.form.get("buyer_marital_status"))
            user.kyc_telefono1  = _fmt(request.form.get("buyer_office_phone"))

            # Address
            user.kyc_calle     = _fmt(request.form.get("buyer_addr_street"))
            user.kyc_numero    = _fmt(request.form.get("buyer_addr_number"))
            user.kyc_edificio  = _fmt(request.form.get("buyer_addr_building"))
            user.kyc_sector    = _fmt(request.form.get("buyer_addr_sector"))
            user.kyc_ciudad    = _fmt(request.form.get("buyer_addr_city"))
            user.kyc_provincia = _fmt(request.form.get("buyer_addr_province"))
            user.kyc_pais      = _fmt(request.form.get("buyer_addr_country"))

            # Persona flags
            sel_business       = request.form.get("tipo_persona_juridica") == "on"
            sel_individual_rnc = request.form.get("tipo_persona_natural_reg") == "on"
            sel_individual     = request.form.get("tipo_persona_natural_no_reg") == "on"
            if sel_business: user.client_type = "business"
            elif sel_individual_rnc: user.client_type = "individual_rnc"
            elif sel_individual: user.client_type = "individual"
            else: user.client_type = user.client_type or "individual"

            # Spouse creation/update if toggle is on
            if request.form.get("is_married") == "on":
                s_holder = _fmt(request.form.get("spouse_holder"))
                s_name, s_last = split_holder(s_holder)
                if spouse is None:
                    spouse = User(name=s_name, last_name=s_last, type="Spouse", broker_id=user.broker_id)
                    db.session.add(spouse); db.session.flush()
                    user.conyugue_id = spouse.id; spouse.conyugue_id = user.id
                else:
                    if s_name: spouse.name = s_name
                    if s_last: spouse.last_name = s_last

                spouse.kyc_rnc_cedula = _fmt(request.form.get("spouse_id_passport"))
                spouse.kyc_gender = _fmt(request.form.get("spouse_gender"))
                sbdate = _fmt(request.form.get("spouse_birthdate"))
                if sbdate:
                    try: spouse.kyc_fecha_constitucion_nacimiento = datetime.strptime(sbdate, "%Y-%m-%d").date()
                    except Exception: pass
                spouse.kyc_lugar_constitucion_pais_ciudadania = _fmt(request.form.get("spouse_nationality"))
                spouse.kyc_actividad_economica_trabajo        = _fmt(request.form.get("spouse_occupation"))
                spouse.mobile        = _fmt(request.form.get("spouse_mobile"))
                s_email              = _fmt(request.form.get("spouse_email"))
                if s_email:
                    spouse.email = s_email
                    spouse.kyc_correo_electronico = s_email
                spouse.marital_status = _fmt(request.form.get("spouse_marital_status"))
                spouse.kyc_telefono1  = _fmt(request.form.get("spouse_office_phone"))
                spouse.kyc_calle     = _fmt(request.form.get("spouse_addr_street"))
                spouse.kyc_numero    = _fmt(request.form.get("spouse_addr_number"))
                spouse.kyc_edificio  = _fmt(request.form.get("spouse_addr_building"))
                spouse.kyc_sector    = _fmt(request.form.get("spouse_addr_sector"))
                spouse.kyc_ciudad    = _fmt(request.form.get("spouse_addr_city"))
                spouse.kyc_provincia = _fmt(request.form.get("spouse_addr_province"))
                spouse.kyc_pais      = _fmt(request.form.get("spouse_addr_country"))
                db.session.add(spouse)

            db.session.add(user)
            db.session.commit()

            # Snapshots and params for CC
            buyer_snapshot  = _snap_user(user)
            broker_snapshot = _snap_user(broker)

            params = {
                "date": user.created_at.strftime("%Y-%m-%d") if user.created_at else "",
                "place": user.lugar_kyc_pre or "",
                "holder": f"{_fmt(user.name)} {_fmt(user.last_name)}".strip(),
                "id_passport": user.kyc_rnc_cedula or "",
                "gender": user.kyc_gender or "",
                "birthdate": user.kyc_fecha_constitucion_nacimiento.strftime("%Y-%m-%d") if user.kyc_fecha_constitucion_nacimiento else "",
                "nationality": user.kyc_lugar_constitucion_pais_ciudadania or "",
                "occupation": user.kyc_actividad_economica_trabajo or "",
                "mobile": user.mobile or "",
                "email": user.email or user.kyc_correo_electronico or "",
                "marital_status": user.marital_status or "",
                "office_phone": user.kyc_telefono1 or "",
                "addr_street": user.kyc_calle or "",
                "addr_number": user.kyc_numero or "",
                "addr_building": user.kyc_edificio or "",
                "addr_sector": user.kyc_sector or "",
                "addr_city": user.kyc_ciudad or "",
                "addr_province": user.kyc_provincia or "",
                "addr_country": user.kyc_pais or "",
                "asset_project": _fmt(getattr(asset, "project", "")),
                "asset_street":  _fmt(getattr(asset, "street", "")),
                "asset_address": _fmt(getattr(asset, "address", "")),

                # Payment plan recap
                "property_value": property_value,
                "plan_initial": plan_initial,
                "plan_months": plan_months,
                "interest_label": interest_label,
                "display_rate": display_rate,
                "monthly_payment": monthly_payment,

                # Representative display (auto from broker)
                "rep_name": f"{_fmt(broker.name)} {_fmt(broker.last_name)}".strip(),
                "rep_email": _fmt(broker.email),
                "rep_mobile": _fmt(broker.mobile),
                "rep_office_phone": office_phone,
                "company_name": company_name,
                "company_country": company_country,
            }

            # Spouse params if available
            if spouse:
                params.update({
                    "sp_holder": f"{_fmt(spouse.name)} {_fmt(spouse.last_name)}".strip(),
                    "sp_id_passport": _fmt(spouse.kyc_rnc_cedula),
                    "sp_gender": _fmt(spouse.kyc_gender),
                    "sp_birthdate": spouse.kyc_fecha_constitucion_nacimiento.strftime("%Y-%m-%d") if getattr(spouse, "kyc_fecha_constitucion_nacimiento", None) else "",
                    "sp_nationality": _fmt(spouse.kyc_lugar_constitucion_pais_ciudadania),
                    "sp_occupation": _fmt(spouse.kyc_actividad_economica_trabajo),
                    "sp_mobile": _fmt(spouse.mobile),
                    "sp_email": _fmt(spouse.email or spouse.kyc_correo_electronico),
                    "sp_marital_status": _fmt(spouse.marital_status),
                    "sp_office_phone": _fmt(spouse.kyc_telefono1),
                    "sp_addr_street": _fmt(spouse.kyc_calle),
                    "sp_addr_number": _fmt(spouse.kyc_numero),
                    "sp_addr_building": _fmt(spouse.kyc_edificio),
                    "sp_addr_sector": _fmt(spouse.kyc_sector),
                    "sp_addr_city": _fmt(spouse.kyc_ciudad),
                    "sp_addr_province": _fmt(spouse.kyc_provincia),
                    "sp_addr_country": _fmt(spouse.kyc_pais),
                })

            params["__skin"] = CONTRACTCENTRAL_SKIN
            params["__kind"] = "kyc_pre_v1"   
            params["logo_url"] = CONTRACTCENTRAL_LOGO_URL

            # NEW: make sure CC can build the webhook URL
            params["asset_id"] = asset_id
            params["user_id"]  = user_id

            # Fire CC (background)
            threading.Thread(
                target=_fire_cc_after_commit,
                args=(buyer_snapshot, broker_snapshot, params),
                daemon=True
            ).start()

            return redirect(url_for("kyc_pre_success"))

        # -------- GET: prefill page --------
        prefill = {
            "date": user.created_at.strftime("%Y-%m-%d") if user.created_at else "",
            "place": user.lugar_kyc_pre or "",
            "holder": f"{_fmt(user.name)} {_fmt(user.last_name)}".strip(),
            "id_passport": user.kyc_rnc_cedula or "",
            "gender": user.kyc_gender or "",
            "birthdate": user.kyc_fecha_constitucion_nacimiento.strftime("%Y-%m-%d") if user.kyc_fecha_constitucion_nacimiento else "",
            "nationality": user.kyc_lugar_constitucion_pais_ciudadania or "",
            "occupation": user.kyc_actividad_economica_trabajo or "",
            "mobile": user.mobile or "",
            "email": user.email or user.kyc_correo_electronico or "",
            "marital_status": user.marital_status or "",
            "office_phone": user.kyc_telefono1 or "",
            "addr_street": user.kyc_calle or "",
            "addr_number": user.kyc_numero or "",
            "addr_building": user.kyc_edificio or "",
            "addr_sector": user.kyc_sector or "",
            "addr_city": user.kyc_ciudad or "",
            "addr_province": user.kyc_provincia or "",
            "addr_country": user.kyc_pais or "",
        }

        spouse_prefill = None
        if getattr(user, "conyugue_id", None):
            s = User.query.get(user.conyugue_id)
            if s:
                spouse_prefill = {
                    "holder": f"{_fmt(s.name)} {_fmt(s.last_name)}".strip(),
                    "id_passport": s.kyc_rnc_cedula or "",
                    "gender": s.kyc_gender or "",
                    "birthdate": s.kyc_fecha_constitucion_nacimiento.strftime("%Y-%m-%d") if s.kyc_fecha_constitucion_nacimiento else "",
                    "nationality": s.kyc_lugar_constitucion_pais_ciudadania or "",
                    "occupation": s.kyc_actividad_economica_trabajo or "",
                    "mobile": s.mobile or "",
                    "email": s.email or s.kyc_correo_electronico or "",
                    "marital_status": s.marital_status or "",
                    "office_phone": s.kyc_telefono1 or "",
                    "addr_street": s.kyc_calle or "",
                    "addr_number": s.kyc_numero or "",
                    "addr_building": s.kyc_edificio or "",
                    "addr_sector": s.kyc_sector or "",
                    "addr_city": s.kyc_ciudad or "",
                    "addr_province": s.kyc_provincia or "",
                    "addr_country": s.kyc_pais or "",
                }

        is_business       = (user.client_type == "business")
        is_individual_rnc = (user.client_type == "individual_rnc")
        is_individual     = (user.client_type in (None, "", "individual")) and not (is_business or is_individual_rnc)

        return render_template(
            "kyc_pre.html",
            asset=asset,
            user=user,
            spouse=User.query.get(user.conyugue_id) if getattr(user, "conyugue_id", None) else None,
            pre=prefill,
            sp=spouse_prefill,
            property_value=property_value,
            plan_initial=plan_initial,
            plan_months=plan_months,
            interest_label=interest_label,
            display_rate=display_rate,
            monthly_payment=monthly_payment,
            broker=broker,
            office_phone=office_phone,
            company_name=company_name or "-",
            company_country=company_country or "-",
            asset_id=asset_id,
            user_id=user_id,
            is_business=is_business,
            is_individual_rnc=is_individual_rnc,
            is_individual=is_individual,
        )

    except Exception as e:
        db.session.rollback()
        return f"Error in kyc_pre: {e}", 500


@app.post("/api/webhook_env")
def webhook_env():
    """ContractCentral -> Farallon callback."""
    raw = request.get_data()

    # Parse JSON body (tolerate empty/invalid)
    try:
        body = json.loads(raw.decode("utf-8") or "{}")
    except Exception:
        body = {}

    # Only react to completion-type events if 'event' is present; otherwise accept any POST
    event = (body.get("event") or "").lower()
    if event and ("complete" not in event and "completed" not in event):
        return {"ok": True, "ignored": True}, 200

    # Query params
    try:
        asset_id = int(request.args.get("asset_id", "0"))
        user_id  = int(request.args.get("user_id", "0"))
    except ValueError:
        return ("asset_id and user_id must be integers", 400)
    if not asset_id or not user_id:
        return ("asset_id and user_id are required", 400)

    # Fetch asset
    asset = Asset.query.get(asset_id)
    if not asset:
        return ("asset not found", 404)

    # Ensure dict structure exists
    details = asset.inquiry_details or {}
    key = str(user_id)
    lst = details.get(key)
    if not isinstance(lst, list):
        lst = []
        details[key] = lst
    if not lst:
        lst.append({"user_id": user_id})

    # Update last record in inquiry_details
    last = dict(lst[-1])  # copy to avoid in-place aliasing
    last["pre_kyc"] = "complete"  # mark KYC pre as completed
    lst[-1] = last
    asset.inquiry_details = details
    flag_modified(asset, "inquiry_details")

    # ALSO: mark users.kyc_pre = True (idempotent)
    user = User.query.get(user_id)
    if user and not bool(user.kyc_pre):
        user.kyc_pre = True
        db.session.add(user)

    # Persist both updates atomically
    db.session.add(asset)
    db.session.commit()

    return {
        "ok": True,
        "asset_id": asset_id,
        "user_id": user_id,
        "event": event or "n/a",
        "kyc_pre_user": bool(user.kyc_pre) if user else None,
        "inquiry_pre_kyc": last.get("pre_kyc"),
    }, 200

@app.route("/kyc_pre_success")
def kyc_pre_success():
    # Optionally accept asset_id/user_id to show context, but not required for the message
    return render_template("kyc_pre_success.html")

def send_inquiry_payment_plan_email(user, asset, initial_payment, loan_amount, monthly_payment, months, *,
                                    base_url: str = "https://app.farallonpc.com"):
    """
    ASCII-only email. Real approval link:
      {base_url}/approve_plan_pre?user_id={user.id}&asset_id={asset.id}
    """
    property_value = float(asset.area) * float(asset.price_per_meter)

    approve_url = f"{base_url}/approve_plan_pre?user_id={user.id}&asset_id={asset.id}"

    email_html = f"""<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8">
  <title>Farallon Punta Cana - Detalles de la Propiedad</title>
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <style>
    body {{
      margin: 0; padding: 0;
      font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
      background-color: #f8f9fa; color: #333;
    }}
    .email-container {{
      width: 100%; display: flex; justify-content: center; align-items: center;
    }}
    .email-content {{
      max-width: 650px; background-color: #ffffff; border-radius: 8px; overflow: hidden;
      box-shadow: 0 4px 12px rgba(0,0,0,0.15);
    }}
    .email-header {{
      background-color: #133a55; padding: 20px; text-align: center;
    }}
    .email-header img {{ max-height: 60px; display: inline-block; }}
    .email-body {{ padding: 30px 20px; text-align: center; }}
    .email-body h1 {{
      font-size: 1.6rem; color: #133a55; border-bottom: 3px solid #335f7f; padding-bottom: 10px;
    }}
    .email-body p {{ line-height: 1.6; margin: 20px 0; }}
    .email-image {{
      width: 100%; height: auto; margin: 20px 0; border-radius: 4px;
      box-shadow: 0 2px 6px rgba(0,0,0,0.1);
    }}
    .separator {{
      border-top: 1px solid #1a4b6e; margin: 20px auto; width: 80%; height: 2px;
      box-shadow: inset 0 0 6px 2px #1a4b6e;
    }}
    table {{
      margin: 0 auto; text-align: left; width: 86%; border-collapse: collapse;
    }}
    th, td {{ padding: 10px; border-bottom: 1px solid #ddd; }}
    th {{ font-weight: bold; }}
    .cta {{
      display: inline-block; background: #133a55; color: #fff !important; text-decoration: none;
      padding: 12px 24px; border-radius: 6px; font-weight: 700; margin: 18px 0;
    }}
    .cta:hover {{ background: #335f7f; }}
    .email-footer {{
      font-size: 0.85rem; padding: 20px; text-align: center; color: #777; background-color: #f1f1f1;
    }}
    .email-footer a {{ color: #333; text-decoration: underline; }}
  </style>
</head>
<body>
  <div class="email-container">
    <div class="email-content">
      <div class="email-header">
        <img src="https://app.farallonpc.com/static/img/logo.png" alt="Farallon Punta Cana">
      </div>

      <div class="email-body">
        <h1>Gracias por su interes en Farallon Punta Cana, {user.name}!</h1>
        <h1>Favor de revisar la oferta y hacer click en Aceptar Oferta o comunicarse con su Agente para cualquier cambio.</h1>
        <img class="email-image" src="https://farallonpc.com/wp-content/uploads/2024/10/V-5.jpg" alt="Imagen destacada">

        <p>Le presentamos los detalles de la propiedad de su interes:</p>

        <table>
          <tr>
            <th>Detalles de la Propiedad:</th>
            <td>{asset.sub_category} | {asset.sub_sub_category} | {asset.address}</td>
          </tr>
          <tr>
            <th>Metraje (m&sup2;):</th>
            <td>{asset.area}</td>
          </tr>
          <tr>
            <th>Precio por Metro:</th>
            <td>US${float(asset.price_per_meter):,.2f}</td>
          </tr>
          <tr>
            <th>Valor de la Propiedad:</th>
            <td>US${property_value:,.2f}</td>
          </tr>
          <tr>
            <th>Pago Inicial:</th>
            <td>US${initial_payment:,.2f}</td>
          </tr>
          <tr>
            <th>Monto del Prestamo:</th>
            <td>US${loan_amount:,.2f}</td>
          </tr>
          <tr>
            <th>Plazo del Prestamo (Meses):</th>
            <td>{months}</td>
          </tr>
          <tr>
            <th>Pago Mensual Aproximado:</th>
            <td>US${monthly_payment:,.2f}</td>
          </tr>
        </table>

        <!-- REAL ACTION LINK -->
        <p style="margin-top:24px;">
          <a class="cta" href="{approve_url}">Aceptar Oferta</a>
        </p>

        <div class="separator"></div>

        <p>
          Nuestro equipo esta listo para brindarle informacion adicional y acompanarle en cada paso del proceso.
          Muchas gracias por confiar en Farallon Punta Cana.
        </p>

        <img class="email-image" src="https://farallonpc.com/wp-content/uploads/2024/10/P1-1024x576.jpg" alt="Vista aerea del proyecto">
        <img class="email-image" src="https://farallonpc.com/wp-content/uploads/2024/10/P2.jpg" alt="Casa club del proyecto">
      </div>

      <div class="email-footer">
        <p>
          <a href="{base_url}/unsubscribe?user_id={user.id}">Cancelar suscripcion</a><br>
          Residencial Farallon Punta Cana, Edificio de Ventas, no. 1<br>
          Punta Cana, Republica Dominicana 23000<br>
          Tel/Whatsapp: <a href="https://wa.me/18495150111">+1 (849) 515-0111</a>
        </p>
        <p>2023 Farallon Punta Cana. Todos los derechos reservados.</p>
      </div>
    </div>
  </div>
</body>
</html>"""

    message = Mail(
        from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
        to_emails=user.email,
        subject="Oferta Formal - Farallon Residences Punta Cana",
        html_content=email_html
    )
    try:
        sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))
        response = sg.send(message)
        print("SendGrid response status_code:", response.status_code)
    except Exception as e:
        print(f"Error sending email: {e}")


@app.route('/download_pdf', methods=['GET'])
def download_pdf():
    user_id = request.args.get('user_id')
    if not user_id:
        flash("No se especific\xf3 el usuario.", "danger")  
        return redirect(url_for('kyc'))

    user = User.query.filter_by(id=user_id).first()
    if not user:
        flash("Usuario no encontrado.", "danger")
        return redirect(url_for('kyc'))

    form_data = {}  # You can prepopulate this if needed

    rendered = render_template("filled_form_pdf.html", user=user, form_data=form_data)
    pdf = weasyprint.HTML(string=rendered).write_pdf()

    response = make_response(pdf)
    response.headers['Content-Type'] = 'application/pdf'
    response.headers['Content-Disposition'] = 'attachment; filename="formulario_firmar.pdf"'
    return response

import os, base64, json
from flask import jsonify, abort
from sendgrid import SendGridAPIClient
from sendgrid.helpers.mail import (Mail, Attachment,
                                   FileContent, FileName,
                                   FileType, Disposition)

def _statement_pdf_bytes(asset_id: int) -> bytes:

    resp = download_statement(asset_id)   # <- existing Flask view
    # If download_statement raised, we never get here.
    return resp.get_data()                


@app.route("/email_statement/<int:asset_id>", methods=["POST"])
def email_statement(asset_id: int):
    asset = Asset.query.get_or_404(asset_id)
    owner = User.query.get_or_404(asset.owner_id)

    if not owner.email:
        return jsonify(error="Owner has no e-mail address"), 400

    try:
        pdf_bytes = _statement_pdf_bytes(asset_id)           # <- new helper

        encoded = base64.b64encode(pdf_bytes).decode()
        attachment = Attachment(
            FileContent(encoded),
            FileName(f"estado_cuenta_{asset_id}.pdf"),
            FileType("application/pdf"),
            Disposition("attachment")
        )

        sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))
        mail = Mail(
            from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
            to_emails=owner.email,
            subject="Estado de Cuenta - Farallon Punta Cana",
            html_content=(
                f"<p>Estimado(a) {owner.name},</p>"
                "<p>Adjunto encontrara su estado de cuenta en PDF.</p>"
                "<p>Saludos cordiales,<br>Farallon Punta Cana</p>"
            )
        )
        mail.attachment = attachment
        sg.send(mail)

        return jsonify(success=True)

    except Exception as exc:
        app.logger.error("[email_statement] %s", exc)
        return jsonify(error="Internal error"), 500


@app.route('/upload_signed_form', methods=['POST'])
def upload_signed_form():
    try:
        user_id = request.args.get('user_id')
        if not user_id:
            flash("No se especific\u00f3 el usuario.", "danger")
            return redirect(url_for('kyc'))

        user = User.query.filter_by(id=user_id).first()
        if not user:
            flash("Usuario no encontrado.", "danger")
            return redirect(url_for('kyc'))

        signed_file = request.files.get('signed_form')
        if not signed_file:
            flash("No se seleccion\u00f3 ning\u00fan archivo.", "danger")
            return redirect(url_for('kyc', user_id=user.id))

        # Use the UPLOAD_FOLDER defined in app.py (e.g., '/var/www/uploads')
        upload_folder = app.config.get('UPLOAD_FOLDER', '/var/www/uploads')
        os.makedirs(upload_folder, exist_ok=True)

        filename = secure_filename(signed_file.filename)
        file_path = os.path.join(upload_folder, filename)
        signed_file.save(file_path)

        # Save the file path to the kyc_url field
        user.kyc_url = file_path
        db.session.commit()
        notify_admins_kyc_uploaded(user)
        
        flash("Tu formulario firmado se ha subido con \u00e9xito y ya ha sido enviado a tu agente y nos pondremos en contacto contigo en breve.", "success")
        return redirect(url_for('kyc', user_id=user.id))

    except Exception as e:
        flash(f"Ocurri\u00f3 un error al subir el formulario firmado: {e}", "danger")
        return redirect(url_for('kyc'))

NEW_SYS_USER_SID     = "HXf80d2177fa37ee8324bfddcbefb37bac"  # template id
TWILIO_WHATSAPP_FROM = "whatsapp:+15166146044"

# ------------------------------------------------------------------
# constants  (put near other Twilio / SendGrid settings)
# ------------------------------------------------------------------
NEW_SYS_USER_SID     = "HX3f7ad18f140a8982c0de15063c66762d"
TWILIO_WHATSAPP_FROM = "whatsapp:+15166146044"

# ------------------------------------------------------------------
# helper
# ------------------------------------------------------------------
from sqlalchemy import func
from sendgrid import SendGridAPIClient
from sendgrid.helpers.mail import Mail

def notify_admins_new_system_user(new_user: "User") -> None:


    email_yes = func.json_unquote(
        func.json_extract(
            User.notifications,
            '$."New System User"."email"'
        )
    )
    wa_yes = func.json_unquote(
        func.json_extract(
            User.notifications,
            '$."New System User"."whatsapp"'
        )
    )

    admins = (
        User.query
        .filter(User.type.ilike("Admin"))
        .filter((email_yes == "YES") | (wa_yes == "YES"))
        .all()
    )
    print("DEBUG NSU: admins total", len(admins))

    if not admins:
        return

    sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))

    for adm in admins:
        flags = (adm.notifications or {}).get("New System User", {})
        send_email = flags.get("email") == "YES" and adm.email
        send_wa    = flags.get("whatsapp") == "YES" and adm.mobile and adm.mobile.startswith("+")

        print("  ADMIN", adm.id,
              "email_flag", flags.get("email"),
              "wa_flag", flags.get("whatsapp"),
              "email", adm.email,
              "mobile", adm.mobile)

        if send_email:
            html = (
                "<p>Se creo un nuevo usuario de sistema:</p>"
                "<ul>"
                f"<li>ID: {new_user.id}</li>"
                f"<li>Nombre: {new_user.name}</li>"
                f"<li>Tipo: {new_user.type}</li>"
                f"<li>Correo: {new_user.email}</li>"
                "</ul>"
            )
            try:
                sg.send(
                    Mail(
                        from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                        to_emails=[adm.email],
                        subject="Nuevo usuario de sistema",
                        html_content=html,
                    )
                )
                print("    email OK")
            except Exception as exc:
                print("    email ERR", exc)

        # -------------- WhatsApp ----------------
        if send_wa:
            try:
                msg = twilio_client.messages.create(
                    content_sid=NEW_SYS_USER_SID,
                    content_variables="{}",
                    from_=TWILIO_WHATSAPP_FROM,
                    to="whatsapp:" + adm.mobile.lstrip("whatsapp:")
                )
                print("    WA SID", msg.sid)
            except Exception as exc:
                print("    WA ERR", exc)

@app.route("/register", methods=["GET", "POST"])
def register():
    """
    Creates a new back-office user (Admin, Broker, Legal).
    If the current user is a Broker:
      - Only a PRIMARY broker (email == company.company_email) may create users.
      - New user is forced to type=Broker and inherits the broker's company.
    """

    # ------------------------------------------------------------------
    # Who is running this?
    # ------------------------------------------------------------------
    current_user_id = session.get("user_id")
    current_user_type = getattr(g, "user_type", None)
    current_company_id = None
    permissions = {}

    me = None
    if current_user_id:
        me = User.query.get(current_user_id)
        if me:
            current_company_id = me.company_id
            # access_permissions can be JSON string or dict
            ap = getattr(me, "access_permissions", {}) or {}
            if isinstance(ap, str):
                try:
                    permissions = json.loads(ap)
                except Exception:
                    permissions = {}
            elif isinstance(ap, dict):
                permissions = ap
            else:
                permissions = {}

    # ---------- helper: is this broker the primary contact? ----------
    def is_primary_broker(user: "User") -> bool:
        try:
            if not user or not user.company_id:
                return False
            company = BrokerCompany.query.get(user.company_id)
            ue = (user.email or "").strip().lower()
            ce = (getattr(company, "company_email", "") or "").strip().lower()
            return bool(company and ue == ce)
        except Exception:
            return False

    primary_broker = (current_user_type == "Broker") and is_primary_broker(me)

    # ==================================================================
    # POST  >>> create user
    # ==================================================================
    if request.method == "POST":
        print("[REG] <- POST /register")

        # ---------- broker server-side guard ----------
        if current_user_type == "Broker" and not primary_broker:
            flash("Solo el contacto principal de la empresa puede crear usuarios.", "danger")
            return redirect(url_for("register"))

        # ---------- grab form ----------
        name = request.form.get("name")
        email = request.form.get("email")
        password = request.form.get("password")
        user_type = request.form.get("type")
        firm_id = request.form.get("firm_name")
        phone = request.form.get("phone")
        mobile = request.form.get("mobile")
        id_number = request.form.get("id_number")
        address = request.form.get("address")
        city = request.form.get("city")
        province_state = request.form.get("province_state")
        zip_postal = request.form.get("zip_postal")

        print(f"[REG]  name={name!r} email={email!r} type={user_type!r}")

        # ---------- force broker context ----------
        if current_user_type == "Broker":
            user_type = "Broker"
            firm_id = current_company_id
            print(f"[REG]  caller is Broker - forcing user_type=Broker company={firm_id}")

        # ---------- sanity ----------
        if not (name and email and password and user_type):
            flash("Please fill out required fields.", "danger")
            print("[REG]  missing required fields -> redirect")
            return redirect(url_for("register"))

        status_label = {
            "Admin": "System Users - Admin",
            "Broker": "System Users - Broker",
            "Legal": "System Users - Legal",
        }.get(user_type, "System Users")

        hashed_pw = generate_password_hash(password, method="pbkdf2:sha256", salt_length=8)

        new_user = User(
            name=name,
            last_name=". ",
            email=email,
            password=hashed_pw,
            type=user_type,
            phone=phone,
            mobile=mobile,
            id_number=id_number,
            address=address,
            city=city,
            province_state=province_state,
            zip_postal=zip_postal,
            status=json.dumps({"status 0": status_label}),
        )

        # ---------- attach broker company ----------
        if user_type == "Broker" and firm_id:
            try:
                new_user.company_id = int(firm_id)
            except ValueError:
                flash("Invalid company selection.", "danger")
                print("[REG]  invalid company id -> redirect")
                return redirect(url_for("register"))

        # ---------- save user ----------
        try:
            db.session.add(new_user)
            db.session.commit()
            notify_admins_new_system_user(new_user)
            print(f"[REG]  DB commit ok  new id={new_user.id}")
        except Exception as e:
            db.session.rollback()
            print("[REG]  DB commit failed:", e)
            flash("Registration failed.", "danger")
            return redirect(url_for("register"))

        # ==================================================================
        # extra steps for BROKER accounts
        # ==================================================================
        if user_type == "Broker":
            # A) Broker WITH firm (existing company) -> simple PIN e-mail
            if firm_id:
                random_pin = random.randint(1000, 9999)
                new_user.pin = str(random_pin)
                new_user.document_pending = json.dumps({"Status 3": "Broker Contract Signed"})
                try:
                    db.session.commit()
                    print("[REG]  PIN stored in DB")
                except Exception as e:
                    db.session.rollback()
                    print("[REG]  PIN save error:", e)
                    flash("User created but PIN could not be saved.", "warning")
                    return redirect(url_for("system_users_list"))

                # Send PIN email
                try:
                    sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))
                    html_pin = (
                        "<!DOCTYPE html><html lang='es'><head><meta charset='UTF-8'></head><body>"
                        "<p>Hola {0},</p>"
                        "<p>Tu c&oacute;digo de verificaci&oacute;n es <strong>{1}</strong>.</p>"
                        "<p><a href='https://app.farallonpc.com/set_password?user_id={2}'>"
                        "Define tu contrase&ntilde;a</a></p>"
                        "</body></html>"
                    ).format(new_user.name, new_user.pin, new_user.id)

                    msg = Mail(
                        from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                        to_emails=new_user.email,
                        subject="Configura tu contrase&ntilde;a",
                        html_content=html_pin,
                    )
                    print(f"[REG]  sending PIN e-mail to {new_user.email}")
                    sg.send(msg)
                except Exception as e:
                    print("[REG]  SendGrid error:", e)
                    flash("User created but PIN e-mail failed.", "warning")

            # B) Broker WITHOUT firm -> generate contract doc & e-mail
            else:
                template_path = "/var/www/loan_app/static/documents/broker_1.docx"
                drafts_folder = "/var/www/loan_app/static/documents/drafts/"
                os.makedirs(drafts_folder, exist_ok=True)

                today = datetime.now()
                months_es = {1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril", 5: "Mayo",
                             6: "Junio", 7: "Julio", 8: "Agosto", 9: "Septiembre",
                             10: "Octubre", 11: "Noviembre", 12: "Diciembre"}
                days = str(today.day)
                month = months_es[today.month]
                year_num = str(today.year)
                year_words = {
                    "23": "veintitres", "24": "veinticuatro", "25": "veinticinco",
                    "26": "veintiseis", "27": "veintisiete", "28": "veintiocho",
                    "29": "veintinueve"
                }.get(year_num[-2:], year_num)

                full_addr = ", ".join(filter(None, [request.form.get("address"), request.form.get("city"),
                                                    request.form.get("province_state"), request.form.get("zip_postal")]))
                repl = {
                    "{name}": (name or "").upper(),
                    "{id}": (id_number or ""),
                    "{address}": full_addr,
                    "{days}": days,
                    "{month}": month,
                    "{year}": f"{year_words} ({year_num})",
                }

                # create docx
                try:
                    print("[REG]  generating broker contract .docx")
                    doc = Document(template_path)
                    for p in doc.paragraphs:
                        for k, v in repl.items():
                            if k in p.text:
                                for r in p.runs:
                                    r.text = r.text.replace(k, v)

                    filename = f"broker_contract_{new_user.id}_{today:%Y-%m-%d}.docx"
                    out_path = os.path.join(drafts_folder, filename)
                    doc.save(out_path)
                except Exception as e:
                    print("[REG]  contract generation error:", e)
                    flash("Contract document could not be generated.", "warning")
                    return redirect(url_for("system_users_list"))

                # email docx
                try:
                    sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))
                    html_contract = (
                        "<!DOCTYPE html><html lang='es'><head><meta charset='UTF-8'></head><body>"
                        "<p>Estimado(a) {0}, gracias por registrarte como Broker.</p>"
                        "<p>Adjuntamos tu contrato generado el d&iacute;a {1} de {2} de {3}.</p>"
                        "<p>Favor imprimirlo, firmarlo y subirlo usando el bot&oacute;n siguiente.</p>"
                        "<p><a href='https://app.farallonpc.com/upload_signed_broker?user_id={4}'>"
                        "Subir Contrato Firmado</a></p></body></html>"
                    ).format(name.upper(), days, month, year_num, new_user.id)

                    with open(out_path, "rb") as fp:
                        data_b64 = base64.b64encode(fp.read()).decode()

                    msg = Mail(
                        from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                        to_emails=new_user.email,
                        subject="Contrato Broker - Farallon Punta Cana",
                        html_content=html_contract,
                    )
                    msg.attachment = Attachment(
                        FileContent(data_b64),
                        FileName(filename),
                        FileType("application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
                        Disposition("attachment"),
                    )
                    print(f"[REG]  sending contract e-mail to {new_user.email}")
                    sg.send(msg)

                    new_user.document_pending = json.dumps({"Status 1": "Broker Contract Sent"})
                    db.session.commit()
                    print("[REG]  contract e-mail sent & flag saved")
                except Exception as e:
                    db.session.rollback()
                    print("[REG]  SendGrid contract mail error:", e)
                    flash("Contract e-mail failed.", "warning")

        flash("Registration successful!", "success")
        return redirect(url_for("system_users_list"))

    # ==================================================================
    # GET  >>> form data
    # ==================================================================
    print("[REG] -> GET /register")

    # Companies dropdown: admins see all; brokers see only their own company
    if current_user_type in ["Admin", "Legal", "Billing"]:
        broker_companies = BrokerCompany.query.order_by(BrokerCompany.company_name).all()
    elif current_user_type == "Broker" and current_company_id:
        broker_companies = BrokerCompany.query.filter_by(id=current_company_id).all()
    else:
        broker_companies = []

    # Tabs visibility:
    # - Admin/Legal/Billing: use permissions
    # - Broker primary contact: force show_agent_tab = True
    # - Broker non-primary: no tabs
    show_broker_tab = permissions.get("Create Brokers") == "YES"
    show_agent_tab = (permissions.get("Create Agents") == "YES") or primary_broker
    show_blank = not (show_broker_tab or show_agent_tab)

    print(f"[REG] show_broker_tab: {show_broker_tab}")
    print(f"[REG] show_agent_tab: {show_agent_tab} (primary_broker={primary_broker})")
    print(f"[REG] show_blank: {show_blank}")

    return render_template(
        "register.html",
        active_page="system_users",
        broker_companies=broker_companies,
        is_admin=(current_user_type == "Admin"),
        is_broker=(current_user_type == "Broker"),
        current_company_id=current_company_id,
        show_broker_tab=show_broker_tab,
        show_agent_tab=show_agent_tab,
        show_blank=show_blank,
    )

# ---------------------------------------------------------------------------
# /create_admin_users  (public admin-bootstrap)
# ---------------------------------------------------------------------------
@app.route("/create_admin_users", methods=["GET", "POST"])
def create_admin_users():
    """Two-step bootstrap:
       1) ask for PIN (hard-coded 1443)
       2) show minimal admin-registration form
    """
    PIN_CODE = "1443"

    # ------------------------------------------------------------------ PIN
    if request.method == "POST" and "pin_try" in request.form:
        if request.form.get("pin_try", "").strip() == PIN_CODE:
            session["admin_pin_ok"] = True
            return redirect(url_for("create_admin_users"))
        flash("Invalid PIN.", "danger")
        return redirect(url_for("create_admin_users"))

    # ------------------------------------------------------------ create user
    if request.method == "POST" and "email" in request.form:
        if not session.get("admin_pin_ok"):
            flash("PIN verification required.", "danger")
            return redirect(url_for("create_admin_users"))

        # fields
        name      = request.form.get("name", "").strip()
        last_name = request.form.get("last_name", "").strip()
        email     = request.form.get("email", "").strip()
        password  = request.form.get("password", "").strip()

        if not (name and last_name and email and password):
            flash("All fields are required.", "danger")
            return redirect(url_for("create_admin_users"))

        # create Admin user
        try:
            new_admin = User(
                name=name,
                last_name=last_name,
                email=email,
                password=generate_password_hash(password,
                                                method="pbkdf2:sha256",
                                                salt_length=8),
                type="Admin",
                status=json.dumps({"status 0": "System Users - Admin"}), 
            )
            db.session.add(new_admin)
            db.session.commit()

            # Log in the newly created Admin user
            session["user_id"] = new_admin.id  # Log the user in by setting their ID in the session
            session["user_type"] = new_admin.type  # Optionally, store user type if needed

            flash("Admin user created successfully and logged in!", "success")
            session.pop("admin_pin_ok", None)  # require PIN next time
            return redirect(url_for("dashboard"))  # Redirect to the dashboard or home page after login
        except Exception as exc:
            db.session.rollback()
            app.logger.error(f"[create_admin_users] DB error: {exc}")
            flash("Server error: could not create user.", "danger")
            return redirect(url_for("create_admin_users"))

    # ---------------------------------------------------------------- render
    return render_template(
        "create_admin_users.html",
        pin_ok=session.get("admin_pin_ok", False),
        active_page="system_users",
    )

NEW_BROKER_CO_SID   = "HX4d5a9328532e774663a6025e05b113ca"
TWILIO_WHATSAPP_FROM = "whatsapp:+15166146044"

from sqlalchemy import func
from sendgrid import SendGridAPIClient
from sendgrid.helpers.mail import Mail

def notify_admins_new_broker_company(broker_co: "BrokerCompany") -> None:
    """
    Alert Admins who opted in to the event "New Broker Company".
    """

    email_yes = func.json_unquote(
        func.json_extract(
            User.notifications,
            '$."New Broker Company"."email"'
        )
    )
    wa_yes = func.json_unquote(
        func.json_extract(
            User.notifications,
            '$."New Broker Company"."whatsapp"'
        )
    )

    admins = (
        User.query
        .filter(User.type.ilike("Admin"))
        .filter((email_yes == "YES") | (wa_yes == "YES"))
        .all()
    )
    if not admins:
        print("DEBUG NBC: no opted-in admins")
        return

    sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))

    for adm in admins:
        flags = (adm.notifications or {}).get("New Broker Company", {})
        send_email = flags.get("email") == "YES" and adm.email
        send_wa    = flags.get("whatsapp") == "YES" and adm.mobile and adm.mobile.startswith("+")

        if send_email:
            html = (
                "<p>Se registro una nueva empresa broker:</p>"
                "<ul>"
                f"<li>ID: {broker_co.id}</li>"
                f"<li>Nombre: {broker_co.company_name}</li>"
                f"<li>RNC: {broker_co.company_tax_id}</li>"
                "</ul>"
            )
            try:
                sg.send(
                    Mail(
                        from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                        to_emails=[adm.email],
                        subject="Nueva empresa broker",
                        html_content=html,
                    )
                )
                print("NBC e-mail OK ->", adm.email)
            except Exception as exc:
                print("NBC e-mail ERR ->", exc)

        if send_wa:
            try:
                msg = twilio_client.messages.create(
                    content_sid=NEW_BROKER_CO_SID,
                    content_variables="{}",
                    from_=TWILIO_WHATSAPP_FROM,
                    to="whatsapp:" + adm.mobile.lstrip("whatsapp:")
                )
                print("NBC WA SID", msg.sid, "->", adm.mobile)
            except Exception as exc:
                print("NBC WA ERR ->", exc)

# --------------------------------------------------------------------------
#  POST /add_broker_company   -- ASCII-only version
# --------------------------------------------------------------------------
@app.route("/add_broker_company", methods=["POST"])
def add_broker_company():
    """
    Creates the BrokerCompany plus its broker-admin user, generates the
    DOCX draft contract and e-mails it to the contact person.
    Fixes:
      * {name}/{address} always replaced, even when split across runs.
      * {name} = contact person for Independiente; company name otherwise.
      * out_path is always defined before the e-mail step.
    """

    # ---------- 1. form data ---------------------------------------------
    f = request.form.get
    forma          = f("forma")               # Independiente / Juridica
    company_name   = f("company_name")
    company_reg_no = f("company_reg_number")
    company_addr   = f("company_address")
    company_city   = f("company_city")
    company_state  = f("company_state")
    company_zip    = f("company_zip")
    contact_name   = f("company_contact_name")
    contact_email  = f("company_contact_email")
    contact_phone  = f("company_contact_phone")
    contact_mobile = f("company_contact_mobile")
    commission_rate                = f("commission_rate")
    assets_to_increase             = f("assets_to_increase")
    commission_rate_after_increase = f("commission_rate_after_increase")

    # ---------- 2. BrokerCompany -----------------------------------------
    try:
        new_company = BrokerCompany(
            forma          = forma,
            company_name   = company_name,
            company_reg_number = company_reg_no,
            company_address    = company_addr,
            company_city       = company_city,
            company_state      = company_state,
            company_zip        = company_zip,
            company_email      = contact_email,
            company_contact_name   = contact_name,
            company_contact_phone  = contact_phone,
            company_contact_mobile = contact_mobile,
            commission_rate              = commission_rate,
            assets_to_increase           = assets_to_increase,
            commission_rate_after_increase = commission_rate_after_increase,
        )
        db.session.add(new_company)
        db.session.commit()
    except Exception as exc:
        db.session.rollback()
        app.logger.error("[NBC] company create %s", exc)
        flash("Failed to create broker company.", "danger")
        return redirect(url_for("register"))

    # ---------- 3. broker admin user -------------------------------------
    first, *rest = (contact_name or "").split()
    temp_pw  = "".join(random.choices(string.ascii_letters + string.digits, k=16))
    hashed_pw = generate_password_hash(temp_pw)

    user = User.query.filter_by(email=contact_email).first() or User(email=contact_email)
    user.name, user.last_name = first, " ".join(rest)
    user.phone, user.mobile   = contact_phone, contact_mobile
    user.password             = hashed_pw
    user.type, user.broker_type, user.company_id = "Broker", "Admin", new_company.id
    user.status = '{"status 0": "System Users - Broker"}'
    db.session.add(user)

    try:
        db.session.commit()
        notify_admins_new_broker_company(new_company)
    except Exception as exc:
        db.session.rollback()
        app.logger.error("[NBC] broker user %s", exc)
        flash("Failed to create broker user.", "danger")
        return redirect(url_for("register"))

    app.logger.debug("Temp PW for %s  :  %s", user.email, temp_pw)

    # ---------- 4. DOCX draft -------------------------------------------
    template   = "/var/www/loan_app/static/documents/broker_1.docx"
    drafts_dir = "/var/www/loan_app/static/documents/drafts/"
    os.makedirs(drafts_dir, exist_ok=True)

    today     = datetime.utcnow()
    months_es = ["", "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
                 "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"]
    full_addr = ", ".join(filter(None, [company_addr, company_city, company_state, company_zip]))
    display_name = (contact_name if (forma or "").lower().startswith("indep")
                    else company_name or "").upper()

    replacements = {
        "{name}"   : display_name,
        "{id}"     : company_reg_no or "",
        "{address}": full_addr,
        "{days}"   : str(today.day),
        "{month}"  : months_es[today.month],
        "{year}"   : str(today.year),
    }

    def patch_paragraph(par):
        full = "".join(r.text for r in par.runs)
        upd  = full
        for k, v in replacements.items():
            upd = upd.replace(k, v)
        if upd != full:
            for r in par.runs:
                r.text = ""
            par.runs[0].text = upd

    try:
        from docx import Document
        doc = Document(template)
        for p in doc.paragraphs:
            patch_paragraph(p)
        for tbl in doc.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        patch_paragraph(p)
        fname    = f"company_contract_{new_company.id}_{today:%Y-%m-%d}.docx"
        out_path = os.path.join(drafts_dir, fname)
        doc.save(out_path)
        doc_ready = True
    except Exception as exc:
        app.logger.error("[NBC] DOCX generation %s", exc)
        flash("Contract draft could not be generated.", "warning")
        doc_ready = False
        out_path  = None

    email_html = f"""
    <!DOCTYPE html>
    <html lang="es">
    <head>
        <meta charset="UTF-8">
        <title>Welcome to Farall\u00f3n Punta Cana</title>
        <style>
            body {{
                font-family: Arial, sans-serif;
                background-color: #f8f9fa;
                color: #333;
                margin: 0;
                padding: 0;
            }}
            .email-container {{
                max-width: 650px;
                margin: 20px auto;
                background-color: #fff;
                padding: 20px;
                border-radius: 8px;
                box-shadow: 0 4px 10px rgba(0, 0, 0, 0.1);
            }}
            .email-header {{
                background-color: #133a55;
                color: #fff;
                padding: 15px;
                text-align: center;
                border-radius: 8px 8px 0 0;
            }}
            .email-body {{
                padding: 20px;
                line-height: 1.6;
            }}
            .email-body p {{
                margin-bottom: 15px;
            }}
            ol {{
                margin-left: 20px;
                padding-left: 10px;
            }}
            .cta-button {{
                background-color: #133a55;
                color: #fff !important;
                padding: 12px 25px;
                text-decoration: none;
                border-radius: 5px;
                display: inline-block;
                font-weight: bold;
                transition: background-color 0.3s;
            }}
            .cta-button:hover {{
                background-color: #0f2a3b;
            }}
            .footer {{
                text-align: center;
                margin-top: 20px;
                font-size: 0.9em;
                color: #777;
            }}
        </style>
    </head>
    <body>
        <div class="email-container">
            <div class="email-header">
                <h2>Farall\u00f3n Punta Cana</h2>
            </div>
            <div class="email-body">
                <p>Hola {contact_name},</p>
                <p>Tu compa\u00f1\u00eda, <strong>{company_name}</strong>, ha sido creada exitosamente como broker afiliado.</p>
                <p>Por favor completa los \u00faltimos pasos:</p>
                <ol>
                    <li>Imprime, firma y entrega la copia original a tu representante de Farall\u00f3n Punta Cana, SRL.</li>
                    <li>Haz clic en el bot\u00f3n aqu\u00ed abajo para subir los siguientes documentos:</li><br>
                    <strong>Personas Jur\u00eddicas (Empresas):</strong><br>
                     - Acta de RNC<br>
                     - Registro Mercantil<br>
                     - Copia de la C\u00e9dula del Gerente<br><br>
                    <strong>Personas F\u00edsicas (Empresas):</strong><br>
                     - Copia de la C\u00e9dula del Gerente<br>
                </ol>
                <p style="text-align:center;">
                    <a href="https://app.farallonpc.com/upload_contract_company?user_id={new_company.id}" class="cta-button">
                        Subir Documento(s)
                    </a>
                </p>
                <p>Quedamos atentos a tus consultas.</p>
            </div>
        </div>
    </body>
    </html>
    """


    try:
        sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))
        mail = Mail(
            from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
            to_emails=contact_email,
            subject="Bienvenido a Farallon Punta Cana",
            html_content=email_html,
        )
        if doc_ready and out_path:
            with open(out_path, "rb") as fh:
                enc = base64.b64encode(fh.read()).decode()
            mail.attachment = Attachment(
                FileContent(enc),
                FileName(os.path.basename(out_path)),
                FileType("application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
                Disposition("attachment"),
            )
        sg.send(mail)
    except Exception as exc:
        app.logger.error("[NBC] sendgrid %s", exc)
        flash("Contract email could not be sent.", "warning")

    # ---------- 6. done --------------------------------------------------
    flash("Broker company and user created successfully.", "success")
    return redirect(url_for("system_users_list"))


@app.route('/upload_signed_broker', methods=['GET', 'POST'])
def upload_signed_broker():
    if request.method == 'POST':
        user_id = request.args.get('user_id')
        if not user_id:
            flash("No se proporcion\xf3 ID de usuario.", "danger")
            return redirect(url_for('register'))

        user = User.query.get(user_id)
        if not user:
            flash("Usuario no encontrado.", "danger")
            return redirect(url_for('register'))

        if 'files[]' not in request.files:
            flash("No se seleccionaron archivos.", "danger")
            return redirect(request.url)

        files = request.files.getlist('files[]')
        uploaded_urls = json.loads(user.other_documents) if user.other_documents else []

        for file in files:
            if file and allowed_file(file.filename):
                filename = f"signed_contract_{user.id}_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{file.filename}"
                filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
                try:
                    file.save(filepath)
                    print(f"File saved: {filepath}")
                    uploaded_urls.append(f"/uploads/documents/{filename}")
                except Exception as e:
                    print(f"Error saving file {filename}: {e}")
                    flash(f"Error al guardar {file.filename}.", "warning")
            else:
                print(f"File {file.filename} not allowed or empty")
                flash(f"Archivo {file.filename} no permitido o vac\xedo.", "warning")

        # Update user's other_documents and document_pending
        try:
            user.other_documents = json.dumps(uploaded_urls)
            user.document_pending = json.dumps({"Status 2": "Broker Contract Uploaded"})
            db.session.commit()
            print(f"Updated user {user.id} other_documents: {user.other_documents}")
            print(f"Updated user {user.id} document_pending: {user.document_pending}")
        except Exception as e:
            db.session.rollback()
            print(f"Error updating user documents: {e}")
            flash("Error al guardar los documentos en la base de datos.", "danger")
            return redirect(request.url)

        # Return nicely designed success message
        success_html = f"""
        <!DOCTYPE html>
        <html lang="es">
        <head>
            <meta charset="UTF-8">
            <title>\xa1Gracias! - Farall\xf3n Punta Cana</title>
            <style>
                body {{ font-family: Arial, sans-serif; background-color: #f8f9fa; color: #333; margin: 0; padding: 0; display: flex; justify-content: center; align-items: center; height: 100vh; }}
                .success-container {{ max-width: 650px; padding: 30px; background-color: #ffffff; border-radius: 10px; box-shadow: 0 4px 8px rgba(0, 0, 0, 0.1); text-align: center; }}
                h2 {{ color: #133a55; font-size: 28px; margin-bottom: 20px; }}
                p {{ font-size: 16px; line-height: 1.6; margin-bottom: 20px; }}
                .icon {{ font-size: 50px; color: #133a55; margin-bottom: 20px; }}
            </style>
        </head>
        <body>
            <div class="success-container">
                <div class="icon">\u2713</div>
                <h2>\xa1Gracias!</h2>
                <p>Gracias por subir tu contrato firmado. Recibir\xe1s un correo electr\xf3nico con tus credenciales del sistema en breve.</p>
            </div>
        </body>
        </html>
        """
        return success_html

    # GET request: Render upload form with user name and last name
    user_id = request.args.get('user_id')
    if not user_id:
        flash("No se proporcion\xf3 ID de usuario.", "danger")
        return redirect(url_for('register'))

    user = User.query.get(user_id)
    if not user:
        flash("Usuario no encontrado.", "danger")
        return redirect(url_for('register'))

    return render_template('upload_signed_broker.html', name=user.name, last_name=user.last_name, user_id=user_id)

BROKER_CO_UPLOAD_SID  = "HXe4eb46863c9ab8a17a64c508c2570e27"
TWILIO_WHATSAPP_FROM  = "whatsapp:+15166146044"  # already defined earlier

from sqlalchemy import func
from sendgrid import SendGridAPIClient
from sendgrid.helpers.mail import Mail

def notify_admins_broker_docs_uploaded(broker_company: "BrokerCompany") -> None:


    email_yes = func.json_unquote(
        func.json_extract(
            User.notifications,
            '$."New Broker Contract Upload"."email"'
        )
    )
    wa_yes = func.json_unquote(
        func.json_extract(
            User.notifications,
            '$."New Broker Contract Upload"."whatsapp"'
        )
    )

    rows = (
        User.query
        .filter(User.type.ilike("Admin"))
        .filter(email_yes == "YES")
        .filter(wa_yes == "YES")
        .all()
    )
    admins = [
        a for a in rows
        if a.email and a.mobile and a.mobile.startswith("+")
    ]
    if not admins:
        print("DEBUG BCU: no opted-in admins")
        return

    sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))
    html_body = (
        "<p>El broker subio documentos firmados:</p>"
        "<ul>"
        f"<li>ID: {broker_company.id}</li>"
        f"<li>Nombre: {broker_company.company_name}</li>"
        "</ul>"
    )

    for adm in admins:
        try:
            sg.send(
                Mail(
                    from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                    to_emails=[adm.email],
                    subject="Documentos de broker cargados",
                    html_content=html_body,
                )
            )
            print("BCU email OK ->", adm.email)
        except Exception as exc:
            print("BCU email ERR ->", exc)

        # WhatsApp template
        try:
            msg = twilio_client.messages.create(
                content_sid=BROKER_CO_UPLOAD_SID,
                content_variables="{}",
                from_=TWILIO_WHATSAPP_FROM,
                to="whatsapp:" + adm.mobile.lstrip("whatsapp:")
            )
            print("BCU WA SID", msg.sid, "->", adm.mobile)
        except Exception as exc:
            print("BCU WA ERR ->", exc)

# ----  upload 3 docs for "Juridica" or only 1 for "Independente"  ----
@app.route("/upload_contract_company", methods=["GET", "POST"])
def upload_contract_company():
    # -----------------------------------------------------------------
    # 0. Helpers
    # -----------------------------------------------------------------
    def save_doc(file_obj, prefix, comp):
        """Save file and return its public URL (no non-ASCII chars)."""
        fn   = f"{prefix}_{comp.id}_{datetime.utcnow():%Y%m%d_%H%M%S}_{file_obj.filename}"
        path = os.path.join(app.config["UPLOAD_FOLDER"], fn)
        file_obj.save(path)
        return f"/uploads/{fn}"

    # -----------------------------------------------------------------
    # A. Resolve company (works for GET and POST)
    # -----------------------------------------------------------------
    cid_raw = request.args.get("user_id")
    if not cid_raw:
        flash("No se proporciono ID de la empresa.", "danger")
        return redirect(url_for("system_users_list"))
    try:
        cid = int(cid_raw)
    except ValueError:
        flash("ID de la empresa invalido.", "danger")
        return redirect(url_for("system_users_list"))

    company = BrokerCompany.query.get(cid)
    if not company:
        flash("Empresa no encontrada.", "danger")
        return redirect(url_for("system_users_list"))

    if request.method == "POST":
        forma = (company.forma or "").strip().title()  # "Juridica" / "Independente"

        # always present
        cedula_file = request.files.get("cedula_file")

        # only for Juridica
        registro_file = request.files.get("registro_file") if forma == "Juridica" else None
        acta_file     = request.files.get("acta_file")     if forma == "Juridica" else None

        uploaded_any = False

        # ---------- Registro Mercantil ----------
        if registro_file:
            if allowed_file(registro_file.filename):
                try:
                    company.registro_url = save_doc(registro_file, "registro", company)
                    uploaded_any = True
                except Exception as exc:
                    current_app.logger.error(f"[upload_contract_company] registro save: {exc}")
                    flash("Error al guardar registro mercantil.", "warning")
            else:
                flash("Archivo de registro mercantil no permitido.", "warning")

        # ---------- Acta ----------
        if acta_file:
            if allowed_file(acta_file.filename):
                try:
                    company.acta_url = save_doc(acta_file, "acta", company)
                    uploaded_any = True
                except Exception as exc:
                    current_app.logger.error(f"[upload_contract_company] acta save: {exc}")
                    flash("Error al guardar acta de RNC.", "warning")
            else:
                flash("Archivo de acta no permitido.", "warning")

        # ---------- Cedula (both formas) ----------
        if cedula_file:
            if allowed_file(cedula_file.filename):
                try:
                    company.cedula_url = save_doc(cedula_file, "cedula", company)
                    uploaded_any = True
                except Exception as exc:
                    current_app.logger.error(f"[upload_contract_company] cedula save: {exc}")
                    flash("Error al guardar cedula.", "warning")
            else:
                flash("Archivo de cedula no permitido.", "warning")
        else:
            flash("Debe subir la cedula.", "warning")

        # ---------- commit & success ----------
        if uploaded_any:
            try:
                db.session.commit()
                notify_admins_broker_docs_uploaded(company)
                return """
                <!DOCTYPE html><html lang="es"><head><meta charset="UTF-8">
                <title>Gracias</title></head><body style="font-family:Arial;
                background:#f8f9fa;display:flex;justify-content:center;
                align-items:center;height:100vh;">
                  <div style="background:#fff;padding:30px;border-radius:10px;
                              box-shadow:0 4px 8px rgba(0,0,0,.1);text-align:center">
                    <h2 style="color:#133a55">Gracias</h2>
                    <p>Los documentos se subieron con exito.<br>
                       Imprima, firme y haga llegar el contrato a Farallon Punta Cana
                       para activar su cuenta.</p>
                    <a href="/" style="display:inline-block;margin-top:15px;
                       padding:10px 20px;background:#133a55;color:#fff;
                       text-decoration:none;border-radius:5px;">
                       Volver al inicio
                    </a>
                  </div>
                </body></html>
                """
            except Exception as exc:
                db.session.rollback()
                current_app.logger.error(f"[upload_contract_company] DB commit: {exc}")
                flash("Error al guardar en la base de datos.", "danger")

        return redirect(url_for("system_users_list"))

    return render_template("upload_contract_company.html", company=company)

BROKER_COMPANY_APPROVED_SID = "HXec37d531ab3b749f177fe1df4c871718"
TWILIO_WHATSAPP_FROM        = "whatsapp:+15166146044"

# ------------------------------------------------------------------
# helper
# ------------------------------------------------------------------
from sqlalchemy import func
from sendgrid import SendGridAPIClient
from sendgrid.helpers.mail import Mail

def notify_admins_broker_company_approved(broker_company: "BrokerCompany") -> None:
    """
    Alert Admins whose JSON flags for
        "New Broker Contract Approved"
    are "email":"YES" AND "whatsapp":"YES".
    Both channels must be YES and valid.
    """

    email_yes = func.json_unquote(
        func.json_extract(
            User.notifications,
            '$."New Broker Contract Approved"."email"'
        )
    )
    wa_yes = func.json_unquote(
        func.json_extract(
            User.notifications,
            '$."New Broker Contract Approved"."whatsapp"'
        )
    )

    rows = (
        User.query
        .filter(User.type.ilike("Admin"))
        .filter(email_yes == "YES")
        .filter(wa_yes == "YES")
        .all()
    )
    admins = [
        a for a in rows
        if a.email and a.mobile and a.mobile.startswith("+")
    ]
    if not admins:
        print("DEBUG BCA: no opted-in admins")
        return

    sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))

    html_body = (
        "<p>Se aprobo el contrato del broker:</p>"
        "<ul>"
        f"<li>ID: {broker_company.id}</li>"
        f"<li>Nombre: {broker_company.company_name}</li>"
        "</ul>"
    )

    for adm in admins:
        try:
            sg.send(
                Mail(
                    from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                    to_emails=[adm.email],
                    subject="Contrato de broker aprobado",
                    html_content=html_body,
                )
            )
            print("BCA email OK ->", adm.email)
        except Exception as exc:
            print("BCA email ERR ->", exc)

        # WhatsApp template
        try:
            msg = twilio_client.messages.create(
                content_sid=BROKER_COMPANY_APPROVED_SID,
                content_variables="{}",
                from_=TWILIO_WHATSAPP_FROM,
                to="whatsapp:" + adm.mobile.lstrip("whatsapp:")
            )
            print("BCA WA SID", msg.sid, "->", adm.mobile)
        except Exception as exc:
            print("BCA WA ERR ->", exc)

@app.route("/confirm_company/<int:company_id>", methods=["GET", "POST"])
def confirm_company(company_id):
    company = BrokerCompany.query.get_or_404(company_id)

    if request.method == "POST":
        # 1) save the signed PDF and activate the company
        signed = request.files.get("contract_file")
        if not signed or not allowed_file(signed.filename):
            flash("PDF de contrato invalido o no subido.", "danger")
            return redirect(url_for("system_users_list"))

        fn   = f"signed_contract_{company.id}_{datetime.now():%Y%m%d_%H%M%S}_{signed.filename}"
        path = os.path.join(app.config["UPLOAD_FOLDER"], fn)
        try:
            signed.save(path)
            company.contract_url = f"/uploads/{fn}"
            company.is_active    = True
            db.session.commit()
            flash("Contrato subido y empresa ACTIVADA.", "success")
        except Exception as exc:
            db.session.rollback()
            app.logger.error("Error al guardar contrato: %s", exc)
            flash("Error al procesar el contrato.", "danger")
            return redirect(url_for("system_users_list"))

        # 2) broker user (company admin)
        broker_user = User.query.filter_by(
            company_id=company.id,
            email=company.company_email
        ).first()
        if not broker_user:
            app.logger.error("No broker user found for company %s", company.id)
            flash("Empresa activada, pero usuario broker no encontrado.", "warning")
            return redirect(url_for("system_users_list"))

        # 3) generate PIN
        broker_user.pin = str(random.randint(1000, 9999))
        broker_user.document_pending = '{"Status 3":"Broker Contract Signed"}'
        try:
            db.session.commit()
        except Exception as exc:
            db.session.rollback()
            app.logger.error("Error actualizando PIN: %s", exc)
            flash("Empresa activada, PIN no actualizado.", "warning")
            return redirect(url_for("system_users_list"))

        pwd_email = (
            "<!DOCTYPE html>"
            "<html lang=\"es\">"
            "<head>"
            "  <meta charset=\"UTF-8\">"
            "  <title>Crear tu Contrasena</title>"
            "  <style>"
            "    body{margin:0;padding:0;background:#f4f6f8;font-family:Arial,sans-serif;color:#333;}"
            "    .wrapper{max-width:640px;margin:20px auto;background:#fff;border-radius:8px;"
            "             box-shadow:0 4px 12px rgba(0,0,0,0.12);overflow:hidden;}"
            "    .hero{background:#133a55;background:linear-gradient(90deg,#133a55 0%,#1d567f 100%);"
            "          color:#fff;text-align:center;padding:30px 20px;}"
            "    .hero h1{margin:0;font-size:1.6rem;letter-spacing:0.5px;}"
            "    .content{padding:30px 25px;line-height:1.6;font-size:1rem;}"
            "    .pin{font-size:2rem;font-weight:bold;margin:10px 0;color:#133a55;}"
            "    .btn{display:inline-block;margin:20px 0;padding:14px 28px;font-size:1rem;"
            "         background:#133a55;color:#fff;text-decoration:none;border-radius:6px;}"
            "    .btn:hover{background:#0e2d40;}"
            "    .footer{background:#fafafa;text-align:center;padding:12px 8px;font-size:0.8rem;"
            "            color:#666;}"
            "  </style>"
            "</head>"
            "<body>"
              "<div class=\"wrapper\">"
                "<div class=\"hero\">"
                   "<h1>Farallon Punta Cana</h1>"
                "</div>"
                "<div class=\"content\">"
                  f"<p>Hola {broker_user.name},</p>"
                  f"<p>El Broker <strong>{company.company_name}</strong> ha sido activado.</p>"
                  "<p>Bienvenido al portal Farallon Punta Cana. Tu usuario es tu correo electronico.</p>"
                  "<p>Usa este c&#243;digo para crear tu contrase&#241;a:</p>"
                  f"<div class=\"pin\">{broker_user.pin}</div>"
                  "<p>"
                    "<a class=\"btn\" href=\"https://app.farallonpc.com/set_password?user_id="
                      + str(broker_user.id) +
                    "\">Crear contrase&#241;a</a>"
                  "</p>"
                  "<p>Si tienes preguntas, cont&#225;ctanos.</p>"
                "</div>"
                "<div class=\"footer\">"
                  "Farallon Punta Cana &middot; Sistema Autom&#225;tico"
                "</div>"
              "</div>"
            "</body>"
            "</html>"
        )


        try:
            sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))
            sg.send(
                Mail(
                    from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                    to_emails=broker_user.email,
                    subject="Crear tu Contrasena",
                    html_content=pwd_email,
                )
            )
        except Exception as exc:
            app.logger.error("PIN email error: %s", exc)
            flash("PIN no enviado al broker.", "warning")

        notify_admins_broker_company_approved(company)

        # 6) redirect
        return redirect(url_for("system_users_list"))

    # GET: show form
    return render_template("confirm_company.html", company=company)

# -------------------------------------------------------------------------
#  /broker_contract_signed/<user_id>   confirm signature + e-mail user & admin
# -------------------------------------------------------------------------
@app.route("/broker_contract_signed/<int:user_id>", methods=["POST"])
def broker_contract_signed(user_id):
    print(f"[DEBUG] Attempting to confirm broker contract signed for user ID: {user_id}")

    try:
        user = User.query.get(user_id)
        if not user:
            print(f"[DEBUG] User ID {user_id} not found")
            return jsonify({"error": "User not found"}), 404

        print(f"[DEBUG] Found user: {user.name} {user.last_name}, email: {user.email}")

        # -------------------------------------------------------------
        # 1) update status + generate PIN
        # -------------------------------------------------------------
        user.document_pending = json.dumps({"Status 3": "Broker Contract Signed"})
        user.pin = str(random.randint(1000, 9999))
        db.session.commit()
        print(f"[DEBUG] document_pending updated, PIN set to {user.pin}")

        # -------------------------------------------------------------
        # 2) build e-mail HTML (ASCII-only)
        # -------------------------------------------------------------
        email_html = f"""
        <!doctype html><html lang="es"><head><meta charset="utf-8">
        <title>Crear tu Contrasena</title></head>
        <body style="font-family:Segoe UI,Tahoma,Geneva,Verdana,sans-serif;
                     background:#f8f9fa;margin:0;padding:0">
          <table role="presentation" width="100%" cellpadding="0" cellspacing="0">
            <tr><td align="center">
              <table role="presentation" width="650" cellpadding="0" cellspacing="0"
                     style="background:#ffffff;border-radius:8px;
                            box-shadow:0 4px 12px rgba(0,0,0,.15);overflow:hidden">
                <tr><td align="center" style="background:#133a55;padding:20px">
                  <img src="https://app.farallonpc.com/static/img/logo.png"
                       alt="Farallon Punta Cana" style="max-height:60px">
                </td></tr>
                <tr><td style="padding:30px 20px;color:#333">
                  <h1 style="color:#133a55;font-size:1.4rem;
                             border-bottom:3px solid #335f7f;padding-bottom:10px">
                     Crear tu Contrasena
                  </h1>
                  <p>Hola {user.name} {user.last_name},<br><br>
                     Tu contrato de broker ha sido confirmado.<br>
                     Visita <strong>https://app.farallonpc.com</strong> y usa tu e-mail
                     como usuario.<br><br>
                     Tu codigo de verificacion es:<br>
                     <strong style="font-size:1.3rem">{user.pin}</strong>
                  </p>
                  <p style="text-align:center">
                    <a href="https://app.farallonpc.com/set_password?user_id={user.id}"
                       style="display:inline-block;padding:12px 30px;
                              background:#133a55;color:#ffffff;text-decoration:none;
                              font-weight:600;border-radius:5px">
                       Crear Contrasena
                    </a>
                  </p>
                </td></tr>
              </table>
            </td></tr>
          </table>
        </body></html>
        """

        # -------------------------------------------------------------
        # 3) send e-mail to broker
        # -------------------------------------------------------------
        message_user = Mail(
            from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
            to_emails=user.email,
            subject="Crear tu Contrasena - Farallon Punta Cana",
            html_content=email_html,
        )

        # -------------------------------------------------------------
        # 4) send notification to Admins
        # -------------------------------------------------------------
        admin_emails = [
            u.email for u in User.query.filter_by(type="Admin").all() if u.email
        ]
        message_admin = Mail(
            from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
            to_emails=admin_emails,
            subject="Nuevo broker confirmado",
            html_content=(
                f"<p>El broker <strong>{user.name} {user.last_name}</strong> "
                f"({user.email}) ha confirmado su contrato y ya cuenta con acceso."
                "</p>"
            ),
        )

        sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))
        sg.send(message_user)
        sg.send(message_admin)
        print("[DEBUG] Emails sent to broker and admin(s)")

        return jsonify({"success": "Broker contract confirmed as signed"}), 200

    except Exception as exc:
        db.session.rollback()
        print(f"[ERROR] Failed to confirm broker contract for user {user_id}: {exc}")
        return (
            jsonify(
                {"error": "Failed to confirm broker contract", "details": str(exc)}
            ),
            500,
        )

@app.route('/login', methods=['GET', 'POST'])
def login():
    print("[DEBUG] /login route accessed.")

    # Check if the user is already logged in
    if 'user_id' in session:
        print(f"[DEBUG] User already logged in with user_id={session['user_id']}. Redirecting to dashboard.")
        return redirect(url_for('dashboard'))  # Redirect to the dashboard if logged in

    if request.method == 'POST':
        print("[DEBUG] POST request received on /login.")

        # Gather form data
        email = request.form.get('email')
        password = request.form.get('password')

        print(f"[DEBUG] Received login attempt with email='{email}' and password={'***' if password else 'None'}.")

        # Basic validation
        if not email or not password:
            print("[DEBUG] Missing 'email' or 'password' in the form data.")
            flash("Email and password are required.", "danger")
            return redirect(url_for('login'))

        # Look up user by email
        user = User.query.filter_by(email=email).first()
        if not user:
            print(f"[DEBUG] No user found with email='{email}'.")
            flash("User not found.", "danger")
            return redirect(url_for('login'))

        # Log raw user data (excluding sensitive fields)
        print(f"[DEBUG] User found: {user.id}, Type: {user.type}")

        # Compare hashed password using check_password_hash
        if not check_password_hash(user.password, password):
            print("[DEBUG] Password mismatch.")
            flash("Invalid password.", "danger")
            return redirect(url_for('login'))

        # Log the user in via session
        session['user_id'] = user.id
        print(f"[DEBUG] Login successful for user_id={user.id}. Session updated.")

        flash("Login successful!", "success")

        # Check user type and redirect accordingly
        if user.type in ["Admin", "Legal", "Broker"]:
            print(f"[DEBUG] User type is {user.type}. Redirecting to dashboard.")
            return redirect(url_for('dashboard'))
        else:
            print(f"[DEBUG] User type is {user.type}. Redirecting to user dashboard.")
            return redirect(url_for('user_dashboard'))

    # If GET, render the login form
    print("[DEBUG] GET request on /login, rendering login.html.")
    return render_template('login.html')

def get_user_permissions(user_id=None):
    """
    Fetch all the permissions for the user from the access_permissions and menu_permissions columns.
    
    Arguments:
        user_id (int): The ID of the user. If None, it fetches the permissions of the current session user.

    Returns:
        dict: A dictionary containing both access and menu permissions for the user.
    """
    if user_id is None:
        user_id = session.get('user_id')

    if not user_id:
        return {}  # Return empty if no user is logged in

    viewer = User.query.get(user_id)
    if viewer is None:
        return {}  # Return empty if the user is not found

    # Combine both access_permissions and menu_permissions into a single dictionary
    user_permissions = {}
    
    # Access permissions are stored in JSON format
    access_permissions = viewer.access_permissions or {}
    menu_permissions = viewer.menu_permissions or {}
    
    user_permissions.update(access_permissions)
    user_permissions.update(menu_permissions)

    return user_permissions

@app.before_request
def load_user_and_permissions():
    print(f"[DEBUG] Running before_request for path: {request.path}")

    # Exempt certain routes like /login, /wipe_db, /create_admin_user, /create_admin_users
    exempt_routes = ['/login', '/wipe_db', '/create_admin_user', '/create_admin_users']
    if request.path in exempt_routes:
        print(f"[DEBUG] Exempting {request.path} from before_request.")
        return  # Skip the rest of the code in the before_request for these routes

    # Load user type and permissions (this part will be skipped for the exempted routes)
    user_id = session.get('user_id')
    if user_id:
        user = db.session.get(User, user_id)  # Blocking query
        if user:
            g.user_type = user.type
            print(f"[DEBUG] User ID {user_id} has type: {user.type}")
        else:
            g.user_type = None
            print(f"[DEBUG] User ID {user_id} not found")
    else:
        g.user_type = None
        print("[DEBUG] No user_id in session")
    
    # Load user permissions
    if user_id:
        viewer = User.query.get(user_id)
        if viewer is None:
            print("[DEBUG] User not found in permissions lookup.")
            return "User not found", 404

        # Retrieve all user permissions (access + menu)
        permissions = get_user_permissions(user_id)

        # Store permissions in the session for quick access in the templates or views
        session['user_permissions'] = permissions
        print(f"[DEBUG] Permissions loaded for user ID {user_id}.")

from sqlalchemy import func

@app.context_processor
def inject_menu_items():
    print("[DEBUG] Injecting menu_items via context processor")

    # Skip for /wipe_db, /login, /create_admin_user, and /create_admin_users routes
    if request.path in ['/wipe_db', '/login', '/create_admin_user', '/create_admin_users']:
        print(f"[DEBUG] Skipping menu injection for path: {request.path}")
        return dict(menu_items={})  # Explicitly return an empty dictionary for menu_items

    # Define menu items for all user types
    menu_items = {
        "dashboard": False,
        "customers": False,
        "system_users": False,
        "legal": False,
        "payments": False,
        "inventory": False,
        "calculator": False,
        "broker_payments": False,
    }

    user_type = getattr(g, "user_type", None)
    user_id = session.get("user_id")

    if user_id:
        user = User.query.get(user_id)
        if user:
            menu_permissions = user.menu_permissions  # Get the menu_permissions from the user
            
            # Debug print to check menu_permissions
            print(f"[DEBUG] User's menu_permissions: {menu_permissions}")

            # For Admin, Legal, and Billing users
            if user_type in ["Admin", "Legal", "Billing"]:
                if menu_permissions.get('View Dashboard') == 'YES':
                    menu_items["dashboard"] = True
                if menu_permissions.get('View Customers') == 'YES':
                    menu_items["customers"] = True
                if menu_permissions.get('View System Users') == 'YES':
                    menu_items["system_users"] = True
                if menu_permissions.get('View Legal') == 'YES':
                    menu_items["legal"] = True
                if menu_permissions.get('View Payments') == 'YES':
                    menu_items["payments"] = True
                if menu_permissions.get('View Commissions') == 'YES':
                    menu_items["broker_payments"] = True
                if menu_permissions.get('View Inventory') == 'YES':
                    menu_items["inventory"] = True
                if menu_permissions.get('View Calculator') == 'YES':
                    menu_items["calculator"] = True

            # For Broker users
            elif user_type == "Broker":
                menu_items.update(
                    dashboard=True,
                    customers=True,
                    inventory=True,
                    calculator=True,
                    broker_payments=True,
                )

                try:
                    broker_user = User.query.get(user_id)
                    if broker_user and broker_user.company_id:
                        company = BrokerCompany.query.get(broker_user.company_id)

                        if company and company.company_email.strip().lower() == broker_user.email.strip().lower():
                            menu_items["system_users"] = True
                            print(f"[DEBUG] Broker {broker_user.id} is primary contact; enabling system_users")
                        else:
                            print(f"[DEBUG] Broker {broker_user.id} NOT primary contact; system_users stays off")
                except Exception as e:
                    print(f"[DEBUG] Error while evaluating broker admin rights: {e!s}")

    # Return the menu items to the template context
    return dict(menu_items=menu_items)

# ----------------------------------------------------------------------
#  PDF: Estado de Cuenta  (styled statement **with receipt breakdown**)
# ----------------------------------------------------------------------
from datetime import datetime
from decimal   import Decimal, InvalidOperation
from collections import defaultdict
import json, re

from flask import (
    abort, make_response, render_template, request, session
)
from weasyprint import HTML


def _to_dec(val) -> Decimal:
    try:
        d = Decimal(str(val).replace(",", "").replace("US$", "").strip())
        return Decimal("0") if d.is_nan() else d
    except (InvalidOperation, ValueError, TypeError):
        return Decimal("0")


_digit_re = re.compile(r"\d+")

# helper to sort mixed payment-number strings  (SEP first, then INI, then PMT)
_ORDER = {"SEP": 0, "INI": 1, "PMT": 2}   # lower value = earlier in sort


def _pno_key(pno: str) -> tuple[int, int]:
    """
    Return a key so that payment numbers are ordered like this:

        SEP-001 < SEP-002 < INI-001 < INI-002 < PMT-001 < PMT-002 ...

    The tuple is:
        (prefix_rank, numeric_part)

    * prefix_rank : 0 for SEP, 1 for INI, 2 for PMT, 99 for anything else
    * numeric_part: the integer found inside the string (defaults to 0)

    Example:
        sorted(["PMT-10", "SEP-2", "INI-1"], key=_pno_key)
        -> ['SEP-2', 'INI-1', 'PMT-10']
    """
    import re

    pno_str = str(pno).strip().upper()
    prefix, number_txt = (pno_str.split("-", 1) + [""])[:2]
    number = int(re.search(r"\d+", number_txt or prefix).group(0)) if re.search(r"\d+", pno_str) else 0
    return (_ORDER.get(prefix, 99), number)


@app.route("/download_statement/<int:asset_id>")
def download_statement(asset_id: int):

    # ---------- std imports ----------
    from collections import defaultdict
    from datetime    import datetime
    from decimal     import Decimal, InvalidOperation
    import json, math
    from weasyprint  import HTML

    # ---------- objects & auth ----------
    asset   = Asset.query.get_or_404(asset_id)
    owner   = User.query.get(asset.owner_id) if asset.owner_id else None
    viewer  = User.query.get(session.get("user_id") or 0)
    if viewer is None or (
        viewer.type not in {"Admin", "Broker"} and viewer.id != asset.owner_id
    ):
        abort(403, "Not authorised")

    today = datetime.utcnow()

    # ---------- helpers ----------
    def _d(val) -> Decimal:
        try:
            d = Decimal(str(val).replace(",", "").replace("US$", "").strip())
            return Decimal("0") if d.is_nan() else d
        except (InvalidOperation, ValueError, TypeError):
            return Decimal("0")

    loan_amt     = _d(asset.loan_amount)
    capital_paid = _capital_paid(asset)
    capital_bal  = max(loan_amt - capital_paid, Decimal("0"))

    rows_all, schedule_by_pno = [], {}
    late_due_amount           = Decimal("0")

    for itm in asset.statement_of_accounts or []:
        cap   = _d(itm.get("due_payment_capital", itm.get("due_payment_amount", 0)))
        intg  = _d(itm.get("due_payment_interest", 0))
        base  = cap + intg
        fees  = sum(_d(f.get("fee", 0))
                    for f in itm.get("late_fee_days", [])
                    if f.get("exempto") != "yes")
        total = base + fees
        pno   = str(itm.get("payment_number"))
        due   = datetime.strptime(itm["due_payment_date"], "%Y-%m-%d")

        row = dict(
            payment_number   = pno,
            due_payment_date = itm["due_payment_date"],
            base_usd         = float(base),
            fee_usd          = float(fees),
            total_usd        = float(total),
            applied_usd      = 0.0,
            due_date_obj     = due,
            status_flag      = "Open",
        )
        rows_all.append(row)
        schedule_by_pno[pno] = row

    order_map = {"SEP": 0, "INI": 1, "PMT": 2}
    def pno_key(p):
        t, n = (p.split("-", 1) + ["0"])[:2]
        return order_map.get(t, 9), int(n) if n.isdigit() else 0

    applied_total = defaultdict(Decimal)
    late_applied  = defaultdict(Decimal)
    tmp_lines     = []  

    for rec in (UserPayment.query
                .filter_by(asset_id=asset_id)
                .order_by(UserPayment.payment_date_time)):
        if (rec.status or "").lower() == "rejected":  
            continue

        uof = rec.use_of_funds or {}
        if isinstance(uof, str):
            try:
                uof = json.loads(uof)
            except json.JSONDecodeError:
                uof = {}

        by_pno = defaultdict(lambda: {"base": Decimal("0"), "late": Decimal("0")})
        for raw_key, raw_val in uof.items():
            val = _d(raw_val); key = str(raw_key)
            if key.endswith("_late"):
                pno = key[:-5]
                by_pno[pno]["late"] += val
                late_applied[pno]   += val
            else:
                pno = key
                by_pno[pno]["base"] += val
                applied_total[pno]  += val

        flat = []
        for pno, b in sorted(by_pno.items(), key=lambda x: pno_key(x[0])):
            tot = b["base"] + b["late"]
            flat.append({
                "pno" : pno.zfill(3),
                "base": float(b["base"]),
                "late": float(b["late"]),
                "total": float(tot),
                "bal" : None,
            })
        tmp_lines.append((rec, flat))

    # ------------------------------------------------------------------
    # 3.  Update schedule rows (applied, late, flags)
    # ------------------------------------------------------------------
    for row in rows_all:
        pno     = row["payment_number"]
        total   = Decimal(str(row["total_usd"]))
        applied = applied_total[pno] + late_applied[pno]
        openbal = total - applied
        row["applied_usd"] = float(applied)

        row["status_flag"] = (
            "Paid"    if openbal <= 0
            else "Partial" if applied > 0
            else "Late"   if row["due_date_obj"] < today else "Open"
        )
        if row["status_flag"] == "Late":
            late_due_amount += openbal

    running_balance = capital_bal + late_due_amount

    # ------------------------------------------------------------------
    # 4.  Finish receipts (add running balance)
    # ------------------------------------------------------------------
    receipts_out = []
    for rec, lines in tmp_lines:
        for ln in lines:
            running_balance -= Decimal(str(ln["total"]))
            ln["bal"] = float(running_balance)

        receipts_out.append(dict(
            id       = rec.id,
            date     = rec.payment_date_time.strftime("%Y-%m-%d"),
            method   = rec.payment_method or "-",
            amount   = float(_d(rec.amount)),
            currency = rec.currency,
            lines    = lines,
        ))

    # ------------------------------------------------------------------
    # 5.  Prepare template vars & render
    # ------------------------------------------------------------------
    processed = sorted(
        [r for r in rows_all if r["due_date_obj"].date() <= today.date()],
        key=lambda r: r["due_date_obj"]
    )

    next_payment = None
    for r in sorted(rows_all, key=lambda r: r["due_date_obj"]):
        if r["status_flag"] in {"Open", "Partial"} and r["due_date_obj"] >= today:
            next_payment = {"date": r["due_payment_date"], "amount": r["total_usd"]}
            break

    info = dict(
        property_value   = asset.area * float(asset.price_per_meter or 0),
        initial_payment  = float(asset.initial_amount
                                 or asset.area * float(asset.price_per_meter or 0) * 0.20),
        loan_value       = float(loan_amt),
        capital_balance  = float(capital_bal),
        late_due_amount  = float(late_due_amount),
        next_payment     = next_payment,
        opening_balance  = float(capital_bal + late_due_amount),
    )

    html = render_template(
        "partials/statement_card.html",
        a                  = asset,
        owner              = owner,
        processed_payments = processed,
        receipts           = receipts_out,
        info               = info,
        generated_on       = today,
    )

    pdf_bytes = HTML(string=html, base_url=request.url_root).write_pdf()
    resp      = make_response(pdf_bytes)
    resp.headers["Content-Type"]        = "application/pdf"
    resp.headers["Content-Disposition"] = f"inline; filename=statement_asset_{asset_id}.pdf"
    resp.headers["Content-Length"]      = len(pdf_bytes)
    return resp



EPS   = Decimal("0.01")          # tolerance when comparing Decimals
XRATE = 63.40                    # USD -> DOP demo rate


# ----------------------------------------------------------------------
# helpers
# ----------------------------------------------------------------------
def _to_dec(val) -> Decimal:
    """Convert any value to Decimal; never NaN."""
    try:
        s = str(val).replace(",", "").replace("US$", "").strip()
        d = Decimal(s)
        return d if not d.is_nan() else Decimal("0")
    except (InvalidOperation, ValueError, TypeError):
        return Decimal("0")


def _receipt_dict(rec: "UserPayment", applied_sum: Decimal) -> dict:
    """Dict used by Jinja when rendering a receipt line."""
    return {
        "id"      : rec.id,
        "date"    : rec.payment_date_time.date().isoformat(),
        "amount"  : float(rec.amount),
        "currency": rec.currency,
        "method"  : rec.payment_method,
        "applied" : float(applied_sum),
        "memo"    : rec.memo or "",
        "url"     : rec.receipt_url,
    }


def _capital_paid(asset: "Asset") -> Decimal:
    """
    Determine capital already paid for the whole asset.

    Rule: money is applied in order
        1) late fees
        2) interest
        3) capital
    """
    # build use-of-funds map
    uof_map: dict[str, Decimal] = defaultdict(Decimal)
    for rec in (
        UserPayment.query
        .filter_by(asset_id=asset.id)
        .all()
    ):
        raw = rec.use_of_funds or {}
        used = raw if isinstance(raw, dict) else json.loads(raw)
        for pno, amt in used.items():
            uof_map[str(pno)] += _to_dec(amt)

    cap_paid = Decimal("0")
    for row in asset.statement_of_accounts or []:
        pno      = str(row.get("payment_number"))
        applied  = uof_map.get(pno, Decimal("0"))
        interest = _to_dec(row.get("due_payment_interest"))
        fees     = sum(
            _to_dec(f.get("fee"))
            for f in row.get("late_fee_days", [])
            if f.get("exempto") != "yes"
        )
        capital  = _to_dec(row.get("due_payment_capital"))

        # apply order: fees -> interest -> capital
        remaining = applied - fees - interest
        if remaining > 0:
            cap_paid += min(remaining, capital)

    return cap_paid


# ----------------------------------------------------------------------
# view
# ----------------------------------------------------------------------
@app.route("/user_dashboard")
def user_dashboard() -> Response:                       # type: ignore[name-defined]
    """Per-customer dashboard with statements, buckets, status bar."""
    # ------------- auth -------------
    uid = session.get("user_id")
    if not uid:
        flash("Please login first.", "danger")
        return redirect(url_for("login"))

    user: "User | None" = User.query.get(uid)
    if not user:
        flash("User not found.", "danger")
        return redirect(url_for("login"))

    # ------------- customer assets -------------
    raw_units = user.unit_numbers or []
    unit_numbers: list[int] = (
        [int(x) for x in raw_units.split(",")] if isinstance(raw_units, str)
        else [int(x) for x in raw_units]
    )

    today = datetime.utcnow()
    assets_info: list[dict] = []

    # ==================================================================
    for aid in unit_numbers:
        asset: "Asset | None" = Asset.query.get(aid)
        if not asset:
            continue

        # ---------- receipts ----------
        receipts = (
            UserPayment.query
            .filter_by(user_id=uid, asset_id=aid)
            .order_by(UserPayment.payment_date_time.desc())
            .all()
        )

        # map payment_number -> list[(date, amount)]
        uof_map: dict[str, list[tuple[datetime.date, Decimal]]] = defaultdict(list)
        for rec in receipts:
            raw  = rec.use_of_funds or {}
            used = raw if isinstance(raw, dict) else json.loads(raw)
            for pno, amt in used.items():
                uof_map[str(pno)].append(
                    (rec.payment_date_time.date(), _to_dec(amt))
                )

        # ---------- schedule rows (include FUTURE for next_payment) ----------
        rows_all: list[dict] = []
        for pay in (asset.statement_of_accounts or []):
            cap      = _to_dec(pay.get("due_payment_capital", "0"))
            interest = _to_dec(pay.get("due_payment_interest", "0"))
            base     = cap + interest
            fees     = sum(
                _to_dec(f.get("fee", "0"))
                for f in pay.get("late_fee_days", [])
                if f.get("exempto") != "yes"
            )
            total    = base + fees

            due_dt   = datetime.strptime(pay["due_payment_date"], "%Y-%m-%d")
            pno      = str(pay.get("payment_number"))
            applied  = sum(a for _, a in uof_map.get(pno, []))
            balance  = total - applied

            # status flag
            if balance <= 0:
                flag = "Paid"
            elif applied > 0:
                flag = "Partial"
            elif due_dt < today:
                flag = "Late"
            else:
                flag = "Open"

            pay_row = dict(pay)  # shallow copy
            pay_row.update(
                applied                 = float(applied),
                status_flag             = flag,
                paid_on_date            = (
                    max(d for d, _ in uof_map[pno]).isoformat()
                    if uof_map.get(pno) else ""
                ),
                fee_total_usd           = float(fees),
                payment_total_due       = float(total),
                payment_total_due_pesos = math.ceil(float(total) * XRATE),
                due_date_obj            = due_dt,
            )
            rows_all.append(pay_row)

        # rows shown: only past or today
        rows_to_show = [
            r for r in rows_all if r["due_date_obj"].date() <= today.date()
        ]
        rows_to_show.sort(key=lambda r: r["due_date_obj"], reverse=True)

        # ---------- status-bar numbers ----------
        loan_amt        = _to_dec(asset.loan_amount)
        capital_paid    = _capital_paid(asset)
        capital_balance = max(loan_amt - capital_paid, Decimal("0"))

        late_due_amount = sum(
            (_to_dec(r["payment_total_due"]) - _to_dec(r["applied"]))
            for r in rows_all               # include future if already late
            if r["status_flag"] == "Late"
        )

        next_payment = None
        for row in sorted(rows_all, key=lambda r: r["due_date_obj"]):
            if row["status_flag"] in {"Open", "Partial"} and row["due_date_obj"] >= today:
                next_payment = {
                    "date"  : row["due_payment_date"],
                    "amount": float(row["payment_total_due"]),
                }
                break

        # ---------- receipt buckets ----------
        buckets = {
            "pending" : [],
            "rejected": [],
            "approved": [],
            "partial" : [],
            "applied" : [],
        }
        for rec in receipts:
            applied_sum = sum(_to_dec(a) for a in (rec.use_of_funds or {}).values())
            st = (rec.status or "").lower()
            if st == "in review":
                buckets["pending"].append(_receipt_dict(rec, applied_sum))
            elif st == "rejected":
                buckets["rejected"].append(_receipt_dict(rec, applied_sum))
            elif st == "confirmed":
                diff = _to_dec(rec.amount) - applied_sum
                if diff.copy_abs() <= EPS:
                    buckets["applied"].append(_receipt_dict(rec, applied_sum))
                elif applied_sum <= EPS:
                    buckets["approved"].append(_receipt_dict(rec, applied_sum))
                else:
                    buckets["partial"].append(_receipt_dict(rec, applied_sum))
            else:
                buckets["applied"].append(_receipt_dict(rec, applied_sum))

        for lst in buckets.values():
            lst.sort(key=lambda r: r["date"], reverse=True)

        # ---------- totals ----------
        tot_base = sum(
            _to_dec(r["due_payment_capital"]) + _to_dec(r["due_payment_interest"])
            for r in rows_to_show
        )
        tot_fee  = sum(_to_dec(r["fee_total_usd"]) for r in rows_to_show)
        totals   = dict(
            base_usd  = float(tot_base),
            fees_usd  = float(tot_fee),
            total_usd = float(tot_base + tot_fee),
            base_rd   = math.ceil(float(tot_base) * XRATE),
            fees_rd   = math.ceil(float(tot_fee)  * XRATE),
            total_rd  = math.ceil(float(tot_base + tot_fee) * XRATE),
        )

        # ---------- asset-level numbers ----------
        prop_val        = asset.area * float(asset.price_per_meter or 0)
        initial_payment = float(asset.initial_amount or prop_val * 0.20)
        loan_val        = prop_val - initial_payment

        warn = ""
        late_rows = [r for r in rows_all if r["status_flag"] == "Late"]
        if late_rows:
            first = min(late_rows, key=lambda p: p["due_date_obj"])
            warn  = f"Your payment dated {first['due_payment_date']} is late."

        assets_info.append({
            "asset"              : asset,
            "processed_payments" : rows_to_show,
            "totals"             : totals,
            "warning"            : warn,
            "exchange_rate"      : XRATE,
            "property_value"     : prop_val,
            "initial_payment"    : initial_payment,
            "loan_value"         : loan_val,
            "next_payment"       : next_payment,
            "capital_balance"    : float(capital_balance),
            "late_due_amount"    : float(late_due_amount),

            # receipt buckets
            "pending_receipts"   : buckets["pending"],
            "rejected_receipts"  : buckets["rejected"],
            "approved_receipts"  : buckets["approved"],
            "partial_receipts"   : buckets["partial"],
            "applied_receipts"   : buckets["applied"],
        })

    # ------------------------------------------------------------------
    return render_template(
        "user_dashboard.html",
        user        = user,
        assets_info = assets_info,
        now         = datetime.utcnow(),
        math        = math,
    )



import re, requests
from bs4 import BeautifulSoup
from functools import lru_cache
from datetime import datetime, timedelta
from flask import jsonify

FLOAT_RE = re.compile(r"\d+(?:[.,]\d+)?")   # 57.45  or 57,45

def _nth_valid_number(text: str, n: int = 2) -> float:

    found = 0
    for m in FLOAT_RE.findall(text):
        try:
            val = float(m.replace(",", "."))
            if 0 < val < 1000:
                found += 1
                if found == n:
                    return val
        except ValueError:
            continue
    return 0.0

def usd_vendemos_quezada() -> float:

    try:
        html = requests.get("https://quezada.do/", timeout=6).text
        soup = BeautifulSoup(html, "html.parser")

        row = next((
            tag for tag in soup.select("div, tr, li")
            if tag and tag.find(string=re.compile(r"\bUSD\b", re.I))
                 and tag.find(string=re.compile(r"\bVendemos\b", re.I))
        ), None)

        if not row:
            raise ValueError("USD Vendemos row not found")

        rate = _nth_valid_number(row.get_text(" ", strip=True), n=2)
        if rate == 0.0:
            raise ValueError("no numeric rate found")

        return rate

    except Exception as exc:
        app.logger.error("[fx] scrape error: %s", exc)
        return 0.0



@lru_cache(maxsize=1)
def _cached_rate():
    return usd_vendemos_quezada(), datetime.utcnow()

@app.route("/api/fx_rate")
def api_fx_rate():
    rate, ts = _cached_rate()
    if datetime.utcnow() - ts > timedelta(minutes=5):
        _cached_rate.cache_clear()
        rate, ts = _cached_rate()        # refresh
    return jsonify(rate=rate)




def _safe_filename(prefix: str, ext: str) -> str:
    ts = int(time.time())
    return f"{prefix}_{ts}.{ext}"

def allowed_file(filename: str) -> bool:
    return (
        "." in filename
        and filename.rsplit(".", 1)[1].lower() in ("pdf", "png", "jpg", "jpeg")
    )

# ----------------------------------------------------------------------
#  UPLOAD PAYMENT RECEIPT  +  NOTIFY ADMINS
# ----------------------------------------------------------------------
@app.route("/upload_payment_receipts", methods=["POST"])
def upload_payment_receipts():
    """
    1. Save the uploaded receipt.
    2. Insert a UserPayment row with status='in review'.
    3. E-mail every Admin user so they know a new receipt is waiting.
    """
    from decimal import Decimal
    import os
    from sendgrid import SendGridAPIClient
    from sendgrid.helpers.mail import Mail

    # ---------- helper to build safe filenames ----------
    def _safe_filename(prefix: str, ext: str) -> str:
        ts = int(time.time())
        return f"{prefix}_{ts}.{ext}"

    def allowed_file(filename: str) -> bool:
        return (
            "." in filename
            and filename.rsplit(".", 1)[1].lower() in ("pdf", "png", "jpg", "jpeg")
        )

    # ---------- 1. auth ----------
    current_id = session.get("user_id")
    print(f"[UPLOAD] session user_id = {current_id}")
    if not current_id:
        return jsonify(error="Sesion expirada."), 401

    current_user = User.query.get_or_404(current_id)
    print(f"[UPLOAD] current_user = {current_user.id} ({current_user.type})")

    form_user_id = request.form.get("user_id", type=int)
    asset_id     = request.form.get("asset_id", type=int)
    print(f"[UPLOAD] form_user_id = {form_user_id}  asset_id = {asset_id}")

    # choose target user (admin can override)
    target_id = form_user_id if (current_user.type.lower() == "admin") else current_id
    if not target_id:
        return jsonify(error="Usuario destino no encontrado."), 404
    target_user = User.query.get_or_404(target_id)
    print(f"[UPLOAD] target_user OK  id={target_user.id}")

    # ---------- 2. form fields ----------
    try:
        payment_date = datetime.strptime(request.form["payment_date"], "%Y-%m-%d").date()
    except (KeyError, ValueError):
        return jsonify(error="Fecha de pago invalida."), 400
    currency   = request.form.get("currency", "USD").upper()
    amount     = Decimal(request.form.get("amount", "0"))
    pay_method = request.form.get("payment_method", "").strip()

    if currency not in ("USD", "RD"):
        return jsonify(error="Moneda invalida."), 400
    if amount <= 0:
        return jsonify(error="Monto invalido."), 400
    if pay_method not in ("Cash", "Check", "Local Wire", "International Wire"):
        return jsonify(error="Metodo de pago invalido."), 400

    # ---------- 3. file ----------
    if "receipt" not in request.files:
        return jsonify(error="Debe adjuntar el recibo."), 400
    f = request.files["receipt"]
    if f.filename == "" or not allowed_file(f.filename):
        return jsonify(error="Tipo de archivo no soportado."), 400

    ext       = f.filename.rsplit(".", 1)[1].lower()
    filename  = secure_filename(_safe_filename(f"recibo_{target_id}", ext))
    save_dir  = os.path.join(app.config["UPLOAD_FOLDER"], "payment_receipts")
    os.makedirs(save_dir, exist_ok=True)
    filepath  = os.path.join(save_dir, filename)
    f.save(filepath)

    receipt_url = url_for("uploads",
                          filename=f"payment_receipts/{filename}",
                          _external=True)

    # ---------- 4. ownership check ----------
    asset = Asset.query.get_or_404(asset_id)
    if str(asset.id) not in map(str, target_user.unit_numbers or []):
        return jsonify(error="Este prestamo no pertenece al usuario seleccionado."), 400

    # duplicate?
    dup = UserPayment.query.filter_by(
        user_id           = target_user.id,
        payment_date_time = datetime.combine(payment_date, datetime.min.time()),
        amount            = amount
    ).first()
    if dup:
        return jsonify(success=False,
                       message="Ya existe un pago con este monto en esa fecha."), 409

    # ---------- 5. insert ----------
    new_pay = UserPayment(
        user_id           = target_user.id,
        asset_id          = asset.id,
        payment_date_time = datetime.combine(payment_date, datetime.min.time()),
        currency          = currency,
        amount            = amount,
        payment_method    = pay_method,
        status            = "in review",
        receipt_url       = receipt_url,
        use_of_funds      = {}
    )
    db.session.add(new_pay)
    db.session.commit()
    print(f"[UPLOAD]   DB commit OK (UserPayment id={new_pay.id})")

    notify_admins_receipt_uploaded(new_pay, target_user, asset)

    # ---------- 7. done ----------
    print("[UPLOAD]   Finished OK")
    return jsonify(success=True,
                   message="Pago registrado. Queda en revision.",
                   receipt_url=receipt_url), 200


@app.delete("/delete_submitted_payment/<int:uid>/<int:pid>")
def delete_submitted_payment(uid: int, pid: int):
    # 1) Who is logged in?
    current_id = session.get("user_id")
    if not current_id:
        return jsonify(error="Session expired."), 401

    current_user = User.query.get(current_id)
    if not current_user:
        return jsonify(error="Logged user not found."), 404

    # 2) Permission check: owners can touch only their own; admins can touch all
    if current_user.type.lower() != "admin" and current_id != uid:
        return jsonify(error="Not authorized."), 403

    # 3) Locate payment row
    pay = UserPayment.query.filter_by(id=pid, user_id=uid).first()
    if pay is None:
        return jsonify(error="Payment record not found."), 404

    # 4) Delete file on disk if present
    if pay.receipt_url:
        parts = pay.receipt_url.split("/uploads/")
        if len(parts) == 2:
            file_path = os.path.join(app.config["UPLOAD_FOLDER"], parts[1])
            try:
                if os.path.exists(file_path):
                    os.remove(file_path)
                    app.logger.info("Deleted file: %s", file_path)
            except OSError as e:
                app.logger.warning("Could not delete file: %s", e)

    # 5) Delete DB row
    try:
        db.session.delete(pay)
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        app.logger.error("DB error when deleting payment: %s", e)
        return jsonify(error="Database error."), 500

    app.logger.info("Payment %s for user %s deleted.", pid, uid)
    return jsonify(success=True, message="Payment deleted successfully."), 200

# New endpoint to serve the uploaded payment receipt files
@app.route('/upload_payment_receipts_file/<path:filename>')
def upload_payment_receipts_file(filename):
    receipts_dir = app.config['UPLOAD_FOLDER']
    return send_from_directory(receipts_dir, filename)

# Set upload folder to uploads/documents (absolute path relative to app root)
app.config['UPLOAD_FOLDER'] = os.path.join(app.root_path, 'uploads', 'documents')
ALLOWED_EXTENSIONS = {'png', 'jpg', 'jpeg', 'pdf'}

def allowed_file(filename):
    is_allowed = '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS
    print(f"[DEBUG] Checking if file '{filename}' is allowed: {is_allowed}")
    return is_allowed


@app.route("/confirm_payment", methods=["POST"])
def confirm_payment():
    # --- 1. auth -------------------------------------------------
    uid = session.get("user_id")
    if not uid:
        flash("Please login first.", "danger")
        return redirect(url_for("login"))

    user = User.query.get(uid)
    if not user:
        flash("User not found.", "danger")
        return redirect(url_for("login"))

    # --- 2. required form data ----------------------------------
    asset_id = request.form.get("asset_id", type=int)
    if not asset_id:
        flash("Missing loan (asset) information.", "danger")
        return redirect(url_for("user_dashboard"))

    asset = Asset.query.get(asset_id)
    if (
        asset is None
        or str(asset.id) not in map(str, user.unit_numbers or [])
    ):
        flash("Loan not found for this user.", "danger")
        return redirect(url_for("user_dashboard"))

    # --- 3. locate next unpaid instalment -----------------------
    next_payment = None
    if asset.statement_of_accounts:
        unpaid = []
        for p in asset.statement_of_accounts:
            try:
                due_dt = datetime.strptime(p["due_payment_date"], "%Y-%m-%d")
                p["_due_dt"] = due_dt
                if not p.get("payment_status"):
                    unpaid.append(p)
            except Exception:
                continue
        if unpaid:
            unpaid.sort(key=lambda r: r["_due_dt"])
            next_payment = unpaid[0]

    if not next_payment:
        flash("No pending payment found for this loan.", "danger")
        return redirect(url_for("user_dashboard"))

    # --- 4. file validations ------------------------------------
    if "receipt" not in request.files:
        flash("No file part.", "danger")
        return redirect(url_for("user_dashboard"))

    f = request.files["receipt"]
    if f.filename == "":
        flash("No selected file.", "danger")
        return redirect(url_for("user_dashboard"))
    if not allowed_file(f.filename):
        flash("Invalid file type (PDF/JPG/PNG only).", "danger")
        return redirect(url_for("user_dashboard"))

    ext = f.filename.rsplit(".", 1)[1].lower()
    try:
        due_dt = datetime.strptime(next_payment["due_payment_date"], "%Y-%m-%d")
    except Exception:
        flash("Bad due-date format.", "danger")
        return redirect(url_for("user_dashboard"))
    formatted_dt = due_dt.strftime("%d-%m-%Y")

    base = f"{user.name.strip()} {user.last_name.strip()} {formatted_dt}"
    user_dir = os.path.join(app.config["UPLOAD_FOLDER"], f"user_{uid}")
    os.makedirs(user_dir, exist_ok=True)

    path = os.path.join(user_dir, f"{base}.{ext}")
    if os.path.exists(path):
        path = os.path.join(user_dir, f"{base}_{uuid.uuid4().hex}.{ext}")

    try:
        f.save(path)
    except Exception:
        flash("File upload failed.", "danger")
        return redirect(url_for("user_dashboard"))

    # --- 5. mark instalment paid --------------------------------
    next_payment["payment_status"] = True
    next_payment["paid_on_date"]   = datetime.utcnow().isoformat()
    next_payment["payment_method"] = "Portal upload"
    next_payment["receipt_url"]    = url_for(
        "uploads",
        filename=f"user_{uid}/{os.path.basename(path)}",
        _external=True,
    )

    # persist JSON on asset
    asset.statement_of_accounts = asset.statement_of_accounts
    flag_modified(asset, "statement_of_accounts")

    # --- 6. create UserPayment row ------------------------------
    pay_row = UserPayment(
        user_id           = uid,
        asset_id          = asset.id,                 #  NOT NULL
        payment_date_time = datetime.combine(due_dt, datetime.min.time()),
        currency          = "USD",
        amount            = Decimal(str(
                               next_payment.get("due_payment_amount", 0)
                           )),
        payment_method    = "Portal upload",
        status            = "confirmed",
        receipt_url       = next_payment["receipt_url"],
        use_of_funds      = {},                       # filled later by admin
    )

    try:
        db.session.add_all([asset, pay_row])
        db.session.commit()
    except Exception as exc:
        db.session.rollback()
        flash("Database error.", "danger")
        app.logger.error("[confirm_payment] DB error: %s", exc)
        return redirect(url_for("user_dashboard"))

    flash("Payment confirmation receipt uploaded successfully.", "success")
    return redirect(url_for("user_dashboard"))


@app.route('/other_documents')
def other_documents():
    app.logger.debug("[DEBUG] Starting other_documents endpoint")
    user_id = session.get('user_id')
    app.logger.debug(f"[DEBUG] User ID from session: {user_id}")
    if not user_id:
        abort(403, description="User not logged in.")
    
    user = User.query.get(user_id)
    if not user:
        abort(404, description="User not found.")

    documents = []
    app.logger.debug(f"[DEBUG] Processing statement_of_accounts for user {user_id}")
    if user.statement_of_accounts:
        for payment in user.statement_of_accounts:
            if payment.get("customer_payment_receipt"):
                # Calculate total late fees (ignoring fees marked as exempt)
                base = float(payment.get("due_payment_amount", 0))
                fee_total = 0.0
                if payment.get("late_fee_days"):
                    for fee in payment["late_fee_days"]:
                        fee_val = 0.0 if fee.get("exempto") == "yes" else float(fee.get("fee", 0))
                        fee_total += fee_val
                total_due = base + fee_total
                receipt = payment["customer_payment_receipt"]
                doc = {
                    "payment_number": payment.get("payment_number"),
                    "due_payment_date": payment.get("due_payment_date"),
                    "total_payment": "{:,.2f}".format(total_due),
                    "receipt_url": receipt.get("url"),
                    "receipt_status": receipt.get("status", "").lower()
                }
                documents.append(doc)
                app.logger.debug(f"[DEBUG] Found receipt for payment {payment.get('payment_number')}: {doc}")
    else:
        app.logger.debug("[DEBUG] No statement_of_accounts found for user.")

    try:
        documents.sort(key=lambda d: datetime.strptime(d["due_payment_date"], "%Y-%m-%d"))
        app.logger.debug("[DEBUG] Documents sorted successfully")
    except Exception as e:
        app.logger.debug(f"[DEBUG] Error sorting documents: {e}")
    app.logger.debug(f"[DEBUG] Final documents list: {documents}")

    return render_template("other_documents.html", documents=documents)

@app.route('/delete_document/<path:filename>', methods=['POST'])
def delete_document(filename):
    # Ensure user is logged in
    user_id = session.get('user_id')
    if not user_id:
        abort(403)
    # Build the path to the file within static/documents/user_{user_id}
    user_folder = os.path.join(app.config['UPLOAD_FOLDER'], f"user_{user_id}")
    file_path = os.path.join(user_folder, filename)
    print(f"[DEBUG] Deleting file: {file_path}")
    if os.path.exists(file_path):
        try:
            os.remove(file_path)
            flash("Document deleted successfully.", "success")
            print(f"[DEBUG] File {file_path} deleted.")
        except Exception as e:
            flash("Failed to delete document.", "danger")
            print(f"[DEBUG] Error deleting file: {e}")
    else:
        flash("Document not found.", "danger")
        print(f"[DEBUG] File {file_path} not found.")
    return redirect(url_for('other_documents'))

# Explicitly set the endpoint name 'uploads' for clarity
@app.route('/uploads/<path:filename>', endpoint='uploads')
def uploads(filename):
    uploads_path = os.path.join(app.root_path, 'uploads')
    print(f"[DEBUG] Serving file from uploads: {filename}")
    return send_from_directory(uploads_path, filename)

@app.route('/logout')
def logout():
    session.pop('user_id', None)
    flash("You have been logged out.", "success")
    return redirect(url_for('login'))

from datetime import datetime
from flask import render_template

import calendar
from flask import request

# ----------------------------------------------------------------------
#  DASHBOARD   (all loan metrics come from Asset + its schedule)
# ----------------------------------------------------------------------
from datetime import datetime
import calendar, json
from decimal import Decimal
from flask import render_template, redirect, url_for, session, request
# db, User, Asset, BrokerCompany already imported higher in the file

@app.route("/dashboard", methods=["GET"])
def dashboard():
    try:
        user_id = session.get("user_id")
        if not user_id:
            return redirect(url_for("login"))
        session["active_page"] = "dashboard"

        me = User.query.get(user_id)
        if not me:
            return "User not found", 404

        user_type   = (me.type or "").strip()
        broker_type = (me.broker_type or "").strip()
        company_id  = me.company_id
        firm_admin  = (user_type == "Broker" and broker_type.lower() == "admin")

        # non-admin / non-broker -> minimal page
        if user_type not in ("Admin", "Broker"):
            return render_template("dashboard.html", user_type=user_type)

        users_all   = User.query.all() or []
        assets_all  = Asset.query.filter(Asset.owner_id.isnot(None)).all()
        now         = datetime.utcnow()

        # ------------------------------------------------------------------
        # system-user strip (Admin only)
        total_sys = bro_cnt = adm_cnt = leg_cnt = 0
        if user_type == "Admin":
            for u in users_all:
                if u.type in ("Broker", "Admin", "Legal"):
                    total_sys += 1
                    if u.type == "Broker": bro_cnt += 1
                    elif u.type == "Admin": adm_cnt += 1
                    elif u.type == "Legal": leg_cnt += 1

        # ------------------------------------------------------------------
        # visible brokers for this viewer
        if user_type == "Admin":
            visible_brokers = [u.id for u in users_all if u.type == "Broker"]
        elif firm_admin and company_id:
            visible_brokers = [u.id for u in users_all
                               if u.type == "Broker" and u.company_id == company_id]
        else:
            visible_brokers = [user_id]

        # firm-admin extra counts
        company_admins = company_agents = None
        if firm_admin and company_id:
            brokers_same_co = [u for u in users_all
                               if u.type == "Broker" and u.company_id == company_id]
            company_admins = sum(1 for b in brokers_same_co
                                 if (b.broker_type or "").lower() == "admin")
            company_agents = len(brokers_same_co)

        # ------------------------------------------------------------------
        # funnel counters (loop USERS)
        total_customers = in_process = pending_sig = 0
        for u in users_all:
            if u.broker_id not in visible_brokers:
                continue
            try:
                st = json.loads(u.status) if u.status else {}
            except Exception:
                st = {}
            if not st:
                continue
            total_customers += 1
            if any(k in st for k in ("status 6", "status 7")):
                pending_sig += 1
            elif "status 8" not in st:
                in_process += 1

        # ------------------------------------------------------------------
        # date-range filter for Admin KPI strip
        if user_type == "Admin":
            s = request.args.get("start_date")
            e = request.args.get("end_date")
            try:
                filter_start = datetime.strptime(s, "%Y-%m-%d") if s else datetime(now.year, now.month, 1)
                filter_end   = datetime.strptime(e, "%Y-%m-%d") if e else datetime(
                               now.year, now.month, calendar.monthrange(now.year, now.month)[1])
            except Exception:
                filter_start = datetime(now.year, now.month, 1)
                filter_end   = datetime(now.year, now.month,
                                        calendar.monthrange(now.year, now.month)[1])
        else:
            filter_start = filter_end = None

        # ------------------------------------------------------------------
        # loan KPIs, late customers, payment metrics (loop ASSETS)
        total_loans = 0
        total_loan_amount = 0.0         # asset.amount (capital+interest only)
        total_balance     = 0.0         # capital+interest still unpaid
        payments_in_range = 0
        range_cap = range_int = range_total = 0.0
        late_customers = []
        recent_payments = []
        total_sales = total_comm = 0.0

        for asset in assets_all:
            sched = asset.statement_of_accounts or []
            if not sched:
                continue

            total_loans += 1
            loan_amt = float(asset.loan_amount or 0)          # capital+interest only
            total_loan_amount += loan_amt

            owner = User.query.get(asset.owner_id)
            if not owner:
                continue

            # outstanding balance: loan_amt minus principal+interest already applied
            applied_cap_int = 0.0
            oldest_overdue  = None

            for row in sched:
                cap  = float(row.get("due_payment_capital",  0))
                intr = float(row.get("due_payment_interest", 0))
                base = cap + intr                             # ignore fees

                applied = float(row.get("applied_amount", 0))
                applied_cap_int += min(applied, base)

                due_str  = row.get("due_payment_date")
                paid_str = row.get("paid_on_date")

                try:
                    due_dt  = datetime.strptime(due_str[:10], "%Y-%m-%d") if due_str else None
                except Exception:
                    due_dt = None
                try:
                    paid_dt = datetime.fromisoformat(paid_str) if paid_str else None
                except Exception:
                    paid_dt = None
                grp_dt = paid_dt or due_dt

                # admin KPI strip range
                if (user_type == "Admin" and grp_dt and filter_start and filter_end
                        and filter_start <= grp_dt <= filter_end):
                    payments_in_range += 1
                    range_cap   += cap
                    range_int   += intr
                    range_total += base

                # recent payments table
                if row.get("payment_status") and paid_dt:
                    recent_payments.append(dict(
                        user_id      = owner.id,
                        name         = owner.name,
                        last_name    = owner.last_name,
                        payment_date = paid_dt.strftime("%Y-%m-%d"),
                        amount       = f"{base:,.2f}",
                        method       = row.get("payment_method"),
                    ))

                # late detection
                if (not row.get("payment_status")) and due_dt and due_dt < now:
                    if oldest_overdue is None or due_dt < oldest_overdue:
                        oldest_overdue = due_dt

            balance = max(loan_amt - applied_cap_int, 0.0)
            total_balance += balance

            if user_type == "Admin" and oldest_overdue:
                late_customers.append(dict(
                    id              = owner.id,
                    name            = owner.name,
                    last_name       = owner.last_name,
                    email           = owner.email,
                    mobile          = owner.mobile,
                    balance         = f"{balance:,.2f}",
                    oldest_due_date = oldest_overdue.strftime("%Y-%m-%d"),
                ))

            # sales & commissions (admin sees all, brokers see their own)
            def buyer_visible(buyer):
                if user_type == "Admin":
                    return True
                if firm_admin:
                    return buyer.broker_id in visible_brokers
                return buyer.broker_id == user_id

            if buyer_visible(owner):
                pv = float(asset.area or 0) * float(asset.price_per_meter or 0)
                total_sales += pv
                rate = 0.0
                if owner.broker_id:
                    br_user = User.query.get(owner.broker_id)
                    if br_user and br_user.company_id:
                        co = BrokerCompany.query.get(br_user.company_id)
                        if co and co.commission_rate:
                            rate = float(co.commission_rate) / 100.0
                total_comm += pv * rate

        # sort / trim admin tables
        if user_type == "Admin":
            late_customers.sort(key=lambda c: c["oldest_due_date"])
            recent_payments.sort(key=lambda p: p["payment_date"], reverse=True)
            recent_payments = recent_payments[:20]

        average_loan_amount = (total_loan_amount / total_loans) if total_loans else 0.0
        average_commission_percent = ((total_comm / total_sales) * 100
                                      if total_sales else 0.0)

        ctx = dict(
            user_type                  = user_type,
            firm_admin                 = firm_admin,
            company_admins             = company_admins,
            company_agents             = company_agents,
            # system users (admin strip)
            total_system_users         = total_sys  if user_type == "Admin" else None,
            brokers_count              = bro_cnt    if user_type == "Admin" else None,
            admin_count                = adm_cnt    if user_type == "Admin" else None,
            legal_count                = leg_cnt    if user_type == "Admin" else None,
            # customer funnel
            total_customers            = total_customers,
            in_process_count           = in_process,
            pending_signature_count    = pending_sig,
            late_customers_count       = len(late_customers) if user_type == "Admin" else None,
            # loans
            total_loans                = total_loans,
            total_loan_amount          = f"${total_loan_amount:,.2f}",
            total_balance              = f"${total_balance:,.2f}"
                                         if user_type == "Admin" else None,
            average_loan_amount        = f"${average_loan_amount:,.2f}",
            # payment KPI strip (admin)
            payments_this_month        = payments_in_range if user_type == "Admin" else None,
            received_capital           = f"${range_cap:,.2f}"
                                         if user_type == "Admin" else None,
            received_interest          = f"${range_int:,.2f}"
                                         if user_type == "Admin" else None,
            received_this_month        = f"${range_total:,.2f}"
                                         if user_type == "Admin" else None,
            filter_start_date          = filter_start.strftime("%Y-%m-%d")
                                         if user_type == "Admin" else None,
            filter_end_date            = filter_end.strftime("%Y-%m-%d")
                                         if user_type == "Admin" else None,
            # sales / commissions
            total_sales                = f"${total_sales:,.2f}",
            average_commission_percent = f"{average_commission_percent:,.2f}",
            total_commissions          = f"${total_comm:,.2f}",
            # tables
            recent_payments            = recent_payments if user_type == "Admin" else [],
            late_customers_list        = late_customers  if user_type == "Admin" else [],
        )

        return render_template("dashboard.html", **ctx)

    except Exception as exc:
        print("[DASHBOARD ERROR]", exc)
        return "Error generating dashboard", 500





@app.route('/dashboard/sales_commissions_breakdown', methods=['GET'])
def sales_commissions_breakdown():
    """
    Returns an HTML snippet showing all sold assets with commission data.
    For each sale, it displays:
      - Asset info, Buyer info, Property value
      - Commission rate (based on old/new logic) and commission value
      - Total paid and due amounts (sourced from broker.broker_commissions)
    Admin users see the data grouped by broker name; Brokers see only their own sales.
    """
    try:
        user_id = session.get('user_id')
        if not user_id:
            return "<p>No session user. Please log in.</p>"
        user_type = g.user_type
        if user_type not in ['Admin', 'Broker']:
            return "<p>You are not authorized to see this data.</p>"

        # 1) Gather "sold" assets: asset.owner_id exists and buyer has non-empty statement_of_accounts.
        assets_with_owners = Asset.query.filter(Asset.owner_id.isnot(None)).all()
        sold_list = []
        for asset in assets_with_owners:
            buyer = User.query.get(asset.owner_id)
            if not buyer:
                continue
            if not buyer.statement_of_accounts or len(buyer.statement_of_accounts) == 0:
                continue
            # For Brokers, only include if buyer.broker_id equals the logged-in broker.
            if user_type == 'Broker' and buyer.broker_id != user_id:
                continue
            property_value = float(asset.area) * float(asset.price_per_meter)
            broker_id = None
            broker_name = "No Broker"
            created_at = buyer.created_at or datetime(1970, 1, 1)
            if buyer.broker_id:
                broker_user = User.query.get(buyer.broker_id)
                if broker_user:
                    broker_id = broker_user.id
                    broker_name = f"{broker_user.name} {broker_user.last_name}".strip()
            sold_list.append({
                "broker_id": broker_id,
                "broker_name": broker_name,
                "asset_id": asset.id,
                "category": asset.category,
                "sub_category": asset.sub_category,
                "sub_sub_category": asset.sub_sub_category,
                "address": asset.address,
                "area": asset.area,
                "price_per_meter": asset.price_per_meter,
                "property_value": property_value,
                "buyer_name": f"{buyer.name} {buyer.last_name}",
                "buyer_created_at": created_at
            })
        sold_list.sort(key=lambda x: x["buyer_created_at"])

        # 2) Compute commission rate per sale based on sale count per broker.
        broker_sale_count = defaultdict(int)
        for item in sold_list:
            br_id = item["broker_id"]
            if not br_id:
                item["commission_rate"] = 0.0
                item["commission_value"] = 0.0
                continue
            broker_user = User.query.get(br_id)
            if not broker_user or not broker_user.company_id:
                item["commission_rate"] = 0.0
                item["commission_value"] = 0.0
                continue
            company = BrokerCompany.query.get(broker_user.company_id)
            if not company:
                item["commission_rate"] = 0.0
                item["commission_value"] = 0.0
                continue
            broker_sale_count[br_id] += 1
            sale_number = broker_sale_count[br_id]
            if sale_number <= (company.assets_to_increase or 0):
                chosen_rate = float(company.commission_rate or 0.0)
            else:
                chosen_rate = float(company.commission_rate_after_increase or 0.0)
            comm_value = (chosen_rate / 100.0) * item["property_value"]
            item["commission_rate"] = chosen_rate
            item["commission_value"] = comm_value

            # 3) For each sale, sum up paid and due commission amounts from broker.broker_commissions.
            paid_amt = 0.0
            due_amt = 0.0
            broker_user = User.query.get(br_id)
            if broker_user and broker_user.broker_commissions and isinstance(broker_user.broker_commissions, list):
                for comm in broker_user.broker_commissions:
                    if str(comm.get("asset_id")) == str(item["asset_id"]):
                        try:
                            amt = float(comm.get("commission_allocated", 0))
                        except (TypeError, ValueError):
                            amt = 0.0
                        if comm.get("paid_on_date"):
                            paid_amt += amt
                        else:
                            due_amt += amt
            item["paid_commission"] = paid_amt
            item["due_commission"] = due_amt

        # 4) Build final HTML snippet.
        html_parts = []
        if user_type == 'Admin':
            # Group by broker_name.
            group_map = defaultdict(list)
            for rec in sold_list:
                group_map[rec["broker_name"]].append(rec)
            for broker_nm, items in group_map.items():
                html_parts.append(f"<h5 class='mt-3'>Broker: {broker_nm}</h5>")
                html_parts.append("""
                <table class="table table-bordered table-hover">
                  <thead class="table-dark">
                    <tr>
                      <th>Asset</th>
                      <th>Owner (Buyer)</th>
                      <th>Property Value</th>
                      <th>Commission Rate</th>
                      <th>Commission Value</th>
                      <th>Paid</th>
                      <th>Due</th>
                    </tr>
                  </thead>
                  <tbody>
                """)
                for it in items:
                    asset_label = (
                        f"{it['category']} / {it['sub_category']} / {it['sub_sub_category']} / {it['address']}"
                        f"<br>{it['area']} m2 @ US${it['price_per_meter']:.2f}"
                    )
                    row = f"""
                    <tr style="cursor:pointer;" onclick="openCommissionDetail({it['broker_id']}, {it['asset_id']})">
                      <td>{asset_label}</td>
                      <td>{it['buyer_name']}</td>
                      <td>US${it['property_value']:,.2f}</td>
                      <td>{it['commission_rate']:.2f}%</td>
                      <td><strong style="color: black;">US${it['commission_value']:,.2f}</strong></td>
                      <td><strong style="color: green;">US${it['paid_commission']:,.2f}</strong></td>
                      <td><strong style="color: orange;">US${it['due_commission']:,.2f}</strong></td>
                    </tr>
                    """
                    html_parts.append(row)
                html_parts.append("</tbody></table>")
        else:
            html_parts.append("<h5>Sales &amp; Commissions</h5>")
            html_parts.append("""
            <table class="table table-bordered table-hover">
              <thead class="table-dark">
                <tr>
                  <th>Asset</th>
                  <th>Owner (Buyer)</th>
                  <th>Property Value</th>
                  <th>Commission Rate</th>
                  <th>Commission Value</th>
                  <th>Paid</th>
                  <th>Due</th>
                </tr>
              </thead>
              <tbody>
            """)
            for it in sold_list:
                asset_label = (
                    f"{it['category']} / {it['sub_category']} / {it['sub_sub_category']} / {it['address']}"
                    f"<br>{it['area']} m2 @ US${it['price_per_meter']:.2f}"
                )
                row = f"""
                <tr style="cursor:pointer;" onclick="openCommissionDetail({it['broker_id']}, {it['asset_id']})">
                  <td>{asset_label}</td>
                  <td>{it['buyer_name']}</td>
                  <td>US${it['property_value']:,.2f}</td>
                  <td>{it['commission_rate']:.2f}%</td>
                  <td><strong style="color: black;">US${it['commission_value']:,.2f}</strong></td>
                  <td><strong style="color: green;">US${it['paid_commission']:,.2f}</strong></td>
                  <td><strong style="color: orange;">US${it['due_commission']:,.2f}</strong></td>
                </tr>
                """
                html_parts.append(row)
            html_parts.append("</tbody></table>")
        return "".join(html_parts)
    except Exception as e:
        return f"<p>Error generating sales_commissions_breakdown: {e}</p>"

@app.route('/dashboard/commission_detail/<int:broker_id>/<int:asset_id>', methods=['GET'])
def commission_detail(broker_id, asset_id):
    """
    Shows detailed commission info for a specific asset belonging to a broker.
    Displays the asset info, property value, and for each commission line:
      - Payment Number with a header badge that is determined as follows:
           * If a payment to the broker was made (i.e. entry has "paid_on_date"), the header shows PAID (in green).
           * Otherwise, it shows DUE (in orange).
      - Commission Amount
      - Date:
           * For INITIAL payments:
                 - If a broker payment was made, show "Customer PAID on [paid_on_date] (Initial Payment)".
                 - Otherwise, show "DUE on Customer Initial Payment" (in orange).
           * For other payments:
                 - First, attempt to match the payment number (formatted as PMT-XXX) against the buyer's statement_of_accounts.
                 - If a match is found, use the helper function to get the date text.
                 - Then, if a broker payment exists (i.e. "paid_on_date" exists on the commission entry), override the date text to show "Customer PAID on [paid_on_date]".
                 - If no match is found, display "No specific date".
    """
    try:
        user_id = session.get('user_id')
        if not user_id:
            return "<p>Please log in first.</p>"
        user_type = g.user_type
        if user_type not in ['Admin', 'Broker']:
            return "<p>Unauthorized user type.</p>"
        if user_type == 'Broker' and user_id != broker_id:
            return "<p>You cannot view another broker's data.</p>"

        broker = User.query.get(broker_id)
        if not broker:
            return f"<p>No broker found with ID {broker_id}</p>"
        asset = Asset.query.get(asset_id)
        if not asset:
            return f"<p>No asset found with ID {asset_id}</p>"

        asset_title = f"{asset.category} | {asset.sub_category} | {asset.sub_sub_category} | {asset.address}"
        property_value = float(asset.area) * float(asset.price_per_meter)

        # Build a mapping of buyer payments from the buyer's statement_of_accounts.
        buyer = User.query.get(asset.owner_id)
        buyer_payments = {}
        if buyer and buyer.statement_of_accounts:
            for payment in buyer.statement_of_accounts:
                pmt_num = payment.get("payment_number")
                if pmt_num:
                    buyer_payments[pmt_num] = payment

        if not broker.broker_commissions or not isinstance(broker.broker_commissions, list):
            return f"<p>No commission data for broker {broker_id}.</p>"

        matched_entries = [entry for entry in broker.broker_commissions if str(entry.get("asset_id")) == str(asset_id)]
        if not matched_entries:
            return f"<p>No commission lines found for asset_id {asset_id} in broker ID {broker_id}.</p>"

        # Helper function for dynamic date display using buyer's payment info.
        def get_payment_status(payment_info):
            due_date_str = payment_info.get("due_payment_date", "N/A")
            paid_on_date_str = payment_info.get("paid_on_date")
            if not paid_on_date_str:
                badge = "<strong><span style='color: orange;'>DUE</span></strong>"
                text = f"Due on Customer Payment Expected on <strong><span style='color: orange;'>{due_date_str}</span></strong>"
            else:
                try:
                    d_due = datetime.strptime(due_date_str, "%Y-%m-%d")
                except Exception:
                    d_due = None
                try:
                    d_paid = datetime.fromisoformat(paid_on_date_str)
                except Exception:
                    d_paid = None
                if d_due and d_paid:
                    if d_paid < d_due:
                        badge = "<strong><span style='color: green;'>PAID</span></strong>"
                        timing = "<strong><span style='color: green;'>early</span></strong>"
                    elif d_paid == d_due:
                        badge = "<strong><span style='color: green;'>PAID</span></strong>"
                        timing = "<strong><span style='color: green;'>on time</span></strong>"
                    else:
                        badge = "<strong><span style='color: red;'>LATE</span></strong>"
                        timing = "<strong><span style='color: red;'>late</span></strong>"
                else:
                    badge = "<strong><span style='color: green;'>PAID</span></strong>"
                    timing = ""
                text = (f"Customer {badge} on <strong><span style='color: green;'>{paid_on_date_str[:10]}</span></strong> "
                        f"({timing}, due on <strong><span style='color: orange;'>{due_date_str}</span></strong>)")
            return badge, text

        html_parts = []
        html_parts.append(f"<h5>Commission Details for {asset_title}</h5>")
        html_parts.append(f"<p><strong>Property Value:</strong> US${property_value:,.2f}</p>")
        grand_total = 0.0

        for entry in matched_entries:
            pmt_num = entry.get("pmt_number") or "N/A"
            try:
                c_alloc = float(entry.get("commission_allocated", 0))
            except Exception:
                c_alloc = 0.0
            note = entry.get("note", "")
            grand_total += c_alloc

            # Determine header badge based solely on whether a broker payment exists.
            if entry.get("paid_on_date"):
                header_badge = "<strong><span style='color: green;'>PAID</span></strong>"
            else:
                header_badge = "<strong><span style='color: orange;'>DUE</span></strong>"

            # Determine the date display.
            if pmt_num == "INITIAL":
                if entry.get("paid_on_date"):
                    paid_date = entry.get("paid_on_date")[:10]
                    due_date_display = f"Customer PAID on <strong><span style='color: green;'>{paid_date}</span></strong> (Initial Payment)"
                else:
                    due_date_display = "<strong><span style='color: orange;'>DUE</span></strong> on Customer Initial Payment"
            else:
                # Format payment number for matching buyer's statement_of_accounts.
                try:
                    pmt_int = int(pmt_num)
                    formatted_pmt = f"PMT-{pmt_int:03d}"
                except Exception:
                    formatted_pmt = pmt_num
                payment_info = buyer_payments.get(formatted_pmt)
                if payment_info:
                    # Use the helper function to get the date text.
                    _, due_date_text = get_payment_status(payment_info)
                    due_date_display = due_date_text
                else:
                    due_date_display = "No specific date"
                # If a broker payment exists, override the date display.
                if entry.get("paid_on_date"):
                    paid_date = entry.get("paid_on_date")[:10]
                    due_date_display = f"Customer PAID on <strong><span style='color: green;'>{paid_date}</span></strong>"

            line_html = f"""
            <div class="card mb-2">
              <div class="card-header bg-light">
                Payment Number: {pmt_num} - {header_badge}
              </div>
              <div class="card-body">
                <p><strong>Commission Amount:</strong> US${c_alloc:,.2f}</p>
                <p><strong>Date:</strong> {due_date_display}</p>
            """
            if note:
                line_html += f"<p><em>{note}</em></p>"
            line_html += "</div></div>"
            html_parts.append(line_html)

            # Process any sub-lines if present.
            schedule = entry.get("commission_schedule")
            if schedule and isinstance(schedule, list):
                for s in schedule:
                    s_pmt = s.get("pmt_number", "N/A")
                    try:
                        s_amt = float(s.get("commission_amount", 0.0))
                    except Exception:
                        s_amt = 0.0
                    s_due = s.get("due_date", "No date")
                    grand_total += s_amt
                    sub_badge = "<strong><span style='color: orange;'>DUE</span></strong>"
                    sub_html = f"""
                    <div class="card mb-2 ms-3">
                      <div class="card-header bg-light">
                        Sub-payment: {s_pmt} - {sub_badge}
                      </div>
                      <div class="card-body">
                        <p><strong>Commission:</strong> US${s_amt:,.2f}</p>
                        <p><strong>Date:</strong> Due on Customer Payment Expected on <strong><span style='color: orange;'>{s_due}</span></strong></p>
                      </div>
                    </div>
                    """
                    html_parts.append(sub_html)
        html_parts.append(f"<hr><p><strong>Total Commission Allocated:</strong> US${grand_total:,.2f}</p>")
        return "".join(html_parts)
    except Exception as e:
        return f"<p>Error displaying commission details: {e}</p>"

@app.route("/dashboard/payment_metrics", methods=["GET"])
def payment_metrics():
    try:
        now = datetime.utcnow()
        sd  = request.args.get("start_date")
        ed  = request.args.get("end_date")

        if sd and ed:
            try:
                start_dt = datetime.strptime(sd, "%Y-%m-%d")
                end_dt   = datetime.strptime(ed, "%Y-%m-%d")
            except Exception:
                start_dt = datetime(now.year, now.month, 1)
                last     = calendar.monthrange(now.year, now.month)[1]
                end_dt   = datetime(now.year, now.month, last)
        else:
            start_dt = datetime(now.year, now.month, 1)
            last     = calendar.monthrange(now.year, now.month)[1]
            end_dt   = datetime(now.year, now.month, last)

        def alloc_breakdown(asset, pno, alloc_amt):
            """
            Given an asset, payment_number, and allocated amount, return a
            tuple (cap, int, fee) representing how that allocation should be
            split. Uses the ratio in the SOA row. Falls back to putting the
            whole amount into capital if the row is missing/bad.
            """
            soa_row = next(
                (r for r in (asset.statement_of_accounts or [])
                 if r.get("payment_number") == pno),
                None
            )
            if not soa_row:
                return alloc_amt, Decimal("0"), Decimal("0")

            try:
                cap_due  = Decimal(str(soa_row.get("due_payment_capital", 0)))
                int_due  = Decimal(str(soa_row.get("due_payment_interest", 0)))
                fee_due  = sum(
                    Decimal(str(f.get("fee", 0)))
                    for f in soa_row.get("late_fee_days", [])
                    if f.get("exempto") != "yes"
                )
                total_due = cap_due + int_due + fee_due
                if total_due <= 0:
                    raise ValueError
            except Exception:
                return alloc_amt, Decimal("0"), Decimal("0")

            ratio_cap = cap_due / total_due
            ratio_int = int_due / total_due
            ratio_fee = fee_due / total_due

            cap  = alloc_amt * ratio_cap
            intr = alloc_amt * ratio_int
            fee  = alloc_amt * ratio_fee
            return cap, intr, fee

        q_receipts = (
            UserPayment.query
            .filter(UserPayment.payment_date_time >= start_dt)
            .filter(UserPayment.payment_date_time <= end_dt)
            .all()
        )

        payments_this_range   = len(q_receipts)
        total_cap   = Decimal("0")
        total_int   = Decimal("0")
        total_fees  = Decimal("0")

        for rcpt in q_receipts:
            uof = rcpt.use_of_funds or {}
            if isinstance(uof, str):
                try:
                    uof = json.loads(uof)
                except Exception:
                    uof = {}

            asset = Asset.query.get(rcpt.asset_id)  # Get the Asset using asset_id from user_payment
            if not asset:
                continue  # Skip if no asset is found for this user_payment

            for pno, raw_amt in uof.items():
                try:
                    alloc_amt = Decimal(str(raw_amt))
                except Exception:
                    continue
                cap, intr, fee = alloc_breakdown(asset, pno, alloc_amt)  # Use asset's statement_of_accounts
                total_cap  += cap
                total_int  += intr
                total_fees += fee

        total_received = total_cap + total_int + total_fees

        data = {
            "payments_this_range": payments_this_range,
            "received_capital"   : f"${total_cap:,.2f}",
            "received_interest"  : f"${total_int:,.2f}",
            "received_late_fees" : f"${total_fees:,.2f}",
            "received_this_range": f"${total_received:,.2f}",
        }
        return jsonify(data)

    except Exception as e:
        print("payment_metrics error:", e)
        return jsonify({"error": str(e)}), 500

@app.route('/late_customers', methods=['GET'])
def late_customers_list():
    try:
        now = datetime.utcnow()
        users = User.query.all() or []
        late_customers_data = []

        for user in users:
            # Exclude system users
            if user.type in ["Broker", "Legal", "Admin"]:
                continue

            # Extract asset_ids from the unit_numbers field
            unit_ids = [int(id_str) for id_str in user.unit_numbers.split(",") if id_str.isdigit()]
            if not unit_ids:
                continue

            overdue_dates = []
            for asset_id in unit_ids:
                asset = Asset.query.get(asset_id)
                if not asset:
                    continue
                
                # Check statement_of_accounts for this asset
                statement = asset.statement_of_accounts or []
                for payment in statement:
                    due_date_str = payment.get("due_payment_date")
                    payment_status = payment.get("payment_status", False)
                    if due_date_str and not payment_status:
                        try:
                            due_date = datetime.fromisoformat(due_date_str)
                            if due_date < now:
                                overdue_dates.append(due_date)
                        except Exception:
                            continue

            if overdue_dates:
                oldest_due_date = min(overdue_dates)
                days_late = (now - oldest_due_date).days
                late_customers_data.append({
                    "id": user.id,
                    "name": user.name or "N/A",
                    "last_name": user.last_name or "",
                    "mobile": user.mobile or "N/A",
                    "email": user.email or "N/A",
                    "oldest_due_date": oldest_due_date.strftime("%Y-%m-%d"),
                    "days_late": days_late
                })

        late_customers_data = sorted(late_customers_data, key=lambda u: (u["name"].lower(), u["last_name"].lower()))
        return jsonify(late_customers_data)
    except Exception as e:
        print(f"Error in late_customers_list: {e}")
        return jsonify({"error": "Error generating late customers list."}), 500

@app.route("/late_payments_calendar", methods=["GET"])
def late_payments_calendar():
    try:
        now = datetime.utcnow()
        buckets: dict[str, dict] = {}

        for asset in Asset.query.filter(Asset.owner_id.isnot(None)).all():
            owner = User.query.get(asset.owner_id)
            if not owner:
                continue

            for row in asset.statement_of_accounts or []:
                if row.get("payment_status"):
                    continue
                due_str = row.get("due_payment_date")
                if not due_str:
                    continue
                try:
                    due_dt = datetime.strptime(due_str[:10], "%Y-%m-%d")
                except Exception:
                    continue
                if due_dt >= now:
                    continue

                cap   = float(row.get("due_payment_capital",   0))
                intr  = float(row.get("due_payment_interest",  0))
                fees  = sum(float(f.get("fee", 0))
                            for f in row.get("late_fee_days", []))
                total = cap + intr + fees
                days  = (now - due_dt).days

                key = due_dt.strftime("%Y-%m")
                g = buckets.setdefault(key, dict(
                    group_key            = key,
                    month                = due_dt.strftime("%B %Y"),
                    payments             = [],
                    total_days_late      = 0,
                    total_capital_late   = 0.0,
                    total_interest_late  = 0.0,
                    total_fees_late      = 0.0,
                    total_amount_late    = 0.0,
                ))

                g["payments"].append(dict(
                    loan_id    = asset.id,              #  <<< NEW
                    user_id    = owner.id,
                    name       = owner.name,
                    last_name  = owner.last_name,
                    due_date   = due_dt.strftime("%Y-%m-%d"),
                    days_late  = days,
                    capital    = cap,
                    interest   = intr,
                    fees       = fees,
                    total      = total,
                ))

                g["total_days_late"]     += days
                g["total_capital_late"]  += cap
                g["total_interest_late"] += intr
                g["total_fees_late"]     += fees
                g["total_amount_late"]   += total

        for g in buckets.values():
            g["payments"].sort(key=lambda p: p["days_late"], reverse=True)

        groups = sorted(buckets.values(), key=lambda g: g["group_key"])
        return render_template("late_payments_calendar_modal.html", groups=groups)

    except Exception as exc:
        print("late_payments_calendar ERROR:", exc)
        return "Error generating late-payments calendar.", 500

@app.route("/dashboard/recent_payments")
def recent_payments():
    rows = (
        UserPayment.query
        .order_by(UserPayment.payment_date_time.desc())
        .limit(20)
        .all()
    )

    out = []
    for rec in rows:
        user = User.query.get(rec.user_id)
        out.append({
            "name"        : user.name,
            "last_name"   : user.last_name,
            "payment_date": rec.payment_date_time.strftime("%Y-%m-%d"),
            "amount"      : f"{Decimal(str(rec.amount)):.2f}",   # plain number
            "method"      : rec.payment_method or "N/A",
        })
    return jsonify(out)

@app.route("/dashboard/late_payments", methods=["GET"])
def dashboard_late_payments():
    late = []
    today = date.today()

    for u in User.query.order_by(User.name).all():
        for entry in u.statement_of_accounts or []:
            due_str = entry.get("due_payment_date")
            try:
                due_dt = datetime.strptime(due_str, "%Y-%m-%d").date()
            except:
                continue

            cap = Decimal(str(entry.get("due_payment_capital", 0)))
            it  = Decimal(str(entry.get("due_payment_interest", 0)))
            fees = sum(
                Decimal(str(f.get("fee", 0)))
                for f in entry.get("late_fee_days", [])
                if f.get("exempto") != "yes"
            )

            total_due = cap + it + fees

            paid_amt, _ = _alloc_sum_and_first_date(u, entry.get("payment_number", ""))

            if due_dt < today and paid_amt < total_due:
                late.append({
                    "user_id"       : u.id,
                    "name"          : u.name,
                    "last_name"     : u.last_name,
                    "payment_number": entry.get("payment_number"),
                    "due_date"      : due_dt.isoformat(),
                    "capital"       : f"{cap:,.2f}",
                    "interest"      : f"{it:,.2f}",
                    "fees"          : f"{fees:,.2f}",
                    "total_due"     : f"{total_due:,.2f}",
                    "paid"          : f"{paid_amt:,.2f}",
                    "balance"       : f"{(total_due - paid_amt):,.2f}",
                })

    late.sort(key=lambda x: (x["due_date"], x["name"]))
    return jsonify(late)

from decimal import Decimal
from datetime  import datetime
from flask     import (
    request, jsonify, render_template,
    redirect, url_for, session
)
# ---------------------------------------------------------------------
# /payment_plan      (unchanged URL; now expects ?asset_id=###) 
# ---------------------------------------------------------------------
@app.route("/payment_plan", methods=["GET", "POST"])
def payment_plan():
    aid_param = request.args.get("asset_id", type=int)
    uid_param = request.args.get("user_id",  type=int)

    selected_asset = Asset.query.get(aid_param) if aid_param else None
    selected_user  = (User.query.get(selected_asset.owner_id)
                      if selected_asset else
                      User.query.get(uid_param) if uid_param else None)

    users = ([selected_user] if selected_user
             else User.query.filter(User.type.notin_(["Admin","Broker","Legal"])).all())

    # -------------- POST ---------------
    if request.method == "POST":
        asset_id      = request.form.get("asset_id", type=int)
        interest_type = request.form.get("interest_type")

        if not asset_id:
            return jsonify({"error": "Asset ID is required"}), 400

        asset = Asset.query.get(asset_id)
        if not asset:
            return jsonify({"error": "Asset not found"}), 404

        user = User.query.get(asset.owner_id)
        if not user:
            return jsonify({"error": "Owner not found"}), 404

        # ------- original maths (unchanged) -------
        total_price       = float(asset.area) * float(asset.price_per_meter)
        separation_amount = float(asset.separation_amount or 0)
        form_sep          = request.form.get("separation_amount")
        if form_sep not in (None, ""):
            separation_amount = float(form_sep)

        if separation_amount <= 0:
            return jsonify({"error": "Separation amount must be > 0"}), 400

        if interest_type == "interest":
            initial_payment  = float(request.form.get("initial_payment_interest", 0))
            number_of_months = int(request.form.get("number_of_months", 12))
            interest_rate    = float(asset.interest_rate or 0.18)
            if interest_rate > 1:
                interest_rate /= 100.0
        else:
            initial_payment  = float(request.form.get("initial_payment", 0))
            number_of_months = int(request.form.get("offer_months") or asset.offer_months or 12)
            interest_rate    = 0.0

        if initial_payment < separation_amount:
            return jsonify({"error": "Initial payment < separation amount"}), 400

        loan_balance = total_price - initial_payment
        if interest_type == "interest":
            r = interest_rate / 12.0
            monthly_payment = (loan_balance * r) / (1 - (1 + r) ** (-number_of_months))
        else:
            monthly_payment = loan_balance / number_of_months

        # ------- persist on the *asset* -------
        from decimal import Decimal
        asset.separation_amount      = Decimal(str(separation_amount)).quantize(Decimal("0.01"))
        asset.separation_date        = datetime.utcnow()
        asset.initial_amount         = Decimal(str(initial_payment)).quantize(Decimal("0.01"))
        asset.loan_amount            = Decimal(str(loan_balance)).quantize(Decimal("0.01"))
        asset.months                 = number_of_months
        asset.interest_rate          = Decimal(str(interest_rate*100)).quantize(Decimal("0.01"))
        asset.monthly_payment_amount = Decimal(str(monthly_payment)).quantize(Decimal("0.01"))
        asset.offer_sent             = True

        # ------- user status -------
        import json
        status_dict = json.loads(user.status) if user.status else {}
        status_dict["status 3"] = "Reserved"
        user.status = json.dumps(status_dict)

        db.session.commit()

        # ------- email -------
        send_payment_plan_email(
            user, asset, interest_type,
            initial_payment, loan_balance, monthly_payment, interest_rate
        )

        return redirect(url_for("users_list"))

    return render_template(
        "payment_plan.html",
        users=users,
        selected_user=selected_user,
        selected_asset=selected_asset,
    )


# ---------------------------------------------------------------------
# /payment_plan/asset_data/<asset_id>
# ---------------------------------------------------------------------
@app.route("/payment_plan/asset_data/<int:asset_id>", methods=["GET"])
def payment_plan_asset_data(asset_id: int):
    asset = Asset.query.get(asset_id)
    if not asset:
        return jsonify({"error":"Asset not found"}), 404

    return jsonify(
        {
            "owner_id"           : asset.owner_id,
            "asset_id"           : asset.id,
            "category"           : asset.category,
            "sub_category"       : asset.sub_category,
            "sub_sub_category"   : asset.sub_sub_category,
            "address"            : asset.address,
            "area"               : float(asset.area),
            "price_per_meter"    : float(asset.price_per_meter),
            "interest_rate"      : float(asset.interest_rate or 18),
            "interest_free_offer": asset.interest_free_offer,
            "offer_months"       : asset.offer_months or 0,
            "separation_amount"  : float(asset.separation_amount or 0),
            "initial_amount"     : float(asset.initial_amount or 0),
            "loan_amount"        : float(asset.loan_amount or 0),
            "months"             : asset.months or 0,
            "monthly_payment"    : float(asset.monthly_payment_amount or 0),
        }
    )



from datetime import datetime, timedelta
from dateutil.relativedelta import relativedelta

def generate_amortization_schedule(
    total_price: float,
    separation_amount: float,
    initial_amount: float,      
    monthly_payment: float,
    interest_rate: float,
    number_of_quotas: int,
    interest_type: str,
    contract_date: datetime,
    payment_day: int = 1,
) -> list[dict]:

    if interest_rate > 1:
        interest_rate /= 100.0
    monthly_rate = interest_rate / 12.0

    def nth_due(n: int) -> datetime:
        d = contract_date + relativedelta(months=n)
        try:
            return d.replace(day=payment_day)
        except ValueError:        
            last = (d + relativedelta(months=1, day=1) - timedelta(days=1)).day
            return d.replace(day=last)

    schedule: list[dict] = []

    schedule.append({
        "id": 1,
        "payment_number": "SEP-001",
        "due_payment_date": nth_due(0).strftime("%Y-%m-%d"),
        "due_payment_amount": round(separation_amount, 2),
        "due_payment_capital": round(separation_amount, 2),
        "due_payment_interest": 0.0,
        "payment_status": False,
        "paid_on_date": None,
    })

    extra_initial = max(initial_amount - separation_amount, 0.0)
    schedule.append({
        "id": 2,
        "payment_number": "INI-001",
        "due_payment_date": nth_due(0).strftime("%Y-%m-%d"),
        "due_payment_amount": round(extra_initial, 2),
        "due_payment_capital": round(extra_initial, 2),
        "due_payment_interest": 0.0,
        "payment_status": False,
        "paid_on_date": None,
    })

    balance = total_price - initial_amount
    for idx in range(1, number_of_quotas + 1):
        if interest_type == "interest":
            interest_portion = balance * monthly_rate
            principal_portion = monthly_payment - interest_portion
        else:
            interest_portion = 0.0
            principal_portion = monthly_payment

        balance -= principal_portion
        due_date = nth_due(idx)

        schedule.append({
            "id": idx + 2,
            "payment_number": f"PMT-{idx:03d}",
            "due_payment_date": due_date.strftime("%Y-%m-%d"),
            "due_payment_amount": round(monthly_payment, 2),
            "due_payment_capital": round(principal_portion, 2),
            "due_payment_interest": round(interest_portion, 2),
            "payment_status": False,
            "paid_on_date": None,
        })

    return schedule

def send_payment_plan_email(user, asset, interest_type, initial_payment, remaining_amount, monthly_payment, interest_rate_used):
    """
    Sends the official payment plan offer email to the user.
    """

    # Convert asset.price_per_meter to float if it's a Decimal
    property_value = asset.area * float(asset.price_per_meter)

    # If user.months is the final chosen number of months:
    months = user.months if user.months else (asset.offer_months or 12)

    # If interest_rate_used is > 1, it means your DB has e.g. "18" for 18%.
    # If it's <= 1, it means e.g. "0.18" for 18%.
    # Convert it into a decimal fraction so "18" => 0.18 => 18.00%
    rate_decimal = interest_rate_used
    if rate_decimal > 1:
        rate_decimal = rate_decimal / 100.0

    # Format as a percentage string with two decimals, e.g. 0.18 => "18.00"
    display_rate = f"{rate_decimal * 100:.2f}"

    # If interest_type is "interest_free", show "No 
    # Otherwise, show e.g. "18.00%"
    tasa_de_interes = (
        "No Inter&eacute;s"
        if interest_type == "interest_free"
        else f"{display_rate}%"
    )

    email_html = f"""
    <!DOCTYPE html>
    <html lang="es">
    <head>
        <meta charset="UTF-8">
        <title>Farallon Punta Cana - Oferta de Pago</title>
        <style>
            body {{
                margin: 0;
                padding: 0;
                font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
                background-color: #f8f9fa;
                color: #333;
            }}
            .email-container {{
                width: 100%;
                display: flex;
                justify-content: center;
                align-items: center;
            }}
            .email-content {{
                max-width: 650px;
                background-color: #ffffff;
                border-radius: 8px;
                overflow: hidden;
                box-shadow: 0 4px 12px rgba(0,0,0,0.15);
            }}
            .email-header {{
                background-color: #133a55;
                padding: 20px;
                text-align: center;
            }}
            .email-header img {{
                max-height: 60px;
                display: inline-block;
            }}
            .email-body {{
                padding: 30px 20px;
                text-align: left;
            }}
            .email-body h1 {{
                font-size: 1.6rem;
                color: #133a55;
                border-bottom: 3px solid #335f7f;
                padding-bottom: 10px;
            }}
            .email-body p {{
                line-height: 1.6;
                margin: 20px 0;
            }}
            .cta-button {{
                display: inline-block;
                padding: 12px 30px;
                background-color: #133a55;
                color: #ffffff !important;
                text-decoration: none;
                font-weight: 600;
                border-radius: 5px;
                margin-top: 20px;
            }}
            .cta-button:hover {{
                background-color: #335f7f;
            }}
            .email-footer {{
                font-size: 0.85rem;
                padding: 20px;
                text-align: center;
                color: #777;
                background-color: #f1f1f1;
            }}
            .email-footer a {{
                color: #333;
                text-decoration: underline;
            }}
            .separator {{
                border-top: 1px solid #1a4b6e;
                margin: 20px 0;
                width: 80%;
                margin-left: auto;
                margin-right: auto;
                height: 2px;
                box-shadow: inset 0px 0px 6px 2px #1a4b6e;
            }}
            .address-details, .payment-details {{
                background-color: #f4f6f9;
                padding: 15px;
                border-radius: 6px;
                margin: 10px 0;
            }}
            .details-title {{
                font-size: 1.1rem;
                color: #133a55;
                font-weight: bold;
                margin-bottom: 10px;
            }}
            .details-list li {{
                padding: 8px;
                border-bottom: 1px solid #ddd;
            }}
        </style>
    </head>
    <body>
        <div class="email-container">
            <div class="email-content">
                <!-- Header with Dark Blue Top Bar -->
                <div class="email-header">
                    <img src="https://app.farallonpc.com/static/img/logo.png" alt="Farallon Punta Cana">
                </div>
                <!-- Email Body -->
                <div class="email-body">
                    <h1>IMPORTANTE - Tu Oferta y Plan de Pago Oficial</h1>
                    <p>
                        Estimado(a) Sr(a). {user.name} {user.last_name},<br>
                        Has recibido la oferta y el plan de pago oficiales que solicitaste para la unidad que has seleccionado en Farallon Punta Cana Residence I.
                    </p>
                    <div class="address-details">
                        <div class="details-title">Detalles de la Propiedad:</div>
                        <ul>
                            <li><strong>Proyecto:</strong> {asset.category}</li>
                            <li><strong>Manzana:</strong> {asset.sub_category}</li>
                            <li><strong>Calle:</strong> {asset.sub_sub_category}</li>
                            <li><strong>Direcci&oacute;n:</strong> {asset.address}</li>
                            <li><strong>Metraje:</strong> {asset.area} m&sup2;</li>
                            <li><strong>Precio por Metro:</strong> US${asset.price_per_meter:,.2f}</li>
                            <li><strong>Valor de la Propiedad:</strong> US${property_value:,.2f}</li>
                        </ul>
                    </div>
                    <div class="payment-details">
                        <div class="details-title">Detalles de tu Oferta de Pago:</div>
                        <ul>
                            <li><strong>Opci&oacute;n de Inter&eacute;s:</strong> 12 Meses Sin Inter&eacute;s</li>
                            <li><strong>Tasa de Inter&eacute;s:</strong> {tasa_de_interes}</li>
                            <li><strong>Pago Inicial:</strong> US${initial_payment:,.2f}</li>
                            <li><strong>Pr&eacute;stamo Restante:</strong> US${remaining_amount:,.2f}</li>
                            <li><strong>Pago Mensual:</strong> US${monthly_payment:,.2f}</li>
                            <li><strong>N&uacute;mero de Meses:</strong> {months} meses</li>
                        </ul>
                    </div>
                    <p>
                        Este es tu plan de pago oficial: un pago inicial de <strong>US${initial_payment:,.2f}</strong> y un 0% de Inter&eacute;s. Tu pago mensual ser&aacute; de <strong>US${monthly_payment:,.2f}</strong> durante un per&iacute;odo de <strong>{months} meses</strong>.
                    </p>
                    <p>
                        Si est&aacute;s listo para aceptar esta oferta, por favor haz clic en el bot&oacute;n de abajo para confirmar tu plan de pago.
                    </p>
                    <p style="text-align: center;">
                        <a href="https://app.farallonpc.com/approve_plan?asset_id={asset.id}" class="cta-button">
                            Aceptar Oferta
                        </a>
                    </p>
                    <div class="separator"></div>
                    <p>
                        {user.name}, has dado el primer paso hacia la adquisici&oacute;n de tu nueva propiedad en Farallon Punta Cana, un lugar &uacute;nico rodeado de naturaleza y seguridad en la zona m&aacute;s exclusiva del Caribe. &#161;Estamos emocionados de que seas parte de nuestra comunidad!
                    </p>
                    <p>Gracias por confiar en nosotros.</p>
                </div>
                <!-- Footer -->
                <div class="email-footer">
                    <p>
                        <a href="https://app.farallonpc.com/unsubscribe?user_id={user.id}">
                            Cancelar suscripci&oacute;n
                        </a><br>
                        Residencial Farallon Punta Cana, Edificio de Ventas, no. 1,<br>
                        Punta Cana, Rep&uacute;blica Dominicana 23000<br>
                        Tel/Whatsapp: <a href="https://wa.me/18495150111">+1 (849) 515-0111</a>
                    </p>
                    <p>2023 Farallon Punta Cana. Todos los derechos reservados.</p>
                </div>
            </div>
        </div>
    </body>
    </html>
    """

    # Build and send with SendGrid
    message = Mail(
        from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
        to_emails=user.email,
        subject="IMPORTANTE - Tu Oferta y Plan de Pago Oficial",
        html_content=email_html
    )

    try:
        sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))
        response = sg.send(message)
        print("SendGrid response status_code:", response.status_code)
    except Exception as e:
        print(f"Error sending email: {e}")

def format_currency(amount):
    """
    Formats a numeric amount in USD as:
    "NUMERAL_IN_WORDS DOLARES ESTADOUNIDENCES CON XX/100 (US$XX,XXX.XX)"
    """
    try:
        amount = float(amount)
    except (TypeError, ValueError):
        return ""
    integer_part = int(amount)
    decimal_part = round((amount - integer_part) * 100)
    decimal_str = f"{decimal_part:02d}"
    words = num2words(integer_part, lang='es').upper()
    formatted_amount = f"US${amount:,.2f}"
    return f"{words} DOLARES ESTADOUNIDENCES CON {decimal_str}/100 ({formatted_amount})"

PAYMENT_PLAN_SID = "HX46e40858006b8c752e8f53c546932539"

def notify_admins_payment_plan_approved(
    buyer:            "User",
    interest_label:   str,           # "Interest" / "Interest Free"
    initial_amt:      float,         # numeric USD
    months:           int,
    monthly_payment:  float,
) -> None:
    """
    Alert Admins with flag YES under "New Payment Plan Set".
       {{1}} buyer full name
       {{2}} buyer.id
       {{3}} interest_label
       {{4}} initial amount (USD)
       {{5}} months
       {{6}} monthly payment (USD)
    """
    email_yes = func.json_unquote(
        func.json_extract(User.notifications,
                          '$."New Payment Plan Set"."email"')
    )
    wa_yes = func.json_unquote(
        func.json_extract(User.notifications,
                          '$."New Payment Plan Set"."whatsapp"')
    )

    admins = (
        User.query
        .filter(User.type.ilike("Admin"))
        .filter((email_yes == "YES") | (wa_yes == "YES"))
        .all()
    )
    if not admins:
        return

    sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))

    init_str   = f"USD {initial_amt:,.2f}"
    month_str  = f"USD {monthly_payment:,.2f}"

    html_body = (
        "<p>Hola Administrador,</p>"
        "<p>El cliente ha aprobado un plan de pago:</p><ul>"
        f"<li>Cliente: {buyer.name} {buyer.last_name}</li>"
        f"<li>ID cliente: {buyer.id}</li>"
        f"<li>Plan: {interest_label}</li>"
        f"<li>Inicial: {init_str}</li>"
        f"<li>Meses: {months}</li>"
        f"<li>Mensualidad: {month_str}</li>"
        "</ul>"
    )

    for adm in admins:
        flags = (adm.notifications or {}).get("New Payment Plan Set", {})
        send_mail = flags.get("email") == "YES" and adm.email
        send_wa   = flags.get("whatsapp") == "YES" and adm.mobile and adm.mobile.startswith("+")

        if send_mail:
            try:
                sg.send(
                    Mail(
                        from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                        to_emails=[adm.email],
                        subject="Nuevo plan de pago aprobado",
                        html_content=html_body,
                    )
                )
            except Exception as exc:
                app.logger.error("NPPA mail %s", exc)

        if send_wa:
            try:
                twilio_client.messages.create(
                    content_sid=PAYMENT_PLAN_SID,
                    content_variables=json.dumps({
                        "1": f"{buyer.name} {buyer.last_name}",
                        "2": str(buyer.id),
                        "3": interest_label,
                        "4": init_str,
                        "5": str(months),
                        "6": month_str,
                    }),
                    from_=TWILIO_WHATSAPP_FROM,
                    to="whatsapp:" + adm.mobile.lstrip("whatsapp:")
                )
            except Exception as exc:
                app.logger.error("NPPA wa %s", exc)

@app.route("/approve_plan", methods=["GET", "POST"])
def approve_plan() -> Response:

    from decimal import Decimal

    UNIDADES = (
        "", "UN", "DOS", "TRES", "CUATRO", "CINCO", "SEIS", "SIETE", "OCHO", "NUEVE",
        "DIEZ", "ONCE", "DOCE", "TRECE", "CATORCE", "QUINCE", "DIECISEIS",
        "DIECISIETE", "DIECIOCHO", "DIECINUEVE", "VEINTE", "VEINTIUNO",
        "VEINTIDOS", "VEINTITRES", "VEINTICUATRO", "VEINTICINCO",
        "VEINTISEIS", "VEINTISIETE", "VEINTIOCHO", "VEINTINUEVE"
    )
    DECENAS  = ("", "", "VEINTE", "TREINTA", "CUARENTA", "CINCUENTA",
                "SESENTA", "SETENTA", "OCHENTA", "NOVENTA")
    CENTENAS = ("", "CIENTO", "DOSCIENTOS", "TRESCIENTOS", "CUATROCIENTOS",
                "QUINIENTOS", "SEISCIENTOS", "SETECIENTOS", "OCHOCIENTOS", "NOVECIENTOS")

    def _triple_to_words(n: int) -> str:
        if n == 0:
            return ""
        if n == 100:
            return "CIEN"
        c = CENTENAS[n // 100]
        r = n % 100
        if r < 30:
            return f"{c} {UNIDADES[r]}".strip()
        d = DECENAS[r // 10]
        u = UNIDADES[r % 10]
        y = " Y " if u else ""
        return f"{c} {d}{y}{u}".strip()

    def money_to_words(amount: float) -> str:
        amt      = Decimal(str(amount)).quantize(Decimal("0.01"))
        entero   = int(amt)
        centavos = int(round((amt - entero) * 100))

        millones = entero // 1_000_000
        miles    = (entero // 1_000) % 1_000
        cientos  = entero % 1_000

        parts = []
        if millones:
            parts.append(_triple_to_words(millones))
            parts.append("MILLON" if millones == 1 else "MILLONES")
        if miles:
            parts.append("MIL" if miles == 1 else f"{_triple_to_words(miles)} MIL")
        if cientos or not parts:
            parts.append(_triple_to_words(cientos))

        entero_txt = " ".join(filter(None, parts)) or "CERO"

        if centavos == 0:
            cent_txt = "CERO"
        elif centavos < 30:
            cent_txt = UNIDADES[centavos]
        else:
            cent_txt = DECENAS[centavos // 10] + (
                " Y " + UNIDADES[centavos % 10] if centavos % 10 else ""
            )

        return f"{entero_txt} DOLARES CON {cent_txt} CENTAVOS (US$ {amt:,.2f})"

    def replace_placeholders(doc, mp: dict[str, str]) -> None:
    
        def _patch(par):
            if not par.runs:
                return
    
            full = "".join(r.text for r in par.runs)
    
            # Build maps: per-char bold flag and run boundaries
            bold_map, run_bounds = [], []
            pos = 0
            for r in par.runs:
                run_bounds.append((pos, pos + len(r.text), r))   # start, end, run
                bold_map.extend([bool(r.bold)] * len(r.text))
                pos += len(r.text)
    
            # Split into chunks (plain / placeholders)
            out: list[tuple[str, bool, "Run|None"]] = []         # text, bold?, donor
            i = 0
            while i < len(full):
                # find next placeholder
                start, key = len(full), None
                for ph in mp:
                    j = full.find(ph, i)
                    if j != -1 and j < start:
                        start, key = j, ph
                if key is None:
                    out.append((full[i:], False, None))
                    break
    
                if start > i:                                    # text before ph
                    out.append((full[i:start], False, None))
    
                end = start + len(key)
                bold_any = any(bold_map[start:end])
    
                # donor = first run that touches this placeholder
                donor = None
                for a, b, r in run_bounds:
                    if a <= start < b:
                        donor = r
                        break
    
                out.append((mp[key], bold_any, donor))
                i = end
    
            # rebuild runs
            for r in par.runs:
                r.text = ""
            tgt = par.runs[0] if par.runs else par.add_run()
    
            first = True
            for chunk, make_bold, donor in out:
                run = tgt if first else par.add_run()
                run.text = chunk
                run.bold = True if make_bold else None
                if donor:
                    run.font.name  = donor.font.name
                    run.font.size  = donor.font.size
                    run.italic     = donor.italic
                    run.underline  = donor.underline
                first = False
    
        for p in doc.paragraphs:
            _patch(p)
        for tbl in doc.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        _patch(p)

    asset_id = request.args.get("asset_id", type=int)
    user_id  = request.args.get("user_id",  type=int)
    print("[approve_plan] hit, asset_id", asset_id, "user_id", user_id)

    if asset_id is None:
        if user_id is None:
            return "User or Asset ID is required", 400
        user = User.query.get(user_id)
        if not user or not user.unit_numbers:
            return "User not found or without asset", 404
        asset_id = int(user.unit_numbers[0])
        asset = Asset.query.get(asset_id)
        if not asset:
            return "Asset not found", 404
    else:
        asset = Asset.query.get(asset_id)
        if not asset:
            return "Asset not found", 404
        user = User.query.get(asset.owner_id)
        if not user:
            return "Owner not found", 404
    print("[approve_plan] asset", asset.id, "user", user.id)

    total_price       = float(asset.area) * float(asset.price_per_meter)
    initial_payment   = float(asset.initial_amount or 0.0)
    remaining_amount  = float(asset.loan_amount   or 0.0)
    total_amount      = initial_payment + remaining_amount
    monthly_payment   = float(asset.monthly_payment_amount or 0.0)
    number_of_months  = int(asset.months or (asset.offer_months or 12))
    interest_rate_pct = float(asset.interest_rate or 0.0)
    print("[approve_plan] numbers - initial", initial_payment,
          "remaining", remaining_amount, "total", total_amount)

    if request.method == "POST":
        print("[approve_plan] POST in")

        # status flags
        try:
            st = json.loads(user.status) if user.status else {}
        except json.JSONDecodeError:
            st = {}
        st["status 1"] = "Reserved"
        if "status 2" in st:
            st["status 5"] = "Pending Contract"
        user.status = json.dumps(st)
        user.offer_approved  = True
        asset.offer_approved = True
        db.session.commit()
        print("[approve_plan] flags committed")

        interest_label = "Interest Free" if interest_rate_pct == 0 else "Interest"
        notify_admins_payment_plan_approved(
            buyer=user,
            interest_label=interest_label,
            initial_amt=initial_payment,
            months=number_of_months,
            monthly_payment=monthly_payment,
        )

        if not user.kyc_approved:
            flash("Payment-plan approved; KYC still pending.", "warning")
            return redirect(url_for("approve_success"))

        contract_path = None
        if "status 5" in st:
            t_name = "contrato_3.docx" if interest_rate_pct == 0 else "contrato_2.docx"
            t_path = f"/var/www/loan_app/static/documents/{t_name}"
            drafts = "/var/www/loan_app/static/documents/drafts/"
            os.makedirs(drafts, exist_ok=True)
            print("[approve_plan] template", t_path)

            try:
                from docx import Document
                docx_doc = Document(t_path)
            except Exception as err:
                print("[approve_plan] template open error", err)
                docx_doc = None

            if docx_doc:
                addr = " ".join(filter(None, [
                    user.kyc_calle, user.kyc_numero, user.kyc_edificio,
                    user.kyc_sector, user.kyc_ciudad, user.kyc_provincia, user.kyc_pais
                ]))

                mp = {
                    "{user.name}"                  : user.name,
                    "{user.last_name}"             : user.last_name,
                    "{user.kyc_lugar_constitucion_pais_ciudadania}" :
                        user.kyc_lugar_constitucion_pais_ciudadania or "",
                    "{user.kyc_rnc_cedula}"        : user.kyc_rnc_cedula or "",
                    "{user.kyc_calle, user.kyc_numero, user.kyc_edificio, user.kyc_ciudad, user.kyc_sector, user.kyc_provincia, user.kyc_pais}" :
                        addr,
                    "{asset.address}"              : asset.address,
                    "{asset.sub_category}"         : asset.sub_category,
                    "{asset.sub_sub_category}"     : asset.sub_sub_category,
                    "{asset.area}"                 : str(asset.area),
                    "{user.amount}"                : money_to_words(total_amount),
                    "{total_amount}"               : money_to_words(total_amount),
                    "{user.separation_amount}"     : money_to_words(asset.separation_amount or 0),
                    "{user.initial_amount}"        : money_to_words(initial_payment),
                    "{user.remaining_amount}"      : money_to_words(remaining_amount),
                    "{user.monthly_payment_amount}": money_to_words(monthly_payment),
                    "{next_month_payment_date}"    : (datetime.utcnow() + timedelta(days=30)).strftime("%Y-%m-%d"),
                    "{todays_date}"                : datetime.utcnow().strftime("%Y-%m-%d"),
                }
                if interest_rate_pct != 0:
                    mp["{user.months}"]         = str(number_of_months)
                    mp["{asset.interest_rate}"] = f"{interest_rate_pct:.2f}%"

                replace_placeholders(docx_doc, mp)
                print("[approve_plan] placeholders patched")

                fname         = f"{user.name}_{user.last_name}_{int(total_amount)}.docx"
                contract_path = os.path.join(drafts, fname)
                try:
                    docx_doc.save(contract_path)
                    print("[approve_plan] draft saved", contract_path)
                except Exception as err:
                    print("[approve_plan] save error", err)
                    contract_path = None

        email_html = (
            "<!DOCTYPE html>"
            "<html lang='es'>"
            "<head>"
            "  <meta charset='UTF-8'>"
            "  <style>"
            "    body{margin:0;padding:0;font-family:Constantia,'Times New Roman',serif;"
            "         font-size:11pt;line-height:1.5;color:#000;}"
            "    .wrap{max-width:650px;margin:auto;padding:24px;}"
            "    .cta{display:inline-block;background:#133a55;color:#fff!important;"
            "         text-decoration:none;padding:10px 22px;border-radius:4px;"
            "         font-weight:bold;font-family:inherit;font-size:11pt;}"
            "    .cta:hover{background:#1f5677;}"
            "  </style>"
            "</head>"
            "<body>"
            "  <div class='wrap'>"
            f"    <p>Estimado/a {user.name} {user.last_name},<br><br>"
            "   <p>Gracias por llenar tu Formulario y aprobar tu Plan de Pago.</p>"
            "   <p>Adjunto encontraras el primer borrador de tu contrato.</p>"
            "   <p>Favor de descargarlo y revisarlo. Si no tienes objecciones o preguntas, puedes hacer click en el boton Aprobar Contrato, aqui a bajo.</p>"
            "   <p>Si tienes alunas objecciones, haz click en el boton Tengo Objecciones aqui a bajo para entrar a la Consola de Objecciones..</p>"
            "    <p style='text-align:center'>"
            f"      <a class='cta' href="
            f"'https://app.farallonpc.com/approve_contract?asset_id={asset_id}'>"
            "         Aprobar Contrato</a>&nbsp;&nbsp;"
            f"      <a class='cta' style='background:#777' href="
            f"'https://app.farallonpc.com/objections_contract?asset_id={asset_id}'>"
            "         Tengo Objeciones</a>"
            "    </p>"
            "  </div>"
            "</body></html>"
        )

        try:
            from sendgrid.helpers.mail import Mail, Attachment, FileContent, FileName, FileType, Disposition
            sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))
            mail = Mail(
                from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                to_emails=user.email,
                subject="IMPORTANTE - Opcion de Compra",
                html_content=email_html,
            )
            if contract_path and os.path.exists(contract_path):
                with open(contract_path, "rb") as fh:
                    enc = base64.b64encode(fh.read()).decode()
                mail.attachment = Attachment(
                    FileContent(enc),
                    FileName(os.path.basename(contract_path)),
                    FileType("application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
                    Disposition("attachment"),
                )
            resp = sg.send(mail)
            notify_admins_contract_sent(asset, user) 
            print("[approve_plan] email status", resp.status_code)
            flash("Contract generated and email sent.", "success")
        except Exception as err:
            print("[approve_plan] email error", err)
            flash("Plan approved, but email failed.", "warning")

        print("[approve_plan] POST done")
        return redirect(url_for("approve_success"))

    display_rate = "No Interest" if interest_rate_pct == 0 else f"{interest_rate_pct:.2f}%"
    return render_template(
        "approve_plan.html",
        user=user,
        asset=asset,
        total_price=total_price,
        property_value=total_price,
        initial_payment=initial_payment,
        remaining_amount=remaining_amount,
        monthly_payment=monthly_payment,
        number_of_months=number_of_months,
        interest_rate=interest_rate_pct,
        display_rate=display_rate,
        interest_option="Interest Free" if interest_rate_pct == 0 else "Interest",
    )

@app.route("/approve_success")
def approve_success():
    return render_template("approve_success.html")

@app.route('/form_user', methods=['GET', 'POST'])
def form_user():
    if request.method == 'POST':
        try:
            loan_amount = float(request.form['amount'])
            interest_rate = float(request.form['interest_rate']) / 100  # Convert to decimal
            months = int(request.form['months'])

            # Calculate the monthly interest rate
            monthly_rate = interest_rate / 12
            # Calculate the monthly payment using the PMT formula
            monthly_payment = ((loan_amount * monthly_rate * (1 + monthly_rate)**months) /
                               ((1 + monthly_rate)**months - 1))

            # Calculate loan term in years and months
            loan_term_years = months // 12
            remaining_months = months % 12

            return render_template(
                'form_user.html',
                monthly_payment=round(monthly_payment, 2),
                loan_term_years=loan_term_years,
                remaining_months=remaining_months
            )

        except ValueError:
            return render_template('form_user.html', error="Invalid input. Please enter valid numbers.")

    return render_template('form_user.html')
    
def clean_phone_number(phone):
    """Utility function to clean phone numbers by removing special characters."""
    return ''.join(filter(str.isdigit, phone)) if phone else None

def parse_contract_date(contract_date_str):
    """Parse the contract date string into a datetime object."""
    if contract_date_str:
        try:
            return datetime.strptime(contract_date_str, '%Y-%m-%d')
        except ValueError:
            # Handle different date formats if necessary
            pass
    return None

def calculate_payment_date(start_date, payment_day, payment_number):
    """
    Calculate the due payment date based on the contract date and payment day.
    """
    # Calculate the month increment
    month_increment = payment_number
    payment_month = start_date.month + month_increment
    payment_year = start_date.year + (payment_month - 1) // 12
    payment_month = (payment_month - 1) % 12 + 1

    # Handle cases where the payment_day might exceed the number of days in the month
    try:
        payment_date = datetime(payment_year, payment_month, payment_day)
    except ValueError:
        # If the day is invalid (e.g., February 30), set it to the last day of the month
        if payment_month == 12:
            next_month = datetime(payment_year + 1, 1, 1)
        else:
            next_month = datetime(payment_year, payment_month + 1, 1)
        last_day = (next_month - timedelta(days=1)).day
        payment_date = datetime(payment_year, payment_month, last_day)

    return payment_date

def generate_statement_of_accounts(principal, rate, n, start_date, payment_day):
    """
    Generate the statement of accounts (amortization schedule) as a list of dictionaries.
    Each dictionary represents a payment installment.
    """
    statement = []
    balance = principal
    monthly_payment = (principal * rate * (1 + rate) ** n / ((1 + rate) ** n - 1)).quantize(Decimal('0.01'))
    current_date = start_date

    for payment_number in range(1, n + 1):
        # Calculate the payment date
        payment_date = calculate_payment_date(current_date, payment_day, payment_number)

        # Calculate interest and principal for this payment
        interest_payment = (balance * rate).quantize(Decimal('0.01'))
        principal_payment = (monthly_payment - interest_payment).quantize(Decimal('0.01'))

        # Ensure that the last payment adjusts for any rounding issues
        if payment_number == n:
            principal_payment = balance
            monthly_payment = (principal_payment + interest_payment).quantize(Decimal('0.01'))
            balance = Decimal('0.00')
        else:
            balance = (balance - principal_payment).quantize(Decimal('0.01'))

        # Append the payment details to the statement
        statement.append({
            "id": payment_number,
            "payment_number": payment_number,
            "due_payment_amount": float(monthly_payment),
            "due_payment_date": payment_date.strftime('%Y-%m-%d'),
            "due_payment_capital": float(principal_payment),
            "due_payment_interest": float(interest_payment),
            "payment_status": False,
            "paid_on_date": None,
            "payment_method": None  # Default to None, updated when a payment is made
        })

    return statement
    
NEW_RECEIPT_UP_SID   = "HX6e18847a3e4822f4906bb6754b48198e"
UNIT_SEPARADA_SID     = "HX7ee89c6cd13e0a18ebbc011efd71190b"
TWILIO_WHATSAPP_FROM  = "whatsapp:+15166146044"   # already defined earlier

from sqlalchemy import func
import json

def notify_admins_receipt_uploaded(
    receipt: "UserPayment",
    buyer:   "User",
    asset:   "Asset",
) -> None:
    """
    Alert Admins who opted YES for 'New Receipt Uploaded'.
      {{1}} = USD amount
      {{2}} = buyer full name
      {{3}} = buyer.id
      {{4}} = sub_cat / sub_sub_cat - address
    """

    email_yes = func.json_unquote(
        func.json_extract(User.notifications,
                          '$."New Receipt Uploaded"."email"')
    )
    wa_yes = func.json_unquote(
        func.json_extract(User.notifications,
                          '$."New Receipt Uploaded"."whatsapp"')
    )

    admins = (
        User.query
        .filter(User.type.ilike("Admin"))
        .filter((email_yes == "YES") | (wa_yes == "YES"))
        .all()
    )
    if not admins:
        return

    sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))
    amount_str = f"USD {receipt.amount:,.2f}"
    unit_str   = f"{asset.sub_category} / {asset.sub_sub_category} - {asset.address}"

    html_body = (
        "<p>Se ha subido un nuevo recibo:</p><ul>"
        f"<li>Monto: {amount_str}</li>"
        f"<li>Cliente: {buyer.name} {buyer.last_name}</li>"
        f"<li>ID cliente: {buyer.id}</li>"
        f"<li>Unidad: {unit_str}</li>"
        f"<li>Recibo ID: {receipt.id}</li>"
        "</ul>"
    )

    for adm in admins:
        flags = (adm.notifications or {}).get("New Receipt Uploaded", {})
        do_mail = flags.get("email") == "YES" and adm.email
        do_wa   = flags.get("whatsapp") == "YES" and adm.mobile and adm.mobile.startswith("+")

        if do_mail:
            try:
                sg.send(
                    Mail(
                        from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                        to_emails=[adm.email],
                        subject="Nuevo recibo subido",
                        html_content=html_body,
                    )
                )
            except Exception as exc:
                app.logger.error("NRU mail %s", exc)

        if do_wa:
            try:
                twilio_client.messages.create(
                    content_sid=NEW_RECEIPT_UP_SID,
                    content_variables=json.dumps({
                        "1": amount_str,
                        "2": f"{buyer.name} {buyer.last_name}",
                        "3": str(buyer.id),
                        "4": unit_str,
                    }),
                    from_=TWILIO_WHATSAPP_FROM,
                    to="whatsapp:" + adm.mobile.lstrip("whatsapp:")
                )
            except Exception as exc:
                app.logger.error("NRU wa %s", exc)

from sqlalchemy import func
from sendgrid import SendGridAPIClient
from sendgrid.helpers.mail import Mail
import json

def notify_admins_unit_separada(asset: "Asset", buyer: "User") -> None:

    # resolve broker agent (may be None)
    broker_user = User.query.get(buyer.broker_id) if buyer.broker_id else None
    broker_name = (broker_user.name + " " + broker_user.last_name) if broker_user else "(sin agente)"

    # resolve broker company (may be None)
    broker_co = BrokerCompany.query.get(broker_user.company_id) if broker_user and broker_user.company_id else None
    broker_co_name = broker_co.company_name if broker_co else "(sin broker)"

    var1 = f"{asset.category} {asset.sub_category} {asset.sub_sub_category} {asset.address}"
    var2 = f"{buyer.name} {buyer.last_name}"
    var3 = broker_name
    var4 = broker_co_name

    # JSON paths
    email_yes = func.json_unquote(
        func.json_extract(
            User.notifications,
            '$."New Unit Separada"."email"'
        )
    )
    wa_yes = func.json_unquote(
        func.json_extract(
            User.notifications,
            '$."New Unit Separada"."whatsapp"'
        )
    )

    admins = (
        User.query
        .filter(User.type.ilike("Admin"))
        .filter((email_yes == "YES") | (wa_yes == "YES"))
        .all()
    )
    if not admins:
        print("DEBUG NUS: no opted-in admins")
        return

    sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))

    html_body = (
        "<p>Se reservo la unidad:</p>"
        "<ul>"
        f"<li>Unidad: {var1}</li>"
        f"<li>Cliente: {var2}</li>"
        f"<li>Agente: {var3}</li>"
        f"<li>Broker: {var4}</li>"
        "</ul>"
    )

    for adm in admins:
        flags = (adm.notifications or {}).get("New Unit Separada", {})
        do_email = flags.get("email") == "YES" and adm.email
        do_wa    = flags.get("whatsapp") == "YES" and adm.mobile and adm.mobile.startswith("+")

        if do_email:
            try:
                sg.send(
                    Mail(
                        from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                        to_emails=[adm.email],
                        subject="Nueva unidad reservada",
                        html_content=html_body,
                    )
                )
            except Exception as exc:
                print("NUS email ERR ->", exc)

        # -------- WhatsApp (template) --------
        if do_wa:
            try:
                twilio_client.messages.create(
                    content_sid=UNIT_SEPARADA_SID,
                    content_variables=json.dumps({
                        "1": var1,
                        "2": var2,
                        "3": var3,
                        "4": var4,
                    }),
                    from_=TWILIO_WHATSAPP_FROM,
                    to="whatsapp:" + adm.mobile.lstrip("whatsapp:")
                )
            except Exception as exc:
                print("NUS WA ERR ->", exc)

# ==== shared truthy helper (module scope) ====
def _is_true(v) -> bool:
    # normalize truthy flags commonly stored in DBs/JSON
    if v is True or v == 1:
        return True
    if isinstance(v, str):
        return v.strip().lower() in {"1", "true", "t", "yes", "y"}
    return False


# ----------------------------------------------------------------------
#  ADD / RESERVE CUSTOMER  +  OPTIONAL INITIAL RECEIPT UPLOAD
#  (partners first; de-duped KYC invites; contract only when all KYC true)
# ----------------------------------------------------------------------
@app.route("/add_user", methods=["GET", "POST"])
def add_user():
    import os, re, json, time, base64, copy
    from decimal import Decimal, ROUND_HALF_UP
    from datetime import datetime, timedelta
    from werkzeug.utils import secure_filename
    from docx import Document
    from pathlib import Path

    # ---------------- helpers ----------------
    def _safe_filename(prefix: str, ext: str) -> str:
        return f"{prefix}_{int(time.time())}.{ext}"

    def allowed_file(filename: str) -> bool:
        return "." in filename and filename.rsplit(".", 1)[1].lower() in ("pdf", "png", "jpg", "jpeg")

    def D(x) -> Decimal:
        if isinstance(x, Decimal):
            return x
        if x is None:
            return Decimal("0")
        return Decimal(str(x))

    def _is_true(v) -> bool:
        if isinstance(v, bool):
            return v
        s = str(v).strip().lower()
        return s in {"1","true","yes","y","t","si"}

    # ---- Spanish legal date in words (ASCII) ----
    def _day_to_words_ascii_es(n: int) -> str:
        ones  = ["", "uno","dos","tres","cuatro","cinco","seis","siete","ocho","nueve"]
        teens = ["diez","once","doce","trece","catorce","quince","dieciseis","diecisiete","dieciocho","diecinueve"]
        if 1 <= n <= 9:   return ones[n]
        if 10 <= n <= 19: return teens[n-10]
        if 20 <= n <= 29: return "veinte" if n == 20 else "veinti" + ones[n-20]
        if n == 30:       return "treinta"
        if n == 31:       return "treinta y uno"
        return str(n)

    def legal_date_ascii_es(dt: datetime) -> str:
        meses = [
            "enero","febrero","marzo","abril","mayo","junio",
            "julio","agosto","septiembre","octubre","noviembre","diciembre"
        ]
        return f"a los {_day_to_words_ascii_es(dt.day)} dias del mes de {meses[dt.month-1]} de {dt.year}"

    # ---- robust placeholder replacement (whitespace tolerant inside {...}) ----
    def replace_placeholders_runs(doc: Document, mapping: dict[str, str]) -> None:
        def normalize_key(k: str) -> str:
            inner = k[1:-1] if k.startswith("{") and k.endswith("}") else k
            inner = re.sub(r"[\s\u00A0]+", "", inner)
            return inner

        norm_map = {normalize_key(k): v for k, v in mapping.items()}
        placeholder_re = re.compile(r"\{[^}]+\}")

        def process_para(par):
            if not par.runs:
                return

            run_ranges, full = [], ""
            for r in par.runs:
                t = r.text or ""
                run_ranges.append((len(full), len(full) + len(t), r))
                full += t

            spans = []
            for m in placeholder_re.finditer(full):
                raw = m.group(0)
                key = re.sub(r"[\s\u00A0]+", "", raw[1:-1])
                if key in norm_map:
                    spans.append((m.start(), m.end(), norm_map[key]))

            if not spans:
                return

            spans.sort(key=lambda t: t[0])
            chunks, pos = [], 0
            for a, b, val in spans:
                if a > pos:
                    chunks.append((full[pos:a], False))
                chunks.append((val, True))
                pos = b
            if pos < len(full):
                chunks.append((full[pos:], False))

            for r in par.runs:
                r.text = ""
            base = par.runs[0] if par.runs else par.add_run()
            first = True
            for txt, make_bold in chunks:
                if not txt:
                    continue
                run = base if first else par.add_run()
                run.text = txt
                run.bold = True if make_bold else None
                if run is not base:
                    run.font.name = base.font.name
                    run.font.size = base.font.size
                    run.italic    = base.italic
                    run.underline = base.underline
                first = False

        for p in doc.paragraphs:
            process_para(p)
        for tbl in doc.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        process_para(p)

    def send_reservation_email(user: "User", asset: "Asset") -> None:
        """Send the KYC link to the buyer (ASCII-safe HTML)."""
        email_html = (
            "<!DOCTYPE html><html lang=\"es\"><head>"
            "<meta charset=\"UTF-8\"><title>Farallon Punta Cana - Reserva</title></head>"
            "<body style=\"font-family:Segoe UI,Tahoma,Verdana,sans-serif;"
            "background:#f8f9fa;color:#333\">"
            "<div style=\"max-width:650px;margin:auto;background:#fff;border-radius:8px;"
            "overflow:hidden;box-shadow:0 4px 12px rgba(0,0,0,.15)\">"
            "<div style=\"background:#133a55;text-align:center;padding:20px\">"
            "<img src=\"https://app.farallonpc.com/static/img/logo.png\" "
            "alt=\"Farallon Punta Cana\" style=\"max-height:60px\"></div>"
            "<div style=\"padding:30px 20px;text-align:center\">"
            f"<h1 style=\"font-size:1.6rem;color:#133a55;border-bottom:3px solid #335f7f;"
            f"padding-bottom:10px\">Bienvenido al Farallon Punta Cana Residences, "
            f"{user.name}!</h1>"
            f"<p>Gracias por reservar el solar No. <strong>{asset.address}</strong>, "
            f"{asset.sub_category}, {asset.sub_sub_category} en Farallon Punta Cana.</p>"
            "<p>Tu agente inmobiliario te hara llegar la oferta final con el plan de pago pronto. "
            "Mientras, favor de llenar nuestro formulario Conozca Su Cliente para agilizar todo.</p>"
            "<p style=\"text-align:center\">"
            f"<a href=\"https://app.farallonpc.com/kyc?user_id={user.id}&asset_id={asset.id}\" "
            "style=\"display:inline-block;padding:12px 30px;background:#133a55;"
            "color:#fff;text-decoration:none;font-weight:600;border-radius:5px\">"
            "Llenar Formulario</a></p></div></div></body></html>"
        )
        try:
            from sendgrid import SendGridAPIClient
            from sendgrid.helpers.mail import Mail
            SendGridAPIClient(os.getenv("SENDGRID_API_KEY")).send(
                Mail(
                    from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                    to_emails=[user.email],
                    subject="IMPORTANTE - Completar Formulario KYC",
                    html_content=email_html,
                )
            )
            print(f"[ADD_USER] Reservation (KYC) email queued -> user_id={user.id}")
        except Exception as exc:
            app.logger.error("[EMAIL-CUS] %s", exc)

    def send_main_user_waiting_partners_email(main_user: "User", asset: "Asset", pending_partners: list["User"]) -> None:
        """Email to main user confirming reservation and listing partners pending KYC."""
        rows = "".join(
            f"<li>{(p.name or '').strip()} {(p.last_name or '').strip()} &lt;{(p.email or '').strip()}&gt;</li>"
            for p in pending_partners
        ) or "<li>(none)</li>"
        html = f"""<!DOCTYPE html>
<html lang="es"><head><meta charset="UTF-8"><title>Reserva recibida</title></head>
<body style="font-family:Segoe UI,Tahoma,Verdana,sans-serif;background:#f8f9fa;color:#333">
  <div style="max-width:650px;margin:auto;background:#fff;border-radius:8px;overflow:hidden;box-shadow:0 4px 12px rgba(0,0,0,.15)">
    <div style="background:#133a55;text-align:center;padding:20px">
      <img src="https://app.farallonpc.com/static/img/logo.png" alt="Farallon Punta Cana" style="max-height:60px">
    </div>
    <div style="padding:30px 20px">
      <h2 style="color:#133a55;margin-top:0">Hemos recibido su reserva</h2>
      <p>Estimado/a {(main_user.name or '')} {(main_user.last_name or '')},</p>
      <p>Su reserva para <strong>{asset.sub_category or ''} {asset.sub_sub_category or ''} - {asset.address or ''}</strong> ha sido registrada.</p>
      <p>Los siguientes co-participes han recibido su enlace KYC. Emitiremos el contrato cuando todos completen el KYC:</p>
      <ul>{rows}</ul>
      <p>Si usted aun no ha completado su KYC, por favor complete su formulario desde su enlace.</p>
      <p>Gracias por su paciencia.</p>
      <p style="margin:0">Equipo Farallon Punta Cana</p>
    </div>
  </div>
</body></html>"""
        try:
            from sendgrid import SendGridAPIClient
            from sendgrid.helpers.mail import Mail
            sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))
            sg.send(Mail(
                from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                to_emails=[(main_user.email or "").strip()],
                subject="Reserva recibida - En espera de KYC de co-participes",
                html_content=html
            ))
        except Exception as exc:
            app.logger.error("[ADD_USER] waiting-partners email error: %s", exc)

    # === helper to generate & email the single-person contract draft ===
    def _send_contract_draft(user: "User", asset: "Asset", upload_folder: str) -> None:
        UNIDADES = (
            "", "UN", "DOS", "TRES", "CUATRO", "CINCO", "SEIS", "SIETE", "OCHO", "NUEVE",
            "DIEZ", "ONCE", "DOCE", "TRECE", "CATORCE", "QUINCE", "DIECISEIS",
            "DIECISIETE", "DIECIOCHO", "DIECINUEVE", "VEINTE", "VEINTIUNO",
            "VEINTIDOS", "VEINTITRES", "VEINTICUATRO", "VEINTICINCO",
            "VEINTISEIS", "VEINTISIETE", "VEINTIOCHO", "VEINTINUEVE"
        )
        DECENAS  = ("", "", "VEINTE", "TREINTA", "CUARENTA", "CINCUENTA",
                    "SESENTA", "SETENTA", "OCHENTA", "NOVENTA")
        CENTENAS = ("", "CIENTO", "DOSCIENTOS", "TRESCIENTOS", "CUATROCIENTOS",
                    "QUINIENTOS", "SEISCIENTOS", "SETECIENTOS", "OCHOCIENTOS", "NOVECIENTOS")

        def _triple_to_words(n: int) -> str:
            if n == 0: return ""
            if n == 100: return "CIEN"
            c = CENTENAS[n // 100]
            r = n % 100
            if r < 30:
                return f"{c} {UNIDADES[r]}".strip()
            d = DECENAS[r // 10]
            u = UNIDADES[r % 10]
            y = " Y " if u else ""
            return f"{c} {d}{y}{u}".strip()

        def money_to_words(amount_num) -> str:
            q = D(amount_num).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            entero   = int(q)
            centavos = int((q - Decimal(entero)) * 100)
            millones = entero // 1_000_000
            miles    = (entero // 1_000) % 1_000
            cientos  = entero % 1_000
            parts = []
            if millones:
                parts.append(_triple_to_words(millones))
                parts.append("MILLON" if millones == 1 else "MILLONES")
            if miles:
                parts.append("MIL" if miles == 1 else f"{_triple_to_words(miles)} MIL")
            if cientos or not parts:
                parts.append(_triple_to_words(cientos) or "CERO")
            entero_txt = " ".join(filter(None, parts)) or "CERO"
            if centavos == 0:
                cent_txt = "CERO"
            elif centavos < 30:
                cent_txt = UNIDADES[centavos]
            else:
                cent_txt = DECENAS[centavos // 10] + (" Y " + UNIDADES[centavos % 10] if centavos % 10 else "")
            return f"{entero_txt} DOLARES AMERICANOS CON {cent_txt} CENTAVOS (US$ {q:,.2f})"

        def fmt_money(n) -> str:
            return f"${D(n).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP):,.2f}"

        today_str         = datetime.utcnow().strftime("%Y-%m-%d")
        next_pmt_date_str = (datetime.utcnow() + timedelta(days=30)).strftime("%Y-%m-%d")

        area        = D(asset.area or 0)
        ppm         = D(asset.price_per_meter or 0)
        total_price = (area * ppm).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

        init_amt    = D(asset.initial_amount or 0).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        loan_amt    = D(asset.loan_amount or (total_price - init_amt)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        total_amt   = (init_amt + loan_amt).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        monthly_amt = D(asset.monthly_payment_amount or 0).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

        months_val   = int(asset.months or asset.offer_months or 0)
        int_rate_pct = D(asset.interest_rate or 0).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

        user_addr = " ".join(
            [s for s in [
                user.kyc_calle, user.kyc_numero, user.kyc_edificio,
                user.kyc_ciudad, user.kyc_sector, user.kyc_provincia, user.kyc_pais
            ] if s]
        ).strip()

        def P(s: str) -> str:
            return "{" + s + "}"

        init_words  = money_to_words(init_amt)
        loan_words  = money_to_words(loan_amt)
        total_words = money_to_words(total_amt)
        month_words = money_to_words(monthly_amt)
        remaining_words = loan_words

        template_name = "contrato_2.docx" if (int_rate_pct and int_rate_pct != 0) else "contrato_3.docx"
        template_path = f"/var/www/loan_app/static/documents/{template_name}"

        try:
            doc = Document(template_path)
        except Exception as exc:
            app.logger.error(f"[ADD_USER] contract template error: {exc}")
            flash("Could not load contract template.", "error")
            return

        mapping = {
            P("USER_NAME"): user.name or "",
            P("USER_LAST"): user.last_name or "",
            P("USER_ID"): user.kyc_rnc_cedula or "",
            P("user.kyc_lugar_constitucion_pais_ciudadania"): user.kyc_lugar_constitucion_pais_ciudadania or "",
            P("ADDRESS_COMBINED"): user_addr,
            P("ASSET_ADDRESS"): asset.address or "",
            P("ASSET_CATEGORY"): asset.category or "",
            P("ASSET_BLOCK"): asset.sub_category or "",
            P("ASSET_STREET"): asset.sub_sub_category or "",
            P("ASSET_AREA"): f"{asset.area}",
            P("asset.address"): asset.address or "",
            P("asset.sub_category"): asset.sub_category or "",
            P("asset.sub_sub_category"): asset.sub_sub_category or "",
            P("asset.area"): f"{asset.area}",
            P("todays_date"): legal_date_ascii_es(datetime.utcnow()),
            P("PRICE_METRO"): fmt_money(ppm),
            P("TOTAL_PRICE"): fmt_money(total_price),
            P("INITIAL_AMT"): fmt_money(init_amt),
            P("LOAN_AMT"):    fmt_money(loan_amt),
            P("TOTAL_AMT"):   fmt_money(total_amt),
            P("MONTH_PMT"):   fmt_money(monthly_amt),
            P("user.initial_amount"):         init_words,
            P("user.remaining_amount"):       loan_words,
            P("user.monthly_payment_amount"): month_words,
            P("user.amount"):                 total_words,
            P("total_amount"):                total_words,
            P("remaining_amount"):            remaining_words + " ",
            P("NEXT_PMT_DATE"): next_pmt_date_str,
            P("TODAY"):         today_str,
            P("user.months"):   str(months_val),
            P("INT_RATE"):      f"{int_rate_pct}",
            P("asset.interest_rate"): f"{int_rate_pct}%",
        }

        replace_placeholders_runs(doc, mapping)

        wt_map = {
            "{user.name}": user.name or "",
            "{user.last_name}": user.last_name or "",
            "{user.kyc_rnc_cedula}": user.kyc_rnc_cedula or "",
            "{user.kyc_calle, user.kyc_numero, user.kyc_edificio, user.kyc_ciudad, user.kyc_sector, user.kyc_provincia, user.kyc_pais}": user_addr,
        }
        replace_placeholders_runs(doc, wt_map)

        Path(upload_folder).mkdir(parents=True, exist_ok=True)
        safe_fname  = secure_filename(f"contract_draft_user{user.id}_asset{asset.id}.docx")
        draft_path  = os.path.join(upload_folder, safe_fname)
        doc.save(draft_path)

        asset.contract_draft_url = os.path.join(upload_folder, safe_fname)
        db.session.commit()

        html_email = f"""
<!DOCTYPE html><html lang="es"><body style="font-family:Arial,Helvetica,sans-serif;margin:0;padding:0;line-height:1.5">
  <table width="100%" cellpadding="0" cellspacing="0" border="0" style="background:#f5f5f5">
    <tr><td align="center">
      <table width="650" cellpadding="0" cellspacing="0" border="0" style="background:#ffffff;padding:24px;border-radius:8px">
        <tr><td align="center" style="padding-bottom:20px">
          <img src="https://app.farallonpc.com/static/img/logo.png" alt="Farallon Punta Cana" style="max-height:60px">
        </td></tr>
        <tr><td>
          <h2 style="color:#133a55;margin:0 0 16px 0">Borrador de Contrato de Opcion de Compra</h2>
          <p>Estimado/a {user.name or ''} {user.last_name or ''},</p>
          <p>Le agradecemos por confirmar su plan de pago y completar su formulario Conozca Su Cliente (KYC). Con esta informacion hemos emitido el <strong>primer borrador</strong> de su contrato de opcion de compra.</p>
          <p>Por favor descargue y revise el documento detenidamente. Si esta conforme con su contenido, haga clic en &quot;Aprobar Borrador&quot;.</p>
          <p style="text-align:center;padding:20px 0">
            <a href="https://app.farallonpc.com/approve_contract?asset_id={asset.id}" style="padding:12px 28px;background:#133a55;color:#ffffff;text-decoration:none;border-radius:4px">Aprobar Borrador</a>
            &nbsp;&nbsp;
            <a href="https://app.farallonpc.com/objections_contract?asset_id={asset.id}" style="padding:12px 28px;background:#888888;color:#ffffff;text-decoration:none;border-radius:4px">Tengo Objeciones</a>
          </p>
          <p>Gracias por elegir Farallon Punta Cana.</p>
        </td></tr>
        <tr><td align="center" style="font-size:0.8em;color:#777;padding-top:24px">
          2025 &copy; Farallon Punta Cana &middot; Todos los derechos reservados.
        </td></tr>
      </table>
    </td></tr>
  </table>
</body></html>
"""
        try:
            from sendgrid import SendGridAPIClient
            from sendgrid.helpers.mail import (Mail, Attachment, FileContent, FileName, FileType, Disposition)
            sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))
            with open(draft_path, "rb") as f:
                data_b64 = base64.b64encode(f.read()).decode()
            attachment = Attachment(
                FileContent(data_b64),
                FileName(safe_fname),
                FileType("application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
                Disposition("attachment")
            )
            email = Mail(
                from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                to_emails=user.email,
                subject="Your Contract Draft",
                html_content=html_email
            )
            email.attachment = attachment
            sg.send(email)
            try:
                notify_admins_contract_sent(asset, user)
            except Exception as _e:
                app.logger.warning("[ADD_USER] notify_admins_contract_sent: %s", _e)
            flash("Reservation saved and contract draft sent.", "success")
        except Exception as exc:
            app.logger.error(f"[ADD_USER] contract email error: {exc}")
            flash("Reserva creada; no se pudo enviar el borrador del contrato por correo.", "warning")

    # === helper to generate & email the GROUP contract draft ===
    def _send_group_contract_draft(owner: "User", partners: list["User"], asset: "Asset", upload_folder: str) -> None:
        from decimal import Decimal, ROUND_HALF_UP
        from docx import Document
        from pathlib import Path
        from datetime import datetime, timedelta
        from werkzeug.utils import secure_filename
        import base64, os

        def fmt_money(n) -> str:
            return f"${D(n).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP):,.2f}"

        # figures
        today_str         = datetime.utcnow().strftime("%Y-%m-%d")
        next_pmt_date_str = (datetime.utcnow() + timedelta(days=30)).strftime("%Y-%m-%d")

        area        = D(asset.area or 0)
        ppm         = D(asset.price_per_meter or 0)
        total_price = (area * ppm).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

        init_amt    = D(asset.initial_amount or 0).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        loan_amt    = D(asset.loan_amount or (total_price - init_amt)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        total_amt   = (init_amt + loan_amt).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        monthly_amt = D(asset.monthly_payment_amount or 0).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

        months_val   = int(asset.months or asset.offer_months or 0)
        int_rate_pct = D(asset.interest_rate or 0).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

        # group text builders (ASCII)
        def full_addr(u: "User") -> str:
            return " ".join([s for s in [
                getattr(u, "kyc_calle", None),
                getattr(u, "kyc_numero", None),
                getattr(u, "kyc_edificio", None),
                getattr(u, "kyc_ciudad", None),
                getattr(u, "kyc_sector", None),
                getattr(u, "kyc_provincia", None),
                getattr(u, "kyc_pais", None),
            ] if s]).strip()

        def nombre(u: "User") -> str:
            return f"{(u.name or '').strip()} {(u.last_name or '').strip()}".strip()

        def generales(u: "User") -> str:
            nm   = nombre(u)
            pais = (getattr(u, "kyc_lugar_constitucion_pais_ciudadania", "") or "").strip()
            idn  = (getattr(u, "kyc_rnc_cedula", "") or "").strip()
            adr  = full_addr(u)
            return f"{nm}, {pais}, mayor de edad, portador/a de la cedula de identidad y electoral No. {idn}, con domicilio en {adr}"

        def join_es(items: list[str]) -> str:
            items = [i for i in (items or []) if i]
            if not items: return ""
            if len(items) == 1: return items[0]
            if len(items) == 2: return f"{items[0]} y {items[1]}"
            return f"{'; '.join(items[:-1])}; y {items[-1]}"

        group_all      = [owner] + (partners or [])
        all_names      = [nombre(x) for x in group_all]
        partner_names  = [nombre(x) for x in (partners or [])]
        generales_list = [generales(x) for x in group_all]

        grupo_firmantes               = join_es(generales_list)
        grupo_firmantes_nombres       = join_es(partner_names) or ""
        grupo_firmantes_nombres_todos = join_es(all_names)
        grupo_firmantes_nombres_firma = "\n\n".join([f"______________________________\n{n}" for n in all_names])

        # load GROUP template (4 with interest, 5 without)
        template_name = "contrato_4.docx" if (int_rate_pct and int_rate_pct != 0) else "contrato_5.docx"
        template_path = f"/var/www/loan_app/static/documents/{template_name}"
        try:
            doc = Document(template_path)
        except Exception as exc:
            app.logger.error(f"[ADD_USER] group template error: {exc}")
            flash("No se pudo cargar la plantilla del contrato de grupo.", "error")
            return

        def P(s: str) -> str: return "{" + s + "}"

        owner_addr = full_addr(owner)

        mapping = {
            # legacy single-user tokens for safety
            P("USER_NAME"): owner.name or "",
            P("USER_LAST"): owner.last_name or "",
            P("USER_ID"): owner.kyc_rnc_cedula or "",
            P("user.kyc_lugar_constitucion_pais_ciudadania"): owner.kyc_lugar_constitucion_pais_ciudadania or "",
            P("ADDRESS_COMBINED"): owner_addr,

            # Asset
            P("ASSET_ADDRESS"): asset.address or "",
            P("ASSET_CATEGORY"): asset.category or "",
            P("ASSET_BLOCK"): asset.sub_category or "",
            P("ASSET_STREET"): asset.sub_sub_category or "",
            P("ASSET_AREA"): f"{asset.area}",
            P("asset.address"): asset.address or "",
            P("asset.sub_category"): asset.sub_category or "",
            P("asset.sub_sub_category"): asset.sub_sub_category or "",
            P("asset.area"): f"{asset.area}",

            # Dates
            P("todays_date"): legal_date_ascii_es(datetime.utcnow()),
            P("NEXT_PMT_DATE"): next_pmt_date_str,
            P("TODAY"): today_str,

            # Money
            P("PRICE_METRO"): fmt_money(ppm),
            P("TOTAL_PRICE"): fmt_money(total_price),
            P("INITIAL_AMT"): fmt_money(init_amt),
            P("LOAN_AMT"):    fmt_money(loan_amt),
            P("TOTAL_AMT"):   fmt_money(total_amt),
            P("MONTH_PMT"):   fmt_money(monthly_amt),

            P("user.months"):   str(months_val),
            P("INT_RATE"):      f"{int_rate_pct}",
            P("asset.interest_rate"): f"{int_rate_pct}%",

            # GROUP placeholders
            P("grupo_firmantes"): grupo_firmantes,
            P("grupo_firmantes_nombres"): grupo_firmantes_nombres,
            P("grupo_firmantes_nombres_firma"): grupo_firmantes_nombres_firma,
            P("grupo_firmantes_nombres_todos"): grupo_firmantes_nombres_todos,
        }

        replace_placeholders_runs(doc, mapping)

        # save & email
        Path(upload_folder).mkdir(parents=True, exist_ok=True)
        safe_fname = secure_filename(f"contract_draft_GROUP_user{owner.id}_asset{asset.id}.docx")
        draft_path = os.path.join(upload_folder, safe_fname)
        doc.save(draft_path)

        asset.contract_draft_url = os.path.join(upload_folder, safe_fname)
        db.session.commit()

        html_email = f"""
<!DOCTYPE html><html lang="es"><body style="font-family:Arial,Helvetica,sans-serif;margin:0;padding:0;line-height:1.5">
  <table width="100%" cellpadding="0" cellspacing="0" border="0" style="background:#f5f5f5">
    <tr><td align="center">
      <table width="650" cellpadding="0" cellspacing="0" border="0" style="background:#ffffff;padding:24px;border-radius:8px">
        <tr><td align="center" style="padding-bottom:20px">
          <img src="https://app.farallonpc.com/static/img/logo.png" alt="Farallon Punta Cana" style="max-height:60px">
        </td></tr>
        <tr><td>
          <h2 style="color:#133a55;margin:0 0 16px 0">Borrador de Contrato (Co-participes)</h2>
          <p>Estimado/a {owner.name or ''} {owner.last_name or ''},</p>
          <p>Hemos aprobado los KYC del grupo y emitido el borrador del contrato con todos los co-participes como "LA SEGUNDA PARTE".</p>
          <p>Por favor descargue y revise el documento detenidamente. Si esta conforme con su contenido, haga clic en "Aprobar Borrador".</p>
          <p style="text-align:center;padding:20px 0">
            <a href="https://app.farallonpc.com/approve_contract?asset_id={asset.id}" style="padding:12px 28px;background:#133a55;color:#ffffff;text-decoration:none;border-radius:4px">Aprobar Borrador</a>
            &nbsp;&nbsp;
            <a href="https://app.farallonpc.com/objections_contract?asset_id={asset.id}" style="padding:12px 28px;background:#888888;color:#ffffff;text-decoration:none;border-radius:4px">Tengo Objeciones</a>
          </p>
          <p>Gracias por elegir Farallon Punta Cana.</p>
        </td></tr>
        <tr><td align="center" style="font-size:0.8em;color:#777;padding-top:24px">
          2025 &copy; Farallon Punta Cana &middot; Todos los derechos reservados.
        </td></tr>
      </table>
    </td></tr>
  </table>
</body></html>
"""
        try:
            from sendgrid import SendGridAPIClient
            from sendgrid.helpers.mail import (Mail, Attachment, FileContent, FileName, FileType, Disposition)
            sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))
            with open(draft_path, "rb") as f:
                data_b64 = base64.b64encode(f.read()).decode()
            attachment = Attachment(
                FileContent(data_b64),
                FileName(safe_fname),
                FileType("application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
                Disposition("attachment")
            )
            email = Mail(
                from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                to_emails=[owner.email],
                subject="Borrador de Contrato (Co-participes)",
                html_content=html_email
            )
            email.attachment = attachment
            sg.send(email)
            try:
                notify_admins_contract_sent(asset, owner)
            except Exception as _e:
                app.logger.warning("[ADD_USER] notify_admins_contract_sent: %s", _e)
            flash("Contrato de grupo generado y enviado.", "success")
        except Exception as exc:
            app.logger.error(f"[ADD_USER] group contract email error: {exc}")
            flash("Contrato de grupo generado; no se pudo enviar por correo.", "warning")

    # -- internal: partners first; KYC de-dupe using roster status snapshot
    def _create_or_link_partners(main_user: "User", asset: "Asset", participants: list[dict]) -> list["User"]:
        """
        Returns ALL partner User objects linked to this asset (including existing roster entries),
        after creating/linking newcomers. Sends KYC only if not previously marked 'sent'.
        """
        from sqlalchemy import func
        from sqlalchemy.orm.attributes import flag_modified

        main_email_norm = (main_user.email or "").strip().lower()
        seen = set()
        clean = []
        for r in (participants or []):
            em = (str(r.get("email") or "").strip().lower())
            fn = (r.get("first_name") or "").strip()
            ln = (r.get("last_name")  or "").strip()
            mo = (r.get("mobile")     or "").strip()
            if not em or em == main_email_norm or em in seen:
                continue
            seen.add(em)
            clean.append({"first_name": fn, "last_name": ln, "email": em, "mobile": mo})

        # snapshot roster BEFORE change
        try:
            pjson = main_user.partner_ids or {}
            if isinstance(pjson, str):
                pjson = json.loads(pjson) if pjson.strip() else {}
        except Exception:
            pjson = {}
        key = str(asset.id)
        bucket_before = copy.deepcopy(pjson.get(key) or {})
        arr_before = bucket_before.get("partners") or []
        status_before = {str(x.get("id")): (x.get("kyc_status") or "").strip().lower()
                         for x in arr_before if isinstance(x, dict)}

        # create/link
        new_partners = []
        for r in clean:
            partner = User.query.filter(func.lower(User.email) == r["email"]).first()
            if partner is None:
                partner = User(
                    name=r["first_name"] or "",
                    last_name=r["last_name"] or "",
                    email=r["email"],
                    mobile=r["mobile"],
                    type="Partner",
                    broker_id=main_user.broker_id,
                )
                db.session.add(partner)
                try:
                    db.session.commit()
                except Exception:
                    db.session.rollback()
                    partner = User.query.filter(func.lower(User.email) == r["email"]).first()
                    if partner is None:
                        app.logger.warning("[ADD_USER] could not create partner %s", r["email"])
                        continue

            # ensure asset link
            try:
                units = set(partner.unit_numbers or [])
            except Exception:
                units = set()
            if asset.id not in units:
                units.add(asset.id)
                partner.unit_numbers = list(units)
                flag_modified(partner, "unit_numbers")
                db.session.add(partner)
                db.session.commit()

            new_partners.append(partner)

        # upsert roster (approved or sent) BEFORE emailing
        bucket = pjson.get(key) or {}
        arr = bucket.get("partners") or []
        by_id = {str(item.get("id")): item for item in arr if isinstance(item, dict)}

        newly_marked_sent_ids = set()

        for p in new_partners:
            pid = str(p.id)
            if _is_true(getattr(p, "kyc_approved", None)):
                by_id[pid] = {"id": p.id, "kyc_status": "approved"}
            else:
                if status_before.get(pid) != "sent":
                    by_id[pid] = {"id": p.id, "kyc_status": "sent"}
                    newly_marked_sent_ids.add(p.id)
                else:
                    by_id[pid] = {"id": p.id, "kyc_status": "sent"}

        # preserve existing entries (already in by_id)
        arr = list(by_id.values())
        bucket["partners"] = arr
        pjson[key] = bucket
        main_user.partner_ids = pjson
        from sqlalchemy.orm.attributes import flag_modified as _flag_modified_main
        _flag_modified_main(main_user, "partner_ids")
        db.session.add(main_user)
        db.session.commit()

        # send emails only to newly marked 'sent'
        partner_ids = [int(x.get("id")) for x in (bucket.get("partners") or []) if x and x.get("id") is not None]
        all_partners = User.query.filter(User.id.in_(partner_ids)).all() if partner_ids else []

        for p in all_partners:
            try:
                if _is_true(getattr(p, "kyc_approved", None)):
                    continue
                if p.id in newly_marked_sent_ids:
                    kyc_link = url_for("kyc", user_id=p.id, asset_id=asset.id, _external=True)
                    send_partner_kyc_invite(invitee=p, main_user=main_user, asset=asset, kyc_link=kyc_link)
            except Exception as em_exc:
                app.logger.warning("[ADD_USER] partner KYC email failure: %s", em_exc)

        return all_partners

    # ==================================================================
    # POST: save reservation (existing customer only)
    # ==================================================================
    if request.method == "POST":
        try:
            f              = request.form
            user_choice    = f["user_select"]
            asset_id       = int(f["asset_id"])
            sep_amount     = D(f["separation_amount"]).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            sep_grace_days = int(f["separation_grace_days"])
            sep_date       = datetime.utcnow()

            if not user_choice or user_choice == "new":
                return "Select an existing customer from the list.", 400

            user = User.query.get(int(user_choice))
            if not user:
                return f"User id {user_choice} not found", 404

            asset = Asset.query.get(asset_id)
            if not asset:
                return f"Asset id {asset_id} not found", 404

            if asset.owner_id and asset.owner_id != user.id:
                print(f"[ADD_USER] WARNING: asset {asset.id} was owned by {asset.owner_id}, overriding to {user.id}")
            asset.owner_id = user.id

            # plan approval check
            details_raw = asset.inquiry_details or {}
            try:
                details = json.loads(details_raw) if isinstance(details_raw, str) else (details_raw or {})
            except Exception:
                details = {}
            user_entries = details.get(str(user.id)) or []
            approved_for_user = any(
                str((e or {}).get("plan_status", "")).strip().lower() == "approved"
                for e in user_entries
            )
            if not approved_for_user:
                return (
                    "Este cliente no tiene un plan aprobado para esta propiedad "
                    "(plan_status != 'approved' en inquiry_details).",
                    400,
                )

            # reservation fields
            asset.separation_amount     = sep_amount
            asset.separation_grace_days = sep_grace_days
            asset.separation_date       = sep_date
            asset.offer_approved        = True
            db.session.add(asset)

            units = set(user.unit_numbers or [])
            units.add(asset_id)
            user.unit_numbers = list(units)
            if not user.broker_id:
                user.broker_id = session.get("user_id")
            if not user.status:
                user.status = json.dumps({"status 1": "Reserved"})
            db.session.add(user)

            # plan math
            plan = next((e for e in user_entries if str(e.get("plan_status", "")).strip().lower() == "approved"), None)
            if plan:
                plan_months   = int(plan.get("months") or 12)
                plan_initial  = D(plan.get("initial_payment") or 0).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
                plan_interest = bool(plan.get("interest"))

                area            = D(asset.area or 0)
                price_per_meter = D(asset.price_per_meter or 0)

                total_price = (area * price_per_meter).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
                loan_amount = (total_price - plan_initial).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

                if plan_interest:
                    rate_pct = D(asset.interest_rate if asset.interest_rate is not None else "18.00").quantize(Decimal("0.01"))
                    r = (rate_pct / Decimal("100")) / Decimal("12")
                    if plan_months > 0 and r > 0:
                        monthly = (loan_amount * r) / (Decimal("1") - (Decimal("1") + r) ** (-plan_months))
                    else:
                        monthly = loan_amount / plan_months if plan_months > 0 else Decimal("0")
                    interest_to_store = rate_pct
                else:
                    monthly = loan_amount / plan_months if plan_months > 0 else Decimal("0")
                    interest_to_store = Decimal("0.00")

                monthly = monthly.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

                asset.initial_amount         = plan_initial
                asset.loan_amount            = loan_amount
                asset.months                 = plan_months
                asset.interest_rate          = interest_to_store
                asset.monthly_payment_amount = monthly

                print(
                    "[ADD_USER] plan applied -> "
                    f"user_id={user.id} asset_id={asset.id} "
                    f"months={plan_months}, initial={plan_initial}, loan={loan_amount}, "
                    f"int%={interest_to_store}, monthly={monthly}"
                )
            else:
                print(f"[ADD_USER] WARNING: No approved plan entry found for user {user.id} in inquiry_details")

            db.session.commit()
            print(f"[ADD_USER] Reservation committed: user_id={user.id}, asset_id={asset.id}")

            try:
                notify_admins_unit_separada(asset, user)
            except Exception as _e:
                app.logger.warning("[ADD_USER] notify_admins_unit_separada: %s", _e)

            # participants: parse, create/link first
            participants = []
            try:
                if request.is_json:
                    body = request.get_json(silent=True) or {}
                    participants = body.get("participants") or []
                else:
                    pj = f.get("participants_json") or f.get("participants")
                    if pj:
                        participants = json.loads(pj)
            except Exception as _pe:
                app.logger.warning("[ADD_USER] participants parse warning: %s", _pe)
                participants = []

            all_partners = _create_or_link_partners(user, asset, participants)

            # receipt (optional)
            receipt_file = request.files.get("receipt_file")
            if receipt_file and allowed_file(receipt_file.filename):
                try:
                    pay_date = datetime.strptime(f["receipt_date"], "%Y-%m-%d").date()
                    amt_usd  = D(f["receipt_amount_usd"]).quantize(Decimal("0.01"))
                    pay_meth = f["receipt_method"]

                    ext = receipt_file.filename.rsplit(".", 1)[1].lower()
                    filename = secure_filename(_safe_filename(f"recibo_{user.id}", ext))
                    save_dir = os.path.join(app.config["UPLOAD_FOLDER"], "payment_receipts")
                    os.makedirs(save_dir, exist_ok=True)
                    filepath = os.path.join(save_dir, filename)
                    receipt_file.save(filepath)

                    receipt_url = url_for("uploads",
                                          filename=f"payment_receipts/{filename}",
                                          _external=True)

                    new_pay = UserPayment(
                        user_id           = user.id,
                        asset_id          = asset.id,
                        payment_date_time = datetime.combine(pay_date, datetime.min.time()),
                        currency          = "USD",
                        amount            = amt_usd,
                        payment_method    = pay_meth,
                        status            = "in review",
                        receipt_url       = receipt_url,
                        use_of_funds      = {},
                    )
                    db.session.add(new_pay)
                    db.session.commit()

                    try:
                        notify_admins_receipt_uploaded(new_pay, user, asset)
                    except Exception as _e:
                        app.logger.warning("[ADD_USER] notify_admins_receipt_uploaded: %s", _e)

                    print(f"[ADD_USER] Receipt stored -> {receipt_url}")

                except Exception as rec_err:
                    db.session.rollback()
                    app.logger.error("[ADD_USER] receipt error: %s", rec_err)
                    flash("Reserva creada, pero hubo un problema subiendo el recibo.", "warning")

            # final decision
            main_user_has_kyc = _is_true(user.kyc_approved)
            pending_partners  = [p for p in (all_partners or []) if not _is_true(getattr(p, "kyc_approved", None))]
            all_partners_ok   = len(pending_partners) == 0

            if approved_for_user and main_user_has_kyc and all_partners_ok:
                if all_partners:  # there are participants and everyone approved
                    _send_group_contract_draft(user, all_partners, asset, app.config["UPLOAD_FOLDER"])
                else:
                    _send_contract_draft(user, asset, app.config["UPLOAD_FOLDER"])
            else:
                if not main_user_has_kyc:
                    send_reservation_email(user, asset)
                if pending_partners:
                    send_main_user_waiting_partners_email(user, asset, pending_partners)
                flash("Reservation saved successfully.", "success")

            return redirect(url_for("users_list"))

        except Exception as exc:
            db.session.rollback()
            app.logger.error("[ADD_USER] error: %s", exc)
            return f"Internal error: {exc}", 500

    # ==================================================================
    # GET: render form (only existing customers w/ eligible inquiries)
    # ==================================================================
    current_user_id = session.get("user_id")

    broker_users = User.query.filter_by(broker_id=current_user_id).all()
    broker_users_by_id = {u.id: u for u in broker_users}

    from collections import defaultdict
    assets_per_user = defaultdict(list)

    unowned_assets = Asset.query.filter(Asset.owner_id.is_(None)).all()
    for a in unowned_assets:
        details = a.inquiry_details
        if not details:
            continue
        try:
            info = json.loads(details) if isinstance(details, str) else (details or {})
        except Exception:
            continue

        for uid_str, entries in info.items():
            try:
                uid = int(uid_str)
            except Exception:
                continue
            if uid not in broker_users_by_id:
                continue

            ok = False
            for e in (entries or []):
                pre = str(e.get("pre_kyc", "")).strip().lower()
                ps  = str(e.get("plan_status", "")).strip().lower()
                if pre == "complete" and ps == "approved":
                    ok = True
                    break
            if not ok:
                continue

            label = f"{a.sub_category} | {a.sub_sub_category} | {a.address}"
            assets_per_user[uid].append({
                "id": a.id,
                "label": label,
                "amount": float(a.separation_amount or 0),
                "days": int(a.separation_grace_days or 0),
            })

    users_selectable = [broker_users_by_id[uid] for uid in assets_per_user.keys()]

    return render_template(
        "new_loan_user.html",
        users_selectable=users_selectable,
        assets_per_user=assets_per_user,
        active_page="add_user",
    )

from sqlalchemy.orm.attributes import flag_modified
from sqlalchemy import func
from sqlalchemy.exc import IntegrityError

# ----------------------------------------------------------------------
#  PARTNERS ADD (de-duped KYC: update roster first, commit, then send)
# ----------------------------------------------------------------------
@app.route("/partners/add", methods=["POST"])
def partners_add():
    import json, copy
    try:
        payload = request.get_json(silent=True) or {}
        main_user_id = int(payload.get("main_user_id") or 0)
        asset_id     = int(payload.get("asset_id") or 0)
        participants = payload.get("participants") or []

        if not main_user_id or not asset_id:
            return jsonify({"ok": False, "error": "Missing main_user_id or asset_id"}), 400
        if not isinstance(participants, list) or not participants:
            return jsonify({"ok": False, "error": "No participants provided"}), 400

        main_user = User.query.get(main_user_id)
        if not main_user:
            return jsonify({"ok": False, "error": "Main user not found"}), 404

        asset = Asset.query.get(asset_id)
        if not asset:
            return jsonify({"ok": False, "error": "Asset not found"}), 404

        main_email_norm = (main_user.email or "").strip().lower()
        seen_emails = set()
        clean_rows = []
        for r in participants:
            em = (r.get("email") or "").strip().lower()
            fn = (r.get("first_name") or "").strip()
            ln = (r.get("last_name")  or "").strip()
            mo = (r.get("mobile")     or "").strip()
            if not em or em == main_email_norm or em in seen_emails:
                continue
            seen_emails.add(em)
            clean_rows.append({"first_name": fn, "last_name": ln, "email": em, "mobile": mo})

        if not clean_rows:
            return jsonify({"ok": False, "error": "No valid participants after filtering"}), 400

        # ---- snapshot current roster BEFORE change
        try:
            pjson = main_user.partner_ids or {}
            if isinstance(pjson, str):
                pjson = json.loads(pjson) if pjson.strip() else {}
        except Exception:
            pjson = {}
        key = str(asset_id)
        bucket_before = copy.deepcopy(pjson.get(key) or {})
        arr_before = bucket_before.get("partners") or []
        status_before = {str(x.get("id")): (x.get("kyc_status") or "").strip().lower()
                         for x in arr_before if isinstance(x, dict)}

        created_ids = []
        to_send_ids = set()

        bucket = pjson.get(key) or {}
        arr = bucket.get("partners") or []
        by_id = {str(item.get("id")): item for item in arr if isinstance(item, dict)}

        for r in clean_rows:
            partner = User.query.filter(func.lower(User.email) == r["email"]).first()
            if partner is None:
                partner = User(
                    name=r["first_name"] or "",
                    last_name=r["last_name"] or "",
                    email=r["email"],
                    mobile=r["mobile"],
                    type="Partner",
                    broker_id=main_user.broker_id
                )
                db.session.add(partner)
                try:
                    db.session.commit()
                except IntegrityError:
                    db.session.rollback()
                    partner = User.query.filter(func.lower(User.email) == r["email"]).first()
                    if partner is None:
                        app.logger.warning("[partners/add] could not create partner for %s", r["email"])
                        continue

            # ensure asset link
            try:
                units = set(partner.unit_numbers or [])
            except Exception:
                units = set()
            if asset_id not in units:
                units.add(asset_id)
                partner.unit_numbers = list(units)
                flag_modified(partner, "unit_numbers")
                db.session.add(partner)
                db.session.commit()

            created_ids.append(partner.id)

            pid = str(partner.id)
            if _is_true(getattr(partner, "kyc_approved", None)):
                by_id[pid] = {"id": partner.id, "kyc_status": "approved"}
            else:
                # only mark 'sent' + queue send if not previously 'sent'
                if status_before.get(pid) != "sent":
                    by_id[pid] = {"id": partner.id, "kyc_status": "sent"}
                    to_send_ids.add(partner.id)
                else:
                    by_id[pid] = {"id": partner.id, "kyc_status": "sent"}

        # write roster first, then commit, then send
        arr = list(by_id.values())
        bucket["partners"] = arr
        pjson[key] = bucket
        main_user.partner_ids = pjson
        flag_modified(main_user, "partner_ids")
        db.session.add(main_user)
        db.session.commit()

        # now actually send emails only to queued ids
        for pid in list(to_send_ids):
            try:
                p = User.query.get(pid)
                if p and not _is_true(getattr(p, "kyc_approved", None)):
                    kyc_link = url_for("kyc", user_id=p.id, asset_id=asset_id, _external=True)
                    send_partner_kyc_invite(invitee=p, main_user=main_user, asset=asset, kyc_link=kyc_link)
            except Exception as em_exc:
                app.logger.warning("[partners/add] email failure for partner_id=%s: %s", pid, em_exc)

        if not created_ids:
            return jsonify({"ok": False, "error": "No valid participants created"}), 400

        return jsonify({"ok": True, "created_ids": created_ids})

    except Exception as e:
        db.session.rollback()
        app.logger.error("[partners/add] error: %s", e)
        return jsonify({"ok": False, "error": "Internal error"}), 500


def send_partner_kyc_invite(invitee: "User", main_user: "User", asset: "Asset", kyc_link: str) -> None:
    """
    Sends the co-buyer KYC email to the *partner* (not the main user).
    """
    html = f"""<!DOCTYPE html>
<html lang="es"><head><meta charset="UTF-8"><title>Completar KYC - Co-comprador</title></head>
<body style="font-family:Segoe UI,Tahoma,Verdana,sans-serif;background:#f8f9fa;color:#333">
  <div style="max-width:650px;margin:auto;background:#fff;border-radius:8px;overflow:hidden;box-shadow:0 4px 12px rgba(0,0,0,.15)">
    <div style="background:#133a55;text-align:center;padding:20px">
      <img src="https://app.farallonpc.com/static/img/logo.png" alt="Farallon Punta Cana" style="max-height:60px">
    </div>
    <div style="padding:30px 20px">
      <h2 style="color:#133a55;margin-top:0">Formulario KYC para Co-comprador</h2>
      <p>Hola {(invitee.name or '')} {(invitee.last_name or '')},</p>
      <p>{(main_user.name or '')} {(main_user.last_name or '')} te ha agregado como co-comprador para el activo
      <strong>{asset.sub_category or ''} {asset.sub_sub_category or ''} - {asset.address or ''}</strong> en Farallon Punta Cana.</p>
      <p>Para avanzar, por favor completa tu formulario <em>Conozca a su Cliente (KYC)</em> en el siguiente enlace:</p>
      <p style="text-align:center;margin:24px 0">
        <a href="{kyc_link}" style="display:inline-block;padding:12px 28px;background:#133a55;color:#fff;text-decoration:none;border-radius:6px;font-weight:600">
          Completar mi KYC
        </a>
      </p>
      <p>Gracias por tu colaboracion.</p>
      <p style="margin:0">Equipo Farallon Punta Cana</p>
    </div>
  </div>
</body></html>"""
    try:
        from sendgrid import SendGridAPIClient
        from sendgrid.helpers.mail import Mail
        sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))
        msg = Mail(
            from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
            to_emails=[str(invitee.email or "").strip()],
            subject="Completar KYC - Co-comprador Farallon Punta Cana",
            html_content=html
        )
        sg.send(msg)
        app.logger.info("[partners/add] Co-buyer KYC sent to %s (partner_id=%s, asset_id=%s)",
                        invitee.email, invitee.id, asset.id)
    except Exception as exc:
        app.logger.error("[partners/add] send_partner_kyc_invite error: %s", exc)


import requests
from flask import jsonify, request

@app.route("/cedula_validate")
def cedula_validate() -> Response:               # type: ignore[name-defined]
    from flask import jsonify, request
    import requests, os, json

    print("------------------------------------------------------------")
    print("[CEDULA] new request")

    ced = (request.args.get("ced") or "").strip()
    print(f"[CEDULA] ced arg = '{ced}'")

    if not ced.isdigit() or len(ced) != 11:
        print("[CEDULA] bad input  must be 11 digits")
        return jsonify({"valid": False, "error": "bad-input"}), 400

    upstream_url = f"https://api.digital.gob.do/v3/cedulas/{ced}/validate"
    print(f"[CEDULA] proxying to {upstream_url}")

    try:
        # Upstream accepts plain GET; no auth headers needed for validation
        resp  = requests.get(upstream_url, timeout=6)
        body  = resp.text.strip()

        print(f"[CEDULA] upstream status = {resp.status_code}")
        print(f"[CEDULA] upstream body preview: {body[:80]!r}")

        # Normal 200  {"valid": true/false}
        if resp.status_code == 200:
            return jsonify(resp.json()), 200

        # Any non-200 comes back here so the client can decide what to do
        return (
            jsonify(
                {
                    "valid": False,
                    "error": f"upstream-{resp.status_code}",
                    "details": body[:250],  # truncate long HTML messages
                }
            ),
            resp.status_code,
        )

    except Exception as exc:
        print(f"[CEDULA] exception: {exc}")
        app.logger.error("Cedula API proxy error: %s", exc)
        return jsonify({"valid": False, "error": "proxy-fail"}), 502

CLIENT_UPLOAD_KYC_SID = "HXb7c7a42ca707d8018c0f2979fa9e29eb"   
TWILIO_WHATSAPP_FROM  = "whatsapp:+15166146044"                

def notify_admins_kyc_uploaded(buyer: "User") -> None:
    """
    Alert Admins who have either channel set to "YES" under
        "New KYC Form Uploaded": {"email":"YES|NO","whatsapp":"YES|NO"}
    """

    email_yes = func.json_unquote(
        func.json_extract(User.notifications,
                          '$."New KYC Form Uploaded"."email"')
    )
    wa_yes = func.json_unquote(
        func.json_extract(User.notifications,
                          '$."New KYC Form Uploaded"."whatsapp"')
    )

    admins = (
        User.query
        .filter(User.type.ilike("Admin"))
        .filter((email_yes == "YES") | (wa_yes == "YES"))
        .all()
    )
    if not admins:
        return                                         

    sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))

    html_body = (
        "<p>Hola Administrador,</p>"
        "<p>El cliente <strong>"
        f"{buyer.name} {buyer.last_name}</strong> (ID&nbsp;{buyer.id}) "
        "ha subido su formulario KYC.<br>"
        "Favor de revisarlo y aprobarlo, o comunicarse con el cliente "
        "para cualquier inconveniente.</p>"
    )

    for adm in admins:
        flags = (adm.notifications or {}).get("New KYC Form Uploaded", {})
        do_email = flags.get("email") == "YES" and adm.email
        do_wa    = flags.get("whatsapp") == "YES" and adm.mobile and adm.mobile.startswith("+")
        if do_email:
            try:
                sg.send(
                    Mail(
                        from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                        to_emails=[adm.email],
                        subject="Nuevo formulario KYC subido",
                        html_content=html_body,
                    )
                )
            except Exception as exc:
                app.logger.error("KYC-email %s", exc)

        # ------- WhatsApp template -------
        if do_wa:
            try:
                twilio_client.messages.create(
                    content_sid=CLIENT_UPLOAD_KYC_SID,
                    content_variables=json.dumps({
                        "1": f"{buyer.name} {buyer.last_name}",
                        "2": str(buyer.id)
                    }),
                    from_=TWILIO_WHATSAPP_FROM,
                    to="whatsapp:" + adm.mobile.lstrip("whatsapp:")
                )
            except Exception as exc:
                app.logger.error("KYC-wa %s", exc)

# ======================= ContractCentral: FULL KYC (ASCII-only, isolated names) =======================
CONTRACTCENTRAL_BASE_URL = os.environ.get("CONTRACTCENTRAL_BASE_URL", "https://app.contractcentral.us").rstrip("/")
CONTRACTCENTRAL_TEMPLATE_NAME_KYC_FULL = "Farallon - KYC (full) - AUTO"
CONTRACTCENTRAL_SKIN = "farallon-v1"
CONTRACTCENTRAL_LOGO_URL = "/img/logofarallon.png"
WEBHOOK_SECRET = (os.environ.get("WEBHOOK_SECRET") or "").encode("utf-8")


def _fmt(x):
    return (x or "").strip()

def _split_holder_kyc_full(fullname: str) -> tuple[str, str]:
    if not fullname:
        return ("", "")
    parts = fullname.strip().split()
    if len(parts) == 1:
        return (parts[0], "")
    cut = max(1, len(parts)//2)
    return (" ".join(parts[:cut]).strip(), " ".join(parts[cut:]).strip())

# ---------- ContractCentral client (FULL-KYC isolated) ----------
def _cc_login_session_kyc_full(email: str, password: str = "whatever") -> requests.Session:
    s = requests.Session()
    s.headers.update({"User-Agent": "loan_app/kyc_full"})
    s.post(
        f"{CONTRACTCENTRAL_BASE_URL}/login",
        headers={"Content-Type": "application/x-www-form-urlencoded"},
        data={"email": _fmt(email), "password": password},
        timeout=25, allow_redirects=True,
    )
    return s

def _cc_create_template_kyc_full(s: requests.Session, name: str, delta: dict) -> str:
    r = s.post(
        f"{CONTRACTCENTRAL_BASE_URL}/api/templates",
        headers={"Content-Type": "application/json"},
        data=json.dumps({"name": name, "kind": "manual", "delta": delta}),
        timeout=30, allow_redirects=False,
    )
    if r.is_redirect or r.status_code in (301, 302, 303, 307, 308):
        loc = r.headers.get("Location")
        raise RuntimeError(f"CC /api/templates redirected to {loc}. Not authenticated.")
    if r.status_code >= 300:
        raise RuntimeError(f"CC /api/templates {r.status_code}: {r.text[:400]}")
    if "json" not in (r.headers.get("Content-Type") or "").lower():
        raise RuntimeError(f"CC /api/templates non-JSON: {r.text[:400]}")
    data = r.json()
    tid = data.get("id") or data.get("templateId") or (data.get("template") or {}).get("id")
    if not tid:
        raise RuntimeError(f"CC /api/templates missing id: {data}")
    return tid

def _cc_send_kyc_full(
    s: requests.Session, template_id: str, sender_name: str, sender_email: str,
    subject: str, message: str, params: dict, signers: list, return_webhook: str = None
):
    payload = {
        "subject": subject, "message": message,
        "senderName": sender_name, "senderEmail": sender_email,
        "params": params or {}, "signers": signers or [],
    }
    if return_webhook:
        payload["returnWebhook"] = return_webhook
    r = s.post(
        f"{CONTRACTCENTRAL_BASE_URL}/api/templates/{template_id}/send",
        headers={"Content-Type": "application/json"},
        data=json.dumps(payload),
        timeout=30, allow_redirects=False,
    )
    if r.is_redirect or r.status_code in (301, 302, 303, 307, 308):
        loc = r.headers.get("Location")
        raise RuntimeError(f"CC send redirected to {loc}. Not authenticated.")
    if r.status_code >= 300:
        raise RuntimeError(f"CC send {r.status_code}: {r.text[:400]}")
    if "json" in (r.headers.get("Content-Type") or "").lower():
        return r.json()
    return {"raw": r.text}

def _buyer_snapshot_from_user(u: "User") -> dict:
    return {
        "id": u.id,
        "name": (getattr(u, "name", "") or "").strip(),
        "last_name": (getattr(u, "last_name", "") or "").strip(),
        "email": (getattr(u, "email", "") or getattr(u, "kyc_correo_electronico", "") or "").strip(),
    }

def _broker_snapshot_from_user(u: "User") -> dict:
    broker_id = getattr(u, "broker_id", None)
    if not broker_id:
        raise RuntimeError("broker_id is required on user")
    broker = User.query.get(broker_id)
    if not broker:
        raise RuntimeError(f"Broker user not found for broker_id={broker_id}")
    return {
        "id": broker.id,
        "name": (getattr(broker, "name", "") or "").strip(),
        "last_name": (getattr(broker, "last_name", "") or "").strip(),
        "email": (getattr(broker, "email", "") or "").strip(),
    }

# ---------- FULL KYC DELTA (ASCII labels only) ----------
def build_kyc_full_delta(logo_url: str = "") -> dict:
    BLUE = "#0B5CAB"; GRAPHITE = "#374151"; MUTED = "#6B7280"; SHADE = "#F2F4F7"
    HR = {"insert": "------------------------------------------------------------\n", "attributes": {"color": "#9CA3AF"}}
    def band(t): return {"insert": f"{t}\n", "attributes": {"bold": True, "background": SHADE, "color": BLUE}}
    def h1(t):  return {"insert": f"{t}\n", "attributes": {"bold": True, "header": 2, "color": BLUE, "align": "center"}}
    def small(t):return {"insert": f"{t}\n", "attributes": {"color": MUTED, "italic": True, "align": "center"}}
    def lbl(t): return {"insert": t, "attributes": {"bold": True, "color": GRAPHITE}}

    ops = []
    if logo_url:
        ops += [{"insert": {"image": logo_url}, "attributes": {"align": "center"}}, {"insert": "\n"}]
    ops += [h1('FORMULARIO "CONOZCA A SU CLIENTE" / Know Your Customer (KYC)'), small("Farallon Punta Cana SRL"), HR]

    # 1. Informacion General
    ops += [
        band("1. INFORMACION GENERAL / GENERAL INFORMATION"),
        lbl("Nombre Completo / Full Name: "), {"insert": {"parameter": {"key": "full_name"}}}, {"insert": "\n"},
        lbl("RNC / Cedula / ID: "), {"insert": {"parameter": {"key": "kyc_rnc_cedula"}}}, {"insert": "   "},
        lbl("Fecha de Constitucion / Nacimiento: "), {"insert": {"parameter": {"key": "kyc_fecha_constitucion_nacimiento"}}}, {"insert": "\n"},
        lbl("Razon Social / Nombre completo: "), {"insert": {"parameter": {"key": "kyc_razon_social_nombre_completo"}}}, {"insert": "\n"},
        lbl("Nombre Comercial: "), {"insert": {"parameter": {"key": "kyc_nombre_comercial"}}}, {"insert": "\n"},
        lbl("Lugar de constitucion / Pais - Ciudadania: "), {"insert": {"parameter": {"key": "kyc_lugar_constitucion_pais_ciudadania"}}}, {"insert": "\n"},
        lbl("Cantidad de Empleados: "), {"insert": {"parameter": {"key": "kyc_cantidad_empleados"}}}, {"insert": "   "},
        lbl("Tiempo de Operacion: "), {"insert": {"parameter": {"key": "kyc_tiempo_operacion"}}}, {"insert": "\n"},
        lbl("Registro Mercantil: "), {"insert": {"parameter": {"key": "kyc_registro_mercantil"}}}, {"insert": "\n\n"},
    ]

    # 2. Direccion
    ops += [
        band("2. DIRECCION / ADDRESS"),
        lbl("Calle / Street: "), {"insert": {"parameter": {"key": "kyc_calle"}}}, {"insert": "   "},
        lbl("Numero / No.: "), {"insert": {"parameter": {"key": "kyc_numero"}}}, {"insert": "   "},
        lbl("Edificio / Building: "), {"insert": {"parameter": {"key": "kyc_edificio"}}}, {"insert": "\n"},
        lbl("Sector: "), {"insert": {"parameter": {"key": "kyc_sector"}}}, {"insert": "   "},
        lbl("Ciudad / City: "), {"insert": {"parameter": {"key": "kyc_ciudad"}}}, {"insert": "   "},
        lbl("Provincia / Province: "), {"insert": {"parameter": {"key": "kyc_provincia"}}}, {"insert": "   "},
        lbl("Pais / Country: "), {"insert": {"parameter": {"key": "kyc_pais"}}}, {"insert": "\n\n"},
    ]

    # 3. Informacion de Actividad Economica
    ops += [
        band("3. INFORMACION DE ACTIVIDAD ECONOMICA / ECONOMIC INFORMATION"),
        lbl("Descripcion y Objetivo del Negocio: "), {"insert": {"parameter": {"key": "kyc_descripcion_negocio"}}}, {"insert": "\n"},
        lbl("Actividad Economica / Trabajo: "), {"insert": {"parameter": {"key": "kyc_actividad_economica_trabajo"}}}, {"insert": "   "},
        lbl("Sector Economico / Posicion: "), {"insert": {"parameter": {"key": "kyc_sector_economico_posicion"}}}, {"insert": "\n"},
        lbl("Ventas / Ingresos / Salario: "), {"insert": {"parameter": {"key": "kyc_ventas_ingresos_salario"}}}, {"insert": "   "},
        lbl("Capital Pagado / Otros Ingresos: "), {"insert": {"parameter": {"key": "kyc_capital_pagado_otros_ingresos"}}}, {"insert": "\n"},
        lbl("Total Activo: "), {"insert": {"parameter": {"key": "kyc_total_activo"}}}, {"insert": "   "},
        lbl("Total Pasivo: "), {"insert": {"parameter": {"key": "kyc_total_pasivo"}}}, {"insert": "\n"},
        lbl("Productos / Servicios que venden: "), {"insert": {"parameter": {"key": "kyc_productos_servicios_venden"}}}, {"insert": "\n"},
        lbl("Porcentaje aproximado recibido en efectivo: "), {"insert": {"parameter": {"key": "kyc_porcentaje_efectivo"}}}, {"insert": "\n\n"},
    ]

    # 4. Contacto
    ops += [
        band("4. CONTACTO / CONTACT INFORMATION"),
        lbl("Telefono Contacto Laboral: "), {"insert": {"parameter": {"key": "kyc_telefono1"}}}, {"insert": "   "},
        lbl("Extension: "), {"insert": {"parameter": {"key": "kyc_extension"}}}, {"insert": "\n"},
        lbl("Correo Electronico: "), {"insert": {"parameter": {"key": "kyc_correo_electronico"}}}, {"insert": "   "},
        lbl("Pagina Web: "), {"insert": {"parameter": {"key": "kyc_pagina_web"}}}, {"insert": "\n\n"},
    ]

    # 5. Proveedores / Referencias (3)
    for i in range(1, 4):
        ops += [
            band(f"5.{i} PROVEEDORES / REFERENCIAS (Entrada {i})"),
            lbl("Nombre: "), {"insert": {"parameter": {"key": f"kyc_proveedorRef{i}_nombre"}}}, {"insert": "   "},
            lbl("Identificacion: "), {"insert": {"parameter": {"key": f"kyc_proveedorRef{i}_identificacion"}}}, {"insert": "   "},
            lbl("Telefono: "), {"insert": {"parameter": {"key": f"kyc_proveedorRef{i}_telefono"}}}, {"insert": "\n"},
            lbl("Productos / Servicios / Vinculo: "), {"insert": {"parameter": {"key": f"kyc_proveedorRef{i}_productosServiciosVinculo"}}}, {"insert": "\n\n"},
        ]

    # 6. Clientes (3)
    for j in range(1, 4):
        ops += [
            band(f"6.{j} PRINCIPALES CLIENTES (Cliente {j})"),
            lbl("Nombre: "), {"insert": {"parameter": {"key": f"kyc_cliente{j}_nombre"}}}, {"insert": "   "},
            lbl("Identificacion: "), {"insert": {"parameter": {"key": f"kyc_cliente{j}_identificacion"}}}, {"insert": "   "},
            lbl("Telefono: "), {"insert": {"parameter": {"key": f"kyc_cliente{j}_telefono"}}}, {"insert": "\n"},
            lbl("Pais: "), {"insert": {"parameter": {"key": f"kyc_cliente{j}_pais"}}}, {"insert": "   "},
            lbl("Tipo de Entidad: "), {"insert": {"parameter": {"key": f"kyc_cliente{j}_tipoEntidad"}}}, {"insert": "\n\n"},
        ]

    # 7. Referencias Comerciales (2)
    for k in range(1, 2+1):
        ops += [
            band(f"7.{k} REFERENCIAS COMERCIALES (Ref {k})"),
            lbl("Proposito de la Relacion: "), {"insert": {"parameter": {"key": f"kyc_refCom{k}_proposito"}}}, {"insert": "\n"},
            lbl("Nombre: "), {"insert": {"parameter": {"key": f"kyc_refCom{k}_nombre"}}}, {"insert": "   "},
            lbl("Identificacion: "), {"insert": {"parameter": {"key": f"kyc_refCom{k}_identificacion"}}}, {"insert": "\n"},
            lbl("Pais donde opera: "), {"insert": {"parameter": {"key": f"kyc_refCom{k}_paisOpera"}}}, {"insert": "   "},
            lbl("Correo: "), {"insert": {"parameter": {"key": f"kyc_refCom{k}_correo"}}}, {"insert": "   "},
            lbl("Nombre de Contacto: "), {"insert": {"parameter": {"key": f"kyc_refCom{k}_nombreContacto"}}}, {"insert": "\n"},
            lbl("Telefono: "), {"insert": {"parameter": {"key": f"kyc_refCom{k}_telefono"}}}, {"insert": "   "},
            lbl("Direccion: "), {"insert": {"parameter": {"key": f"kyc_refCom{k}_direccion"}}}, {"insert": "\n\n"},
        ]

    # 8. Beneficiario Final
    ops += [
        band("8. BENEFICIARIO FINAL / ULTIMATE BENEFICIARY (Solo Negocio)"),
        lbl("Nombre Completo: "), {"insert": {"parameter": {"key": "kyc_beneficiarioFinal_nombreCompleto"}}}, {"insert": "\n"},
        lbl("Ocupacion: "), {"insert": {"parameter": {"key": "kyc_beneficiarioFinal_ocupacion"}}}, {"insert": "   "},
        lbl("Identificacion: "), {"insert": {"parameter": {"key": "kyc_beneficiarioFinal_identificacion"}}}, {"insert": "\n"},
        lbl("Fecha de Nacimiento: "), {"insert": {"parameter": {"key": "kyc_beneficiarioFinal_fechaNacimiento"}}}, {"insert": "   "},
        lbl("Nacionalidad: "), {"insert": {"parameter": {"key": "kyc_beneficiarioFinal_nacionalidad"}}}, {"insert": "\n"},
        lbl("Telefono: "), {"insert": {"parameter": {"key": "kyc_beneficiarioFinal_telefono"}}}, {"insert": "   "},
        lbl("Direccion: "), {"insert": {"parameter": {"key": "kyc_beneficiarioFinal_direccion"}}}, {"insert": "\n\n"},
    ]

    # 9. Declaraciones
    ops += [
        band("9. DECLARACIONES / DECLARATIONS"),
        lbl("Investigaciones ilicitas o FT?: "), {"insert": {"parameter": {"key": "kyc_investigaciones_ilicitas"}}}, {"insert": "\n"},
        lbl("Explicacion: "), {"insert": {"parameter": {"key": "kyc_explicacion_investigaciones"}}}, {"insert": "\n"},
        lbl("PEP?: "), {"insert": {"parameter": {"key": "kyc_pep"}}}, {"insert": "\n\n"},
    ]

    # 10. Accionistas / Propietarios (5)
    for i in range(1, 6):
        ops += [
            band(f"10.{i} ACCIONISTAS / PROPIETARIOS (Hasta 5) - {i}"),
            lbl("Nombre: "), {"insert": {"parameter": {"key": f"kyc_accProp{i}_nombre"}}}, {"insert": "   "},
            lbl("Identificacion: "), {"insert": {"parameter": {"key": f"kyc_accProp{i}_identificacion"}}}, {"insert": "\n"},
            lbl("Fecha de Nacimiento: "), {"insert": {"parameter": {"key": f"kyc_accProp{i}_fechaNacimiento"}}}, {"insert": "   "},
            lbl("Nacionalidad: "), {"insert": {"parameter": {"key": f"kyc_accProp{i}_nacionalidad"}}}, {"insert": "\n"},
            lbl("% Acciones: "), {"insert": {"parameter": {"key": f"kyc_accProp{i}_porcentajeAcciones"}}}, {"insert": "   "},
            lbl("Direccion: "), {"insert": {"parameter": {"key": f"kyc_accProp{i}_direccion"}}}, {"insert": "\n\n"},
        ]

    # 11. Directores (2)
    for i in range(1, 3):
        ops += [
            band(f"11.{i} DIRECTORES - {i}"),
            lbl("Nombre y Apellido: "), {"insert": {"parameter": {"key": f"kyc_director{i}_nombreApellido"}}}, {"insert": "   "},
            lbl("Identificacion: "), {"insert": {"parameter": {"key": f"kyc_director{i}_identificacion"}}}, {"insert": "\n"},
            lbl("Cargo que Ocupa: "), {"insert": {"parameter": {"key": f"kyc_director{i}_cargo"}}}, {"insert": "   "},
            lbl("Telefono: "), {"insert": {"parameter": {"key": f"kyc_director{i}_telefono"}}}, {"insert": "\n"},
            lbl("Direccion: "), {"insert": {"parameter": {"key": f"kyc_director{i}_direccion"}}}, {"insert": "\n\n"},
        ]

    # 12. Intermediario de Operaciones (Opcional)
    ops += [
        band("12. INTERMEDIARIO DE OPERACIONES (Opcional)"),
        lbl("Nombre: "), {"insert": {"parameter": {"key": "kyc_intermediario_nombre"}}}, {"insert": "   "},
        lbl("Identificacion: "), {"insert": {"parameter": {"key": "kyc_intermediario_identificacion"}}}, {"insert": "\n"},
        lbl("Puesto: "), {"insert": {"parameter": {"key": "kyc_intermediario_puesto"}}}, {"insert": "   "},
        lbl("Fecha de Nacimiento: "), {"insert": {"parameter": {"key": "kyc_intermediario_fechaNacimiento"}}}, {"insert": "\n"},
        lbl("Nacionalidad: "), {"insert": {"parameter": {"key": "kyc_intermediario_nacionalidad"}}}, {"insert": "\n\n"},
    ]

    # 13. Referencias Bancarias (2)
    for i in range(1, 3):
        ops += [
            band(f"13.{i} REFERENCIAS BANCARIAS - Banco {i}"),
            lbl("Nombre del Banco: "), {"insert": {"parameter": {"key": f"kyc_banco{i}_nombre"}}}, {"insert": "   "},
            lbl("Moneda: "), {"insert": {"parameter": {"key": f"kyc_banco{i}_moneda"}}}, {"insert": "\n"},
            lbl("Tipo de Cuenta: "), {"insert": {"parameter": {"key": f"kyc_banco{i}_tipoCuenta"}}}, {"insert": "   "},
            lbl("No. de Cuenta: "), {"insert": {"parameter": {"key": f"kyc_banco{i}_noCuenta"}}}, {"insert": "\n"},
            lbl("Proposito de la Cuenta: "), {"insert": {"parameter": {"key": f"kyc_banco{i}_propositoCuenta"}}}, {"insert": "   "},
            lbl("Oficial de Cuenta: "), {"insert": {"parameter": {"key": f"kyc_banco{i}_oficialCuenta"}}}, {"insert": "\n"},
            lbl("Telefono: "), {"insert": {"parameter": {"key": f"kyc_banco{i}_telefono"}}}, {"insert": "\n\n"},
        ]

    # 14. Documentos (nota informativa)
    ops += [
        band("14. DOCUMENTOS REQUERIDOS / REQUIRED DOCUMENTS"),
        {"insert": "Adjunte:\n"},
        {"insert": "1) Copia de cedula o pasaporte vigente.\n", "attributes": {"list": "bullet"}},
        {"insert": "2) Comprobante de domicilio (factura de servicio publico) a su nombre.\n", "attributes": {"list": "bullet"}},
        {"insert": "Nota: Informacion tratada con estricta confidencialidad y provista a requerimiento de la autoridad competente.\n"},
        {"insert": "\n"},
    ]

    # Signature block
    ops += [
        HR,
        {"insert": {"signatureBlock": {
            "dateKey": "date_signed",
            "columns": 2,
            "signers": [
                {"role": "Cliente / Buyer", "name": "{buyer_name}", "email": "{buyer_email}", "sigKey": "sig_buyer"},
                {"role": "Representante / Representative of Farallon Punta Cana SRL", "name": "{rep_name}", "email": "{rep_email}", "sigKey": "sig_rep"}
            ]
        }}},
        {"insert": "\n"}
    ]
    return {"ops": ops}

def _cc_create_and_send_kyc_full(buyer_snap: dict, broker_snap: dict, params: dict) -> dict:
    if not broker_snap or not broker_snap.get("email"):
        raise RuntimeError("Broker email required for CC login")
    s = _cc_login_session_kyc_full(email=broker_snap["email"])
    delta = build_kyc_full_delta(logo_url=params.get("logo_url", ""))
    template_id = _cc_create_template_kyc_full(s, CONTRACTCENTRAL_TEMPLATE_NAME_KYC_FULL, delta)

    buyer_full = f"{_fmt(buyer_snap.get('name'))} {_fmt(buyer_snap.get('last_name'))}".strip() or "Cliente"
    buyer_email = _fmt(buyer_snap.get("email"))
    rep_full    = f"{_fmt(broker_snap.get('name'))} {_fmt(broker_snap.get('last_name'))}".strip() or "Representante"
    rep_email   = _fmt(broker_snap.get("email"))

    signers = [
        {"role": "Cliente / Buyer", "name": buyer_full, "email": buyer_email},
        {"role": "Representante / Representative of Farallon Punta Cana SRL", "name": rep_full, "email": rep_email},
    ]
    p = dict(params or {})
    p.update({
        "buyer_name": buyer_full, "buyer_email": buyer_email,
        "rep_name": rep_full, "rep_email": rep_email,
        "date_signed": datetime.utcnow().strftime("%Y-%m-%d"),
        "__skin": CONTRACTCENTRAL_SKIN,
        "__doc":  "kyc-full",
        "__ver":  "v2",         # optional version pin
        "logo_url": CONTRACTCENTRAL_LOGO_URL,
    })
    subject = f"KYC - {buyer_full}"
    message = "Por favor revise y firme el formulario KYC.\nPlease review and sign the KYC form."

    user_id  = str(params.get("user_id", "")).strip()
    asset_id = str(params.get("asset_id", "")).strip() if params.get("asset_id") else ""
    qs = f"user_id={user_id}" + (f"&asset_id={asset_id}" if asset_id else "")
    return_webhook = f"https://app.farallonpc.com/api/webhook_env_kyc_full?{qs}" if user_id else None

    send_resp = _cc_send_kyc_full(
        s, template_id, rep_full, rep_email, subject, message, p, signers,
        return_webhook=return_webhook
    )
    return {"template_id": template_id, "send": send_resp}

def _fire_cc_after_commit_kyc_full(buyer_snapshot, broker_snapshot, params):
    try:
        out = _cc_create_and_send_kyc_full(buyer_snapshot, broker_snapshot, params)
        app.logger.info("ContractCentral FULL-KYC sent: %s", str(out)[:600])
    except Exception as e:
        app.logger.exception("ContractCentral FULL-KYC flow failed: %s", e)

# ---------- field filtering for persona ----------
# exact keys that are business-only in the UI (hidden when user_type == persona)
_BUSINESS_ONLY_KEYS = set([
    # section 1
    "kyc_cantidad_empleados", "kyc_tiempo_operacion", "kyc_registro_mercantil", "kyc_nombre_comercial",
    # section 3
    "kyc_descripcion_negocio", "kyc_total_activo", "kyc_total_pasivo", "kyc_productos_servicios_venden", "kyc_porcentaje_efectivo",
    # section 6 (clientes)
    *[f"kyc_cliente{j}_{suf}" for j in range(1,4) for suf in ("nombre","identificacion","telefono","pais","tipoEntidad")],
    # section 8 (beneficiario final)
    "kyc_beneficiarioFinal_nombreCompleto","kyc_beneficiarioFinal_ocupacion","kyc_beneficiarioFinal_identificacion",
    "kyc_beneficiarioFinal_fechaNacimiento","kyc_beneficiarioFinal_nacionalidad","kyc_beneficiarioFinal_telefono","kyc_beneficiarioFinal_direccion",
    # section 10 (accionistas)
    *[f"kyc_accProp{i}_{suf}" for i in range(1,6) for suf in ("nombre","identificacion","fechaNacimiento","nacionalidad","porcentajeAcciones","direccion")],
    # section 11 (directores)
    *[f"kyc_director{i}_{suf}" for i in range(1,3) for suf in ("nombreApellido","identificacion","cargo","telefono","direccion")],
])

def _filter_params_for_user_type(params: dict, user_type: str) -> dict:
    if (user_type or "").lower() != "persona":
        return params
    return {k: v for k, v in params.items() if k not in _BUSINESS_ONLY_KEYS}

import os, json, uuid, hashlib, hmac

PUBLIC_BASE_URL = os.getenv("PUBLIC_BASE_URL", "https://app.contractcentral.us")
# WEBHOOK_SECRET may be str or bytes
_WS = os.getenv("WEBHOOK_SECRET", "")
WEBHOOK_SECRET = _WS.encode("utf-8") if isinstance(_WS, str) else _WS  # now bytes or b""

def _trunc(b, n=3000):
    s = b if isinstance(b, str) else (b.decode("utf-8", "replace") if isinstance(b, (bytes, bytearray)) else str(b))
    return s[:n] + ("...[truncated]" if len(s) > n else "")

@app.route("/api/webhook_env_kyc_full", methods=["POST"])
def webhook_env_kyc_full():
    rid = str(uuid.uuid4())[:8]
    try:
        ip = request.headers.get("X-Forwarded-For", request.remote_addr)
        raw = request.get_data() or b""
        print(f"[KYC {rid}] IN POST {request.path} ip={ip}", flush=True)
        print(f"[KYC {rid}] Query: user_id={request.args.get('user_id')} asset_id={request.args.get('asset_id')}", flush=True)
        print(f"[KYC {rid}] Headers: CT={request.headers.get('Content-Type','')} UA={request.headers.get('User-Agent','')}", flush=True)
        print(f"[KYC {rid}] X-CC-Webhook-Signature: {'<present>' if request.headers.get('X-CC-Webhook-Signature') else '<missing>'}", flush=True)
        print(f"[KYC {rid}] Raw body: {_trunc(raw, 4000)}", flush=True)

        # ---- HMAC verify (optional) ----
        if WEBHOOK_SECRET:
            sent_sig = request.headers.get("X-CC-Webhook-Signature", "") or ""
            exp_sig  = hmac.new(WEBHOOK_SECRET, raw, hashlib.sha256).hexdigest()
            ok = hmac.compare_digest(sent_sig, exp_sig)
            print(f"[KYC {rid}] HMAC sent={sent_sig} exp={exp_sig} -> {'OK' if ok else 'FAIL'}", flush=True)
            if not ok:
                return {"ok": False, "req_id": rid, "error": "Bad signature"}, 403
        else:
            print(f"[KYC {rid}] HMAC skipped (no WEBHOOK_SECRET)", flush=True)

        # ---- Parse JSON ----
        data = request.get_json(silent=True) or {}
        print(f"[KYC {rid}] JSON: {json.dumps(data)[:4000]}", flush=True)

        # ---- user_id: query first, then payload.params.user_id as fallback ----
        user_id = request.args.get("user_id", type=int)
        if not user_id:
            try:
                user_id = int((data.get("params", {}) or {}).get("user_id") or 0)
            except Exception:
                user_id = 0
        if not user_id:
            print(f"[KYC {rid}] Missing user_id (query & payload)", flush=True)
            return {"ok": False, "req_id": rid, "error": "Missing user_id"}, 400

        user = User.query.get(user_id)
        if not user:
            print(f"[KYC {rid}] User not found: {user_id}", flush=True)
            return {"ok": False, "req_id": rid, "error": "User not found"}, 404

        # ---- Build the real PDF URL from envelopeId ----
        envelope_id = (data.get("envelopeId") or "").strip()
        status_raw  = (data.get("status") or "").strip()
        status_lc   = status_raw.lower()

        if envelope_id:
            pdf_url = f"{PUBLIC_BASE_URL.rstrip('/')}/envelopes/{envelope_id}.pdf"
        else:
            pdf_url = ""  # nothing to build
        print(f"[KYC {rid}] envelopeId={envelope_id!r} -> pdf_url={pdf_url!r} status={status_raw!r}", flush=True)

        # ---- Persist fields ----
        if status_lc in {"complete", "completed", "returned", "signed"}:
            user.kyc_received = True
            print(f"[KYC {rid}] user.kyc_received = True", flush=True)

        if pdf_url:
            user.kyc_url = pdf_url
            print(f"[KYC {rid}] user.kyc_url = {pdf_url}", flush=True)
        else:
            print(f"[KYC {rid}] No envelopeId in payload; kyc_url unchanged", flush=True)

        # ---- Your status bookkeeping (unchanged) ----
        old_status = user.status
        try:
            st = json.loads(user.status) if user.status else {}
        except json.JSONDecodeError:
            print(f"[KYC {rid}] user.status invalid JSON; resetting", flush=True)
            st = {}
        st["status 2"] = "Reserved"
        if "status 4" in st and "Pending Contract" not in st.values():
            st["status 5"] = "Pending Contract"
        user.status = json.dumps(st)
        print(f"[KYC {rid}] status(old)={old_status} -> status(new)={user.status}", flush=True)

        db.session.commit()
        print(f"[KYC {rid}] COMMIT OK for user_id={user_id}", flush=True)
        return {"ok": True, "req_id": rid}
    except Exception as e:
        db.session.rollback()
        print(f"[KYC {rid}] ERROR: {e}", flush=True)
        return {"ok": False, "req_id": rid, "error": str(e)}, 500

# ---------- Main KYC endpoint ----------
@app.route("/kyc", methods=["GET", "POST"])
def kyc():
    user_id = request.args.get("user_id")
    print("[DEBUG] Received user_id:", user_id)
    if not user_id:
        print("[ERROR] No user_id provided.")
        return "No user_id provided.", 400

    user = User.query.get(user_id)
    if not user:
        print(f"[ERROR] No user found with id={user_id}.")
        return f"No user found with id={user_id}.", 404
    print(f"[DEBUG] Fetched user: {getattr(user,'name','')} {getattr(user,'last_name','')} (ID: {user.id})")

    def set_if_missing(obj, attr, default):
        if getattr(obj, attr, None) is None:
            setattr(obj, attr, default)

    if request.method == "POST":
        print("[DEBUG] Handling POST request for KYC.")

        # persist user_type from hidden toggle ("persona" or "negocio")
        posted_user_type = (request.form.get("user_type") or "").strip().lower()
        if posted_user_type in ("persona", "negocio"):
            user.user_type = posted_user_type
        elif not getattr(user, "user_type", None):
            user.user_type = "persona"

        # bind full_name -> split to name/last_name
        full_name = (request.form.get("full_name") or "").strip()
        if full_name:
            n, ln = _split_holder_kyc_full(full_name)
            user.name = n
            user.last_name = ln
            print("[DEBUG] Split full_name:", full_name, "->", user.name, "|", user.last_name)

        # --- General Information ---
        user.kyc_lugar_constitucion_pais_ciudadania = request.form.get("kyc_lugar_constitucion_pais_ciudadania") or None
        user.kyc_cantidad_empleados = request.form.get("kyc_cantidad_empleados") or None
        user.kyc_tiempo_operacion = request.form.get("kyc_tiempo_operacion") or None
        user.kyc_rnc_cedula = request.form.get("kyc_rnc_cedula") or None
        user.kyc_registro_mercantil = request.form.get("kyc_registro_mercantil") or None

        date_str = request.form.get("kyc_fecha_constitucion_nacimiento")
        try:
            user.kyc_fecha_constitucion_nacimiento = datetime.strptime(date_str, "%Y-%m-%d").date() if date_str else None
        except Exception as e:
            print("[ERROR] Failed to convert kyc_fecha_constitucion_nacimiento:", e)
            user.kyc_fecha_constitucion_nacimiento = None

        user.kyc_razon_social_nombre_completo = request.form.get("kyc_razon_social_nombre_completo") or None
        user.kyc_nombre_comercial = request.form.get("kyc_nombre_comercial") or None

        # --- Address ---
        user.kyc_calle = request.form.get("kyc_calle") or None
        user.kyc_numero = request.form.get("kyc_numero") or None
        user.kyc_edificio = request.form.get("kyc_edificio") or None
        user.kyc_sector = request.form.get("kyc_sector") or None
        user.kyc_ciudad = request.form.get("kyc_ciudad") or None
        user.kyc_provincia = request.form.get("kyc_provincia") or None
        user.kyc_pais = request.form.get("kyc_pais") or None

        # --- Economic Information ---
        user.kyc_descripcion_negocio = request.form.get("kyc_descripcion_negocio") or None
        user.kyc_actividad_economica_trabajo = request.form.get("kyc_actividad_economica_trabajo") or None
        user.kyc_sector_economico_posicion = request.form.get("kyc_sector_economico_posicion") or None
        user.kyc_ventas_ingresos_salario = request.form.get("kyc_ventas_ingresos_salario") or None
        user.kyc_capital_pagado_otros_ingresos = request.form.get("kyc_capital_pagado_otros_ingresos") or None
        user.kyc_total_activo = request.form.get("kyc_total_activo") or None
        user.kyc_total_pasivo = request.form.get("kyc_total_pasivo") or None
        user.kyc_productos_servicios_venden = request.form.get("kyc_productos_servicios_venden") or None
        user.kyc_porcentaje_efectivo = request.form.get("kyc_porcentaje_efectivo") or None

        # --- Contact Information ---
        user.kyc_telefono1 = request.form.get("kyc_telefono1") or None
        user.kyc_extension = request.form.get("kyc_extension") or None
        user.kyc_correo_electronico = request.form.get("kyc_correo_electronico") or None
        user.kyc_pagina_web = request.form.get("kyc_pagina_web") or None

        # --- Overrides for User Model ---
        user.id_number = request.form.get("kyc_rnc_cedula") or user.id_number
        address_parts = [
            request.form.get("kyc_calle") or "",
            request.form.get("kyc_numero") or "",
            request.form.get("kyc_edificio") or "",
            request.form.get("kyc_sector") or ""
        ]
        user.address = " ".join(part for part in address_parts if part) or user.address
        user.city = request.form.get("kyc_ciudad") or user.city
        user.province_state = request.form.get("kyc_provincia") or user.province_state
        user.zip_postal = request.form.get("kyc_zip_postal") or user.zip_postal
        user.phone = request.form.get("kyc_telefono1") or user.phone

        # --- Ensure complex attributes exist BEFORE use ---
        set_if_missing(user, "kyc_proveedores_referencias", [])
        set_if_missing(user, "kyc_principales_clientes", [])
        set_if_missing(user, "kyc_referencias_comerciales", [])
        set_if_missing(user, "kyc_beneficiario_final", {})
        set_if_missing(user, "kyc_declaraciones", {})
        set_if_missing(user, "kyc_referencias_bancarias", [])
        set_if_missing(user, "kyc_accProp", [])
        set_if_missing(user, "kyc_directores", [])
        set_if_missing(user, "kyc_intermediario_operaciones", {})
        set_if_missing(user, "copy_of_id", {})

        # --- References & Clients ---
        def get_references(prefix, count):
            refs = []
            for i in range(1, count + 1):
                ref = {
                    "nombre": request.form.get(f"{prefix}{i}_nombre") or "",
                    "identificacion": request.form.get(f"{prefix}{i}_identificacion") or "",
                    "telefono": request.form.get(f"{prefix}{i}_telefono") or "",
                    "productosServiciosVinculo": request.form.get(f"{prefix}{i}_productosServiciosVinculo") or "",
                }
                refs.append(ref)
            return refs

        user.kyc_proveedores_referencias = get_references("kyc_proveedorRef", 3)
        user.kyc_principales_clientes = get_references("kyc_cliente", 3)

        # --- Commercial References ---
        user.kyc_referencias_comerciales = [
            {
                "proposito": request.form.get(f"kyc_refCom{i}_proposito") or "",
                "nombre": request.form.get(f"kyc_refCom{i}_nombre") or "",
                "identificacion": request.form.get(f"kyc_refCom{i}_identificacion") or "",
                "pais_opera": request.form.get(f"kyc_refCom{i}_paisOpera") or "",
                "correo": request.form.get(f"kyc_refCom{i}_correo") or "",
                "nombre_contacto": request.form.get(f"kyc_refCom{i}_nombreContacto") or "",
                "telefono": request.form.get(f"kyc_refCom{i}_telefono") or "",
                "direccion": request.form.get(f"kyc_refCom{i}_direccion") or "",
            }
            for i in range(1, 3)
        ]

        # --- Final Beneficiary ---
        user.kyc_beneficiario_final = {
            "nombre_completo": request.form.get("kyc_beneficiarioFinal_nombreCompleto") or "",
            "ocupacion": request.form.get("kyc_beneficiarioFinal_ocupacion") or "",
            "identificacion": request.form.get("kyc_beneficiarioFinal_identificacion") or "",
            "fecha_nacimiento": request.form.get("kyc_beneficiarioFinal_fechaNacimiento") or "",
            "nacionalidad": request.form.get("kyc_beneficiarioFinal_nacionalidad") or "",
            "telefono": request.form.get("kyc_beneficiarioFinal_telefono") or "",
            "direccion": request.form.get("kyc_beneficiarioFinal_direccion") or "",
        }

        # --- Declarations ---
        user.kyc_declaraciones = {
            "investigaciones_ilicitas": request.form.get("kyc_investigaciones_ilicitas") or "",
            "explicacion_investigaciones": request.form.get("kyc_explicacion_investigaciones") or "",
            "pep": request.form.get("kyc_pep") or "",
        }

        # --- Bank References ---
        user.kyc_referencias_bancarias = [
            {
                "nombre_banco": request.form.get(f"kyc_banco{i}_nombre") or "",
                "moneda": request.form.get(f"kyc_banco{i}_moneda") or "",
                "tipo_cuenta": request.form.get(f"kyc_banco{i}_tipoCuenta") or "",
                "numero_cuenta": request.form.get(f"kyc_banco{i}_noCuenta") or "",
                "proposito_cuenta": request.form.get(f"kyc_banco{i}_propositoCuenta") or "",
                "oficial_cuenta": request.form.get(f"kyc_banco{i}_oficialCuenta") or "",
                "telefono": request.form.get(f"kyc_banco{i}_telefono") or "",
            }
            for i in range(1, 3)
        ]

        # --- File Upload Handling (cedula mandatory) ---
        if 'kyc_mi_cedula' not in request.files or request.files['kyc_mi_cedula'].filename == '':
            flash("You must upload a copy of your cedula in PDF format.")
            return redirect(request.url)

        mi_cedula_file = request.files['kyc_mi_cedula']
        if mi_cedula_file and allowed_file(mi_cedula_file.filename):
            mi_cedula_filename = secure_filename(mi_cedula_file.filename)
            mi_cedula_filename = f"mi_cedula_{user_id}_{mi_cedula_filename}"
            mi_cedula_path = os.path.join(app.config['UPLOAD_FOLDER'], mi_cedula_filename)
            try:
                mi_cedula_file.save(mi_cedula_path)
            except Exception as e:
                flash("Error saving your cedula file.", "warning")
                return redirect(request.url)
            user.copy_of_id['mi_cedula'] = mi_cedula_path
        else:
            flash("Your cedula copy must be a PDF file.")
            return redirect(request.url)

        # Intermediario optional file if intermediario section filled
        intermediario_fields = [
            request.form.get("kyc_intermediario_nombre"),
            request.form.get("kyc_intermediario_identificacion"),
            request.form.get("kyc_intermediario_puesto"),
            request.form.get("kyc_intermediario_fechaNacimiento"),
            request.form.get("kyc_intermediario_nacionalidad")
        ]
        intermediario_filled = any(field for field in intermediario_fields)
        if intermediario_filled:
            if 'kyc_cedula_intermediario' not in request.files or request.files['kyc_cedula_intermediario'].filename == '':
                flash("You must upload the intermediary cedula PDF if Section 12 has data.")
                return redirect(request.url)

            cedula_intermediario_file = request.files['kyc_cedula_intermediario']
            if cedula_intermediario_file and allowed_file(cedula_intermediario_file.filename):
                cedula_intermediario_filename = secure_filename(cedula_intermediario_file.filename)
                cedula_intermediario_filename = f"cedula_intermediario_{user_id}_{cedula_intermediario_filename}"
                cedula_intermediario_path = os.path.join(app.config['UPLOAD_FOLDER'], cedula_intermediario_filename)
                try:
                    cedula_intermediario_file.save(cedula_intermediario_path)
                except Exception as e:
                    flash("Error saving the intermediary cedula file.", "warning")
                    return redirect(request.url)
                user.copy_of_id['cedula_intermediario'] = cedula_intermediario_path
            else:
                flash("The intermediary cedula must be a PDF file.")
                return redirect(request.url)
        else:
            if 'cedula_intermediario' in user.copy_of_id:
                del user.copy_of_id['cedula_intermediario']

        # mark locally as received and update status
        user.kyc_received = True
        try:
            current_status = json.loads(user.status) if user.status else {}
        except json.JSONDecodeError:
            current_status = {}
        current_status["status 2"] = "Reserved"
        if "status 4" in current_status:
            current_status["status 5"] = "Pending Contract"
        user.status = json.dumps(current_status)

        # commit all local writes first
        try:
            db.session.commit()
            print("[DEBUG] KYC information committed to the database for user ID:", user.id)
        except Exception as e:
            db.session.rollback()
            flash("Error committing KYC information.", "danger")
            return redirect(request.url)

        # -------- Build params for ContractCentral (from submitted form) --------
        params_for_cc = {}
        for k in request.form.keys():
            params_for_cc[k] = request.form.get(k) or ""

        # enrich with server-side values
        full_name_joined = f"{(user.name or '').strip()} {(user.last_name or '').strip()}".strip()
        params_for_cc["full_name"] = full_name_joined
        params_for_cc["kyc_fecha_constitucion_nacimiento"] = request.form.get("kyc_fecha_constitucion_nacimiento") or ""
        params_for_cc["logo_url"] = CONTRACTCENTRAL_LOGO_URL
        params_for_cc["user_id"] = user.id
        asset_id_q = request.args.get("asset_id")
        if asset_id_q:
            params_for_cc["asset_id"] = str(asset_id_q)

        # filter if persona (only visible fields are sent)
        params_filtered = _filter_params_for_user_type(params_for_cc, getattr(user, "user_type", "persona"))

        # buyer and broker snapshots (strictly via user.broker_id)
        buyer_snap = _buyer_snapshot_from_user(user)
        broker_snap = _broker_snapshot_from_user(user)

        # asynchronous fire to ContractCentral
        _fire_cc_after_commit_kyc_full(
            buyer_snapshot=buyer_snap,
            broker_snapshot=broker_snap,
            params=params_filtered
        )

        flash("Tu informacion fue guardada y se envio para firma electronica.", "success")
        return redirect(url_for('kyc', user_id=user.id))

    # GET: prefill full name for the new field
    pre_full_name = " ".join([p for p in [getattr(user, "name", ""), getattr(user, "last_name", "")] if p]).strip()
    print("[DEBUG] Rendering KYC form for user:", getattr(user,'name',''), getattr(user,'last_name',''))
    return render_template("kyc.html", user=user, pre_full_name=pre_full_name)


from collections import defaultdict, OrderedDict
from decimal import Decimal, ROUND_HALF_UP
from datetime import datetime
import json

# ---------------------------------------------------------------------------
# helper: late flag
# ---------------------------------------------------------------------------
def user_is_late(u: "User") -> bool:
    today = datetime.utcnow().date()
    for p in (u.statement_of_accounts or []):
        if p.get("payment_status"):
            continue          # already paid
        try:
            due = datetime.strptime(p["due_payment_date"], "%Y-%m-%d").date()
            if due < today:
                return True
        except Exception:
            pass
    return False


# ---------------------------------------------------------------------------
# helper: applied -> capital (never negative)
# ---------------------------------------------------------------------------
def capital_from_allocation(applied: Decimal,
                            interest: Decimal,
                            late: Decimal) -> Decimal:
    cap = applied - interest - late
    return cap if cap > 0 else Decimal("0")

def total_capital_paid(user: User) -> Decimal:

    total = Decimal("0")

    # fetch every receipt for this customer
    receipts = UserPayment.query.filter_by(user_id=user.id).all()

    for r in receipts:
        uof = r.use_of_funds or {}
        if isinstance(uof, str):
            try:
                uof = json.loads(uof)
            except json.JSONDecodeError:
                continue

        # walk each allocation on the receipt
        for pay_no, amt in uof.items():
            if pay_no.startswith(("SEP-", "INI-")):
                #  special instalments are NOT counted
                continue
            try:
                total += Decimal(str(amt))
            except Exception:
                pass

    # round to cents
    return total.quantize(Decimal("0.01"))

from decimal   import Decimal, ROUND_HALF_UP
from datetime  import datetime
from dateutil.relativedelta import relativedelta
from sqlalchemy.orm.attributes import flag_modified

APORTE_CAPITAL_SID = "HXbc18bed09fd990152380be446648c5ce"

def notify_admins_capital_payment(buyer: "User",
                                  usd_amount: Decimal) -> None:

    email_yes = func.json_unquote(
        func.json_extract(User.notifications,
                          '$."Capital Payment Applied"."email"')
    )
    wa_yes = func.json_unquote(
        func.json_extract(User.notifications,
                          '$."Capital Payment Applied"."whatsapp"')
    )

    admins = (
        User.query
        .filter(User.type.ilike("Admin"))
        .filter((email_yes == "YES") | (wa_yes == "YES"))
        .all()
    )
    if not admins:
        return

    amt_str   = f"USD {usd_amount:,.2f}"
    full_name = f"{buyer.name} {buyer.last_name}"

    sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))
    html_body = (
        f"<p>Hola Administrador, el cliente <strong>{full_name}</strong> "
        f"con id <strong>{buyer.id}</strong> ha hecho un "
        f"<strong>aporte a capital</strong> por monto <strong>{amt_str}</strong>.</p>"
    )

    for adm in admins:
        flags   = (adm.notifications or {}).get("Capital Payment Applied", {})
        do_mail = flags.get("email") == "YES" and adm.email
        do_wa   = flags.get("whatsapp") == "YES" and adm.mobile and adm.mobile.startswith("+")

        if do_mail:
            try:
                sg.send(Mail(
                    from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                    to_emails=[adm.email],
                    subject="Aporte a capital aplicado",
                    html_content=html_body,
                ))
            except Exception as exc:
                app.logger.error("CAP-mail %s", exc)

        if do_wa:
            try:
                twilio_client.messages.create(
                    content_sid=APORTE_CAPITAL_SID,
                    content_variables=json.dumps({
                        "1": full_name,
                        "2": str(buyer.id),
                        "3": amt_str
                    }),
                    from_=TWILIO_WHATSAPP_FROM,
                    to="whatsapp:" + adm.mobile.lstrip("whatsapp:")
                )
            except Exception as exc:
                app.logger.error("CAP-wa %s", exc)

# --------------------------------------------------------------------------
#  POST /apply_capital_payment
#     Body: { "user_id": 12, "asset_id": 34, "receipt_id": 99 }
# --------------------------------------------------------------------------
@app.route("/apply_capital_payment", methods=["POST"])
def apply_capital_payment():
    data       = request.get_json(force=True) or {}
    user_id    = data.get("user_id")
    asset_id   = data.get("asset_id")
    receipt_id = data.get("receipt_id")
    print("[CAP] body:", data, flush=True)

    # ---------- sanity checks --------------------------------------------
    if not all([user_id, asset_id, receipt_id]):
        return jsonify(success=False, error="missing parameters"), 400

    rcpt  = UserPayment.query.get(receipt_id)
    asset = Asset.query.get(asset_id)
    if (not rcpt or not asset or
        rcpt.user_id != user_id or asset.owner_id != user_id):
        return jsonify(success=False, error="user / receipt / asset mismatch"), 404

    # ---------- remaining balance on receipt -----------------------------
    uof = rcpt.use_of_funds or {}
    if isinstance(uof, str):
        try:
            uof = json.loads(uof)
        except json.JSONDecodeError:
            uof = {}

    used     = sum(Decimal(str(v)) for v in uof.values())
    balance  = (Decimal(str(rcpt.amount)) - used).quantize(Decimal("0.01"))
    print(f"[CAP] receipt balance = {balance}", flush=True)

    if balance < Decimal("0.01"):
        return jsonify(success=False, error="nothing left on receipt"), 400

    # ---------- work on the asset schedule -------------------------------
    soa = asset.statement_of_accounts or []
    # sort by original due date (oldest first)
    soa.sort(key=lambda r: r.get("due_payment_date", ""))

    touched_idx = []
    today_iso   = datetime.utcnow().strftime("%Y-%m-%d")

    for idx, row in enumerate(soa):
        if balance < Decimal("0.01"):
            break
        if row.get("payment_status"):                 # already paid
            continue
        if row["payment_number"].startswith(("SEP-", "INI-")):
            continue                                   # skip specials

        capital_due      = Decimal(str(row.get("due_payment_capital", "0") or "0"))
        already_applied  = Decimal(str(row.get("applied_amount", "0") or "0"))
        cap_left         = max(capital_due - already_applied, Decimal("0.00"))
        if cap_left <= 0:
            continue

        use   = min(cap_left, balance)
        balance -= use
        balance  = balance.quantize(Decimal("0.01"), ROUND_HALF_UP)

        # zero the interest, mark paid, set new dates
        row["due_payment_interest"] = "0.00"
        row["due_payment_amount"]   = f"{capital_due:.2f}"
        row["applied_amount"]       = f"{capital_due:.2f}"
        row["payment_status"]       = True
        row["paid_on_date"]         = today_iso
        row["due_payment_date"]     = today_iso

        touched_idx.append(idx)
        uof[row["payment_number"]] = f"{use:.2f}"

        print(f"[CAP] cleared capital on {row['payment_number']}  use={use}", flush=True)

    # ---------- cascade date shift for future quotas ---------------------
    if touched_idx:
        last_paid_date = datetime.strptime(
            soa[touched_idx[-1]]["due_payment_date"], "%Y-%m-%d").date()
        next_date = last_paid_date + relativedelta(months=+1)

        for row in soa[touched_idx[-1] + 1:]:
            if row.get("payment_status"):
                continue
            old_date = row.get("due_payment_date")
            row["due_payment_date"] = next_date.strftime("%Y-%m-%d")
            print(f"[CAP] move {row['payment_number']} {old_date} -> {row['due_payment_date']}",
                  flush=True)
            next_date += relativedelta(months=+1)

    # ---------- persist --------------------------------------------------
    rcpt.use_of_funds           = uof
    asset.statement_of_accounts = soa
    flag_modified(rcpt,  "use_of_funds")
    flag_modified(asset, "statement_of_accounts")

    try:
        db.session.add_all([rcpt, asset])
        db.session.commit()
        notify_admins_capital_payment(asset.owner, rcpt.amount)

        print("[CAP] commit OK. balance left:", balance, flush=True)
    except Exception as exc:
        db.session.rollback()
        print("[CAP] DB error:", exc, flush=True)
        return jsonify(success=False, error="db error"), 500

    # send mail if receipt fully depleted
    if balance < Decimal("0.01"):
        try:
            _email_receipt_fully_used(asset.owner, rcpt)  # asset.owner is User obj
        except Exception as e:
            app.logger.error(f"[CAP] email error: {e}")

    return jsonify(success=True, message="Capital payment applied")


def _remaining_unallocated(receipt: UserPayment) -> Decimal:

    uof = receipt.use_of_funds or {}
    if isinstance(uof, str):
        try: uof = json.loads(uof)
        except: uof = {}
    used = sum(Decimal(str(v)) for v in uof.values())
    return (Decimal(str(receipt.amount)) - used).quantize(Decimal("0.01"))

from collections import defaultdict, OrderedDict
from decimal     import Decimal, ROUND_HALF_UP
from datetime    import datetime
import json

def nz(val, fallback=0):
    return fallback if val is None else val



from collections import defaultdict, OrderedDict
from decimal      import Decimal, ROUND_HALF_UP
from datetime     import datetime
import json

def nz(val, fallback=0):
    return fallback if val is None else val

def _capital_paid(asset: Asset) -> Decimal:
    """
    Suma el capital efectivamente pagado para un asset.
    Capital pagado por cuota = min(applied_total, due_payment_capital).
    """
    total = Decimal("0")
    if not asset.statement_of_accounts:
        return total

    for row in asset.statement_of_accounts:
        pay_no = row.get("payment_number")
        if not pay_no:
            continue

        applied, _ = _applied_totals_asset(asset.id, pay_no)
        cap_due    = Decimal(str(row.get("due_payment_capital", 0)))
        total     += min(applied, cap_due)

    return total


from collections import defaultdict, OrderedDict
from datetime import datetime, timedelta
from decimal import Decimal
import json

from flask import render_template, session, redirect, url_for


def _iter_inquiry_assets_for_user(user_id: int):
    """
    Yield (asset, latest_rec) for assets whose inquiry_ids or inquiry_details
    include this user_id. latest_rec is the last entry from inquiry_details[user_id]
    (or {} if not present).
    """
    uid_str = str(user_id)

    # Prefilter: inquiry_ids string contains uid
    maybe = Asset.query.filter(
        Asset.inquiry_ids.isnot(None),
        Asset.inquiry_ids.ilike(f"%{uid_str}%")
    ).all()

    by_id = {a.id: a for a in maybe}

    # Also pick up assets where inquiry_ids wasn't set but inquiry_details has the key
    more = Asset.query.filter(Asset.inquiry_details.isnot(None)).all()
    for a in more:
        if a.id in by_id:
            continue
        det = a.inquiry_details or {}
        if isinstance(det, dict) and uid_str in det:
            by_id[a.id] = a

    # Return latest inquiry record for this user on each asset
    for a in by_id.values():
        det = a.inquiry_details or {}
        user_list = det.get(uid_str)
        latest = user_list[-1] if isinstance(user_list, list) and user_list else {}
        yield a, latest

from collections import defaultdict, OrderedDict
from datetime import datetime, timedelta
from decimal import Decimal
import json

from flask import render_template, session, redirect, url_for

# Assuming these models / app exist in your project
# from yourapp import app
# from yourapp.models import User, Asset, BrokerCompany


def _iter_inquiry_assets_for_user(user_id: int):
    """
    Yield (asset, latest_rec) for assets whose inquiry_ids or inquiry_details
    include this user_id. latest_rec is the last entry from inquiry_details[user_id]
    (or {} if not present).
    """
    uid_str = str(user_id)

    # Prefilter: inquiry_ids string contains uid
    maybe = Asset.query.filter(
        Asset.inquiry_ids.isnot(None),
        Asset.inquiry_ids.ilike(f"%{uid_str}%")
    ).all()

    by_id = {a.id: a for a in maybe}

    # Also pick up assets where inquiry_ids wasn't set but inquiry_details has the key
    more = Asset.query.filter(Asset.inquiry_details.isnot(None)).all()
    for a in more:
        if a.id in by_id:
            continue
        det = a.inquiry_details or {}
        if isinstance(det, dict) and uid_str in det:
            by_id[a.id] = a

    # Return latest inquiry record for this user on each asset
    for a in by_id.values():
        det = a.inquiry_details or {}
        user_list = det.get(uid_str)
        latest = user_list[-1] if isinstance(user_list, list) and user_list else {}
        yield a, latest

@app.route("/users_list", methods=["GET"])
def users_list():
    """
    Customers/agents/users dashboard (per-asset bucketing).

    Bucketing rules (per asset):
      - Sold Units (a.k.a. Contract Signed): statement_of_accounts exists and is non-empty.
      - Separated Units:
          * contract_status present AND no statement_of_accounts, OR
          * separation amount/date present AND no statement_of_accounts.
      - Inquiries: inquiry-only assets (no assigned unit; comes from inquiry tables).
      - Reserved: attached asset without SOA, separation, or contract status.

    A user can appear in multiple buckets (one row per ASSET per bucket).

    IMPORTANT: If an asset appears in Reserved / Separated Units / Sold Units,
    suppress any Inquiry entries for that same asset id across the whole page.

    NEW: Attached assets are displayed **only once** under their primary owner
    (asset.owner_id). If owner_id is missing, we still show the attached asset
    only once total.
    """
    try:
        viewer_id = session.get("user_id")
        if not viewer_id:
            return redirect(url_for("login"))

        viewer = User.query.get(viewer_id)
        if viewer is None:
            return "User not found", 404

        viewer_type        = (viewer.type or "").strip()
        viewer_company_id  = viewer.company_id
        viewer_broker_type = (viewer.broker_type or "").strip().lower()
        viewer_full_name   = f"{(viewer.name or '').strip()} {(viewer.last_name or '').strip()}"

        # Non-brokers / non-admins: blank shell
        if viewer_type not in {"Admin", "Broker"}:
            return render_template(
                "users_list.html",
                users_by_status = {},
                kpi             = {"Reserved": 0, "In Contract": 0, "Loan Active": 0},
                active_page     = "users",
                viewer_type     = viewer_type,
                now             = datetime.utcnow(),
            )

        # Lookups
        all_users    = User.query.all()
        broker_users = User.query.filter(User.type == "Broker").all()
        companies    = BrokerCompany.query.all()

        company_name = {c.id: (c.company_name or "Independent").strip() for c in companies}
        broker_name  = {b.id: f"{(b.name or '').strip()} {(b.last_name or '').strip()}" for b in broker_users}

        firm_admin = viewer_type == "Broker" and viewer_broker_type == "admin"
        allowed_broker_ids = (
            {b.id for b in broker_users}                                       if viewer_type == "Admin" else
            {b.id for b in broker_users if b.company_id == viewer_company_id}  if firm_admin            else
            {viewer_id}
        )

        # Output buckets (status -> company -> broker -> [users])
        users_by_status_bucket = defaultdict(lambda: defaultdict(lambda: defaultdict(list)))

        # KPIs (counted per asset)
        kpi = {"Reserved": 0, "In Contract": 0, "Loan Active": 0}
        now = datetime.utcnow()

        # Track assets that already appear as Reserved/Separated/Signed to suppress inquiries
        taken_asset_ids: set[int] = set()

        def _join_addr(uobj):
            parts = [
                getattr(uobj, "kyc_calle", None),
                getattr(uobj, "kyc_numero", None),
                getattr(uobj, "kyc_edificio", None),
                getattr(uobj, "kyc_sector", None),
            ]
            return " ".join(p for p in parts if p)

        def embed_spouse(cust_dict, user_obj):
            # Always set conyugue_id if present; also populate spouse object if found
            if getattr(user_obj, "conyugue_id", None):
                cust_dict["conyugue_id"] = user_obj.conyugue_id
                s = User.query.get(user_obj.conyugue_id)
                if s:
                    cust_dict["spouse"] = {
                        "name": (s.name or "").strip(),
                        "last_name": (s.last_name or "").strip(),
                        "email": (s.email or getattr(s, "kyc_correo_electronico", "") or "").strip(),
                        "mobile": (s.mobile or getattr(s, "kyc_telefono1", "") or "").strip(),
                        "id_number": (getattr(s, "kyc_rnc_cedula", None) or getattr(s, "cedula", None) or ""),
                        "address": _join_addr(s),
                        "city": (getattr(s, "kyc_ciudad", "") or "").strip(),
                        "country": (getattr(s, "kyc_pais", "") or "").strip(),
                    }

        def _capital_paid(asset: "Asset") -> Decimal:
            """Sum of capital portions from paid statements."""
            total = Decimal("0")
            soa = getattr(asset, "statement_of_accounts", None)
            if not soa or not isinstance(soa, list):
                return total
            for row in soa:
                try:
                    if row.get("payment_status"):
                        total += Decimal(str(row.get("due_payment_capital") or "0"))
                except Exception:
                    continue
            return total

        def _make_asset_dict(asset):
            # SOA presence
            soa = asset.statement_of_accounts or None
            has_oa = False  # legacy guard (kept for compatibility)
            has_soa = bool(soa and isinstance(soa, (list, tuple)) and len(soa) > 0)

            # oldest unpaid date (for payment_flag)
            oldest_due = None
            if soa:
                unpaid = [p for p in soa if not p.get("payment_status")]
                if unpaid:
                    try:
                        oldest_due = min(
                            datetime.strptime(p["due_payment_date"], "%Y-%m-%d")
                            for p in unpaid
                            if p.get("due_payment_date")
                        )
                    except Exception:
                        oldest_due = None

            pay_flag = "Late" if oldest_due and oldest_due < now else ("Current" if oldest_due else "-")

            a = asset.to_dict()
            loan_amt  = Decimal(str(a.get("loan_amount") or 0))
            cap_paid  = _capital_paid(asset)
            balance   = max(loan_amt - cap_paid, Decimal("0"))

            return {
                "id": asset.id,
                "unit_number": asset.id,

                # separation info
                "separation_amount": float(a.get("separation_amount") or 0),
                "separation_grace_days": int(a.get("separation_grace_days") or 0),
                "separation_date": asset.separation_date,
                "separation_status": (
                    "Current"
                    if (asset.separation_date and (asset.separation_date + timedelta(days=int(asset.separation_grace_days or 0))) >= now)
                    else ("Late" if asset.separation_date else "-")
                ),

                # contract / links
                "offer_sent": bool(a.get("offer_sent")),
                "offer_approved": bool(a.get("offer_approved")),
                "contract_url": a.get("contract_url"),
                "contract_status": a.get("contract_status"),

                # loan figures
                "loan_amount": float(loan_amt),
                "balance": float(balance),
                "initial_amount": float(a.get("initial_amount") or 0),
                "interest_rate": float(a.get("interest_rate") or 0),

                # schedule helpers
                "payment_day": a.get("payment_day"),
                "statement_of_accounts": soa,
                "has_oa": has_oa,
                "has_soa": has_soa,
                "next_due_date": oldest_due,
                "oldest_due_date": oldest_due,
                "payment_flag": pay_flag,

                # details for modal
                "category": a["category"],
                "sub_category": a["sub_category"],
                "sub_sub_category": a["sub_sub_category"],
                "address": a["address"],
                "area": float(a["area"] or 0),
                "price_per_meter": float(a["price_per_meter"] or 0),
                "interest_free_offer": bool(a.get("interest_free_offer")),
            }

        # -------- NEW: partner enrichment helper --------
        def _partners_for(user_obj, asset_id: int):
            out = []
            pid_map = getattr(user_obj, "partner_ids", None) or {}
            try:
                if isinstance(pid_map, str):
                    import json as _json
                    pid_map = _json.loads(pid_map or "{}")
            except Exception:
                pid_map = {}
        
            entry = pid_map.get(str(asset_id)) or pid_map.get(asset_id)
            partners = (entry or {}).get("partners") or []
            for p in partners:
                try:
                    pid = p.get("id")
                    if pid is None:
                        continue
                    pu = User.query.get(pid)
                    if not pu:
                        continue
                    out.append({
                        "id": pu.id,
                        "kyc_status": (p.get("kyc_status") or "").strip(),
                        "kyc_received": bool(getattr(pu, "kyc_received", False)),
                        "kyc_approved": bool(getattr(pu, "kyc_approved", False)),
                        "kyc_url": (getattr(pu, "kyc_url", None) or ""),
                        "name": (pu.name or "").strip(),
                        "last_name": (pu.last_name or "").strip(),
                        "email": (getattr(pu, "email", None) or getattr(pu, "kyc_correo_electronico", None) or "").strip(),
                        "mobile": (getattr(pu, "mobile", None) or getattr(pu, "kyc_telefono1", None) or "").strip(),
                    })
                except Exception:
                    continue
            return out

        # ------------------------------------------------

        # =========================
        # PASS A: attached assets (DEDUPED BY owner_id)
        # =========================
        shown_asset_ids: set[int] = set()

        for u in all_users:
            if u.type in {"Admin", "Broker", "Legal"}:
                continue
            if u.broker_id not in allowed_broker_ids:
                continue

            comp_lbl = company_name.get(
                next((b.company_id for b in broker_users if b.id == u.broker_id), None),
                "Farallon Punta Cana",
            )
            bro_lbl = broker_name.get(u.broker_id, viewer_full_name)

            # Attached assets
            unit_ids = []
            if u.unit_numbers:
                if isinstance(u.unit_numbers, str):
                    unit_ids = [int(x) for x in u.unit_numbers.split(",") if str(x).strip().isdigit()]
                else:
                    unit_ids = [int(x) for x in list(u.unit_numbers) if str(x).strip().isdigit()]

            for aid in unit_ids:
                asset = Asset.query.get(aid)
                if not asset:
                    continue

                # DEDUPE / OWNER FILTER:
                if asset.owner_id:
                    if u.id != asset.owner_id:
                        continue
                else:
                    if aid in shown_asset_ids:
                        continue
                    shown_asset_ids.add(aid)

                a_dict = _make_asset_dict(asset)

                # ---- NEW: attach pre-fetched partners to this asset ----
                a_dict["partners_info"] = _partners_for(u, asset.id)
                # --------------------------------------------------------

                # per-asset bucket choice
                has_soa        = bool(a_dict.get("has_soa"))
                has_contract   = bool(a_dict.get("contract_status"))
                has_separation = (float(a_dict.get("separation_amount") or 0) > 0) or (a_dict.get("separation_date") is not None)

                if has_soa:
                    bucket = "Sold Units"
                elif has_contract and not has_soa:
                    bucket = "Separated Units"
                elif has_separation:
                    bucket = "Separated Units"
                else:
                    bucket = "Reserved"

                # KPIs per asset (unchanged)
                if bucket.startswith("Reserved"):
                    kpi["Reserved"] += 1
                elif "Contract" in bucket:
                    kpi["In Contract"] += 1
                elif bucket == "Loan Active":
                    kpi["Loan Active"] += 1

                taken_asset_ids.add(asset.id)

                cust = u.to_dict()
                cust["partner_ids"] = u.partner_ids or {}
                cust["email"] = getattr(u, "email", None) or getattr(u, "kyc_correo_electronico", None)
                cust["mobile"] = getattr(u, "mobile", None) or getattr(u, "kyc_telefono1", None)

                embed_spouse(cust, u)
                cust.update({
                    "assets": [a_dict],
                    "highest_status": bucket,
                    "amount": float(a_dict["loan_amount"]),
                    "balance": float(a_dict["balance"]),
                    "interest_rate": a_dict["interest_rate"],
                    "oldest_due_date": a_dict["oldest_due_date"],
                })
                users_by_status_bucket[bucket][comp_lbl][bro_lbl].append(cust)

        # =========================
        # PASS B: inquiry-only rows (skip any asset in taken_asset_ids)
        # =========================
        for u in all_users:
            if u.type in {"Admin", "Broker", "Legal"}:
                continue
            if u.broker_id not in allowed_broker_ids:
                continue

            comp_lbl = company_name.get(
                next((b.company_id for b in broker_users if b.id == u.broker_id), None),
                "Farallon Punta Cana",
            )
            bro_lbl = broker_name.get(u.broker_id, viewer_full_name)

            for asset, latest in _iter_inquiry_assets_for_user(u.id):
                if asset.id in taken_asset_ids:
                    continue  # already shown as attached; suppress inquiry entry

                a = asset.to_dict()
                inq_asset = {
                    "id": asset.id,
                    "unit_number": asset.id,
                    "category": a["category"],
                    "sub_category": a["sub_category"],
                    "sub_sub_category": a["sub_sub_category"],
                    "address": a["address"],
                    "area": float(a["area"] or 0),
                    "price_per_meter": float(a["price_per_meter"] or 0),

                    "contract_status": None,
                    "payment_flag": "-",

                    "offer_sent": True,
                    "offer_approved": True,

                    "pre_kyc_status": ("Complete" if str((latest or {}).get("pre_kyc", "")).strip().lower() == "complete" else "Sent"),

                    # keys expected by UI
                    "separation_amount": float(a.get("separation_amount") or 0),
                    "separation_grace_days": int(a.get("separation_grace_days") or 0),
                    "separation_date": None,
                    "separation_status": "-",
                    "loan_amount": 0.0,
                    "balance": 0.0,
                    "interest_rate": float(a.get("interest_rate") or 0),
                    "next_due_date": None,
                    "oldest_due_date": None,
                    "statement_of_accounts": None,
                    "has_soa": False,
                    "contract_url": None,
                }

                # ---- NEW: attach pre-fetched partners to this inquiry asset too (if any) ----
                inq_asset["partners_info"] = _partners_for(u, asset.id)
                # ---------------------------------------------------------------------------

                cust = u.to_dict()
                cust["partner_ids"] = u.partner_ids or {}
                cust["email"] = getattr(u, "email", None) or getattr(u, "kyc_correo_electronico", None)
                cust["mobile"] = getattr(u, "mobile", None) or getattr(u, "kyc_telefono1", None)

                embed_spouse(cust, u)
                cust.update({
                    "assets": [inq_asset],
                    "highest_status": "Inquiries",
                    "amount": 0.0,
                    "balance": 0.0,
                    "interest_rate": inq_asset["interest_rate"],
                    "oldest_due_date": None,
                })
                users_by_status_bucket["Inquiries"][comp_lbl][bro_lbl].append(cust)

        # pretty ordering (keep INTERNAL keys here)
        def order_dict(d):
            out = OrderedDict()
            priority = {
                "Inquiries": 0,
                "Separated Units": 1,
                "Contract Signed": 2,  # legacy; safe to keep
                "Sold Units": 2,       # when used instead of "Contract Signed"
                "Reserved": 3,
            }
            def sort_key(k):
                return (priority.get(str(k), 99), str(k).lower())
            for k in sorted(d.keys(), key=sort_key):
                out[k] = order_dict(d[k]) if isinstance(d[k], dict) else \
                         sorted(d[k], key=lambda x: (x.get("name", "") or "").lower())
            return out

        # ----- ONLY CHANGE DISPLAY NAMES (headers) HERE --------------------
        display_map = {
            "Sold Units": "Unidades Vendidas",
            "Separated Units": "Unidades Separadas",
            "Inquiries": "Ofertas Enviadas",
            # "Reserved" left as-is
        }

        ordered = order_dict(users_by_status_bucket)

        def relabel_top_level(d: OrderedDict) -> OrderedDict:
            out = OrderedDict()
            for k, v in d.items():
                dk = display_map.get(k, k)
                out[dk] = v
            return out

        users_by_status_for_view = relabel_top_level(ordered)
        # -------------------------------------------------------------------

        return render_template(
            "users_list.html",
            users_by_status = users_by_status_for_view,
            kpi             = kpi,
            active_page     = "users",
            viewer_type     = viewer_type,
            now             = datetime.utcnow(),
        )

    except Exception as exc:
        app.logger.error("[users_list] internal error: %s", exc)
        return "Internal error while building users list.", 500

@app.route("/approve_kyc_group/<int:owner_id>/<int:asset_id>", methods=["POST"])
def approve_kyc_group(owner_id: int, asset_id: int):
    """
    Approve KYC for owner + all co-participes of an asset and, if the offer is approved,
    generate/send a GROUP contract using templates:
      - contrato_4.docx  (with interest)
      - contrato_5.docx  (interest-free)

    Group placeholders filled in these templates:
      {grupo_firmantes}               -> full "generales" for each signer (name, citizenship, ID, full address)
      {grupo_firmantes_nombres}       -> names list (partners only; owner named elsewhere in notary paragraph)
      {grupo_firmantes_nombres_firma} -> signature block (each with a line)
      {todays_date}                   -> Spanish legal date in words (ASCII)
    """
    # ---------- auth ----------
    viewer_id = session.get("user_id")
    viewer = User.query.get(viewer_id) if viewer_id else None
    perms = (session.get("user_permissions") or {})
    if (not viewer) or (viewer.type != "Admin" and perms.get("Approve KYC", "NO") != "YES"):
        flash("No autorizado para aprobar KYC.", "error")
        return redirect(url_for("users_list"))

    # ---------- load ----------
    owner = User.query.get_or_404(owner_id)
    asset = Asset.query.get_or_404(asset_id)

    if asset.id not in (owner.unit_numbers or []):
        flash("El activo no pertenece a este usuario.", "error")
        return redirect(url_for("users_list"))

    # ---------- collect partners ----------
    try:
        import json as _json
        pjson = owner.partner_ids or {}
        if isinstance(pjson, str):
            pjson = _json.loads(pjson or "{}")
    except Exception:
        pjson = {}

    partners_meta = (pjson.get(str(asset_id)) or {}).get("partners") or []
    partner_ids = [p.get("id") for p in partners_meta if p and p.get("id")]
    partners = [User.query.get(pid) for pid in partner_ids if pid]
    partners = [p for p in partners if p]

    # If there is no group, fallback to single flow
    if not partners:
        return approve_kyc(owner_id, asset_id)

    # ---------- ensure everyone submitted ----------
    def _submitted(u) -> bool:
        return bool(getattr(u, "kyc_received", False) or getattr(u, "kyc_url", None))

    group = [owner] + partners
    if not all(_submitted(u) for u in group):
        flash("No se puede aprobar: faltan KYC recibidos de uno o mas co-participes.", "error")
        return redirect(url_for("users_list"))

    # ---------- approve anyone still pending ----------
    changed = 0
    for u in group:
        if not getattr(u, "kyc_approved", False):
            u.kyc_approved = True
            changed += 1
    db.session.commit()

    # ---------- if no offer yet, stop here ----------
    if not getattr(asset, "offer_approved", False):
        flash(f"KYC aprobado para {changed} participante(s). La oferta aun no esta aprobada.", "success")
        return redirect(url_for("users_list"))

    # ===================== GROUP CONTRACT GENERATION =====================
    from decimal import Decimal, ROUND_HALF_UP
    from docx import Document
    from pathlib import Path
    from werkzeug.utils import secure_filename
    from datetime import datetime, timedelta
    import base64, os, re

    def D(x):
        if isinstance(x, Decimal): return x
        if x is None: return Decimal("0")
        return Decimal(str(x))

    def fmt_money(n) -> str:
        return f"${D(n).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP):,.2f}"

    # ASCII Spanish legal date
    def _day_to_words_ascii_es(n: int) -> str:
        ones  = ["", "uno","dos","tres","cuatro","cinco","seis","siete","ocho","nueve"]
        teens = ["diez","once","doce","trece","catorce","quince","dieciseis","diecisiete","dieciocho","diecinueve"]
        if 1 <= n <= 9:   return ones[n]
        if 10 <= n <= 19: return teens[n-10]
        if 20 <= n <= 29: return "veinte" if n == 20 else "veinti" + ones[n-20]
        if n == 30:       return "treinta"
        if n == 31:       return "treinta y uno"
        return str(n)

    def legal_date_ascii_es(dt: datetime) -> str:
        meses = ["enero","febrero","marzo","abril","mayo","junio","julio","agosto","septiembre","octubre","noviembre","diciembre"]
        return f"a los {_day_to_words_ascii_es(dt.day)} dias del mes de {meses[dt.month-1]} de {dt.year}"

    # Robust placeholder replacer (handles split runs and whitespace inside {...})
    def replace_placeholders_runs(doc: Document, mapping: dict[str, str]) -> None:
        def _norm_key(k: str) -> str:
            inner = k[1:-1] if k.startswith("{") and k.endswith("}") else k
            inner = re.sub(r"[\s\u00A0]+", "", inner)
            return inner

        norm_map = { _norm_key(k): v for k, v in mapping.items() }
        brace_re = re.compile(r"\{[^}]+\}")

        def process_para(par):
            if not par.runs: return
            run_ranges, full = [], ""
            for r in par.runs:
                t = r.text or ""
                run_ranges.append((len(full), len(full)+len(t), r))
                full += t
            spans = []
            for m in brace_re.finditer(full):
                raw = m.group(0)
                key = re.sub(r"[\s\u00A0]+","", raw[1:-1])
                if key in norm_map:
                    spans.append((m.start(), m.end(), norm_map[key]))
            if not spans: return
            spans.sort(key=lambda t:t[0])
            out, pos = [], 0
            for a,b,val in spans:
                if a>pos: out.append((full[pos:a], False))
                out.append((val, True))
                pos=b
            if pos<len(full): out.append((full[pos:], False))
            for r in par.runs: r.text=""
            base = par.runs[0] if par.runs else par.add_run()
            first=True
            for txt,make_bold in out:
                if not txt: continue
                run = base if first else par.add_run()
                run.text = txt
                run.bold = True if make_bold else None
                if run is not base:
                    run.font.name = base.font.name
                    run.font.size = base.font.size
                    run.italic    = base.italic
                    run.underline = base.underline
                first=False

        for p in doc.paragraphs:
            process_para(p)
        for tbl in doc.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        process_para(p)

    # Asset-derived figures
    today_str         = datetime.utcnow().strftime("%Y-%m-%d")
    next_pmt_date_str = (datetime.utcnow() + timedelta(days=30)).strftime("%Y-%m-%d")

    area        = D(asset.area or 0)
    ppm         = D(asset.price_per_meter or 0)
    total_price = (area * ppm).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    init_amt    = D(asset.initial_amount or 0).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    loan_amt    = D(asset.loan_amount or (total_price - init_amt)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    total_amt   = (init_amt + loan_amt).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    monthly_amt = D(asset.monthly_payment_amount or 0).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    months_val   = int(asset.months or asset.offer_months or 0)
    int_rate_pct = D(asset.interest_rate or 0).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    # Build GROUP strings
    def full_addr(u: "User") -> str:
        return " ".join([s for s in [
            getattr(u, "kyc_calle", None),
            getattr(u, "kyc_numero", None),
            getattr(u, "kyc_edificio", None),
            getattr(u, "kyc_ciudad", None),
            getattr(u, "kyc_sector", None),
            getattr(u, "kyc_provincia", None),
            getattr(u, "kyc_pais", None),
        ] if s]).strip()

    def nombre(u: "User") -> str:
        return f"{(u.name or '').strip()} {(u.last_name or '').strip()}".strip()

    def generales(u: "User") -> str:
        nm   = nombre(u)
        pais = (getattr(u, "kyc_lugar_constitucion_pais_ciudadania", "") or "").strip()
        idn  = (getattr(u, "kyc_rnc_cedula", "") or "").strip()
        adr  = full_addr(u)
        # Gender-neutral wording
        return f"{nm}, {pais}, mayor de edad, portador/a de la cedula de identidad y electoral No. {idn}, con domicilio en {adr}"

    def join_es(items):
        items = [i for i in (items or []) if i]
        if not items: return ""
        if len(items) == 1: return items[0]
        if len(items) == 2: return f"{items[0]} y {items[1]}"
        return f"{'; '.join(items[:-1])}; y {items[-1]}"

    all_names      = [nombre(x) for x in group]
    partner_names  = [nombre(x) for x in partners]  # for notary clause after main
    generales_list = [generales(x) for x in group]

    grupo_firmantes               = join_es(generales_list)
    grupo_firmantes_nombres       = join_es(partner_names) or ""
    grupo_firmantes_nombres_todos = join_es(all_names)
    grupo_firmantes_nombres_firma = "\n\n".join([f"______________________________\n{n}" for n in all_names])

    # Pick GROUP template (interest vs not)
    template_name = "contrato_4.docx" if (int_rate_pct and int_rate_pct != 0) else "contrato_5.docx"
    template_path = f"/var/www/loan_app/static/documents/{template_name}"

    try:
        doc = Document(template_path)
    except Exception as exc:
        app.logger.error(f"[approve_kyc_group] contract template error: {exc}")
        flash("No se pudo cargar la plantilla del contrato de grupo.", "error")
        return redirect(url_for("users_list"))

    def P(s: str) -> str: return "{" + s + "}"

    mapping = {
        # Owner identity (legacy tokens if present)
        P("USER_NAME"): owner.name or "",
        P("USER_LAST"): owner.last_name or "",
        P("USER_ID"): owner.kyc_rnc_cedula or "",
        P("user.kyc_lugar_constitucion_pais_ciudadania"): owner.kyc_lugar_constitucion_pais_ciudadania or "",
        P("ADDRESS_COMBINED"): full_addr(owner),

        # Asset basics
        P("ASSET_ADDRESS"): asset.address or "",
        P("ASSET_CATEGORY"): asset.category or "",
        P("ASSET_BLOCK"): asset.sub_category or "",
        P("ASSET_STREET"): asset.sub_sub_category or "",
        P("ASSET_AREA"): f"{asset.area}",
        P("asset.address"): asset.address or "",
        P("asset.sub_category"): asset.sub_category or "",
        P("asset.sub_sub_category"): asset.sub_sub_category or "",
        P("asset.area"): f"{asset.area}",

        # Dates
        P("todays_date"): legal_date_ascii_es(datetime.utcnow()),
        P("NEXT_PMT_DATE"): next_pmt_date_str,
        P("TODAY"): today_str,

        # Money (figures)
        P("PRICE_METRO"): fmt_money(ppm),
        P("TOTAL_PRICE"): fmt_money(total_price),
        P("INITIAL_AMT"): fmt_money(init_amt),
        P("LOAN_AMT"):    fmt_money(loan_amt),
        P("TOTAL_AMT"):   fmt_money(total_amt),
        P("MONTH_PMT"):   fmt_money(monthly_amt),

        # Misc
        P("user.months"):   str(months_val),
        P("INT_RATE"):      f"{int_rate_pct}",
        P("asset.interest_rate"): f"{int_rate_pct}%",

        # -------- GROUP-SPECIFIC --------
        P("grupo_firmantes"): grupo_firmantes,
        P("grupo_firmantes_nombres"): grupo_firmantes_nombres,
        P("grupo_firmantes_nombres_firma"): grupo_firmantes_nombres_firma,
        # optional
        P("grupo_firmantes_nombres_todos"): grupo_firmantes_nombres_todos,
    }

    replace_placeholders_runs(doc, mapping)

    # Save & persist path
    upload_folder = app.config["UPLOAD_FOLDER"]
    Path(upload_folder).mkdir(parents=True, exist_ok=True)
    safe_fname = secure_filename(f"contract_draft_GROUP_owner{owner.id}_asset{asset.id}.docx")
    draft_path = os.path.join(upload_folder, safe_fname)
    doc.save(draft_path)

    asset.contract_draft_url = os.path.join(upload_folder, safe_fname)
    db.session.commit()

    # Email draft to MAIN user (owner)
    html_email = f"""
<!DOCTYPE html><html lang="es"><body style="font-family:Arial,Helvetica,sans-serif;margin:0;padding:0;line-height:1.5">
  <table width="100%" cellpadding="0" cellspacing="0" border="0" style="background:#f5f5f5">
    <tr><td align="center">
      <table width="650" cellpadding="0" cellspacing="0" border="0" style="background:#ffffff;padding:24px;border-radius:8px">
        <tr><td align="center" style="padding-bottom:20px">
          <img src="https://app.farallonpc.com/static/img/logo.png" alt="Farallon Punta Cana" style="max-height:60px">
        </td></tr>
        <tr><td>
          <h2 style="color:#133a55;margin:0 0 16px 0">Borrador de Contrato (Co-participes)</h2>
          <p>Estimado/a {owner.name or ''} {owner.last_name or ''},</p>
          <p>Hemos aprobado los KYC del grupo y emitido el borrador del contrato con todos los co-participes como "LA SEGUNDA PARTE".</p>
          <p>Por favor descargue y revise el documento detenidamente. Si esta conforme con su contenido, haga clic en "Aprobar Borrador".</p>
          <p style="text-align:center;padding:20px 0">
            <a href="https://app.farallonpc.com/approve_contract?asset_id={asset.id}" style="padding:12px 28px;background:#133a55;color:#ffffff;text-decoration:none;border-radius:4px">Aprobar Borrador</a>
            &nbsp;&nbsp;
            <a href="https://app.farallonpc.com/objections_contract?asset_id={asset.id}" style="padding:12px 28px;background:#888888;color:#ffffff;text-decoration:none;border-radius:4px">Tengo Objeciones</a>
          </p>
          <p>Gracias por elegir Farallon Punta Cana.</p>
        </td></tr>
        <tr><td align="center" style="font-size:0.8em;color:#777;padding-top:24px">
          2025 &copy; Farallon Punta Cana &middot; Todos los derechos reservados.
        </td></tr>
      </table>
    </td></tr>
  </table>
</body></html>
"""
    try:
        from sendgrid import SendGridAPIClient
        from sendgrid.helpers.mail import (Mail, Attachment, FileContent, FileName, FileType, Disposition)
        sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))
        with open(draft_path, "rb") as f:
            data_b64 = base64.b64encode(f.read()).decode()

        attachment = Attachment(
            FileContent(data_b64),
            FileName(safe_fname),
            FileType("application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
            Disposition("attachment")
        )
        email = Mail(
            from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
            to_emails=[owner.email],
            subject="Borrador de Contrato (Co-participes)",
            html_content=html_email
        )
        email.attachment = attachment
        sg.send(email)

        try:
            notify_admins_contract_sent(asset, owner)
        except Exception as _e:
            app.logger.warning("[approve_kyc_group] notify_admins_contract_sent: %s", _e)

        flash("KYC de grupo aprobado y borrador de contrato enviado.", "success")
    except Exception as exc:
        app.logger.error(f"[approve_kyc_group] contract email error: {exc}")
        flash("KYC de grupo aprobado; no se pudo enviar el borrador del contrato por correo.", "warning")

    return redirect(url_for("users_list"))


from decimal import Decimal
from datetime import datetime, timedelta
from collections import defaultdict, OrderedDict

def _resolve_partner_contacts(partner_ids_map: dict) -> dict[int, list[dict]]:
    """
    partner_ids_map shape (example):
    {
      "1435": {"partners": [{"id": 207, "kyc_status": "sent"}, ...]},
      "9999": {"partners": [...]}
    }

    Returns:
      { 1435: [ {id, kyc_status, name, last_name, email, mobile}, ... ], ... }
    """
    out: dict[int, list[dict]] = {}
    if not partner_ids_map:
        return out

    # Accept JSON-string or dict
    try:
        pm = partner_ids_map
        if isinstance(pm, str):
            import json
            pm = json.loads(pm or "{}")
    except Exception:
        pm = {}

    for asset_key, blob in (pm or {}).items():
        try:
            asset_id = int(asset_key)
        except Exception:
            continue

        partners = []
        for p in (blob or {}).get("partners", []):
            try:
                pid = int(p.get("id"))
            except Exception:
                continue
            pu = User.query.get(pid)
            if not pu:
                continue
            partners.append({
                "id": pid,
                "kyc_status": (p.get("kyc_status") or "").strip(),
                "name": (pu.name or "").strip(),
                "last_name": (pu.last_name or "").strip(),
                "email": (getattr(pu, "email", None) or getattr(pu, "kyc_correo_electronico", None) or "").strip(),
                "mobile": (getattr(pu, "mobile", None) or getattr(pu, "kyc_telefono1", None) or "").strip(),
            })
        if partners:
            out[asset_id] = partners
    return out

@app.route("/user_overview/<int:user_id>", methods=["GET"])
def user_overview(user_id: int):
    u = User.query.get(user_id)
    if not u:
        return jsonify({"error": "user not found"}), 404

    id_number = getattr(u, "id_number", None) or getattr(u, "kyc_rnc_cedula", None) or getattr(u, "cedula", None) or ""

    result = {
        "user": {
            "id": u.id,
            "name": (u.name or "").strip(),
            "last_name": (u.last_name or "").strip(),
            "id_number": id_number,
            "email": (getattr(u, "email", None) or getattr(u, "kyc_correo_electronico", None) or "").strip(),
            "mobile": (getattr(u, "mobile", None) or getattr(u, "kyc_telefono1", None) or "").strip(),
            "partner_ids": u.partner_ids or {},
        },
        "spouse": None,
        "assets": {"inquired": [], "separated": [], "purchased": []},
        # >>> NEW: fully resolved co-participes by asset id <<<
        "partners_by_asset": _resolve_partner_contacts(u.partner_ids or {}),
    }

    if getattr(u, "conyugue_id", None):
        s = User.query.get(u.conyugue_id)
        if s:
            sp_id_number = getattr(s, "id_number", None) or getattr(s, "kyc_rnc_cedula", None) or getattr(s, "cedula", None) or ""
            result["spouse"] = {
                "id": s.id,
                "name": (s.name or "").strip(),
                "last_name": (s.last_name or "").strip(),
                # >>> make sure we return spouse email/mobile too <<<
                "email": (getattr(s, "email", None) or getattr(s, "kyc_correo_electronico", None) or "").strip(),
                "mobile": (getattr(s, "mobile", None) or getattr(s, "kyc_telefono1", None) or "").strip(),
                "id_number": sp_id_number,
            }
        else:
            result["spouse"] = {"id": u.conyugue_id}

    # Attached assets
    unit_ids = []
    if u.unit_numbers:
        if isinstance(u.unit_numbers, str):
            unit_ids = [int(x) for x in u.unit_numbers.split(",") if str(x).strip().isdigit()]
        else:
            unit_ids = [int(x) for x in list(u.unit_numbers) if str(x).strip().isdigit()]

    def _brief(asset):
        a = asset.to_dict()
        return {
            "id": asset.id,
            "sub_category": a.get("sub_category"),
            "sub_sub_category": a.get("sub_sub_category"),
            "address": a.get("address"),
        }

    for aid in unit_ids:
        asset = Asset.query.get(aid)
        if not asset:
            continue
        has_soa = bool(asset.statement_of_accounts and len(asset.statement_of_accounts) > 0)
        if has_soa:
            result["assets"]["purchased"].append(_brief(asset))
        else:
            has_contract = bool(asset.contract_status)
            has_sep = bool(asset.separation_date or (asset.separation_amount and float(asset.separation_amount) > 0))
            if has_contract or has_sep:
                result["assets"]["separated"].append(_brief(asset))
            else:
                # treat as reserved but still show with "separated" bucket to avoid extra bucket
                result["assets"]["separated"].append(_brief(asset))

    # Inquiries
    for asset, _latest in _iter_inquiry_assets_for_user(u.id):
        result["assets"]["inquired"].append(_brief(asset))

    return jsonify(result), 200
            
@app.route('/exempt_fee', methods=['POST'])
def exempt_fee():
    try:
        data = request.get_json()
        user_id = data.get('user_id')
        payment_number = data.get('payment_number')
        fee_date = data.get('fee_date')
        
        if not user_id or not payment_number or not fee_date:
            return jsonify({'success': False, 'message': 'Missing data'}), 400

        user = User.query.get(user_id)
        if not user or not user.statement_of_accounts:
            return jsonify({'success': False, 'message': 'User or payments not found'}), 404
        
        schedule = user.statement_of_accounts
        updated = False
        
        # Loop through payments to find the matching payment
        for payment in schedule:
            if payment.get('payment_number') == payment_number:
                if 'late_fee_days' in payment:
                    # Loop through fee entries and mark matching fee_date as exempt
                    for fee in payment['late_fee_days']:
                        if fee.get('date') == fee_date:
                            # Only update if not already exempt
                            if fee.get('exempto') != "yes":
                                fee['exempto'] = "yes"
                                updated = True
                break  # Assuming payment_number is unique

        if updated:
            # Reassign schedule and flag the JSON field as modified
            user.statement_of_accounts = schedule
            from sqlalchemy.orm.attributes import flag_modified
            flag_modified(user, "statement_of_accounts")
            db.session.add(user)
            db.session.commit()
            # Expire session to force fresh data next time
            db.session.expire_all()
            return jsonify({'success': True})
        else:
            return jsonify({'success': False, 'message': 'Fee not found or already exempted'}), 404
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

# ---------------------------------------------------------------------------
#  Helpers
# ---------------------------------------------------------------------------
from sqlalchemy.orm.attributes import flag_modified

def _err(msg, code=400):
    return jsonify({"success": False, "msg": msg}), code

from sqlalchemy import func
from sendgrid import SendGridAPIClient
from sendgrid.helpers.mail import Mail
import json, os

# ============================================================================
#  FEES  --  exempted  /  un-exempted  notifications
# ============================================================================

from decimal import Decimal
FEES_EXEMPTED_SID    = "HXbea9c5e5f72a8ec28610d82d89f6abdd"
FEES_UNEXEMPTED_SID  = "HX2db04e4d04f0e8af40abeec8a0871580"

def _mk_fee_lines(fee_list: list[dict[str, str]]) -> tuple[str, str, str]:
    """
    fee_list -> (html_rows , txt_rows , total_str)
    Each item must contain keys 'date' and 'amt' (amt is string or Decimal).
    """
    rows_html = []
    rows_txt  = []
    total = Decimal("0.00")
    for f in fee_list:
        date = f.get("date", "")
        amt  = Decimal(str(f.get("amt", "0")))
        total += amt
        amt_str = f"USD {amt:,.2f}"
        rows_html.append(
            f"<tr><td>{date}</td><td style='text-align:right'>{amt_str}</td></tr>"
        )
        rows_txt.append(f"{date} | {amt_str}")
    total_str = f"USD {total:,.2f}"
    return "\n".join(rows_html), "   ".join(rows_txt), total_str


def _notify_fees_generic(
    buyer:     "User",
    fee_list:  list[dict[str, str]],
    email_subj:str,
    email_head:str,
    wa_sid:    str,
) -> None:
    if not fee_list:
        return

    email_yes = func.json_unquote(
        func.json_extract(User.notifications,
                          '$."Fees Exempted"."email"')
    )
    wa_yes = func.json_unquote(
        func.json_extract(User.notifications,
                          '$."Fees Exempted"."whatsapp"')
    )

    admins = (
        User.query
        .filter(User.type.ilike("Admin"))
        .filter((email_yes == "YES") | (wa_yes == "YES"))
        .all()
    )
    if not admins:
        return

    rows_html, rows_txt, total_str = _mk_fee_lines(fee_list)
    full_name = f"{buyer.name} {buyer.last_name}"
    sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))

    html_body = (
        f"<p>{email_head} <strong>{full_name}</strong> "
        f"con id <strong>{buyer.id}</strong>.</p>"
        f"<p><strong>Total:</strong> {total_str}</p>"
        "<table style='border-collapse:collapse'>"
        "<thead><tr><th style='text-align:left'>Fecha</th>"
        "<th style='text-align:right'>Monto</th></tr></thead>"
        f"<tbody>{rows_html}</tbody></table>"
    )
    wa_body = f"TOTAL: {total_str}   {rows_txt}"

    for adm in admins:
        flags   = (adm.notifications or {}).get("Fees Exempted", {})
        do_mail = flags.get("email") == "YES" and adm.email
        do_wa   = flags.get("whatsapp") == "YES" and adm.mobile and adm.mobile.startswith("+")

        if do_mail:
            try:
                sg.send(Mail(
                    from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                    to_emails=[adm.email],
                    subject=email_subj,
                    html_content=html_body,
                ))
            except Exception as exc:
                app.logger.error("FeeMail %s", exc)

        if do_wa:
            try:
                twilio_client.messages.create(
                    content_sid=wa_sid,
                    content_variables=json.dumps({
                        "1": full_name,
                        "2": str(buyer.id),
                        "3": wa_body
                    }),
                    from_=TWILIO_WHATSAPP_FROM,
                    to="whatsapp:" + adm.mobile.lstrip("whatsapp:")
                )
            except Exception as exc:
                app.logger.error("FeeWA %s", exc)


def notify_admins_fees_exempted(buyer: "User",
                                fee_list: list[dict[str, str]]) -> None:
    _notify_fees_generic(
        buyer      = buyer,
        fee_list   = fee_list,
        email_subj = "Moras canceladas",
        email_head = "Se han <strong>cancelado</strong> las siguientes moras para el cliente",
        wa_sid     = FEES_EXEMPTED_SID,
    )


def notify_admins_fees_unexempted(buyer: "User",
                                  fee_list: list[dict[str, str]]) -> None:
    _notify_fees_generic(
        buyer      = buyer,
        fee_list   = fee_list,
        email_subj = "Moras reinstauradas",
        email_head = "Se han <strong>reinstaurado</strong> las siguientes moras para el cliente",
        wa_sid     = FEES_UNEXEMPTED_SID,
    )



@app.route("/toggle_fee", methods=["POST"])
def toggle_fee():

    d = request.get_json(force=True) or {}
    aid      = d.get("asset_id")
    pmt_no   = d.get("payment_number")
    fee_date = d.get("fee_date")

    if not (aid and pmt_no and fee_date):
        return _err("asset_id, payment_number and fee_date are required")

    asset = Asset.query.get(aid)
    if not (asset and asset.statement_of_accounts):
        return _err("asset or schedule not found", 404)

    changed = False
    for quota in asset.statement_of_accounts:
        if quota.get("payment_number") == pmt_no and quota.get("late_fee_days"):
            for lf in quota["late_fee_days"]:
                if lf.get("date") == fee_date:
                    lf["exempto"] = "no" if lf.get("exempto") == "yes" else "yes"
                    changed = True
                    break
            break

    if not changed:
        return _err("fee not found", 404)

    flag_modified(asset, "statement_of_accounts")
    db.session.commit()

    if lf["exempto"] == "yes":      
        notify_admins_fees_exempted(
            buyer    = asset.owner,
            fee_list = [{"date": fee_date,
                         "amt" : next(lf["fee"] for lf in quota["late_fee_days"]
                                      if lf["date"] == fee_date)}],
        )
    else:                           
        notify_admins_fees_unexempted(
            buyer    = asset.owner,
            fee_list = [{"date": fee_date,
                         "amt" : next(lf["fee"] for lf in quota["late_fee_days"]
                                      if lf["date"] == fee_date)}],
        )

    db.session.expire_all()
    return jsonify({"success": True})


@app.route("/toggle_all_fees", methods=["POST"])
def toggle_all_fees():
    """
    Flip *every* late-fee row for a quota (payment_number) in the asset.
    Body:
        { "asset_id": 25,
          "payment_number": "PMT-004" }
    """
    d      = request.get_json(force=True) or {}
    aid    = d.get("asset_id")
    pmt_no = d.get("payment_number")

    if not (aid and pmt_no):
        return _err("asset_id and payment_number are required")

    asset = Asset.query.get(aid)
    if not (asset and asset.statement_of_accounts):
        return _err("asset or schedule not found", 404)

    changed = False
    for quota in asset.statement_of_accounts:
        if quota.get("payment_number") == pmt_no and quota.get("late_fee_days"):
            all_ex = all(lf.get("exempto") == "yes" for lf in quota["late_fee_days"])
            new_flag = "no" if all_ex else "yes"
            for lf in quota["late_fee_days"]:
                lf["exempto"] = new_flag
            changed = True
            break

    if not changed:
        return _err("no late fees found", 404)

    flag_modified(asset, "statement_of_accounts")
    db.session.commit()

    fees_toggled = [
        {"date": lf["date"], "amt": lf["fee"]}
        for quota in asset.statement_of_accounts
        if quota.get("payment_number") == pmt_no
        for lf in quota.get("late_fee_days", [])
    ]

    if new_flag == "yes":          
        notify_admins_fees_exempted(
            buyer    = asset.owner,
            fee_list = fees_toggled,
        )
    else:                          
        notify_admins_fees_unexempted(
            buyer    = asset.owner,
            fee_list = fees_toggled,
        )

    db.session.expire_all()
    return jsonify({"success": True})


from flask import flash, redirect, url_for
from docx import Document
from sendgrid import SendGridAPIClient
from sendgrid.helpers.mail import Mail, Attachment, FileContent, FileName, FileType, Disposition
import os, base64
from datetime import datetime, timedelta

###########################################################################
#  approve_kyc: approve KYC for a single asset and, if allowed, send draft
###########################################################################
from werkzeug.utils import secure_filename
from pathlib   import Path
from datetime  import datetime, timedelta
import base64, os
from docx   import Document
from flask  import flash, redirect, url_for

UPLOAD_FOLDER = "uploads"                     # already exists

NEW_CONTRACT_SENT_SID = "HX09fa553a209cbd075ae047667112b6df"

from sqlalchemy import func
from sendgrid import SendGridAPIClient
from sendgrid.helpers.mail import Mail
import json

from sqlalchemy import func
from sendgrid import SendGridAPIClient
from sendgrid.helpers.mail import Mail
import json

def notify_admins_contract_sent(asset: "Asset", buyer: "User") -> None:


    # JSON flags
    email_yes = func.json_unquote(
        func.json_extract(User.notifications,
                          '$."New Unit Contract Sent"."email"')
    )
    wa_yes = func.json_unquote(
        func.json_extract(User.notifications,
                          '$."New Unit Contract Sent"."whatsapp"')
    )

    admins = (
        User.query
        .filter(User.type.ilike("Admin"))
        .filter((email_yes == "YES") | (wa_yes == "YES"))
        .all()
    )
    if not admins:
        return

    # vars for template
    full_name = f"{buyer.name} {buyer.last_name}"
    asset_info = f"{asset.category} {asset.sub_category} {asset.sub_sub_category} {asset.address}"
    sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))

    html_body = (
        "<p>Se le ha enviado su contrato al cliente:</p>"
        "<ul>"
        f"<li>{full_name} (ID {buyer.id})</li>"
        f"<li>Unidad: {asset_info}</li>"
        "</ul>"
    )

    for adm in admins:
        flags = (adm.notifications or {}).get("New Unit Contract Sent", {})
        do_email = flags.get("email") == "YES" and adm.email
        do_wa    = flags.get("whatsapp") == "YES" and adm.mobile and adm.mobile.startswith("+")

        if do_email:
            try:
                sg.send(
                    Mail(
                        from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                        to_emails=[adm.email],
                        subject="Contrato enviado al cliente",
                        html_content=html_body,
                    )
                )
            except Exception as exc:
                app.logger.error("NUCSmail %s", exc)

        if do_wa:
            try:
                twilio_client.messages.create(
                    content_sid=NEW_CONTRACT_SENT_SID,
                    content_variables=json.dumps({
                        "1": full_name,
                        "2": str(buyer.id),
                        "3": asset_info
                    }),
                    from_=TWILIO_WHATSAPP_FROM,
                    to="whatsapp:" + adm.mobile.lstrip("whatsapp:")
                )
            except Exception as exc:
                app.logger.error("NUCSwa %s", exc)

# --- helpers: money to words (ES) + robust placeholder replacement with bold ---
from decimal import Decimal

UNIDADES = (
    "", "UN", "DOS", "TRES", "CUATRO", "CINCO", "SEIS", "SIETE", "OCHO", "NUEVE",
    "DIEZ", "ONCE", "DOCE", "TRECE", "CATORCE", "QUINCE", "DIECISEIS",
    "DIECISIETE", "DIECIOCHO", "DIECINUEVE", "VEINTE", "VEINTIUNO",
    "VEINTIDOS", "VEINTITRES", "VEINTICUATRO", "VEINTICINCO",
    "VEINTISEIS", "VEINTISIETE", "VEINTIOCHO", "VEINTINUEVE"
)
DECENAS  = ("", "", "VEINTE", "TREINTA", "CUARENTA", "CINCUENTA",
            "SESENTA", "SETENTA", "OCHENTA", "NOVENTA")
CENTENAS = ("", "CIENTO", "DOSCIENTOS", "TRESCIENTOS", "CUATROCIENTOS",
            "QUINIENTOS", "SEISCIENTOS", "SETECIENTOS", "OCHOCIENTOS", "NOVECIENTOS")

def _triple_to_words(n: int) -> str:
    if n == 0: return ""
    if n == 100: return "CIEN"
    c = CENTENAS[n // 100]
    r = n % 100
    if r < 30:
        return f"{c} {UNIDADES[r]}".strip()
    d = DECENAS[r // 10]
    u = UNIDADES[r % 10]
    y = " Y " if u else ""
    return f"{c} {d}{y}{u}".strip()

def money_to_words_es(amount: float) -> str:
    amt = Decimal(str(amount)).quantize(Decimal("0.01"))
    entero   = int(amt)
    centavos = int(round((amt - entero) * 100))

    millones = entero // 1_000_000
    miles    = (entero // 1_000) % 1_000
    cientos  = entero % 1_000

    parts = []
    if millones:
        parts.append(_triple_to_words(millones))
        parts.append("MILLON" if millones == 1 else "MILLONES")
    if miles:
        parts.append("MIL" if miles == 1 else f"{_triple_to_words(miles)} MIL")
    if cientos or not parts:
        parts.append(_triple_to_words(cientos))

    entero_txt = " ".join(filter(None, parts)) or "CERO"

    if centavos == 0:
        cent_txt = "CERO"
    elif centavos < 30:
        cent_txt = UNIDADES[centavos]
    else:
        cent_txt = DECENAS[centavos // 10] + (
            " Y " + UNIDADES[centavos % 10] if centavos % 10 else ""
        )

    # Wording exactly as you asked:
    num_fmt = f"{amt:,.2f}"
    return f"{entero_txt} DOLARES AMERICANOS CON {cent_txt} CENTAVOS (US$ {num_fmt})"

def replace_placeholders_runs(doc: Document, mapping: dict[str, str]) -> None:
    """
    Replaces placeholders in DOCX paragraphs/tables with a bold value.
    Matches are whitespace-tolerant: any spaces/tabs/newlines/nbsp inside {...}
    are ignored during key lookup.
    """
    # Build a normalized key map: strip ALL whitespace inside braces for matching
    def normalize_key(k: str) -> str:
        # remove braces if present
        inner = k[1:-1] if k.startswith("{") and k.endswith("}") else k
        # unify all whitespace (space, tab, newline, NBSP) -> removed
        inner = re.sub(r"[\s\u00A0]+", "", inner)
        return inner

    norm_map = { normalize_key(k): v for k, v in mapping.items() }

    placeholder_re = re.compile(r"\{[^}]+\}")  # find {...}

    def process_para(par):
        if not par.runs:
            return

        # Build the full text and run index ranges
        run_ranges, full = [], ""
        for r in par.runs:
            t = r.text or ""
            run_ranges.append((len(full), len(full) + len(t), r))
            full += t

        # Find all placeholders in the current paragraph text
        repl_spans = []
        for m in placeholder_re.finditer(full):
            raw = m.group(0)  # includes braces
            norm = normalize_key(raw)
            if norm in norm_map:
                repl_spans.append((m.start(), m.end(), norm_map[norm]))

        if not repl_spans:
            return

        # Build output chunks (original -> replacement), mark replacements as bold
        repl_spans.sort(key=lambda t: t[0])
        out_chunks, pos = [], 0
        for a, b, val in repl_spans:
            if a > pos:
                out_chunks.append((full[pos:a], False))
            out_chunks.append((val, True))  # replacements in bold
            pos = b
        if pos < len(full):
            out_chunks.append((full[pos:], False))

        # Clear current runs
        for r in par.runs:
            r.text = ""

        # Use the first run as the base for styling to prevent tiny-font artifacts
        base = par.runs[0] if par.runs else par.add_run()
        first = True
        for txt, make_bold in out_chunks:
            if not txt:
                continue
            run = base if first else par.add_run()
            run.text = txt
            run.bold = True if make_bold else None
            if run is not base:
                run.font.name = base.font.name
                run.font.size = base.font.size
                run.italic    = base.italic
                run.underline = base.underline
            first = False

    for p in doc.paragraphs:
        process_para(p)
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    process_para(p)

from datetime import datetime

def _day_to_words_ascii_es(n: int) -> str:
    ones  = ["", "uno","dos","tres","cuatro","cinco","seis","siete","ocho","nueve"]
    teens = ["diez","once","doce","trece","catorce","quince","dieciseis","diecisiete","dieciocho","diecinueve"]
    if 1 <= n <= 9:   return ones[n]
    if 10 <= n <= 19: return teens[n-10]
    if 20 <= n <= 29: return "veinte" if n == 20 else "veinti" + ones[n-20]
    if n == 30:       return "treinta"
    if n == 31:       return "treinta y uno"
    return str(n)

def legal_date_ascii_es(dt: datetime) -> str:
    meses = [
        "enero","febrero","marzo","abril","mayo","junio",
        "julio","agosto","septiembre","octubre","noviembre","diciembre"
    ]
    return f"a los {_day_to_words_ascii_es(dt.day)} dias del mes de {meses[dt.month-1]} de {dt.year}"

from flask import request, redirect, url_for, flash
from pathlib import Path
from werkzeug.utils import secure_filename
from datetime import datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
import base64, os, json, re

from docx import Document
from docx.text.run import Run

UPLOAD_FOLDER = "uploads"  # keep your actual path here

@app.route("/approve_kyc/<int:user_id>/<int:asset_id>", methods=["POST"])
def approve_kyc(user_id: int, asset_id: int):
    print(f">>> approve_kyc(): user_id={user_id}  asset_id={asset_id}")

    user  = User.query.get_or_404(user_id)
    asset = Asset.query.get_or_404(asset_id)

    # Must have been received first
    if not user.kyc_received:
        flash("KYC must be received before it can be approved.", "error")
        print("    KYC not yet received  aborting.")
        return redirect(url_for("users_list"))

    # Ownership sanity
    if asset.id not in (user.unit_numbers or []):
        flash("Asset does not belong to this user.", "error")
        print(f"    asset.id {asset.id} NOT in user.unit_numbers {user.unit_numbers}")
        return redirect(url_for("users_list"))

    # Mark approved
    user.kyc_approved = True
    db.session.commit()
    print("    KYC flag set to TRUE and committed.")

    # Need an approved offer to generate & send the contract
    if not asset.offer_approved:
        flash("KYC approved but offer is not yet approved, so contract was not sent.", "success")
        print("    Offer is NOT approved for this asset; done.")
        return redirect(url_for("users_list"))

    # -------- helpers (ASCII only) --------
    from decimal import Decimal, ROUND_HALF_UP
    from docx import Document
    from pathlib import Path
    from werkzeug.utils import secure_filename
    import base64, os, re
    from datetime import datetime, timedelta

    UNIDADES = (
        "", "UN", "DOS", "TRES", "CUATRO", "CINCO", "SEIS", "SIETE", "OCHO", "NUEVE",
        "DIEZ", "ONCE", "DOCE", "TRECE", "CATORCE", "QUINCE", "DIECISEIS",
        "DIECISIETE", "DIECIOCHO", "DIECINUEVE", "VEINTE", "VEINTIUNO",
        "VEINTIDOS", "VEINTITRES", "VEINTICUATRO", "VEINTICINCO",
        "VEINTISEIS", "VEINTISIETE", "VEINTIOCHO", "VEINTINUEVE"
    )
    DECENAS  = ("", "", "VEINTE", "TREINTA", "CUARENTA", "CINCUENTA",
                "SESENTA", "SETENTA", "OCHENTA", "NOVENTA")
    CENTENAS = ("", "CIENTO", "DOSCIENTOS", "TRESCIENTOS", "CUATROCIENTOS",
                "QUINIENTOS", "SEISCIENTOS", "SETECIENTOS", "OCHOCIENTOS", "NOVECIENTOS")

    def _triple_to_words(n: int) -> str:
        if n == 0: return ""
        if n == 100: return "CIEN"
        c = CENTENAS[n // 100]
        r = n % 100
        if r < 30:
            return f"{c} {UNIDADES[r]}".strip()
        d = DECENAS[r // 10]
        u = UNIDADES[r % 10]
        y = " Y " if u else ""
        return f"{c} {d}{y}{u}".strip()

    def money_to_words(amount_num) -> str:
        # Accept Decimal/float/int, output ASCII phrase
        q = Decimal(str(amount_num)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        entero   = int(q)
        centavos = int((q - Decimal(entero)) * 100)

        millones = entero // 1_000_000
        miles    = (entero // 1_000) % 1_000
        cientos  = entero % 1_000

        parts = []
        if millones:
            parts.append(_triple_to_words(millones))
            parts.append("MILLON" if millones == 1 else "MILLONES")
        if miles:
            parts.append("MIL" if miles == 1 else f"{_triple_to_words(miles)} MIL")
        if cientos or not parts:
            parts.append(_triple_to_words(cientos) or "CERO")
        entero_txt = " ".join(filter(None, parts)) or "CERO"

        if centavos == 0:
            cent_txt = "CERO"
        elif centavos < 30:
            cent_txt = UNIDADES[centavos]
        else:
            cent_txt = DECENAS[centavos // 10] + (" Y " + UNIDADES[centavos % 10] if centavos % 10 else "")

        return f"{entero_txt} DOLARES AMERICANOS CON {cent_txt} CENTAVOS (US$ {q:,.2f})"

    def fmt_money(n) -> str:
        return f"${Decimal(str(n)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP):,.2f}"

    # Your original run-aware replacer (kept as-is)
    def replace_placeholders_runs(doc: Document, mapping: dict[str, str]) -> None:
        def process_para(par):
            if not par.runs:
                return

            # Materialize the paragraph into a string with run boundaries
            run_ranges = []
            full = ""
            for r in par.runs:
                s = r.text or ""
                run_ranges.append((len(full), len(full)+len(s), r))
                full += s

            repl_spans = []
            for key, val in mapping.items():
                start = 0
                while True:
                    i = full.find(key, start)
                    if i == -1: break
                    repl_spans.append((i, i+len(key), val))
                    start = i + len(key)

            if not repl_spans:
                return

            repl_spans.sort(key=lambda t: t[0])
            # Build output chunks (text, bold_flag)
            out_chunks = []
            pos = 0
            for a, b, val in repl_spans:
                if a > pos:
                    out_chunks.append((full[pos:a], False))
                out_chunks.append((val, True))  # replacements in BOLD
                pos = b
            if pos < len(full):
                out_chunks.append((full[pos:], False))

            # Clear current runs
            for r in par.runs:
                r.text = ""

            # Use the first run as base for paragraph styling
            base_run = par.runs[0] if par.runs else par.add_run()

            first = True
            for text, as_bold in out_chunks:
                if not text:
                    continue
                run = base_run if first else par.add_run()
                run.text = text
                run.bold = True if as_bold else None
                # inherit font from base run to avoid tiny font artifacts
                if base_run is not run:
                    run.font.name = base_run.font.name
                    run.font.size = base_run.font.size
                    run.italic    = base_run.italic
                    run.underline = base_run.underline
                first = False

        for p in doc.paragraphs:
            process_para(p)
        for tbl in doc.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        process_para(p)

    # -------- values (use ASSET as the source of truth) --------
    today_str         = datetime.utcnow().strftime("%Y-%m-%d")
    next_pmt_date_str = (datetime.utcnow() + timedelta(days=30)).strftime("%Y-%m-%d")

    area             = Decimal(str(asset.area or 0))
    ppm              = Decimal(str(asset.price_per_meter or 0))
    total_price      = (area * ppm).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    init_amt         = Decimal(str(asset.initial_amount or 0)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    loan_amt         = Decimal(str(asset.loan_amount or (total_price - init_amt))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    total_amt        = (init_amt + loan_amt).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    monthly_amt      = Decimal(str(asset.monthly_payment_amount or 0)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    months_val       = int(asset.months or asset.offer_months or 0)
    int_rate_pct     = Decimal(str(asset.interest_rate or 0)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    # user long address
    user_addr = " ".join(
        [s for s in [
            user.kyc_calle, user.kyc_numero, user.kyc_edificio,
            user.kyc_ciudad, user.kyc_sector, user.kyc_provincia, user.kyc_pais
        ] if s]
    ).strip()

    # words
    init_words      = money_to_words(init_amt)
    loan_words      = money_to_words(loan_amt)
    total_words     = money_to_words(total_amt)
    month_words     = money_to_words(monthly_amt)
    remaining_words = loan_words  # alias used below

    # Template file (interest -> contrato_2, no interest -> contrato_3)
    template_name = "contrato_2.docx" if (int_rate_pct and int_rate_pct != 0) else "contrato_3.docx"
    template_path = f"/var/www/loan_app/static/documents/{template_name}"
    print(f"    Template selected: {template_name}")

    try:
        doc = Document(template_path)
        print("    Template loaded.")
    except Exception as exc:
        print(f"    ERROR loading template: {exc}")
        flash("Could not load contract template.", "error")
        return redirect(url_for("users_list"))

    # Helper to avoid brace typos
    def P(s: str) -> str:
        return "{" + s + "}"

    mapping = {
        # User identity
        P("USER_NAME"): user.name or "",
        P("USER_LAST"): user.last_name or "",
        P("USER_ID"): user.kyc_rnc_cedula or "",

        # KYC specific
        P("user.kyc_lugar_constitucion_pais_ciudadania"): user.kyc_lugar_constitucion_pais_ciudadania or "",

        # Combined address (generic)
        P("ADDRESS_COMBINED"): user_addr,

        # Asset basics
        P("ASSET_ADDRESS"): asset.address or "",
        P("ASSET_CATEGORY"): asset.category or "",
        P("ASSET_BLOCK"): asset.sub_category or "",
        P("ASSET_STREET"): asset.sub_sub_category or "",
        P("ASSET_AREA"): f"{asset.area}",

        # Specific tokens used in that description line
        P("asset.address"): asset.address or "",
        P("asset.sub_category"): asset.sub_category or "",
        P("asset.sub_sub_category"): asset.sub_sub_category or "",
        P("asset.area"): f"{asset.area}",
        P("todays_date"): legal_date_ascii_es(datetime.utcnow()),

        # Money (figures)
        P("PRICE_METRO"): fmt_money(ppm),
        P("TOTAL_PRICE"): fmt_money(total_price),
        P("INITIAL_AMT"): fmt_money(init_amt),
        P("LOAN_AMT"):    fmt_money(loan_amt),
        P("TOTAL_AMT"):   fmt_money(total_amt),
        P("MONTH_PMT"):   fmt_money(monthly_amt),

        # Money (words + figures)
        P("user.initial_amount"):         init_words,
        P("user.remaining_amount"):       loan_words,
        P("user.monthly_payment_amount"): month_words,
        P("user.amount"):                 total_words,
        P("total_amount"):                total_words,

        P("remaining_amount"):            remaining_words + " ",

        # Timing / misc
        P("NEXT_PMT_DATE"): next_pmt_date_str,
        P("TODAY"):         today_str,
        P("user.months"):   str(months_val),
        P("INT_RATE"):      f"{int_rate_pct}",
        P("asset.interest_rate"): f"{int_rate_pct}%",
    }

    # First pass: your normal replacements (kept as-is)
    replace_placeholders_runs(doc, mapping)

    # ----- SECOND PASS (only for the stubborn paragraph) -----
    # Whitespace-tolerant replacer for these four keys (tabs/newlines/NBSP inside {...})
    def replace_whitespace_tolerant(doc_obj: Document, wt_map: dict[str, str]) -> None:
        # Normalize a placeholder key by stripping ALL whitespace and NBSP inside braces
        def norm_key(text_in_braces: str) -> str:
            inner = text_in_braces
            if inner.startswith("{") and inner.endswith("}"):
                inner = inner[1:-1]
            inner = re.sub(r"[\s\u00A0]+", "", inner)
            return inner

        wt_norm = { norm_key(k): v for k, v in wt_map.items() }
        brace_re = re.compile(r"\{[^}]+\}")

        def process_para(par):
            if not par.runs:
                return

            # materialize
            full = ""
            for r in par.runs:
                full += r.text or ""

            # collect replacement spans using normalized keys
            spans = []
            for m in brace_re.finditer(full):
                raw = m.group(0)              # e.g. "{user.kyc_calle,   user.kyc_numero, ...}"
                nk  = norm_key(raw)           # e.g. "user.kyccalle,user.kycnumero,..."
                if nk in wt_norm:
                    spans.append((m.start(), m.end(), wt_norm[nk]))

            if not spans:
                return

            spans.sort(key=lambda t: t[0])
            out, pos = [], 0
            for a, b, val in spans:
                if a > pos:
                    out.append((full[pos:a], False))
                out.append((val, True))  # bold
                pos = b
            if pos < len(full):
                out.append((full[pos:], False))

            # clear & rebuild with bold for replacements, preserve base styling
            for r in par.runs:
                r.text = ""
            base = par.runs[0] if par.runs else par.add_run()
            first = True
            for txt, make_bold in out:
                if not txt:
                    continue
                run = base if first else par.add_run()
                run.text = txt
                run.bold = True if make_bold else None
                if run is not base:
                    run.font.name = base.font.name
                    run.font.size = base.font.size
                    run.italic    = base.italic
                    run.underline = base.underline
                first = False

        for p in doc_obj.paragraphs:
            process_para(p)
        for tbl in doc_obj.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        process_para(p)

    # Build whitespace-tolerant map ONLY for those four placeholders in that paragraph
    wt_map = {
        "{user.name}": user.name or "",
        "{user.last_name}": user.last_name or "",
        "{user.kyc_rnc_cedula}": user.kyc_rnc_cedula or "",
        "{user.kyc_calle, user.kyc_numero, user.kyc_edificio, user.kyc_ciudad, user.kyc_sector, user.kyc_provincia, user.kyc_pais}": user_addr,
    }
    replace_whitespace_tolerant(doc, wt_map)
    # ----- END SECOND PASS -----

    # Save draft & email
    Path(UPLOAD_FOLDER).mkdir(parents=True, exist_ok=True)
    safe_fname  = secure_filename(f"contract_draft_user{user_id}_asset{asset_id}.docx")
    draft_path  = os.path.join(UPLOAD_FOLDER, safe_fname)
    doc.save(draft_path)

    asset.contract_draft_url = os.path.join(UPLOAD_FOLDER, safe_fname)  # stored path in DB
    db.session.commit()
    print(f"    Draft saved at {draft_path}")
    print("    contract_draft_url column updated & committed.")

    # Send e-mail w/ attachment
    html_email = f"""
<!DOCTYPE html><html lang="es"><body style="font-family:Arial,Helvetica,sans-serif;margin:0;padding:0;line-height:1.5">
  <table width="100%" cellpadding="0" cellspacing="0" border="0" style="background:#f5f5f5">
    <tr><td align="center">
      <table width="650" cellpadding="0" cellspacing="0" border="0" style="background:#ffffff;padding:24px;border-radius:8px">
        <tr><td align="center" style="padding-bottom:20px">
          <img src="https://app.farallonpc.com/static/img/logo.png" alt="Farallon Punta Cana" style="max-height:60px">
        </td></tr>
        <tr><td>
          <h2 style="color:#133a55;margin:0 0 16px 0">Borrador de Contrato de Opcion de Compra</h2>
          <p>Estimado/a {user.name or ''} {user.last_name or ''},</p>
          <p>Le agradecemos por confirmar su plan de pago y completar su formulario Conozca Su Cliente (KYC). Con esta informacion hemos emitido el <strong>primer borrador</strong> de su contrato de opcion de compra.</p>
          <p>Por favor descargue y revise el documento detenidamente. Si esta conforme con su contenido, haga clic en <strong>&laquo;Aprobar Borrador&raquo;</strong> para confirmar.</p>
          <p>Si tiene dudas, comentarios u objeciones, haga clic en <strong>&laquo;Tengo Objeciones&raquo;</strong>; sera dirigido a nuestra consola de objeciones para comunicarse con nuestro equipo juridico.</p>
          <p style="text-align:center;padding:20px 0">
            <a href="https://app.farallonpc.com/approve_contract?asset_id={asset_id}" style="padding:12px 28px;background:#133a55;color:#ffffff;text-decoration:none;border-radius:4px">Aprobar Borrador</a>
            &nbsp;&nbsp;
            <a href="https://app.farallonpc.com/objections_contract?asset_id={asset_id}" style="padding:12px 28px;background:#888888;color:#ffffff;text-decoration:none;border-radius:4px">Tengo Objeciones</a>
          </p>
          <p>Gracias por elegir Farallon Punta Cana. Quedamos a su disposicion para cualquier consulta.</p>
          <p style="margin:0">Atentamente,<br><strong>Equipo Farallon Punta Cana</strong></p>
        </td></tr>
        <tr><td align="center" style="font-size:0.8em;color:#777;padding-top:24px">
          2025 &copy; Farallon Punta Cana &middot; Todos los derechos reservados.
        </td></tr>
      </table>
    </td></tr>
  </table>
</body></html>
"""

    try:
        from sendgrid import SendGridAPIClient
        from sendgrid.helpers.mail import (Mail, Attachment,
                                           FileContent, FileName,
                                           FileType, Disposition)

        sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))
        with open(draft_path, "rb") as f:
            data_b64 = base64.b64encode(f.read()).decode()

        attachment = Attachment(
            FileContent(data_b64),
            FileName(safe_fname),
            FileType("application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
            Disposition("attachment")
        )

        email = Mail(
            from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
            to_emails=user.email,
            subject="Your Contract Draft",
            html_content=html_email
        )
        email.attachment = attachment

        resp = sg.send(email)
        notify_admins_contract_sent(asset, user)
        print(f"    SendGrid response: {resp.status_code}")
        flash("KYC approved and draft contract sent.", "success")

    except Exception as exc:
        print(f"    ERROR sending e-mail: {exc}")
        flash("KYC approved but e-mail failed to send.", "warning")

    print("<<< approve_kyc() FINISHED OK")
    return redirect(url_for("users_list"))

@app.route('/system_users_list', methods=['GET'])
def system_users_list():
    print("\n[DEBUG] Route '/system_users_list' accessed at", datetime.utcnow())
    try:
        current_user_id   = session.get('user_id')
        current_user_type = getattr(g, 'user_type', None)
        current_company_id = None
        if current_user_id:
            me = User.query.get(current_user_id)
            if me:
                current_company_id = me.company_id
        print(f"[DEBUG] Logged in user_type={current_user_type}, company_id={current_company_id}")

        if current_user_type == 'Admin':
            users = User.query.all()
        else:
            users = []
            if current_company_id:
                users = User.query.filter_by(type='Broker', company_id=current_company_id).all()
        print(f"[DEBUG] Users fetched: {len(users)}")

        companies = BrokerCompany.query.all()
        company_name_map = {c.id: c.company_name for c in companies}

        users_grouped_by_status = defaultdict(list)
        system_users_list = []
        now = datetime.utcnow()

        for u in users:
            status_json = {}
            if isinstance(u.status, str):
                try:
                    status_json = json.loads(u.status)
                except:
                    pass

            highest_key = max(
                (k for k in status_json if k.startswith('status ')),
                key=lambda k: int(k.split(' ')[1]),
                default=None
            )
            highest_value = status_json.get(highest_key, 'Unknown')
            if 'System Users' not in highest_value:
                continue

            ud = u.to_dict()
            ud['orig_type'] = u.type
            ud['highest_status'] = highest_value
            ud['firm_name'] = company_name_map.get(u.company_id, 'No Company')

            display_type = u.type

            if current_user_type == 'Broker' and u.type == 'Broker' and getattr(u, 'broker_type', None) == 'Admin':
                display_type = 'Admin'
                ud['highest_status'] = 'System Users - Admin'
                print(f"[DEBUG] Promoted broker {u.id} into Admin bucket")

            ud['display_type'] = display_type

            users_grouped_by_status[ud['highest_status']].append(ud)
            system_users_list.append(ud)

        system_user_kpi = {'Admin':0,'Broker':0,'Legal':0}
        for u in system_users_list:
            t = u['display_type']
            if t in system_user_kpi:
                system_user_kpi[t] += 1

        for status, group in users_grouped_by_status.items():
            group.sort(key=lambda x: x.get('oldest_due_date') or datetime.max)

        if current_user_type == 'Admin':
            broker_companies = companies
        else:
            broker_companies = [c for c in companies if c.id == current_company_id]

        return render_template(
            'system_users_list.html',
            users_grouped_by_status=users_grouped_by_status,
            system_user_kpi=system_user_kpi,
            broker_companies=broker_companies,
            active_page='system_users',
            now=now,
            show_company_actions=(current_user_type=='Admin')
        )

    except Exception as e:
        app.logger.error(f"Error in system_users_list: {e}")
        return "Error occurred while fetching system users.", 500


# ---------------- Wipe-out utility ----------------
from flask import (
    render_template, request, session, redirect,
    url_for, flash
)
from sqlalchemy import text

PIN_CODE       = "1443"
MAX_CONFIRMS   = 4          # how many presses
DELETE_ORDER   = [          # strict order you demanded
    "bot_messages",
    "user_payments",
    "broker_companies",
    "assets"                # users handled separately
]

@app.route("/wipe_db", methods=["GET", "POST"])
def wipe_db():
    """
    1) serve PIN form
    2) after correct pin -> show confirm button
    3) after 4 presses -> wipe, then reset state so next visit shows PIN again
    """
    error = None

    # ---------- PIN submission ----------
    if request.method == "POST" and request.form.get("action") == "enter_pin":
        if request.form.get("pin") == PIN_CODE:
            session["pin_ok"]   = True
            session["confirms"] = 0
            flash("PIN accepted  press the red button four times to confirm wipe.", "success")
        else:
            error = "Incorrect PIN."

    # ---------- Confirmation presses ----------
    elif request.method == "POST" and request.form.get("action") == "confirm_wipe":
        if not session.get("pin_ok"):
            error = "Enter the PIN first."
        else:
            session["confirms"] = session.get("confirms", 0) + 1
            if session["confirms"] >= MAX_CONFIRMS:
                try:
                    # turn FK off
                    db.session.execute(text("SET FOREIGN_KEY_CHECKS = 0"))

                    # delete in strict order
                    for tbl in DELETE_ORDER:
                        db.session.execute(text(f"DELETE FROM {tbl}"))

                    # users table: drop FK, purge, recreate FK
                    db.session.execute(
                        text("ALTER TABLE users DROP FOREIGN KEY users_ibfk_1"))
                    db.session.execute(text("DELETE FROM users"))
                    db.session.execute(text("""
                        ALTER TABLE users
                          ADD CONSTRAINT users_ibfk_1
                          FOREIGN KEY (broker_id) REFERENCES users(id)
                          ON DELETE RESTRICT ON UPDATE RESTRICT
                    """))

                    db.session.execute(text("SET FOREIGN_KEY_CHECKS = 1"))
                    db.session.commit()
                    flash("Database wiped successfully.", "success")
                except Exception as exc:
                    db.session.rollback()
                    flash(f"Error while wiping DB: {exc}", "danger")

                # wipe finished  reset session so next visit starts at PIN
                session.pop("pin_ok", None)
                session.pop("confirms", None)

                return redirect(url_for("wipe_db"))

    return render_template(
        "wipe_db.html",
        pin_ok       = session.get("pin_ok", False),
        confirms     = session.get("confirms", 0),
        max_confirms = MAX_CONFIRMS,
        error        = error
    )


@app.route('/broker_company/<int:company_id>/delete', methods=['POST'])
def delete_broker_company(company_id):
    company = BrokerCompany.query.get_or_404(company_id)
    try:
        db.session.delete(company)
        db.session.commit()
        flash("Broker Company deleted successfully.", "success")
    except Exception as e:
        db.session.rollback()
        flash(f"Error deleting Broker Company: {e}", "danger")
    return redirect(url_for('system_users_list'))

@app.route('/broker_company/<int:company_id>/edit', methods=['GET', 'POST'])
def edit_broker_company(company_id):
    company = BrokerCompany.query.get_or_404(company_id)
    if request.method == 'POST':
        # Update fields from form data; adjust fields as needed.
        company.company_name = request.form.get('company_name')
        company.company_tax_id = request.form.get('company_tax_id')
        company.company_reg_number = request.form.get('company_reg_number')
        company.company_phone = request.form.get('company_phone')
        company.company_address = request.form.get('company_address')
        company.company_city = request.form.get('company_city')
        company.company_state = request.form.get('company_state')
        company.company_zip = request.form.get('company_zip')
        company.company_country = request.form.get('company_country')
        company.company_email = request.form.get('company_email')
        company.company_contact_name = request.form.get('company_contact_name')
        company.company_contact_phone = request.form.get('company_contact_phone')
        company.company_contact_mobile = request.form.get('company_contact_mobile')
        company.company_contact_email = request.form.get('company_contact_email')
        company.commission_rate = request.form.get('commission_rate')
        company.assets_to_increase = request.form.get('assets_to_increase')
        company.commission_rate_after_increase = request.form.get('commission_rate_after_increase')
        try:
            db.session.commit()
            flash("Broker Company updated successfully.", "success")
            return redirect(url_for('system_users_list'))
        except Exception as e:
            db.session.rollback()
            flash(f"Error updating Broker Company: {e}", "danger")
    return render_template('edit_broker_company.html', company=company)

# ---------------------------------------------------------------------
# /legal_list       asset-centric version
# ---------------------------------------------------------------------
@app.route("/legal_list", methods=["GET"])
def legal_list():
    """
    Build the Legal dashboard with one table-row per *Asset*
    (instead of one row per customer).
    """
    from collections import defaultdict
    import json
    from datetime import datetime

    try:
        # ------------------------------------------------------------------
        # Pull *all* assets together with their owners in one small query-set
        # ------------------------------------------------------------------
        assets = (db.session.query(Asset, User)
                  .join(User, User.id == Asset.owner_id)
                  .all())

        # ------------------------------------------------------------------
        # Buckets keyed by the "highest" status of *that asset*
        # ------------------------------------------------------------------
        rows_by_status: dict[str, list[dict]] = defaultdict(list)

        # KPI counters (still asset-based)
        kpi = {
            "Contract Approved": 0,
            "Contract Pending" : 0,
            "Contract Signed"  : 0,
        }

        for asset, user in assets:
            if user.type in ("Admin", "Broker", "Legal"):
                continue                                            # skip staff

            # --------------------------------------------------------------
            # Derive the *asset* status  Signed > Approved > Pending
            # --------------------------------------------------------------
            if asset.contract_status == "Signed":
                highest_status = "Contract Signed"
            elif asset.contract_status == "Approved":
                highest_status = "Contract Approved"
            else:
                # fall back to legacy JSON status (status 5  Pending Contract)
                try:
                    status_dict = json.loads(user.status) if user.status else {}
                except json.JSONDecodeError:
                    status_dict = {}
                highest_status = status_dict.get("status 5",
                                   status_dict.get("status 2",
                                   "Contract Pending"))

            # KPI bump
            if highest_status in kpi:
                kpi[highest_status] += 1

            # --------------------------------------------------------------
            # First *open* (un-paid) SOA payment for this asset / user
            # --------------------------------------------------------------
            oldest_due = None
            if user.statement_of_accounts:
                unpaid_lines = [p for p in user.statement_of_accounts
                                if not p.get("payment_status")]
                if unpaid_lines:
                    oldest_due = min(
                        datetime.strptime(p["due_payment_date"], "%Y-%m-%d")
                        for p in unpaid_lines
                        if p.get("due_payment_date")
                    )

            # --------------------------------------------------------------
            # Build one row dictionary  everything the template needs
            # --------------------------------------------------------------
            row = {
                # asset side
                "asset_id"          : asset.id,
                "category"          : asset.category,
                "sub_category"      : asset.sub_category,
                "sub_sub_category"  : asset.sub_sub_category,
                "address"           : asset.address,
                "area"              : float(asset.area),
                "price_per_meter"   : float(asset.price_per_meter),
                "loan_amount"       : float(asset.loan_amount or 0),
                "balance"           : float(asset.loan_amount or 0),   # alias
                "monthly_payment"   : float(asset.monthly_payment_amount or 0),
                "contract_draft"    : getattr(asset, "contract_draft_url", None),

                # owner side (kept because the modal still needs them)
                "user_id"           : user.id,
                "name"              : user.name,
                "last_name"         : user.last_name,
                "email"             : user.email,
                "mobile"            : user.mobile,
                "interest_rate"     : float(asset.interest_rate or 0),
                "kyc_received"      : user.kyc_received,
                "statement_of_accounts": user.statement_of_accounts or [],

                # dashboard helpers
                "highest_status"    : highest_status,
                "oldest_due_date"   : oldest_due,
            }

            rows_by_status[highest_status].append(row)

        # sort each bucket by oldest open due-date
        for bucket in rows_by_status.values():
            bucket.sort(key=lambda r: r["oldest_due_date"] or datetime.max)

        # Rename KPI keys so *existing* column-titles remain unchanged
        kpi_display = {
            "Reserved"    : kpi["Contract Approved"],
            "In Contract" : kpi["Contract Pending"],
            "Loan Active" : kpi["Contract Signed"],
        }

        return render_template(
            "legal_list.html",
            users_grouped_by_status = rows_by_status,
            kpi                     = kpi_display,
            active_page             = "legal",
            now                     = datetime.utcnow(),
        )

    except Exception as exc:
        print("[ERROR] /legal_list failed:", exc)
        return "Error building legal list", 500



from datetime import datetime
import time

def broker_count_sales(broker_id):
    """
    Returns how many 'sold' assets this broker has.
    'Sold' means any buyer user with non-empty user.statement_of_accounts
    and user.broker_id == broker_id.
    
    We also count how many assets each buyer has in buyer.unit_numbers
    if buyer.unit_numbers is set, else we just count the buyer as 1.
    """
    if not broker_id:
        return 0
    
    # Query all "buyer" users whose broker_id == broker_id
    buyers = User.query.filter_by(broker_id=broker_id).all()
    
    sold_count = 0
    for buyer in buyers:
        # If buyer has a non-empty statement_of_accounts => "sold"
        if buyer.statement_of_accounts and len(buyer.statement_of_accounts) > 0:
            # Check how many assets in buyer.unit_numbers
            if buyer.unit_numbers:
                sold_count += len(buyer.unit_numbers)
            else:
                # If they have no unit_numbers but do have a statement_of_accounts,
                # interpret that as 1 sale
                sold_count += 1
    return sold_count

CONTRACT_APPROVED_SID = "HX21b2b99e817af2fc61d6be128b652cf6"
TWILIO_WHATSAPP_FROM  = "whatsapp:+15166146044"

from sqlalchemy import func
from sendgrid import SendGridAPIClient
from sendgrid.helpers.mail import Mail
import json

def notify_admins_contract_approved(buyer: "User", asset: "Asset") -> None:

    email_yes = func.json_unquote(
        func.json_extract(
            User.notifications,
            '$."User Contract Approved"."email"')
    )
    wa_yes = func.json_unquote(
        func.json_extract(
            User.notifications,
            '$."User Contract Approved"."whatsapp"')
    )

    admins = (
        User.query
            .filter(User.type.ilike("Admin"))
            .filter((email_yes == "YES") | (wa_yes == "YES"))
            .all()
    )
    if not admins:
        return

    full_name  = f"{buyer.name} {buyer.last_name}"
    asset_info = (f"{asset.category} {asset.sub_category} "
                  f"{asset.sub_sub_category} {asset.address}")

    sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))

    html_body = (
        "<p>Hola Administrador,</p>"
        f"<p>El cliente <strong>{full_name}</strong> (ID {buyer.id}) "
        "ha <strong>aprobado</strong> su contrato para la unidad:</p>"
        f"<p>{asset_info}</p>"
    )

    for adm in admins:
        flags    = (adm.notifications or {}).get("User Contract Approved", {})
        do_email = flags.get("email") == "YES" and adm.email
        do_wa    = flags.get("whatsapp") == "YES" and adm.mobile and adm.mobile.startswith("+")

        if do_email:
            try:
                sg.send(
                    Mail(
                        from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                        to_emails=[adm.email],
                        subject="Contrato aprobado por el cliente",
                        html_content=html_body
                    )
                )
            except Exception as exc:
                app.logger.error("UCA-mail %s", exc)

        if do_wa:
            try:
                twilio_client.messages.create(
                    content_sid=CONTRACT_APPROVED_SID,
                    content_variables=json.dumps({
                        "1": full_name,
                        "2": str(buyer.id),
                        "3": asset_info
                    }),
                    from_=TWILIO_WHATSAPP_FROM,
                    to="whatsapp:" + adm.mobile.lstrip("whatsapp:")
                )
            except Exception as exc:
                app.logger.error("UCA-wa %s", exc)

@app.route("/approve_contract", methods=["GET", "POST"])
def approve_contract():

    print(f">>> /approve_contract  method: {request.method}")

    if request.method == "GET":
        asset_id = request.args.get("asset_id", type=int)
    else:
        asset_id = (request.form.get("asset_id", type=int) or
                    request.args.get("asset_id",  type=int))

    if not asset_id:
        return "asset_id is required", 400

    asset = Asset.query.get(asset_id)
    if not asset:
        return "Asset not found", 404

    user = asset.owner
    if not user:
        return "User (asset owner) not found", 404

    if request.method == "GET":
        return render_template("approve_contract.html", user=user, asset=asset)

    asset.contract_status = "Approved"
    flag_modified(asset, "contract_status")     # mark dirty

    try:
        db.session.commit()
        print(f"Contract approved on asset {asset.id} (user {user.id})")

        # notify opted-in Admins (email + WA)
        notify_admins_contract_approved(user, asset)

        flash("Contrato aprobado exitosamente!", "success")
        return render_template("approve_contract_success.html",
                               user=user, asset=asset)

    except SQLAlchemyError as exc:
        db.session.rollback()
        app.logger.error("DB error approving contract: %s", exc)
        return jsonify({"error": str(exc)}), 500


@app.template_filter('format_datetime')
def format_datetime(value):
    # Convert the ISO string to a datetime object.
    dt = datetime.fromisoformat(value)
    # Define Spanish month names.
    months = {
         1: 'Enero', 2: 'Febrero', 3: 'Marzo', 4: 'Abril', 5: 'Mayo',
         6: 'Junio', 7: 'Julio', 8: 'Agosto', 9: 'Septiembre', 10: 'Octubre', 11: 'Noviembre', 12: 'Diciembre'
    }
    month = months.get(dt.month, dt.strftime('%B'))
    # Format date as "Mayo 23, 2025 10:22 am" (lowercase am/pm)
    formatted = f"{month} {dt.day}, {dt.year} {dt.strftime('%I:%M %p').lower()}"
    return formatted

from sqlalchemy.orm.attributes import flag_modified

from sqlalchemy.orm.attributes import flag_modified
from datetime import datetime
import json

from sqlalchemy.orm.attributes import flag_modified
from datetime import datetime
import json


CUSTOMER_OBJECTION_SID = "HXd0a4d8e614aeefec06846d25766d531b"

def notify_admins_contract_objection(buyer: "User", asset: "Asset") -> None:

    email_yes = func.json_unquote(
        func.json_extract(User.notifications,
                          '$."Contract Objections Submitted"."email"')
    )
    wa_yes = func.json_unquote(
        func.json_extract(User.notifications,
                          '$."Contract Objections Submitted"."whatsapp"')
    )

    admins = (
        User.query
        .filter(User.type.ilike("Admin"))
        .filter((email_yes == "YES") | (wa_yes == "YES"))
        .all()
    )
    if not admins:
        return

    full_name = f"{buyer.name} {buyer.last_name}"
    asset_info = f"{asset.category} {asset.sub_category} " \
                 f"{asset.sub_sub_category} {asset.address}"
    link = f"https://app.farallonpc.com/objections_contract_admin?asset_id={asset.id}"
    sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))

    html_body = (
        f"<p>Hola Administrador, cliente <strong>{full_name}</strong> "
        f"con id <strong>{buyer.id}</strong> ha sometido una "
        f"<strong>objeci&oacute;n</strong> a su contrato para la unidad "
        f"<strong>{asset_info}</strong>.</p>"
        f"<p>Favor de revisar en el siguiente enlace: "
        f"<a href=\"{link}\">{link}</a></p>"
    )

    for adm in admins:
        flags = (adm.notifications or {})\
                    .get("Contract Objections Submitted", {})
        do_mail = flags.get("email") == "YES" and adm.email
        do_wa   = flags.get("whatsapp") == "YES" and adm.mobile \
                  and adm.mobile.startswith("+")

        if do_mail:
            try:
                sg.send(Mail(
                    from_email=("sistema@farallonpc.com",
                                "Farallon Punta Cana"),
                    to_emails=[adm.email],
                    subject="Objecion de contrato recibida",
                    html_content=html_body,
                ))
            except Exception as exc:
                app.logger.error("OBJ-Mail %s", exc)

        if do_wa:
            try:
                twilio_client.messages.create(
                    content_sid=CUSTOMER_OBJECTION_SID,
                    content_variables=json.dumps({
                        "1": full_name,
                        "2": str(buyer.id),
                        "3": asset_info,
                        "4": link
                    }),
                    from_=TWILIO_WHATSAPP_FROM,
                    to="whatsapp:" + adm.mobile.lstrip("whatsapp:")
                )
            except Exception as exc:
                app.logger.error("OBJ-WA %s", exc)

@app.route("/objections_contract", methods=["GET", "POST"])
def objections_contract():
    asset_id = request.args.get("asset_id", type=int)
    user_id  = request.args.get("user_id",  type=int)

    if asset_id:
        asset = Asset.query.get(asset_id)
        if not asset:
            flash("No se encontro la propiedad.")
            return redirect(url_for("recent_payments"))
        user = User.query.get(asset.owner_id)

    elif user_id:
        user  = User.query.get(user_id)
        asset = Asset.query.filter_by(owner_id=user_id).first()
        if not user or not asset:
            flash("No se encontro una propiedad asociada a tu cuenta.")
            return redirect(url_for("recent_payments"))
        asset_id = asset.id  # reuse below

    else:
        flash("Falta asset_id o user_id.")
        return redirect(url_for("recent_payments"))

    # ---------------------------------------------------------------
    # 1. Contract approved?  (based on asset.contract_status)
    # ---------------------------------------------------------------
    contract_approved = (asset.contract_status == "Approved")
    print("[OBJECTIONS] asset", asset_id, "approved =", contract_approved)

    # ---------------------------------------------------------------
    # 2. Handle POST (submit objections)
    # ---------------------------------------------------------------
    if request.method == "POST":
        objections_html = request.form.get("objections", "")
        new_message = {
            "sender": "user",
            "message": objections_html,
            "timestamp": datetime.utcnow().isoformat()
        }

        messages = asset.contract_objection_details or []
        messages.append(new_message)

        asset.contract_objection_details = messages
        asset.has_contract_objection = True
        flag_modified(asset, "contract_objection_details")
        db.session.commit()

        notify_admins_contract_objection(user, asset)

        flash("Tus objeciones han sido enviadas.")
        return redirect(url_for("objections_contract", asset_id=asset_id))

    # ---------------------------------------------------------------
    # 3. Render template
    # ---------------------------------------------------------------
    messages = asset.contract_objection_details or []
    return render_template(
        "objections_contract.html",
        asset_id=asset_id,   # used by the form and Approve link
        user_id=user.id,     # still needed for unsubscribe
        messages=messages,
        contract_approved=contract_approved
    )


# ---------------------------------------------------------------------------
# ADMIN NOTICE - cliente aprobo la version final del contrato
# ---------------------------------------------------------------------------
# Fires from /approve_version cuando el comprador pulsa "Aprobar"

from typing import Optional

CLIENT_APPROVED_NEW_DRAFT_SID = "HX248369611534f74ce96bdd4368d1225c"

def notify_admins_contract_draft_approved(
        buyer: "User",
        asset: Optional["Asset"] = None) -> None:
    """
    Trigger "Contract Objection Draft Approved"
      {1} = buyer full name
      {2} = buyer id
    """
    print("[CODA] notifier start")

    # ---- 1. find opted-in admins ----------------------------------------
    email_yes = func.json_unquote(
        func.json_extract(
            User.notifications,
            '$."Contract Objection Draft Approved"."email"')
    )
    wa_yes = func.json_unquote(
        func.json_extract(
            User.notifications,
            '$."Contract Objection Draft Approved"."whatsapp"')
    )

    admins = (User.query
              .filter(User.type.ilike("Admin"))
              .filter((email_yes == "YES") | (wa_yes == "YES"))
              .all())

    print(f"[CODA] admins found: {len(admins)}")

    if not admins:
        print("[CODA] nobody opted in, exit")
        return

    # ---- 2. prepare content --------------------------------------------
    full_name = f"{buyer.name} {buyer.last_name}"
    sg        = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))

    html_body = (
        "<p>Hola Administrador,</p>"
        f"<p>El cliente <strong>{full_name}</strong> (ID {buyer.id}) "
        "ha aprobado la <strong>version final</strong> de su contrato.</p>"
        "<p>Puedes descargarla en el portal y, una vez firmada, subir el "
        "escaneo para activar el prestamo.</p>"
    )

    wa_vars = json.dumps({
        "1": full_name,
        "2": str(buyer.id)
    })

    # ---- 3. loop admins and send ---------------------------------------
    for adm in admins:
        flags   = (adm.notifications or {}).get(
                    "Contract Objection Draft Approved", {})
        do_mail = flags.get("email")    == "YES" and adm.email
        do_wa   = flags.get("whatsapp") == "YES" and adm.mobile and adm.mobile.startswith("+")

        print(f"[CODA] admin {adm.id}  email={do_mail}  wa={do_wa}")

        if do_mail:
            try:
                sg.send(Mail(
                    from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                    to_emails=[adm.email],
                    subject="Version final de contrato aprobada por el cliente",
                    html_content=html_body,
                ))
                print("[CODA]   email OK")
            except Exception as exc:
                print("[CODA]   email ERR", exc)
                app.logger.error("CODA_mail %s", exc)

        if do_wa:
            try:
                twilio_client.messages.create(
                    content_sid=CLIENT_APPROVED_NEW_DRAFT_SID,
                    content_variables=wa_vars,
                    from_=TWILIO_WHATSAPP_FROM,
                    to="whatsapp:" + adm.mobile.lstrip("whatsapp:")
                )
                print("[CODA]   WA OK")
            except Exception as exc:
                print("[CODA]   WA ERR", exc)
                app.logger.error("CODA_wa %s", exc)

    print("[CODA] notifier end")

# ---------------------------------------------------------------------------
# /approve_version (only the changed part is shown)
# ---------------------------------------------------------------------------
@app.route("/approve_version", methods=["GET"])
def approve_version():
    asset_id = request.args.get("asset_id", type=int)
    doc_url  = request.args.get("doc_url")
    print("[APPROVE] called   asset_id =", asset_id, "doc_url =", doc_url)

    if not asset_id or not doc_url:
        flash("Faltan parametros requeridos.", "error")
        return redirect(url_for("objections_contract_admin", asset_id=asset_id))

    asset = Asset.query.get(asset_id)
    if not asset:
        flash("Propiedad no encontrada.", "error")
        return redirect(url_for("objections_contract_admin"))

    user = asset.owner   # buyer

    asset.contract_draft_url = doc_url
    asset.contract_status    = "Approved"

    db.session.commit()
    print(f"[APPROVE] asset {asset.id} draft approved by user {user.id}")

    # call notifier
    print("[APPROVE] calling notify_admins_contract_draft_approved()")
    notify_admins_contract_draft_approved(user, asset)

    flash("Version aprobada, contrato actualizado.", "success")
    return redirect(url_for("objections_contract", asset_id=asset_id))




FARALLON_REPLIED_OBJECTION_SID        = "HXbaf16f09b9d9963e203f6ce427867cfd"  
FARALLON_REPLIED_OBJECTION_ADMIN_SID  = "HX77728e432410f1086b07bde431a75174"  

def notify_user_objection_reply(buyer: "User", asset: "Asset") -> None:

    full_name  = f"{buyer.name} {buyer.last_name}"
    asset_info = f"{asset.category} {asset.sub_category} " \
                 f"{asset.sub_sub_category} {asset.address}"
    link       = f"https://app.farallonpc.com/objections_contract?asset_id={asset.id}"
    sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))

    html_body = (
        f"<p>Hola {full_name},</p>"
        f"<p><strong>Farallon Legal</strong> ha respondido tu objeci&oacute;n "
        f"al contrato para la unidad <strong>{asset_info}</strong>.</p>"
        f"<p>Puedes revisarla aqu&iacute;: "
        f"<a href=\"{link}\">{link}</a></p>"
    )

    if buyer.email:
        try:
            sg.send(Mail(
                from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                to_emails=[buyer.email],
                subject="Respuesta a tus objeciones de contrato",
                html_content=html_body,
            ))
        except Exception as exc:
            app.logger.error("OBJ-UserMail %s", exc)

    if buyer.mobile and buyer.mobile.startswith("+"):
        try:
            twilio_client.messages.create(
                content_sid=FARALLON_REPLIED_OBJECTION_SID,
                content_variables=json.dumps({
                    "1": "Farallon Legal",
                    "2": asset_info,
                    "3": link
                }),
                from_=TWILIO_WHATSAPP_FROM,
                to="whatsapp:" + buyer.mobile.lstrip("whatsapp:")
            )
        except Exception as exc:
            app.logger.error("OBJ UserWA %s", exc)


def notify_admins_objection_answered(buyer: "User", asset: "Asset") -> None:

    email_yes = func.json_unquote(
        func.json_extract(User.notifications,
                          '$."Contract Objection Answered"."email"')
    )
    wa_yes = func.json_unquote(
        func.json_extract(User.notifications,
                          '$."Contract Objection Answered"."whatsapp"')
    )

    admins = (
        User.query
        .filter(User.type.ilike("Admin"))
        .filter((email_yes == "YES") | (wa_yes == "YES"))
        .all()
    )
    if not admins:
        return

    full_name  = f"{buyer.name} {buyer.last_name}"
    asset_info = f"{asset.category} {asset.sub_category} " \
                 f"{asset.sub_sub_category} {asset.address}"
    sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))

    html_body = (
        f"<p>Farallon Legal ha respondido a las objeciones del cliente "
        f"<strong>{full_name}</strong> (ID {buyer.id}) sobre su contrato "
        f"de la unidad <strong>{asset_info}</strong>.</p>"
    )

    for adm in admins:
        flags   = (adm.notifications or {}).get("Contract Objection Answered", {})
        do_mail = flags.get("email") == "YES" and adm.email
        do_wa   = flags.get("whatsapp") == "YES" and adm.mobile \
                  and adm.mobile.startswith("+")

        if do_mail:
            try:
                sg.send(Mail(
                    from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                    to_emails=[adm.email],
                    subject="Objeciones respondidas por Farallon Legal",
                    html_content=html_body,
                ))
            except Exception as exc:
                app.logger.error("OBJ AdmMail %s", exc)

        if do_wa:
            try:
                twilio_client.messages.create(
                    content_sid=FARALLON_REPLIED_OBJECTION_ADMIN_SID,
                    content_variables=json.dumps({
                        "1": full_name,
                        "2": str(buyer.id),
                        "3": asset_info
                    }),
                    from_=TWILIO_WHATSAPP_FROM,
                    to="whatsapp:" + adm.mobile.lstrip("whatsapp:")
                )
            except Exception as exc:
                app.logger.error("OBJ AdmWA %s", exc)


# ---------------------------------------------------------------------------
#  /objections_contract_admin
# ---------------------------------------------------------------------------
@app.route("/objections_contract_admin", methods=["GET", "POST"])
def objections_contract_admin():
    user_id = request.args.get("user_id", type=int) or session.get("user_id")
    if not user_id:
        flash("Debes iniciar sesion primero.")
        return redirect(url_for("login"))

    asset_id = request.args.get("asset_id", type=int)

    if asset_id:
        asset = Asset.query.get(asset_id)
        user  = User.query.get(asset.owner_id) if asset else None
    else:
        user  = User.query.get(user_id)
        asset = Asset.query.filter_by(owner_id=user_id).first() if user else None
        asset_id = asset.id if asset else None

    if not user or not asset:
        flash("No se encontro la propiedad o el usuario.")
        return redirect(url_for("login"))

    # ---------------------------------------------------------------
    # 1. Handle POST (admin reply)
    # ---------------------------------------------------------------
    if request.method == "POST":
        reply_html = request.form.get("reply", "")
        new_msg = {
            "sender": "admin",
            "message": reply_html,
            "timestamp": datetime.utcnow().isoformat()
        }

        file = request.files.get("attachment")
        if file and file.filename:
            filename  = secure_filename(file.filename)
            save_path = os.path.join(app.config["UPLOAD_FOLDER"], filename)
            file.save(save_path)
        
            new_msg["doc_url"] = url_for("uploads", filename=filename, _external=True)


        msgs = asset.contract_objection_details or []
        msgs.append(new_msg)

        asset.contract_objection_details = msgs
        asset.has_contract_objection = True
        flag_modified(asset, "contract_objection_details")
        db.session.commit()

        # NEW: notifications
        notify_user_objection_reply(user, asset)
        notify_admins_objection_answered(user, asset)

        flash("Respuesta enviada al cliente.")
        return redirect(url_for("objections_contract_admin", asset_id=asset_id))

    # ---------------------------------------------------------------
    # 2. Is the contract approved?
    # ---------------------------------------------------------------
    contract_approved = (asset.contract_status == "Approved")

    # ---------------------------------------------------------------
    # 3. Render template
    # ---------------------------------------------------------------
    messages = asset.contract_objection_details or []
    return render_template(
        "objections_contract_admin.html",
        asset_id=asset_id,
        user_id=user.id,
        messages=messages,
        contract_approved=contract_approved
    )


# ---------------------------------------------------------------------------
#  /confirm_signed/<asset_id>   (POST - receives: contract_file + loan_start_date)
#  Finalises an asset's contract:
#
#    1. stores the signed PDF,
#    2. marks the asset as Signed,
#    3. builds / overwrites its amortisation schedule,
#    4. generates broker-commission lines (logic unchanged),
#    5. e-mails the owner a PIN + "create-password" link.
#
#  All look-ups start from the asset; the owner user is fetched via
#  asset.owner_id  NO user_id in the URL.
# ---------------------------------------------------------------------------
# ---------------------------------------------------------------------------
# /confirm_signed/<asset_id>
# ---------------------------------------------------------------------------
CONTRACT_SIGNED_SID   = "HX676a4de83c77438ce0508f11a68b2e3a"   # Twilio template
TWILIO_WHATSAPP_FROM  = "whatsapp:+15166146044"

from sqlalchemy import func
from sendgrid import SendGridAPIClient
from sendgrid.helpers.mail import Mail
import json, os

def notify_admins_contract_signed(buyer: "User", asset: "Asset") -> None:
    """
    Notify Admins who have opted-in for 'User Contract Signed'.
    Flags live under:
        "User Contract Signed": { "email": "YES|NO", "whatsapp": "YES|NO" }
    """

    email_yes = func.json_unquote(
        func.json_extract(
            User.notifications,
            '$."User Contract Signed"."email"')
    )
    wa_yes = func.json_unquote(
        func.json_extract(
            User.notifications,
            '$."User Contract Signed"."whatsapp"')
    )

    admins = (
        User.query
            .filter(User.type.ilike("Admin"))
            .filter((email_yes == "YES") | (wa_yes == "YES"))
            .all()
    )
    if not admins:
        return

    full_name  = f"{buyer.name} {buyer.last_name}"
    asset_info = f"{asset.category} {asset.sub_category} {asset.sub_sub_category} {asset.address}"
    sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))

    html_body = (
        "<p>Hola Administrador,</p>"
        f"<p>El cliente <strong>{full_name}</strong> (ID {buyer.id}) ha "
        "<strong>firmado</strong> su contrato para la unidad:</p>"
        f"<p>{asset_info}</p>"
    )

    for adm in admins:
        flags    = (adm.notifications or {}).get("User Contract Signed", {})
        do_email = flags.get("email") == "YES" and adm.email
        do_wa    = flags.get("whatsapp") == "YES" and adm.mobile and adm.mobile.startswith("+")

        if do_email:      # ---- email ----
            try:
                sg.send(
                    Mail(
                        from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                        to_emails=[adm.email],
                        subject="Contrato firmado por el cliente",
                        html_content=html_body
                    )
                )
            except Exception as exc:
                app.logger.error("UCS-mail %s", exc)

        if do_wa:         # ---- WhatsApp ----
            try:
                twilio_client.messages.create(
                    content_sid=CONTRACT_SIGNED_SID,
                    content_variables=json.dumps({
                        "1": full_name,
                        "2": str(buyer.id),
                        "3": asset_info
                    }),
                    from_=TWILIO_WHATSAPP_FROM,
                    to="whatsapp:" + adm.mobile.lstrip("whatsapp:")
                )
            except Exception as exc:
                app.logger.error("UCS-wa %s", exc)

@app.route("/confirm_signed/<int:asset_id>", methods=["POST"])
def confirm_signed(asset_id: int):
    # ------------------------------------------------------------------
    # unchanged imports -------------------------------------------------
    # ------------------------------------------------------------------
    from sqlalchemy.orm.attributes import flag_modified
    import random, time, os, json
    from datetime import datetime
    from werkzeug.utils import secure_filename
    from sendgrid import SendGridAPIClient
    from sendgrid.helpers.mail import Mail

    try:
        # ------------------------------------------------------------------
        # 1) fetch asset & owner  (UNCHANGED)
        # ------------------------------------------------------------------
        asset: Asset | None = Asset.query.get(asset_id)
        if asset is None:
            return jsonify({"error": "Asset not found"}), 404

        user: User | None = User.query.get(asset.owner_id)
        if user is None:
            return jsonify({"error": "Owner not found"}), 404

        # ------------------------------------------------------------------
        # 2) validate form  (UNCHANGED)
        # ------------------------------------------------------------------
        loan_start_raw = request.form.get("loan_start_date")
        if not loan_start_raw:
            return jsonify({"error": "Loan start date is required"}), 400
        try:
            loan_start = datetime.strptime(loan_start_raw, "%Y-%m-%d")
        except ValueError:
            return jsonify({"error": "Invalid date format, use YYYY-MM-DD"}), 400
        payment_day = loan_start.day                        # 1-31

        if "contract_file" not in request.files:
            return jsonify({"error": "No PDF attached"}), 400
        pdf = request.files["contract_file"]
        if pdf.filename == "":
            return jsonify({"error": "Empty filename"}), 400
        if not pdf.filename.lower().endswith(".pdf"):
            return jsonify({"error": "Only .pdf files allowed"}), 400

        # ------------------------------------------------------------------
        # 3) store PDF + flag asset  (UNCHANGED)
        # ------------------------------------------------------------------
        upload_dir = app.config.get("UPLOAD_FOLDER", "uploads")
        os.makedirs(upload_dir, exist_ok=True)

        pdf_name = secure_filename(
            f"contract_{asset_id}_{datetime.utcnow():%Y%m%d_%H%M%S}.pdf"
        )
        pdf_path = os.path.join(upload_dir, pdf_name)
        pdf.save(pdf_path)

        asset.contract_url    = f"/{upload_dir}/{pdf_name}"
        asset.contract_status = "Signed"
        asset.payment_day     = payment_day

        # ------------------------------------------------------------------
        # 4) build amortisation schedule  (UNCHANGED)
        # ------------------------------------------------------------------
        property_value   = float(asset.area) * float(asset.price_per_meter)
        separation_amt   = float(asset.separation_amount or 0)
        initial_amt      = float(asset.initial_amount      or 0)
        loan_balance     = float(asset.loan_amount         or 0)
        monthly_payment  = float(asset.monthly_payment_amount or 0)
        n_quotas         = int(asset.months or 12)

        ir_percent  = float(asset.interest_rate or 0)       # e.g. 18.00
        ir_decimal  = ir_percent / 100.0
        interest_ty = "interest_free" if ir_percent == 0 else "interest"

        schedule = generate_amortization_schedule(
            total_price       = property_value,
            separation_amount = separation_amt,
            initial_amount    = initial_amt,
            monthly_payment   = monthly_payment,
            interest_rate     = ir_decimal,
            number_of_quotas  = n_quotas,
            interest_type     = interest_ty,
            contract_date     = loan_start,
            payment_day       = payment_day,
        )

        asset.statement_of_accounts = schedule
        asset.balance               = loan_balance

        # ------------------------------------------------------------------
        # 5) send PIN / create-password mail to CLIENT  (UNCHANGED)
        # ------------------------------------------------------------------
        user.pin = str(random.randint(1000, 9999))

        email_html = f"""
        <!DOCTYPE html><html lang="es"><head><meta charset="UTF-8">
        <title>Crear tu Contrasena - Farallon Punta Cana</title>
        <style>body{{font-family:'Segoe UI',Tahoma,Geneva,Verdana,sans-serif;
        background:#f8f9fa;color:#333;margin:0;padding:0}}
        .container{{max-width:650px;margin:auto;background:#fff;border-radius:8px;
        box-shadow:0 4px 12px rgba(0,0,0,.15);overflow:hidden}}
        .header{{background:#133a55;text-align:center;padding:20px}}
        .header img{{max-height:60px}}
        .content{{padding:30px 20px;text-align:left}}
        .content h1{{font-size:1.6rem;color:#133a55;border-bottom:3px solid #335f7f;
        padding-bottom:10px}}
        .cta{{display:inline-block;background:#133a55;color:#fff!important;
        padding:12px 30px;border-radius:5px;font-weight:600;text-decoration:none}}
        .cta:hover{{background:#335f7f}}</style></head><body>
        <div class="container"><div class="header">
        <img src="https://app.farallonpc.com/static/img/logo.png"></div>
        <div class="content"><h1>Crear tu Contrasena</h1>
        <p>Hola {user.name} {user.last_name},<br><br>
        Haz clic en el boton para crear la contrasena de tu cuenta.</p>
        <p>Tu codigo de verificacion es: <strong>{user.pin}</strong></p>
        <p style="text-align:center">
        <a class="cta"
        href="https://app.farallonpc.com/set_password?user_id={user.id}">
        Crear Contrasena</a></p></div></div></body></html>"""

        try:
            sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))
            sg.send(Mail(
                from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                to_emails=user.email,
                subject="Crear tu Contrasena - Farallon Punta Cana",
                html_content=email_html))
        except Exception as mail_err:
            app.logger.error(f"[SendGrid] {mail_err}")

        # ------------------------------------------------------------------
        # 6) broker-commission logic  (UNCHANGED)
        # ------------------------------------------------------------------
        broker_comm_rate = 0.0
        if user.broker_id:
            broker = User.query.get(user.broker_id)
            if broker and broker.company_id:
                company = BrokerCompany.query.get(broker.company_id)
                if company:
                    sold = broker_count_sales(broker.id)
                    broker_comm_rate = (
                        float(company.commission_rate or 0.0)
                        if sold < company.assets_to_increase
                        else float(company.commission_rate_after_increase or 0.0)
                    )

            total_commission = broker_comm_rate / 100.0 * property_value
            if broker and total_commission > 0:
                if not isinstance(broker.broker_commissions, list):
                    broker.broker_commissions = []
                sale_id = f"sale_{user.id}_{asset_id}_{int(time.time())}"
                lines: list[dict] = []

                if initial_amt >= total_commission:          # all from initial
                    lines.append({"sale_id": sale_id, "buyer_id": user.id,
                                  "asset_id": asset_id, "pmt_number": "INITIAL",
                                  "commission_allocated": total_commission,
                                  "timestamp": datetime.utcnow().isoformat(),
                                  "note": "All commission from initial payment"})
                else:
                    if initial_amt > 0:
                        lines.append({"sale_id": sale_id, "buyer_id": user.id,
                                      "asset_id": asset_id, "pmt_number": "INITIAL",
                                      "commission_allocated": initial_amt,
                                      "timestamp": datetime.utcnow().isoformat(),
                                      "note": "Partial commission from initial payment"})
                    remainder = total_commission - initial_amt
                    for pmt in range(1, n_quotas + 1):
                        if remainder <= 0:
                            break
                        portion = min(0.30 * monthly_payment, remainder)
                        lines.append({"sale_id": sale_id, "buyer_id": user.id,
                                      "asset_id": asset_id, "pmt_number": pmt,
                                      "commission_allocated": portion,
                                      "timestamp": datetime.utcnow().isoformat(),
                                      "note": f"30 percent of monthly payment {pmt}"})
                        remainder -= portion

                broker.broker_commissions.extend(lines)
                db.session.add(broker)
                flag_modified(broker, "broker_commissions")

        # ------------------------------------------------------------------
        # 7) commit DB changes  (UNCHANGED)
        # ------------------------------------------------------------------
        db.session.add_all([asset, user])
        db.session.commit()

        notify_admins_contract_signed(user, asset)

        # ------------------------------------------------------------------
        # successful response
        # ------------------------------------------------------------------
        return jsonify({"success": True})

    except Exception as exc:
        app.logger.error(f"[confirm_signed] {exc}")
        db.session.rollback()
        return jsonify({"error": "Error processing contract upload"}), 500

SET_PASSWORD_TEMPLATE = """
<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8">
  <title>Crear tu Contrasena - Farallon Punta Cana</title>
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <!-- Bootstrap CSS -->
  <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css">
  <style>
    body {
      margin: 0;
      padding: 0;
      font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
      background-color: #f8f9fa;
      color: #333;
    }
    .card-custom {
      max-width: 700px;
      margin: 30px auto;
      border: none;
      border-radius: 8px;
      overflow: hidden;
      box-shadow: 0 4px 12px rgba(0, 0, 0, 0.15);
    }
    .card-header {
      background-color: #133a55;
      padding: 20px;
      text-align: center;
    }
    .card-header img {
      max-height: 60px;
    }
    .card-body {
      padding: 30px 20px;
    }
    .card-body h1 {
      font-size: 1.8rem;
      color: #133a55;
      border-bottom: 3px solid #335f7f;
      padding-bottom: 10px;
      margin-bottom: 20px;
    }
    .form-group {
      margin-bottom: 15px;
    }
    .cta-button {
      display: block;
      width: 100%;
      padding: 12px 0;
      background-color: #133a55;
      color: #ffffff;
      text-decoration: none;
      font-weight: 600;
      border-radius: 5px;
      margin-top: 20px;
      text-align: center;
      border: none;
    }
    .cta-button:hover {
      background-color: #335f7f;
    }
    .card-footer {
      font-size: 0.85rem;
      padding: 20px;
      text-align: center;
      color: #777;
      background-color: #f1f1f1;
    }
    .card-footer a {
      color: #333;
      text-decoration: underline;
    }
  </style>
</head>
<body>
  <div class="container">
    <div class="card card-custom">
      <!-- Card Header -->
      <div class="card-header">
        <img src="https://app.farallonpc.com/static/img/logo.png" alt="Farallon Punta Cana">
      </div>
      <!-- Card Body -->
      <div class="card-body">
        <h1>Crear tu Contrasena</h1>
        <p>Hola {{ user.name }} {{ user.last_name }},</p>
        <p class="mb-4">Por favor crea tu contrasena abajo. Tu username sera tu email registrado.</p>
        <form method="POST">
          <div class="form-group">
            <label for="pin">Enter Pin</label>
            <input type="text" class="form-control" id="pin" name="pin" placeholder="Enter Pin" required>
          </div>
          <div class="form-group">
            <label for="password">Enter Password</label>
            <input type="password" class="form-control" id="password" name="password" placeholder="Enter Password" required>
          </div>
          <div class="form-group">
            <label for="confirm_password">Confirm Password</label>
            <input type="password" class="form-control" id="confirm_password" name="confirm_password" placeholder="Confirm Password" required>
          </div>
          <button type="submit" class="cta-button">Set Password</button>
        </form>
      </div>
      <!-- Card Footer -->
      <div class="card-footer">
        <p>
          <a href="https://app.farallonpc.com/unsubscribe?user_id={{ user.id }}">Cancelar suscripcion</a><br>
          Residencial Farallon Punta Cana, Edificio de Ventas, no. 1, Punta Cana, Republica Dominicana 23000<br>
          Tel/Whatsapp: <a href="https://wa.me/18495150111">+1 (849) 515-0111</a>
        </p>
        <p>2023 Farallon Punta Cana. Todos los derechos reservados.</p>
      </div>
    </div>
  </div>
</body>
</html>
"""

def user_is_late(u: "User") -> bool:
    """True if the user has any unpaid instalment whose due date is past today."""
    print(f"Checking late payments for user: {u.id}")
    today = datetime.utcnow().date()
    for p in (u.statement_of_accounts or []):
        print(f"Checking payment: {p.get('due_payment_date')}")
        if (not p.get("payment_status")):              
            try:
                due = datetime.strptime(p["due_payment_date"], "%Y-%m-%d").date()
                if due < today:
                    print(f"Payment is late: {p['due_payment_date']}")
                    return True
            except Exception as e:
                print(f"Error processing payment due date: {e}")
                pass
    return False

@app.route("/get_all_submitted_payments")
def get_all_submitted_payments():
    print("Fetching all submitted payments.")
    order = ["in review", "confirmed", "rejected"]
    rows = db.session.query(UserPayment).order_by(UserPayment.payment_date_time.desc()).all()
    print(f"Found {len(rows)} payments in the database.")
    
    docs = []
    for up in rows:
        usr = User.query.get(up.user_id)
        print(f"Processing payment {up.id} for user {up.user_id}")
        
        uof = up.use_of_funds or {}
        if isinstance(uof, str):
            try:
                uof = json.loads(uof)
            except:
                uof = {}
        applied_num = sum(Decimal(str(v)) for v in uof.values() if v)
        balance_num = up.amount - applied_num

        docs.append({
            "id": up.id,
            "user_id": up.user_id,
            "url": up.receipt_url or "",
            "filename": (up.receipt_url or "").rsplit("/", 1)[-1],
            "user_name": f"{usr.name} {usr.last_name}" if usr else f"User {up.user_id}",
            "payment_date": up.payment_date_time.date().isoformat(),
            "payment_amount": f"{up.amount:,.2f}",
            "payment_method": up.payment_method or "N/A",
            "applied": f"{applied_num:,.2f}",
            "balance": f"{balance_num:,.2f}",
            "status": up.status.lower(),
            "late": user_is_late(usr) if usr else False,
            "asset_id": up.asset_id
        })

    # Sort docs based on the order and payment date
    docs.sort(key=lambda d: (order.index(d["status"]) if d["status"] in order else 99, d["payment_date"]))

    # Log the JSON response
    print("Returning the following response to the frontend:")
    print(docs)

    return jsonify(docs)

# -- imports (top of the file) --------------------------------------------
import collections                     # ? add this
from decimal import Decimal
from datetime import datetime
import json
# -----------------------------------------------------------------------

PREFIX_ORDER = {
    "SEP": 0,  
    "INI": 1,   
    "PMT": 2,  
}

def sort_key(payment_number: str) -> tuple[int, int]:

    head, _, tail = payment_number.partition("-")
    rank = PREFIX_ORDER.get(head.upper(), 99)
    try:
        num = int(tail)
    except ValueError:
        num = 0
    return (rank, num)


from decimal     import Decimal
from datetime    import datetime
import collections, json
from datetime import datetime, date

# ------------------------------------------------------------------
#  Order:  Separation  ?  Initial  ?  Monthly payments
# ------------------------------------------------------------------
# ---------------------------------------------------------------
# helpers_get_user_unpaid.py   (put at top of your views file)
# ---------------------------------------------------------------
import json, collections
from decimal import Decimal
from datetime import datetime, date

_PREFIX_RANK = {"SEP": 0, "INI": 1, "PMT": 2}          # sort order


def sort_payment_no(pay_no: str) -> tuple[int, int]:
    """
    'SEP-001' ? (0,1)   'INI-001' ? (1,1)   'PMT-004' ? (2,4)
    Unknown prefixes go to the bottom (rank 99).
    """
    head, _, tail = pay_no.partition("-")
    rank = _PREFIX_RANK.get(head.upper(), 99)
    try:
        num = int(tail)
    except ValueError:
        num = 0
    return rank, num


def total_due(row: dict) -> Decimal:
    """capital + **non-exempt** late-fees for one plan row"""
    base = Decimal(str(row.get("due_payment_amount", 0)))
    fees = sum(
        Decimal(str(f.get("fee", 0)))
        for f in row.get("late_fee_days", [])
        if f.get("exempto") != "yes"
    )
    return base + fees


def applied_totals(user_id: int, pay_no: str) -> tuple[Decimal, str]:
    """
    Sum every allocation for payment `pay_no` across **all** receipts
    ? (total_applied, latest_receipt_iso_date)
    """
    tot, dates = Decimal("0"), []
    for rec in UserPayment.query.filter_by(user_id=user_id).all():
        uof = rec.use_of_funds or {}
        if isinstance(uof, str):
            uof = json.loads(uof)

        if pay_no in uof:
            tot += Decimal(str(uof[pay_no]))
            dates.append(rec.payment_date_time.date())

    return tot, (max(dates).isoformat() if dates else "")



@app.route("/get_asset_unpaid/<int:asset_id>")
def get_asset_unpaid(asset_id: int):
    """
    Returns the amortisation schedule for ONE loan/asset, together
    with how much of each instalment has already been applied from
    every receipt (and from THIS receipt, if the query param
    ?receipt_id=xxx is present).

    Front-end: applyPaymentModal(...)
    """
    # ---------- fetch the asset ----------
    asset = Asset.query.get(asset_id)
    if not asset:
        return jsonify({"unpaid_installs": [],
                        "total_applied_this_receipt": "0.00"}), 404

    schedule   = asset.statement_of_accounts or []          # 
    receipt_id = request.args.get("receipt_id", type=int)
    today      = date.today()

    # ---------- build allocation maps ----------
    all_alloc   = collections.defaultdict(Decimal)   # across *all* receipts
    this_alloc  = collections.defaultdict(Decimal)   # only this receipt
    this_total  = Decimal("0")

    for pay in UserPayment.query.filter_by(asset_id=asset_id).all():
        uof = pay.use_of_funds or {}
        if isinstance(uof, str):
            try:
                uof = json.loads(uof)
            except Exception:
                uof = {}

        for pno, amt in uof.items():
            amt = Decimal(str(amt))
            all_alloc[pno] += amt
            if pay.id == receipt_id:
                this_alloc[pno] += amt
                this_total      += amt

    # ---------- assemble rows ----------
    rows = []
    for row in schedule:
        pno = row.get("payment_number")
        if not pno:
            continue                    # skip broken lines

        due_total    = total_due(row)   # <- we already imported this
        applied_all  = all_alloc[pno]
        applied_this = this_alloc[pno]
        balance_all  = due_total - applied_all

        # status badge
        if balance_all <= 0:
            status_txt = "Paid"
        elif applied_all > 0:
            status_txt = "Partially Paid"
        else:
            due_dt     = datetime.strptime(row["due_payment_date"], "%Y-%m-%d").date()
            status_txt = "Late" if due_dt < today else "Current"

        rows.append({
            "payment_number"          : pno,
            "due_date"                : row["due_payment_date"],
            "total_due"               : f"{due_total:,.2f}",
            "applied_this_receipt"    : f"{applied_this:,.2f}",
            "applied_all_receipts"    : f"{applied_all:,.2f}",
            "balance_all"             : f"{balance_all:,.2f}",
            "late_fee_days"           : row.get("late_fee_days", []),
            "late"                    : status_txt == "Late",
            "status"                  : status_txt,
        })

    rows.sort(key=lambda r: sort_payment_no(r["payment_number"]))

    return jsonify({
        "unpaid_installs"            : rows,
        "total_applied_this_receipt" : f"{this_total:,.2f}"
    })


# ------------------------------------------------------------------
# Confirm (approve) a submitted receipt
# ------------------------------------------------------------------
@app.route('/approve_submitted_payment/<int:user_id>/<int:receipt_id>', methods=['POST'])
def approve_submitted_payment(user_id, receipt_id):
    up = UserPayment.query.get(receipt_id)
    if not up or up.user_id != user_id:
        return jsonify(error="Receipt not found"), 404

    if up.status.lower() != "in review":
        return jsonify(error="Receipt not in review"), 400

    # if you NEED the asset_id that the JS sends, grab it right here
    asset_id = request.args.get("asset_id", type=int)   
    if asset_id and asset_id != up.asset_id:
        return jsonify(error="Wrong loan / asset"), 400

    up.status = "Confirmed"
    try:
        db.session.add(up)
        db.session.commit()
        return jsonify(success=True, message="Receipt confirmed"), 200
    except Exception as e:
        db.session.rollback()
        return jsonify(error="Database error: " + str(e)), 500


# ------------------------------------------------------------------
# Reject a submitted receipt (with memo)
# ------------------------------------------------------------------
@app.route("/reject_submitted_payment/<int:user_id>/<int:receipt_id>",
           methods=["POST"])
def reject_submitted_payment(user_id: int, receipt_id: int):

    current_id = session.get("user_id")
    if not current_id:
        return jsonify(error="login required"), 401

    current_user = User.query.get(current_id)
    if not current_user:
        return jsonify(error="current user not found"), 404

    if (current_user.type or "").lower() != "admin" and current_id != user_id:
        return jsonify(error="forbidden"), 403

    pay = UserPayment.query.filter_by(id=receipt_id, user_id=user_id).first()
    if not pay:
        return jsonify(error="payment not found"), 404

    memo_txt = (request.json or {}).get("memo", "").strip()
    pay.status        = "rejected"
    pay.use_of_funds  = {}
    pay.memo          = memo_txt            # <-- stores the note

    try:
        db.session.commit()
        return jsonify(success=True,
                       message="Receipt rejected; memo saved.")
    except Exception as err:
        db.session.rollback()
        app.logger.error("[reject_submitted_payment] %s", err)
        return jsonify(error="database error"), 500

@app.route('/confirm_submitted_payment/<int:target_user_id>/<payment_identifier>', methods=['POST'])
def confirm_submitted_payment(target_user_id, payment_identifier):
    print("[DEBUG] confirm_submitted_payment endpoint hit")
    print(f"[DEBUG] Payment identifier received: {payment_identifier}")
    print(f"[DEBUG] Target user ID from URL: {target_user_id}")
    
    # Fetch the target user (the one who owns the payment)
    user = User.query.get(target_user_id)
    if not user:
        print(f"[DEBUG] No user found with ID {target_user_id}, aborting with 404")
        abort(404)
    print(f"[DEBUG] Retrieved target user: {user}")
    
    # Load the statement_of_accounts field (decode JSON if needed)
    statement = user.statement_of_accounts
    if isinstance(statement, str):
        try:
            statement = json.loads(statement)
            print(f"[DEBUG] Decoded statement_of_accounts for user {target_user_id}: {statement}")
        except Exception as e:
            print(f"[DEBUG] Error decoding statement_of_accounts for user {target_user_id}: {e}")
            statement = []
    elif not isinstance(statement, list):
        statement = []
    else:
        print(f"[DEBUG] statement_of_accounts is already a list for user {target_user_id}")

    # Search for the payment record with a matching payment_number
    found = None
    if statement:
        print("[DEBUG] Iterating through target user's statement_of_accounts")
        for p in statement:
            print(f"[DEBUG] Checking payment record: {p}")
            if p.get("payment_number") == payment_identifier:
                found = p
                print(f"[DEBUG] Match found: {p}")
                break
    else:
        print("[DEBUG] No statement_of_accounts for target user")
    
    if not found:
        print(f"[DEBUG] Payment record with identifier {payment_identifier} not found")
        return jsonify({"error": "Payment record not found"}), 404

    # Update the payment record: mark as confirmed.
    current_time = datetime.utcnow().isoformat()
    found["paid_on_date"] = current_time
    found["payment_status"] = True
    print(f"[DEBUG] Updated payment record: {found}")

    try:
        user.statement_of_accounts = statement
        db.session.add(user)
        flag_modified(user, "statement_of_accounts")
        db.session.commit()
        print("[DEBUG] Database commit successful")
    except SQLAlchemyError as e:
        db.session.rollback()
        print(f"[DEBUG] Database commit failed: {e}")
        return jsonify({"error": "Failed to confirm payment"}), 500

    return jsonify({"success": True, "message": "Payment confirmed."})

@app.route('/set_password', methods=['GET', 'POST'])
def set_password():
    # Get user_id from query string
    user_id = request.args.get('user_id')
    if not user_id:
        abort(400, description="Missing user_id")
    
    # Get the user from the database
    user = User.query.get(user_id)
    if not user:
        abort(404, description="User not found")
    
    if request.method == 'POST':
        # Get form data
        entered_pin = request.form.get('pin')
        password = request.form.get('password')
        confirm_password = request.form.get('confirm_password')
        
        # Validate the entered pin against the stored pin
        if entered_pin != user.pin:
            flash("Invalid pin. Please try again.", "danger")
            return render_template_string(SET_PASSWORD_TEMPLATE, user=user)
        
        # Validate that the two passwords match
        if password != confirm_password:
            flash("Passwords do not match. Please try again.", "danger")
            return render_template_string(SET_PASSWORD_TEMPLATE, user=user)
        
        # Save the new password (hashed)
        user.password = generate_password_hash(password)
        db.session.commit()
        
        flash("Password set successfully. Please login with your email and new password.", "success")
        return redirect(url_for("login"))
    
    # GET request - render the password setup form
    return render_template_string(SET_PASSWORD_TEMPLATE, user=user)

@app.route('/update_user/<int:user_id>', methods=['POST'])
def update_user(user_id):
    # Log incoming request for debugging
    print(f"Received POST request to update user {user_id}")

    try:
        # Get the updated data from the request
        updated_data = request.get_json()

        # Log the incoming data
        print(f"Updated data received: {updated_data}")

        # Get the user from the DB
        user = User.query.get_or_404(user_id)

        # Log if the user is found
        print(f"Found user: {user.name} {user.last_name} with ID {user.id}")

        # Validate and update user fields
        user.name = updated_data.get('name', user.name)
        user.last_name = updated_data.get('last_name', user.last_name)
        user.email = updated_data.get('email', user.email)
        user.mobile = updated_data.get('mobile', user.mobile)
        user.phone = updated_data.get('phone', user.phone)
        user.phone_2 = updated_data.get('phone_2', user.phone_2)
        user.address = updated_data.get('address', user.address)
        user.city = updated_data.get('city', user.city)
        user.zip_postal = updated_data.get('zip_postal', user.zip_postal)
        user.amount = updated_data.get('amount', user.amount)
        user.interest_rate = updated_data.get('interest_rate', user.interest_rate)
        user.months = updated_data.get('months', user.months)
        user.late_fee = updated_data.get('late_fee', user.late_fee)

        # Convert contract_date to proper format (if it exists)
        contract_date_str = updated_data.get('contract_date')
        if contract_date_str:
            try:
                # Remove the 'Z' and convert to Python datetime object
                contract_date = datetime.strptime(contract_date_str.replace("Z", ""), "%Y-%m-%dT%H:%M:%S.%f")
                user.contract_date = contract_date
            except ValueError as e:
                print(f"Error parsing contract_date: {e}")
                return jsonify({"message": "Invalid contract_date format."}), 400

        user.payment_day = updated_data.get('payment_day', user.payment_day)

        # Log the updated fields
        print(f"Updated user details: {user.name} {user.last_name}, {user.email}")

        # Commit the changes
        db.session.commit()

        # Log successful update
        print(f"User {user_id} updated successfully")

        return jsonify({"message": "User updated successfully!"}), 200
    except Exception as e:
        # Log the error
        print(f"Error updating user {user_id}: {str(e)}")
        db.session.rollback()
        return jsonify({"message": "Error updating user."}), 500

@app.route('/delete_user/<int:user_id>', methods=['DELETE'])
def delete_user(user_id):
    print(f"[DEBUG] Attempting to delete user with ID: {user_id}")
    try:
        # Find the user by ID
        user = User.query.get(user_id)
        if not user:
            print(f"[DEBUG] User ID {user_id} not found")
            return jsonify({"error": "User not found"}), 404

        print(f"[DEBUG] Found user: {user.name} {user.last_name}, Email: {user.email}")
        
        # Reassign broker_id for dependent users, if any
        dependent_users = User.query.filter_by(broker_id=user_id).all()
        if dependent_users:
            print(f"[DEBUG] User ID {user_id} is referenced by {len(dependent_users)} other users as broker_id")
            for dep_user in dependent_users:
                dep_user.broker_id = None
                print(f"[DEBUG] Reassigned broker_id of User ID {dep_user.id} to None")
            db.session.commit()
            print(f"[DEBUG] Committed reassignment of broker_id to None for {len(dependent_users)} users")

        # Manually delete all BotMessage records for this user
        bot_msgs = BotMessage.query.filter_by(user_id=user_id).all()
        for msg in bot_msgs:
            db.session.delete(msg)
            print(f"[DEBUG] Deleted BotMessage ID {msg.id} for user {user_id}")

        # If desired, manually delete Assets owned by the user too
        assets = Asset.query.filter_by(owner_id=user_id).all()
        for asset in assets:
            db.session.delete(asset)
            print(f"[DEBUG] Deleted Asset ID {asset.id} for user {user_id}")

        # Finally, delete the user record
        db.session.delete(user)
        db.session.commit()
        print(f"[DEBUG] User ID {user_id} deleted successfully")
        return jsonify({"message": "User deleted successfully"}), 200

    except Exception as e:
        db.session.rollback()
        print(f"[ERROR] Failed to delete user ID {user_id}: {str(e)}")
        print("[ERROR] Stacktrace:", traceback.format_exc())
        return jsonify({"error": "Internal server error", "details": str(e)}), 500

# ---------------------------------------------------------------------------
# /delete_asset    detach an asset from its owner and factory-reset fields
# ---------------------------------------------------------------------------
@app.route("/delete_asset/<int:asset_id>", methods=["DELETE"])
def delete_asset(asset_id: int):
    print(f"[delete_asset] incoming asset_id={asset_id}")

    try:
        asset: Asset | None = Asset.query.get(asset_id)
        if not asset:
            print(f"[delete_asset] asset_id {asset_id} NOT FOUND")
            return jsonify({"error": "Asset not found"}), 404

        print(f"[delete_asset] asset located, owner_id={asset.owner_id}")

        # -------------------------------------------------------- #
        # 1) update the owner's unit_numbers (if an owner exists)
        # -------------------------------------------------------- #
        if asset.owner_id:
            owner: User | None = User.query.get(asset.owner_id)
            if owner:
                raw_units = owner.unit_numbers or ""
                # support list OR csv string
                if isinstance(raw_units, list):
                    nums = [str(x).strip() for x in raw_units if str(x).strip()]
                else:
                    nums = [s.strip() for s in str(raw_units).split(",") if s.strip()]

                print(f"[delete_asset] unit_numbers BEFORE -> {nums}")

                if str(asset_id) in nums:
                    nums.remove(str(asset_id))
                    owner.unit_numbers = ",".join(nums) if nums else None
                    print(f"[delete_asset] unit_numbers AFTER  -> {owner.unit_numbers or 'EMPTY'}")
                else:
                    print("[delete_asset] asset_id not present in unit_numbers  nothing to remove")
            else:
                print(f"[delete_asset] owner_id {asset.owner_id} missing  skipped owner update")

        # -------------------------------------------------------- #
        # 2) delete user_payments linked to this asset
        # -------------------------------------------------------- #
        payments = UserPayment.query.filter_by(asset_id=asset_id).all()
        print(f"[delete_asset] found {len(payments)} user_payments rows to delete")
        for p in payments:
            db.session.delete(p)

        # -------------------------------------------------------- #
        # 3) factory-reset the asset rows (keep the record, clear data)
        # -------------------------------------------------------- #
        asset.owner_id               = None
        asset.separation_amount      = None
        asset.separation_grace_days  = None
        asset.separation_date        = None
        asset.initial_amount         = None
        asset.loan_amount            = None
        asset.months                 = None
        asset.monthly_payment_amount = None
        asset.offer_sent             = False
        asset.offer_approved         = False
        asset.contract_status        = None
        asset.status                 = None
        asset.payment_day            = None
        asset.balance                = None
        asset.has_contract_objection = False
        asset.contract_objection_details = None
        asset.statement_of_accounts  = None
        asset.contract_draft_url     = None
        asset.contract_url           = None

        print(f"[delete_asset] asset {asset_id} reset to factory defaults")

        db.session.commit()
        print(f"[delete_asset] SUCCESS asset_id={asset_id}")
        return jsonify({"message": "Asset detached and reset successfully"}), 200

    except Exception as exc:
        db.session.rollback()
        print(f"[delete_asset] ERROR asset_id={asset_id}: {exc}")
        import traceback, sys
        traceback.print_exc(file=sys.stdout)
        return jsonify({"error": "Internal server error", "details": str(exc)}), 500

@app.route('/get_unpaid_payments/<int:user_id>', methods=['GET'])
def get_unpaid_payments(user_id):
    print(f"Endpoint '/get_unpaid_payments/{user_id}' was hit.")
    print(f"Fetching user data for user_id: {user_id}")

    # Fetch the user from the database
    user = User.query.get(user_id)
    if not user:
        print(f"User with user_id {user_id} not found.")
        return jsonify({'error': 'User not found'}), 404

    print(f"User found: {user}. Attempting to parse 'statement_of_accounts' field.")

    # Parse and validate the statement_of_accounts field
    try:
        statement_of_accounts = user.statement_of_accounts
        if isinstance(statement_of_accounts, str):
            print("Parsing 'statement_of_accounts' from JSON string.")
            statement_of_accounts = json.loads(statement_of_accounts)
        elif not isinstance(statement_of_accounts, list):
            print("'statement_of_accounts' is not a list. Invalid format.")
            return jsonify({'error': 'Invalid statement of accounts data format.'}), 500
    except json.JSONDecodeError as e:
        print(f"Error decoding JSON for user_id {user_id}: {e}")
        return jsonify({'error': 'Invalid statement of accounts data.'}), 500

    print(f"'statement_of_accounts' parsed successfully: {statement_of_accounts}")

    # Extract unpaid payments from the statement_of_accounts
    unpaid_payments = []
    for payment in statement_of_accounts:
        # Only include payments where 'payment_status' is False (or missing)
        if not payment.get('payment_status', False):
            print(f"Unpaid payment found: {payment}")
            unpaid_payments.append({
                'id': payment.get('id'),
                'payment_number': payment.get('payment_number'),
                'due_payment_date': payment.get('due_payment_date'),
                'due_payment_amount': payment.get('due_payment_amount'),
                'due_payment_capital': payment.get('due_payment_capital'),
                'due_payment_interest': payment.get('due_payment_interest')
            })

    print(f"Unpaid payments for user_id {user_id}: {unpaid_payments}")
    return jsonify(unpaid_payments), 200

# === helpers_totals.py (or top of app.py) =============================
from decimal import Decimal
import json
from datetime import datetime
from base64 import b64encode   

def _applied_totals_asset(asset_id: int, pay_no: str):
    """Sum of all allocations for that asset/payment_number."""
    tot, dates = Decimal("0"), []
    for r in UserPayment.query.filter_by(asset_id=asset_id).all():
        uof = r.use_of_funds or {}
        if isinstance(uof, str):
            try: uof = json.loads(uof)
            except Exception: uof = {}
        if pay_no in uof:
            tot += Decimal(str(uof[pay_no]))
            dates.append(r.payment_date_time.date())
    latest = max(dates).isoformat() if dates else ""
    return tot, latest


def _total_due_for_row(row: dict):
    """capital + non-exempt late fees for one statement row"""
    base = Decimal(str(row.get("due_payment_amount", 0)))
    fees = sum(
        Decimal(str(f.get("fee", 0)))
        for f in row.get("late_fee_days", [])
        if f.get("exempto") != "yes"
    )
    return base + fees
# =====================================================================

# app/utils/fees.py
from decimal import Decimal
from datetime import datetime
from typing import Tuple, List, Dict

# ---------------------------------------------------------------------
#  UTIL prune_late_fees
# ---------------------------------------------------------------------
from datetime import datetime
from decimal   import Decimal
from typing    import List, Dict

def prune_late_fees(quota: dict, as_of: datetime.date) -> Decimal:
    """
    Strip from quota["late_fee_days"] every row whose date > as_of.
    Returns the Decimal total of fees removed.
    """
    fees: List[Dict] = quota.get("late_fee_days", [])
    if not fees:
        return Decimal("0")

    keep, removed_total = [], Decimal("0")
    for f in fees:
        try:
            day = datetime.strptime(f["date"], "%Y-%m-%d").date()
        except Exception:
            keep.append(f); continue
        if day > as_of:
            removed_total += Decimal(str(f.get("fee", 0)))
        else:
            keep.append(f)
    quota["late_fee_days"] = keep
    return removed_total


# ---------------------------------------------------------------------
#  PREVIEW - read-only (never mutates DB)
# ---------------------------------------------------------------------
from copy import deepcopy
from flask import request, jsonify

@app.route("/preview_allocation", methods=["POST"])
def preview_allocation():
    """
    Body JSON:
      { user_id, asset_id, payment_number, receipt_id, amount }
    Response JSON:
      { needs_prune: bool, fees_to_remove: "0.00",
        original_due: "450.00", new_due: "426.50" }
    """
    data       = request.get_json(force=True)
    user_id    = data.get("user_id")
    asset_id   = data.get("asset_id")
    pno        = data.get("payment_number")
    receipt_id = data.get("receipt_id")
    amount_raw = data.get("amount")

    if not all([user_id, asset_id, pno, receipt_id, amount_raw]):
        return jsonify(error="missing data"), 400

    asset = Asset.query.get_or_404(asset_id)
    quota_src = next((q for q in asset.statement_of_accounts
                      if q.get("payment_number") == pno), None)
    if not quota_src:
        return jsonify(error="payment_number not found"), 404

    quota = deepcopy(quota_src)      # work on a copy - no DB mutation

    original_due  = _total_due_for_row(quota)
    applied_all, _ = _applied_totals_asset(asset_id, pno)
    remaining      = original_due - applied_all

    try:
        amount = Decimal(str(amount_raw))
    except Exception:
        return jsonify(error="bad amount"), 400

    liquidates  = (remaining - amount) <= Decimal("0.01")
    needs_prune = False
    removed     = Decimal("0")

    if liquidates:
        receipt  = UserPayment.query.get_or_404(receipt_id)
        removed  = prune_late_fees(quota, receipt.payment_date_time.date())
        needs_prune = removed > 0

    new_due = _total_due_for_row(quota)

    return jsonify(
        needs_prune    = needs_prune,
        fees_to_remove = f"{removed:.2f}",
        original_due   = f"{original_due:.2f}",
        new_due        = f"{new_due:.2f}"
    )


# ---------------------------------------------------------------------
#  ALLOCATE - commits prune + allocation
# ---------------------------------------------------------------------
from sqlalchemy.orm.attributes import flag_modified

from sqlalchemy import func
from sendgrid import SendGridAPIClient
from sendgrid.helpers.mail import Mail
import json

RECEIPT_APPLIED_SID = "HX6e971b13128af05042d2d36171555ee0"

def notify_admins_receipt_applied(receipt: "UserPayment", buyer: "User") -> None:
    email_yes = func.json_unquote(
        func.json_extract(User.notifications,
                          '$."New Receipt Applied"."email"')
    )
    wa_yes = func.json_unquote(
        func.json_extract(User.notifications,
                          '$."New Receipt Applied"."whatsapp"')
    )

    admins = (
        User.query
        .filter(User.type.ilike("Admin"))
        .filter((email_yes == "YES") | (wa_yes == "YES"))
        .all()
    )
    if not admins:
        return

    amount_str = f"USD {receipt.amount:,.2f}"
    msg_html = (
        f"<p>Hola Administrador, el recibo <strong>{receipt.id}</strong> "
        f"por <strong>{amount_str}</strong> del cliente "
        f"<strong>{buyer.name} {buyer.last_name}</strong> (ID {buyer.id}) "
        "ha sido aplicado en su totalidad.</p>"
    )

    sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))

    for adm in admins:
        flags = (adm.notifications or {}).get("New Receipt Applied", {})
        do_email = flags.get("email") == "YES" and adm.email
        do_wa    = flags.get("whatsapp") == "YES" and adm.mobile and adm.mobile.startswith("+")

        # -------- email ----------
        if do_email:
            try:
                sg.send(Mail(
                    from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                    to_emails=[adm.email],
                    subject="Recibo aplicado",
                    html_content=msg_html,
                ))
            except Exception as exc:
                app.logger.error("NRA-mail %s", exc)

        # -------- WhatsApp template ----------
        if do_wa:
            try:
                twilio_client.messages.create(
                    content_sid=RECEIPT_APPLIED_SID,
                    content_variables=json.dumps({
                        "1": str(receipt.id),
                        "2": amount_str,
                        "3": f"{buyer.name} {buyer.last_name}",
                        "4": str(buyer.id),
                    }),
                    from_=TWILIO_WHATSAPP_FROM,
                    to="whatsapp:" + adm.mobile.lstrip("whatsapp:")
                )
            except Exception as exc:
                app.logger.error("NRA-wa %s", exc)

@app.route("/allocate_from_receipt", methods=["POST"])
def allocate_from_receipt():

    data       = request.get_json(force=True)
    user_id    = data.get("user_id")
    asset_id   = data.get("asset_id")
    receipt_id = data.get("receipt_id")
    pay_no     = data.get("payment_number")
    raw_amt    = data.get("amount")

    # ---------- sanity checks ---------------------------------------
    if not all([user_id, asset_id, receipt_id, pay_no, raw_amt is not None]):
        return jsonify(success=False, msg="missing data"), 400
    try:
        user_id, asset_id, receipt_id = map(int, (user_id, asset_id, receipt_id))
        amount = Decimal(str(raw_amt))
    except Exception:
        return jsonify(success=False, msg="bad ids / amount"), 400

    rcpt = UserPayment.query.get(receipt_id)
    if not rcpt or rcpt.user_id != user_id or rcpt.asset_id != asset_id:
        return jsonify(success=False, msg="receipt mismatch"), 404

    # ---------- unallocated balance on this receipt -----------------
    uof = rcpt.use_of_funds or {}
    if isinstance(uof, str):
        try: uof = json.loads(uof)
        except Exception: uof = {}

    taken       = sum(Decimal(str(v)) for v in uof.values()) - Decimal(str(uof.get(pay_no, 0)))
    unallocated = Decimal(str(rcpt.amount)) - taken
    if amount > unallocated:
        amount = unallocated
    if amount <= 0:
        return jsonify(success=False, msg="no funds left"), 400

    # ---------- find the asset & quota row --------------------------
    asset = Asset.query.get(asset_id)
    if not asset or not asset.statement_of_accounts:
        return jsonify(success=False, msg="schedule missing"), 404

    quota = next((r for r in asset.statement_of_accounts
                  if r.get("payment_number") == pay_no), None)
    if not quota:
        return jsonify(success=False, msg="payment number not in schedule"), 404

    # ---------- totals BEFORE any prune -----------------------------
    total_due_before = _total_due_for_row(quota)          # includes all late fees
    applied_all, _   = _applied_totals_asset(asset_id, pay_no)
    remaining        = total_due_before - applied_all     # still includes all fees

    tolerance      = Decimal("0.01")
    rcpt_date      = rcpt.payment_date_time.date()

    # Fees dated after the receipt date
    late_fee_future_total = sum(
        Decimal(str(f.get("fee", 0)))
        for f in quota.get("late_fee_days", [])
        if f.get("date") and datetime.strptime(f["date"], "%Y-%m-%d").date() > rcpt_date
    )

    remaining_net = remaining - late_fee_future_total

    liquidates = (remaining_net - amount) <= tolerance

    # ---------- prune if liquidates ---------------------------------
    removed_fees = Decimal("0")
    if liquidates and quota.get("late_fee_days"):
        removed_fees = prune_late_fees(quota, rcpt_date)  # strips rows > rcpt_date

    # ---------- recompute after possible prune ----------------------
    total_due_now = _total_due_for_row(quota)
    remaining     = total_due_now - applied_all
    amount        = min(amount, remaining)

    # ---------- record allocation ----------------------------------
    uof[pay_no]        = str(amount)
    rcpt.use_of_funds  = uof
    flag_modified(rcpt, "use_of_funds")

    # ---------- refresh applied / paid flags ------------------------
    applied_now, latest_paid_date = _applied_totals_asset(asset_id, pay_no)
    quota["applied_amount"] = f"{applied_now:.2f}"

    if total_due_now - applied_now < tolerance:
        quota["payment_status"] = True
        quota["paid_on_date"]   = latest_paid_date
    else:
        quota["payment_status"] = False
        quota.pop("paid_on_date", None)

    flag_modified(asset, "statement_of_accounts")

    # ---------- commit ----------------------------------------------
    try:
        db.session.add_all([rcpt, asset])
        db.session.commit()
    except Exception:
        db.session.rollback()
        return jsonify(success=False, msg="db error"), 500

    # ---------- fully used receipt? ---------------------------------
    still_free = Decimal(str(rcpt.amount)) - sum(
        Decimal(str(v)) for v in (rcpt.use_of_funds or {}).values()
    )
    if still_free < tolerance:
        _email_receipt_fully_used(User.query.get(user_id), rcpt)
        notify_admins_receipt_applied(rcpt, User.query.get(user_id))

    return jsonify(
        success          = True,
        removed_latefees = f"{removed_fees:.2f}",
        new_total_due    = f"{total_due_now:.2f}",
        new_applied      = f"{applied_now:.2f}"
    ), 200



import sys
#  --------------------------------------------------------------------------
def _email_receipt_fully_used(user: User, receipt: UserPayment) -> None:
    """
    Build HTML + PDF, e-mail via SendGrid.  Extra DEBUG prints everywhere.
    """
    print("[EMAIL] entered _email_receipt_fully_used()")
    print(f"[EMAIL] user.id={user.id}  user.email={user.email}")
    print(f"[EMAIL] receipt.id={receipt.id}  amount={receipt.amount}")
    sys.stdout.flush()

    # ------------------------------------------------ allocations
    allocations = receipt.use_of_funds or {}
    if isinstance(allocations, str):
        allocations = json.loads(allocations)
    print("[EMAIL] raw allocations dict:", allocations)
    rows_html, pdf_rows = "", []
    for pay_no, amt in allocations.items():
        amt_dec = Decimal(str(amt))
        rows_html += (
            "<tr><td style='padding:8px;border-bottom:1px solid #ddd;'>"
            f"{pay_no}</td>"
            "<td style='padding:8px;border-bottom:1px solid #ddd;'>"
            f"${amt_dec:,.2f}</td></tr>"
        )
        pdf_rows.append((pay_no, f"${amt_dec:,.2f}"))
    print(f"[EMAIL] will render {len(pdf_rows)} rows in table")
    sys.stdout.flush()

    late_left = _customer_has_late_payments(user.id)
    print("[EMAIL] remaining late instalments ?", late_left)
    sys.stdout.flush()

    # ------------------------------------------------ html (ASCII source only)
    html_body = f"""<!DOCTYPE html><html lang="es"><head>
<meta charset="UTF-8"><title>Recibo aplicado</title>
<style>
body{{margin:0;padding:0;font-family:'Segoe UI',Tahoma,Geneva,Verdana,sans-serif;
background:#f8f9fa;color:#333}}
.email-container{{width:100%;display:flex;justify-content:center}}
.email-content{{max-width:650px;background:#fff;border-radius:8px;overflow:hidden;
box-shadow:0 4px 12px rgba(0,0,0,0.15)}}
.email-header{{background:#133a55;padding:20px;text-align:center}}
.email-header img{{max-height:60px}}
.email-body{{padding:30px 20px;text-align:center}}
.email-body h1{{font-size:1.6rem;color:#133a55;border-bottom:3px solid #335f7f;
padding-bottom:10px}}
.email-body p{{line-height:1.6;margin:20px 0}}
table{{margin:0 auto;width:90%;border-collapse:collapse;text-align:left}}
th,td{{padding:8px;border-bottom:1px solid #ddd}}
th{{background:#133a55;color:#fff;font-weight:600}}
.email-footer{{font-size:.85rem;padding:20px;text-align:center;color:#777;
background:#f1f1f1}}
.email-footer a{{color:#333;text-decoration:underline}}
</style></head><body>
<div class="email-container"><div class="email-content">
<div class="email-header">
<img src="https://app.farallonpc.com/static/img/logo.png" alt="logo">
</div>
<div class="email-body">
<h1>Pago aplicado con exito, {user.name}!</h1>
<p>Confirmamos la recepcion de tu pago por
<strong>${Decimal(str(receipt.amount)):,.2f}</strong>.</p>
<p>El pago se aplico de la siguiente manera:</p>
<table><thead><tr><th>Cuota</th><th>Monto aplicado</th></tr></thead>
<tbody>{rows_html}</tbody></table>
<p>{'No tienes pagos pendientes. Gracias por mantener tu cuenta al dia.'
      if not late_left else
      'Aun existen cuotas pendientes o con recargos. Revisa tu estado de cuenta en el portal.'}
</p><p>Adjuntamos tu recibo oficial en PDF.</p>
</div>
<div class="email-footer">
<p><a href="https://app.farallonpc.com/unsubscribe?user_id={user.id}">
Cancelar suscripcion</a><br>Residencial Farallon Punta Cana<br>
Punta Cana, Republica Dominicana 23000<br>
Tel/WhatsApp: +1 (849) 515-0111</p>
<p>2025 Farallon Punta Cana. Todos los derechos reservados.</p>
</div></div></div></body></html>"""

    # ------------------------------------------------ pdf
    pdf_bytes = _build_pdf_receipt(user, receipt, pdf_rows)
    print("[EMAIL] pdf size bytes =", len(pdf_bytes))
    sys.stdout.flush()
    encoded = b64encode(pdf_bytes).decode()
    attach = Attachment(FileContent(encoded),
                        FileName(f"Recibo_{receipt.id}.pdf"),
                        FileType("application/pdf"),
                        Disposition("attachment"))

    # ------------------------------------------------ send
    try:
        print("[EMAIL] init SendGrid client")
        sg = SendGridAPIClient(os.getenv("SENDGRID_API_KEY"))
        msg = Mail(
            from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
            to_emails=user.email,
            subject="Confirmacion de pago aplicado",
            html_content=html_body)
        msg.attachment = attach
        resp = sg.send(msg)
        print("[EMAIL] SendGrid status_code:", resp.status_code)
        print("[EMAIL] SendGrid body first 400 chars:",
              resp.body.decode()[:400] if resp.body else "NO BODY")
    except Exception as ex:
        print("[EMAIL] SendGrid exception:", ex)
    sys.stdout.flush()

#  --------------------------------------------------------------------------
def _build_pdf_receipt(user: User,
                       receipt: UserPayment,
                       rows: list[tuple[str, str]]) -> bytes:
    """
    Build a modern blue-on-white receipt PDF.
    Entire source is ASCII.  No smart quotes or accents.
    Missing user fields are rendered as "-".
    """

    import io
    from decimal import Decimal
    from reportlab.lib.pagesizes import letter
    from reportlab.lib import colors
    from reportlab.lib.units import inch
    from reportlab.lib.utils import ImageReader
    from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT
    from reportlab.platypus import (
        SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    )
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle

    # ---------- palette & layout ----------
    PAGE_W, PAGE_H = letter
    BLUE1   = colors.HexColor("#133a55")
    BLUE2   = colors.HexColor("#2472a0")
    GREY_BG = colors.HexColor("#f7f8fa")
    GREY_TR = colors.HexColor("#f1f3f5")
    CARD_BD = colors.HexColor("#d6d9dd")
    WHITE   = colors.white

    GRAD_H  = 0.9 * inch
    CARD_L  = 1.5 * inch
    CARD_W  = PAGE_W - CARD_L * 2

    # ---------- gradient helper ----------
    def _h_gradient(canv, y, h, steps=140):
        step = PAGE_W / steps
        for i in range(steps):
            t = i / (steps - 1)
            r = BLUE1.red   + t * (BLUE2.red   - BLUE1.red)
            g = BLUE1.green + t * (BLUE2.green - BLUE1.green)
            b = BLUE1.blue  + t * (BLUE2.blue  - BLUE1.blue)
            canv.setFillColor(colors.Color(r, g, b))
            canv.rect(i * step, y, step + 0.8, h, stroke=0, fill=1)

    # ---------- static logo ----------
    try:
        LOGO = ImageReader("static/img/logo.png")
    except Exception:
        LOGO = None

    # ---------- canv header / card ----------
    def _page_bg(c):
        c.setFillColor(GREY_BG)
        c.rect(0, 0, PAGE_W, PAGE_H, stroke=0, fill=1)

    def _draw_header(c, title="Recibo de Pago"):
        _page_bg(c)
        _h_gradient(c, PAGE_H - GRAD_H, GRAD_H)
        if LOGO:
            sz = 0.60 * inch
            c.drawImage(LOGO, 0.65 * inch, PAGE_H - GRAD_H / 2 - sz / 2,
                        sz, sz, mask="auto")
        c.setFont("Helvetica-Bold", 18)
        c.setFillColor(WHITE)
        c.drawString(1.45 * inch, PAGE_H - GRAD_H / 2 - 6, title)

    def _draw_card(c, doc):
        x0 = CARD_L
        y0 = doc.height + doc.topMargin + 0.25 * inch
        h  = doc.height + doc.bottomMargin + 0.25 * inch
        c.setFillColor(WHITE)
        c.roundRect(x0, y0 - h, CARD_W, h, 8, stroke=0, fill=1)
        c.setStrokeColor(CARD_BD)
        c.setLineWidth(0.7)
        c.roundRect(x0, y0 - h, CARD_W, h, 8, stroke=1, fill=0)

    def _first_page(c, d):
        _draw_header(c)
        _draw_card(c, d)

    def _later_page(c, d):
        _draw_header(c)
        _draw_card(c, d)

    # ---------- styles ----------
    styles = getSampleStyleSheet()
    meta = ParagraphStyle("meta", parent=styles["Normal"], fontSize=9,
                          leading=11, alignment=TA_LEFT,
                          textColor=colors.HexColor("#444"))
    body = ParagraphStyle("body", parent=styles["Normal"], fontSize=9,
                          leading=12, alignment=TA_LEFT)
    note = ParagraphStyle("note", parent=styles["Normal"], fontSize=8,
                          leading=10, alignment=TA_CENTER, textColor=BLUE1)

    # ---------- story ----------
    story = [Spacer(0, GRAD_H - 0.30 * inch)]

    # fallbacks for missing columns
    safe = lambda obj, attr: getattr(obj, attr, "-") or "-"

    meta_lines = (
        f"<b>Recibo No.:</b> {receipt.id:06d}",
        f"<b>Fecha:</b> {receipt.payment_date_time:%d/%m/%Y}",
        f"<b>Metodo:</b> {receipt.payment_method or '-'}",
        f"<b>Cliente:</b> {safe(user, 'name')} {safe(user, 'last_name')}",
        f"<b>E-mail:</b>  {safe(user, 'email')}",
        f"<b>Telefono:</b> {safe(user, 'phone')}",
        f"<b>Direccion:</b> "
        f"{safe(user, 'address')} "
        f"{safe(user, 'city')} {safe(user, 'state')} {safe(user, 'zip_code')}",
    )
    for ln in meta_lines:
        story.append(Paragraph(ln, meta))
    story.append(Spacer(0, 8))

    story.append(Paragraph(
        "Este recibo confirma la recepcion del pago detallado a continuacion. "
        "Conserve este comprobante para sus archivos.",
        body))
    story.append(Spacer(0, 10))

    # ---------- table ----------
    tbl = [["Descripcion", "Monto"]]
    total = Decimal("0")
    for desc, amt in rows:
        amt_num = Decimal(str(amt).replace("$", "").replace(",", ""))
        total += amt_num
        tbl.append([desc, f"${amt_num:,.2f}"])
    tbl += [["", ""], ["TOTAL", f"${total:,.2f}"]]

    t = Table(tbl, colWidths=[4.9 * inch, 1.6 * inch], repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), BLUE1),
        ("TEXTCOLOR",  (0, 0), (-1, 0), WHITE),
        ("FONTNAME",   (0, 0), (-1, 0), "Helvetica-Bold"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -3), [WHITE, GREY_TR]),
        ("ALIGN", (1, 1), (-1, -2), "RIGHT"),
        ("FONTSIZE", (0, 1), (-1, -1), 9),
        ("BOX", (0, 0), (-1, -3), 0.4, CARD_BD),
        ("INNERGRID", (0, 1), (-1, -3), 0.25, CARD_BD),
        ("BACKGROUND", (0, -1), (-1, -1), BLUE2),
        ("TEXTCOLOR",  (0, -1), (-1, -1), WHITE),
        ("FONTNAME",   (0, -1), (-1, -1), "Helvetica-Bold"),
        ("ALIGN", (0, -1), (-1, -1), "RIGHT"),
    ]))
    story.append(t)
    story.append(Spacer(0, 14))

    story.append(Paragraph(
        "Gracias por su pago. Puede revisar su estado de cuenta completo en el portal de clientes.",
        note))

    # ---------- build ----------
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=letter,
        leftMargin=CARD_L, rightMargin=CARD_L,
        topMargin=1.2 * inch, bottomMargin=1.0 * inch
    )
    doc.build(story, onFirstPage=_first_page, onLaterPages=_later_page)
    buf.seek(0)
    return buf.getvalue()



def _customer_has_late_payments(user_id: int) -> bool:
    """
    True if the customer still has at least one overdue instalment with balance.
    """
    usr = User.query.get(user_id)
    today = datetime.utcnow().date()

    for row in usr.statement_of_accounts or []:
        if row.get("payment_status"):
            continue
        due_str = row.get("due_payment_date")
        if not due_str:
            continue
        try:
            due = datetime.strptime(due_str, "%Y-%m-%d").date()
        except Exception:
            continue
        bal = _total_due(row) - Decimal(str(row.get("applied_amount", "0") or "0"))
        if due < today and bal > 0:
            return True
    return False

def _rebuild_late_fees_until_today(row: dict, asset) -> int:
    """
    Append one late-fee row per missing day from the last recorded date
    (or grace end) up to today.  Returns number of rows added.
    """
    grace   = int(asset.late_fee_grace_days or 0)
    fee_val = Decimal(str(asset.late_fee or 0))

    today   = datetime.utcnow().date()
    due_dt  = datetime.strptime(row["due_payment_date"], "%Y-%m-%d").date()
    eff_dt  = due_dt + timedelta(days=grace)

    fees = row.setdefault("late_fee_days", [])
    start_dt = eff_dt
    if fees:
        last_dt = datetime.strptime(fees[-1]["date"], "%Y-%m-%d").date()
        start_dt = max(start_dt, last_dt + timedelta(days=1))

    if start_dt > today:
        return 0

    added = 0
    for i in range((today - start_dt).days + 1):
        day = start_dt + timedelta(days=i)
        fees.append({
            "date"   : day.strftime("%Y-%m-%d"),
            "fee"    : str(fee_val),
            "exempto": "no"
        })
        added += 1
    return added

@app.route("/cancel_allocation", methods=["POST"])
def cancel_allocation():
    d          = request.get_json(force=True)
    user_id    = d.get("user_id")
    asset_id   = d.get("asset_id")
    receipt_id = d.get("receipt_id")
    pay_no     = d.get("payment_number")

    if not all([user_id, asset_id, receipt_id, pay_no]):
        return jsonify(success=False, msg="missing data"), 400

    up = UserPayment.query.get(receipt_id)
    if not up or up.user_id != user_id or up.asset_id != asset_id:
        return jsonify(success=False, msg="receipt mismatch"), 404

    uof = up.use_of_funds or {}
    if isinstance(uof, str):
        try: uof = json.loads(uof)
        except Exception: uof = {}
    if pay_no not in uof:
        return jsonify(success=False, msg="allocation not found"), 404
    del uof[pay_no]
    up.use_of_funds = uof or None
    flag_modified(up, "use_of_funds")

    asset = Asset.query.get(asset_id)
    if not asset or not asset.statement_of_accounts:
        return jsonify(success=False, msg="schedule missing"), 404
    quota = next((q for q in asset.statement_of_accounts
                  if q.get("payment_number") == pay_no), None)
    if not quota:
        return jsonify(success=False, msg="payment number not in schedule"), 404

    fees_added = _rebuild_late_fees_until_today(quota, asset)

    total_due = _total_due_for_row(quota)
    applied, latest = _applied_totals_asset(asset_id, pay_no)
    quota["applied_amount"] = f"{applied:.2f}"

    tol = Decimal("0.01")
    if total_due - applied < tol:
        quota["payment_status"] = True
        quota["paid_on_date"]   = latest
    else:
        quota["payment_status"] = False
        quota.pop("paid_on_date", None)

    flag_modified(asset, "statement_of_accounts")

    try:
        db.session.add_all([up, asset])
        db.session.commit()
        return jsonify(success=True,
                       fees_restored=fees_added,
                       new_total_due=f"{total_due:.2f}"), 200
    except Exception:
        db.session.rollback()
        return jsonify(success=False, msg="database error"), 500


@app.route("/get_user_assets/<int:user_id>")
def get_user_assets(user_id: int):
    """
    Return every Asset owned by *user_id*.
    The front-end wants:  [{id: 123, label: "123 | Manzana A | Calle Coral | 3"}, ]
    """
    user = User.query.get_or_404(user_id)

    assets = (
        Asset.query.filter(Asset.owner_id == user.id)
        .order_by(Asset.id.asc())
        .all()
    )

    rows = []
    for a in assets:
        # build the label exactly:  id | sub_category | sub_sub_category | address
        lbl = f"{a.id} | {a.sub_category} | {a.sub_sub_category} | {a.address}"
        rows.append({"id": a.id, "label": lbl})

    return jsonify(rows)

@app.route("/apply_payment", methods=["GET", "POST"])
def apply_payment():

    viewer_id = session.get("user_id")
    viewer    = User.query.get(viewer_id) if viewer_id else None
    viewer_type = (viewer.type or "").strip() if viewer else ""

    def clean_filename(fname: str) -> str:
        """Remove weird chars and collapse whitespace."""
        fname = re.sub(r"[^\w\s\-.]", "", fname)
        return re.sub(r"\s+", " ", fname).strip()

    if request.method == "POST":
        app.logger.info("[apply_payment] POST received")

        if request.is_json:
            data            = request.get_json()
            user_id         = data.get("user_id")
            asset_id        = data.get("asset_id")      # NEW
            payment_id      = data.get("payment_id")
            payment_method  = data.get("payment_method")
        else:
            user_id         = request.form.get("user_id")
            asset_id        = request.form.get("asset_id")  # NEW
            payment_id      = request.form.get("payment_id")
            payment_method  = request.form.get("payment_method")

        if not (user_id and asset_id and payment_id and payment_method):
            return jsonify({"error": "All fields are required."}), 400

        # cast to int
        try:
            user_id   = int(user_id)
            asset_id  = int(asset_id)                   # NEW
            payment_id = int(payment_id)
        except ValueError:
            return jsonify({"error": "IDs must be integers."}), 400

        user  = User.query.get_or_404(user_id)
        asset = Asset.query.get_or_404(asset_id)

        if str(asset.id) not in map(str, user.unit_numbers or []):
            return jsonify({"error": "Loan does not belong to this user."}), 400

        # schedule is stored on the ASSET
        schedule: list = asset.statement_of_accounts or []
        if not isinstance(schedule, list):
            return jsonify({"error": "Invalid statement_of_accounts format."}), 500

        # find the payment row
        payment_row = next((row for row in schedule if row.get("id") == payment_id), None)
        if not payment_row:
            return jsonify({"error": "Payment not found."}), 404
        if payment_row.get("payment_status"):
            return jsonify({"error": "This payment has already been made."}), 400

        receipt      = request.files.get("receipt")
        receipt_name = None
        if receipt:
            due_date_str = payment_row.get("due_payment_date", "unknown")
            try:
                due_dt   = datetime.strptime(due_date_str, "%Y-%m-%d")
                nice_date = due_dt.strftime("%d-%m-%Y")
            except Exception:
                nice_date = "unknown_date"

            ext      = receipt.filename.rsplit(".", 1)[1].lower() if "." in receipt.filename else ""
            raw_name = f"{user.name} {user.last_name} {nice_date}.{ext}"
            receipt_name = clean_filename(raw_name)

            user_dir  = os.path.join(app.config["UPLOAD_FOLDER"], f"user_{user_id}")
            os.makedirs(user_dir, exist_ok=True)
            path      = os.path.join(user_dir, receipt_name)
            receipt.save(path)

        payment_row["payment_status"] = True
        payment_row["paid_on_date"]   = datetime.utcnow().isoformat()
        payment_row["payment_method"] = payment_method
        if receipt_name:
            payment_row["receipt_url"] = url_for(
                "uploads", filename=f"user_{user_id}/{receipt_name}", _external=False
            )

        # replace the row inside the list (so flag_modified detects change)
        schedule = [
            payment_row if row.get("id") == payment_id else row
            for row in schedule
        ]
        asset.statement_of_accounts = schedule

        try:
            due_amt = Decimal(str(payment_row.get("due_payment_amount", "0")))
        except Exception:
            return jsonify({"error": "Bad due_payment_amount value."}), 400

        new_bal = (Decimal(str(asset.balance or 0)) - due_amt).quantize(Decimal("0.01"))
        if new_bal < 0:
            return jsonify({"error": "Insufficient balance to apply this payment."}), 400
        asset.balance = float(new_bal)

        try:
            from sqlalchemy.orm.attributes import flag_modified
            flag_modified(asset, "statement_of_accounts")
            db.session.add(asset)
            db.session.commit()
            return jsonify({"message": "Payment applied successfully."}), 200
        except Exception as exc:
            db.session.rollback()
            app.logger.error("[apply_payment] DB error: %s", exc)
            return jsonify({"error": "Database error while applying payment."}), 500

    # Build form: users who actually own at least one asset with a schedule
    users = (
        User.query
        .filter(User.unit_numbers != None, User.unit_numbers != [])
        .order_by(User.name)
        .all()
    )

    return render_template(
        "apply_payments.html",
        users       = users,
        viewer_type = viewer_type,
        success     = False,
        error       = None,
        active_page = "payments"
    )


from decimal import Decimal
from collections import defaultdict

from decimal   import Decimal
from datetime  import datetime
import json

def _break_down_receipts(user: User) -> list[dict]:
    row_info  = {}
    remaining = {}
    for row in (user.statement_of_accounts or []):
        pno = row.get("payment_number")
        if not pno:
            continue

        fee_due = sum(
            Decimal(str(item.get("fee", 0)))
            for item in row.get("late_fee_days", [])
            if item.get("exempto") != "yes"
        )
        row_info[pno] = row
        remaining[pno] = {
            "capital":  Decimal(str(row.get("due_payment_capital", 0))),
            "interest": Decimal(str(row.get("due_payment_interest", 0))),
            "fees":     fee_due,
        }

    out = []
    for receipt in sorted(user.user_payments,
                          key=lambda r: r.payment_date_time):

        try:
            uof = receipt.use_of_funds or {}
            if isinstance(uof, str):
                uof = json.loads(uof)
        except Exception:
            uof = {}

        cap_used  = Decimal("0")
        int_used  = Decimal("0")
        fee_used  = Decimal("0")
        alloc_tbl = []          

        for pno, alloc_raw in uof.items():
            alloc = Decimal(str(alloc_raw))
            if pno not in remaining:
                continue

            stmt = row_info[pno]
            due_dt  = datetime.strptime(stmt["due_payment_date"], "%Y-%m-%d")
            paid_dt = receipt.payment_date_time
            on_time = paid_dt.date() <= due_dt.date()

            take = min(alloc, remaining[pno]["capital"])
            cap_used += take
            alloc    -= take
            remaining[pno]["capital"] -= take

            take = min(alloc, remaining[pno]["interest"])
            int_used += take
            alloc     -= take
            remaining[pno]["interest"] -= take

            take = min(alloc, remaining[pno]["fees"])
            fee_used += take
            alloc     -= take
            remaining[pno]["fees"] -= take

            bal_left = (
                remaining[pno]["capital"] +
                remaining[pno]["interest"] +
                remaining[pno]["fees"]
            )

            alloc_tbl.append({
                "pno":       pno,
                "due_date":  due_dt.strftime("%m-%d-%Y"),
                "paid_date": paid_dt.strftime("%m-%d-%Y"),
                "ontime":    on_time,
                "applied":   float(alloc_raw),
                "status":    "Paid Full Amount" if bal_left == 0 else "Partial Amount",
            })

        out.append({
            "id":               receipt.id,
            "pay_date":         receipt.payment_date_time.strftime("%m-%d-%Y"),
            "amount":           Decimal(str(receipt.amount or 0)),
            "capital_applied":  cap_used,
            "interest_applied": int_used,
            "fees_applied":     fee_used,
            "user_name":        f"{user.name} {user.last_name}",
            "receipt_url":      receipt.receipt_url or "",
            "allocations":      alloc_tbl,
        })

    return out


@app.route("/soa", methods=["GET"])
def soa():

    try:
        from collections import defaultdict
        from decimal     import Decimal
        from datetime    import datetime
        import json, math  # math only used in template

        by_month = defaultdict(list)

        for user in User.query.all():
            if not getattr(user, "user_payments", None):
                continue

            for payment in user.user_payments:
                if (payment.status or "").lower() == "rejected":
                    continue

                pay_dt = payment.payment_date_time

                # asset may have been deleted
                asset = Asset.query.get(payment.asset_id)
                if not asset:
                    continue

                no_soa = not asset.statement_of_accounts  # tag only

                # -------- breakdown of use-of-funds -------------------
                uof = payment.use_of_funds or {}
                if isinstance(uof, str):
                    try:
                        uof = json.loads(uof)
                    except Exception:
                        uof = {}

                cap = intr = fees = Decimal("0")
                for k, v in uof.items():
                    amt = Decimal(str(v or 0))
                    k   = str(k)
                    if k.startswith("PMT"):
                        cap  += amt
                    elif k.startswith("SEP"):
                        fees += amt
                    elif k.startswith("INI"):
                        intr += amt

                face_value = Decimal(str(payment.amount or 0))

                rec = {
                    "pay_date"        : pay_dt.strftime("%m-%d-%Y"),
                    "capital_applied" : cap,
                    "interest_applied": intr,
                    "fees_applied"    : fees,
                    "amount"          : face_value,
                    "payment_number"  : payment.id,
                    "user_name"       : user.name,
                    "user_id"         : user.id,
                    "receipt_img"     : payment.receipt_url,
                    "label"           : "ANTICIPO" if no_soa else "",
                }

                by_month[pay_dt.strftime("%B %Y")].append(rec)

        # --------------------------------------------------------------
        # Aggregate & sort
        # --------------------------------------------------------------
        soa_data = []
        key_fun  = lambda s: datetime.strptime(s, "%B %Y")
        for month in sorted(by_month.keys(), key=key_fun):
            recs = sorted(
                by_month[month],
                key=lambda r: (datetime.strptime(r["pay_date"], "%m-%d-%Y"),
                               r["user_name"])
            )

            tot_cap  = sum(r["capital_applied"]  for r in recs)
            tot_int  = sum(r["interest_applied"] for r in recs)
            tot_fees = sum(r["fees_applied"]     for r in recs)
            tot_amt  = sum(r["amount"]           for r in recs)

            soa_data.append({
                "month"         : month,
                "records"       : recs,
                "total_capital" : tot_cap,
                "total_interest": tot_int,
                "total_fees"    : tot_fees,
                "total_amount"  : tot_amt,
            })

        return render_template(
            "soa.html",
            soa_data    = soa_data,
            active_page = "payments",
            math        = math,          # if templates still use it
        )

    except Exception as exc:
        app.logger.error("[/soa] %s", exc)
        return "Internal error while building SOA.", 500

# Set the folder paths for ID and other documents
ID_UPLOAD_FOLDER = '/var/www/loan_app/id_documents/'
DOCUMENT_UPLOAD_FOLDER = '/var/www/loan_app/other_documents/'

# Allowed file extensions
ALLOWED_EXTENSIONS = {'pdf', 'jpg', 'jpeg', 'png', 'doc', 'docx'}

# Function to check if file extension is allowed
def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

@app.route('/upload_id', methods=['POST'])
def upload_id():
    if 'id_file' not in request.files:
        return jsonify({'error': 'No file part'})
    
    file = request.files['id_file']
    id_name = request.form['id_name']
    
    if file and allowed_file(file.filename):
        filename = secure_filename(file.filename)
        filepath = os.path.join(ID_UPLOAD_FOLDER, filename)
        file.save(filepath)

        # Load the JSON data (or create if doesn't exist)
        try:
            with open('id_documents.json', 'r') as f:
                id_documents = json.load(f)
        except FileNotFoundError:
            id_documents = []

        # Append new document info
        id_documents.append({
            'id': len(id_documents) + 1,
            'name': id_name,
            'url': f"/static/id_documents/{filename}"  # URL for the uploaded file
        })

        # Save updated data back to the JSON file
        with open('id_documents.json', 'w') as f:
            json.dump(id_documents, f, indent=4)

        return redirect(url_for('success'))  # Redirect to a success page or wherever you need

@app.route('/upload_documents', methods=['POST'])
def upload_documents():
    if 'doc_file' not in request.files:
        return jsonify({'error': 'No file part'})

    file = request.files['doc_file']
    doc_name = request.form['doc_name']
    
    if file and allowed_file(file.filename):
        filename = secure_filename(file.filename)
        filepath = os.path.join(DOCUMENT_UPLOAD_FOLDER, filename)
        file.save(filepath)

        # Load the JSON data (or create if doesn't exist)
        try:
            with open('other_documents.json', 'r') as f:
                other_documents = json.load(f)
        except FileNotFoundError:
            other_documents = []

        # Append new document info
        other_documents.append({
            'id': len(other_documents) + 1,
            'name': doc_name,
            'url': f"/static/other_documents/{filename}"  # URL for the uploaded file
        })

        # Save updated data back to the JSON file
        with open('other_documents.json', 'w') as f:
            json.dump(other_documents, f, indent=4)

        return redirect(url_for('success'))  # Redirect to a success page or wherever you need

@app.route('/success')
def success():
    return "Upload Successful!"  # You can customize this to redirect to another page or show a message

# Directory to save uploaded Excel files
UPLOAD_FOLDER = 'uploads'
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

# ---------------------------------------------------------------------
# Standard imports you already have elsewhere.  Shown for completeness.
# ---------------------------------------------------------------------
import os
import pandas as pd
from flask import (
    request, flash, redirect, url_for, render_template, Response
)
from sqlalchemy import func
from sendgrid import SendGridAPIClient
from sendgrid.helpers.mail import Mail
from werkzeug.utils import secure_filename

from sqlalchemy import func

ADD_INV_TPL_SID = "HXf80d2177fa37ee8324bfddcbefb37bac"  # add_inventory_notification_es

def notify_admins_inventory_added_batch(assets: list["Asset"]) -> None:
    if not assets:
        return

    email_flag = func.json_unquote(
        func.json_extract(User.notifications,
                          '$."Inventory Added"."email"')
    )
    wa_flag = func.json_unquote(
        func.json_extract(User.notifications,
                          '$."Inventory Added"."whatsapp"')
    )

    # pre-filter rows whose flags are BOTH YES
    base = (
        User.query
        .filter(User.type.ilike("Admin"))
        .filter(email_flag == "YES")
        .filter(wa_flag == "YES")
        .all()
    )
    print("DEBUG admins both flags YES =", len(base))

    # keep only those with valid email AND mobile +E164
    eligible = [
        a for a in base
        if a.email and a.mobile and a.mobile.startswith("+")
    ]
    print("DEBUG admins passing email/mobile check =", len(eligible))

    if not eligible:
        return

    # ---------- build email HTML once ----------
    rows = [
        "<tr><td>{}</td><td>{}/{}</td><td>{}</td>"
        "<td>{}</td><td>{:,.2f}&nbsp;m&sup2;</td>"
        "<td>USD&nbsp;{:,.2f}</td></tr>".format(
            x.id, x.category, x.sub_category,
            x.sub_sub_category, x.address, x.area, x.price_per_meter
        )
        for x in assets
    ]
    html_body = (
        "<p>Hola Administrador,</p>"
        "<p>Se agrego una o varias unidades al inventario:</p>"
        "<table border='1' cellpadding='4' cellspacing='0'>"
        "<thead><tr><th>ID</th><th>Categoria</th><th>Sub-Categoria</th>"
        "<th>Direccion</th><th>Area</th><th>Precio/m&sup2;</th>"
        "</tr></thead><tbody>" + "".join(rows) + "</tbody></table>"
    )

    # ---------- loop over eligible admins ----------
    for adm in eligible:
        print("SEND to admin", adm.id, adm.email, adm.mobile)

        # e-mail
        try:
            SendGridAPIClient(os.getenv("SENDGRID_API_KEY")).send(
                Mail(
                    from_email=("sistema@farallonpc.com", "Farallon Punta Cana"),
                    to_emails=[adm.email],
                    subject="Nueva unidad anadida al inventario",
                    html_content=html_body,
                )
            )
            print("  email OK")
        except Exception as exc:
            print("  email error", exc)

        # WhatsApp template
        try:
            msg = twilio_client.messages.create(
                content_sid=ADD_INV_TPL_SID,
                content_variables="{}",
                from_=TWILIO_WHATSAPP_FROM,
                to="whatsapp:" + adm.mobile.lstrip("whatsapp:")
            )
            print("  WA SID", msg.sid)
        except Exception as exc:
            print("  WA error", exc)

# =====================================================================
# /inventory route
# =====================================================================
@app.route("/inventory", methods=["GET", "POST"])
def inventory() -> Response:
    if request.method == "POST":
        try:
            print("DEBUG /inventory POST received")
            print("DEBUG form keys :", list(request.form.keys()))
            print("DEBUG file keys :", list(request.files.keys()))

            batch = []  # collect every Asset created in this request

            # ------------------- manual form --------------------------
            if "manual_entry" in request.form:
                print("DEBUG branch: manual_entry")
                asset = Asset(
                    category              = request.form["category"],
                    sub_category          = request.form["sub_category"],
                    sub_sub_category      = request.form["sub_sub_category"],
                    address               = request.form["address"],
                    area                  = float(request.form["area"]),
                    price_per_meter       = float(request.form["price_per_meter"]),
                    plus_valia            = float(request.form["plus_valia"]),
                    plus_valia_sales      = int(request.form["plus_valia_sales"]),
                    interest_rate         = (
                        float(request.form["interest_rate"])
                        if request.form["interest_rate"] else None
                    ),
                    interest_free_offer   = (
                        request.form.get("interest_free_offer") == "on"
                    ),
                    offer_months          = (
                        int(request.form["offer_months"])
                        if request.form["offer_months"] else None
                    ),
                    late_fee              = float(request.form["late_fee"] or 0),
                    late_fee_grace_days   = int(request.form["late_fee_grace_days"] or 0),
                    separation_amount     = float(request.form["separation_amount"] or 0),
                    separation_grace_days = int(request.form["separation_grace_days"] or 0),
                )
                db.session.add(asset)
                db.session.commit()
                print("DEBUG committed manual asset id", asset.id)
                batch.append(asset)
                flash("Asset added successfully.", "success")

            # ------------------- excel upload -------------------------
            elif "excel_file" in request.files:
                print("DEBUG branch: excel_file")
                file = request.files["excel_file"]

                if not (file and file.filename.lower().endswith(".xlsx")):
                    print("DEBUG invalid file extension")
                    flash("Invalid file format; upload an .xlsx file.", "danger")
                    return redirect(url_for("inventory", active_page="inventory"))

                filename = secure_filename(file.filename)
                path     = os.path.join(app.config["UPLOAD_FOLDER"], filename)
                file.save(path)
                print("DEBUG saved file to", path)

                df = pd.read_excel(path)
                print("DEBUG rows read from Excel:", len(df))
                df = df.dropna(subset=["Category", "Sub Category"], how="all")
                print("DEBUG rows after drop:", len(df))

                for col, default in (
                    ("Plus Valia Sales",      0),
                    ("Offer Months",          0),
                    ("Late Fee",              0),
                    ("Late Fees Grace Days",  0),
                    ("Separation Amount",     0),
                    ("Separation Grace Days", 0),
                ):
                    if col in df.columns:
                        df[col] = df[col].fillna(default)

                for _, row in df.iterrows():
                    asset = Asset(
                        category              = row["Category"],
                        sub_category          = row["Sub Category"],
                        sub_sub_category      = row["Sub Sub Category"],
                        address               = row["Address"],
                        area                  = float(row["Area"]),
                        price_per_meter       = float(row["Price Per Meter"]),
                        plus_valia            = float(row["Plus Valia"]),
                        plus_valia_sales      = int(row["Plus Valia Sales"]),
                        interest_rate         = (
                            float(row["Interest Rate"])
                            if pd.notna(row.get("Interest Rate")) else None
                        ),
                        interest_free_offer   = bool(
                            row.get("Offer Without Interest", False)
                        ),
                        offer_months          = int(row["Offer Months"]),
                        late_fee              = float(row["Late Fee"]),
                        late_fee_grace_days   = int(row["Late Fees Grace Days"]),
                        separation_amount     = float(row["Separation Amount"]),
                        separation_grace_days = int(row["Separation Grace Days"]),
                    )
                    db.session.add(asset)
                    batch.append(asset)

                db.session.commit()
                print("DEBUG committed", len(batch), "assets from Excel")
                flash("Assets added from Excel successfully.", "success")

            # ------------------- send notification -------------------
            print("DEBUG batch size:", len(batch))
            notify_admins_inventory_added_batch(batch)

        except Exception as err:
            db.session.rollback()
            print("ERROR /inventory route:", err)
            flash(f"Error adding asset: {err}", "danger")

        return redirect(url_for("inventory", active_page="inventory"))

    # GET request
    return render_template("inventory.html", active_page="inventory")

# ------------------------------------------------------------------------------
@app.route("/inventory_list", methods=["GET"])
def inventory_list():
    # 1) viewer permissions ----------------------------------------------------
    is_admin = (g.user_type == "Admin")

    # 2) quick-lookup tables ---------------------------------------------------
    all_users        = User.query.all()                 # buyers + brokers
    all_broker_comps = BrokerCompany.query.all() or []

    owner_by_asset_id = {}                              # asset_id -> User (buyer)
    brokers_by_id     = {}                              # broker_id -> broker User
    company_by_id     = {c.id: c for c in all_broker_comps}

    for u in all_users:
        if u.type == "Broker":
            brokers_by_id[u.id] = u

        # user.unit_numbers is a list of asset-ids
        for unit_id in u.unit_numbers or []:
            try:
                owner_by_asset_id[int(unit_id)] = u
            except Exception:
                continue

    # 3) pull & order assets ---------------------------------------------------
    assets = (
        Asset.query
        .order_by(
            Asset.category,
            Asset.sub_category,
            Asset.sub_sub_category,
            cast(func.substring_index(Asset.address, " ", -1), Integer),
        )
        .all()
    )

    # 4) build nested dict  category subcat  street  [asset-dicts] ---------
    grouped_assets: dict = {}
    for asset in assets:
        buyer      = owner_by_asset_id.get(asset.id)
        owner_name = f"{buyer.name} {buyer.last_name}" if buyer else "Inventory"

        # ------------ broker / brokerage --------------------------------------
        agent_name = ""
        brokerage  = ""
        if buyer and buyer.broker_id:
            broker = brokers_by_id.get(buyer.broker_id)
            if broker:
                agent_name = f"{broker.name} {broker.last_name}"
                if broker.company_id and broker.company_id in company_by_id:
                    brokerage = company_by_id[broker.company_id].company_name or ""

        # ------------ status flag  (Vendido / Separado / Disponible) ----------
        if asset.owner_id is None:
            status_flag = "Disponible"
        elif str(asset.contract_status or "").lower() == "signed":
            status_flag = "Vendido"
        else:
            status_flag = "Separado"

        # ------------ assemble ------------------------------------------------
        grouped_assets                   \
            .setdefault(asset.category, {})        \
            .setdefault(asset.sub_category, {})    \
            .setdefault(asset.sub_sub_category, [])\
            .append({
                "asset"       : asset,         # original SQLAlchemy object
                "owner_name"  : owner_name,
                "agent_name"  : agent_name,
                "brokerage"   : brokerage,
                "status_flag" : status_flag,   # <<< NEW
            })

    # 5) hand to template ------------------------------------------------------
    return render_template(
        "inventory_list.html",
        grouped_assets = grouped_assets,
        active_page    = "inventory",
        is_admin       = is_admin,
    )



@app.route('/update_category', methods=['POST'])
def update_category():
    category_id = request.json.get('category_id')
    new_name = request.json.get('new_name')
    asset = Asset.query.filter_by(id=category_id).first()
    
    if asset:
        asset.category = new_name
        db.session.commit()
        return jsonify({'message': 'Category updated successfully!'}), 200
    return jsonify({'message': 'Category not found'}), 404

@app.route('/update_sub_category', methods=['POST'])
def update_sub_category():
    sub_category_id = request.json.get('sub_category_id')
    new_name = request.json.get('new_name')
    asset = Asset.query.filter_by(id=sub_category_id).first()

    if asset:
        asset.sub_category = new_name
        db.session.commit()
        return jsonify({'message': 'Sub-category updated successfully!'}), 200
    return jsonify({'message': 'Sub-category not found'}), 404

@app.route('/update_sub_sub_category', methods=['POST'])
def update_sub_sub_category():
    sub_sub_category_id = request.json.get('sub_sub_category_id')
    new_name = request.json.get('new_name')
    asset = Asset.query.filter_by(id=sub_sub_category_id).first()

    if asset:
        asset.sub_sub_category = new_name
        db.session.commit()
        return jsonify({'message': 'Sub-sub-category updated successfully!'}), 200
    return jsonify({'message': 'Sub-sub-category not found'}), 404

@app.route('/update_unit', methods=['POST'])
def update_unit():
    unit_id = request.json.get('unit_id')
    category = request.json.get('category')
    sub_category = request.json.get('sub_category')
    sub_sub_category = request.json.get('sub_sub_category')
    address = request.json.get('address')
    area = request.json.get('area')
    price_per_meter = request.json.get('price_per_meter')
    plus_valia = request.json.get('plus_valia')
    plus_valia_sales = request.json.get('plus_valia_sales')
    interest_rate = request.json.get('interest_rate')
    interest_free_offer = request.json.get('interest_free_offer') == 'True'
    offer_months = request.json.get('offer_months')

    asset = Asset.query.filter_by(id=unit_id).first()

    if asset:
        # Update all fields
        asset.category = category
        asset.sub_category = sub_category
        asset.sub_sub_category = sub_sub_category
        asset.address = address
        asset.area = area
        asset.price_per_meter = price_per_meter
        asset.plus_valia = plus_valia
        asset.plus_valia_sales = plus_valia_sales
        asset.interest_rate = interest_rate
        asset.interest_free_offer = interest_free_offer
        asset.offer_months = offer_months

        db.session.commit()
        return jsonify({'message': 'Asset updated successfully!'}), 200

    return jsonify({'message': 'Asset not found'}), 404

from decimal import Decimal, InvalidOperation
from datetime import datetime
import json
from flask import jsonify

def dec_safe(val):
    """Return Decimal or 0 (never NaN)."""
    try:
        d = Decimal(str(val))
        if d.is_nan():
            return Decimal("0")
        return d
    except (InvalidOperation, TypeError, ValueError):
        return Decimal("0")

from decimal import Decimal, InvalidOperation
from datetime import datetime
import json
from flask import jsonify

def dec_safe(val, default="0"):
    """
    Always return a Decimal; never NaN / None / blank.
    """
    try:
        d = Decimal(str(val))
        if d.is_nan():
            return Decimal(default)
        return d
    except (InvalidOperation, TypeError, ValueError):
        return Decimal(default)

@app.route("/get_amortization_asset/<int:asset_id>")
def get_amortization_asset(asset_id: int):

    asset = Asset.query.get(asset_id)
    if asset is None:
        return jsonify({"error": "Asset not found"}), 404

    schedule = asset.statement_of_accounts or []

    # ------------------------------------------------------------------ #
    # Build: payment_number -> list of (date, amount_applied)
    # ------------------------------------------------------------------ #
    alloc_map = {}
    payments = (
        UserPayment.query
        .filter_by(asset_id=asset_id)                 # <-- ONLY this line changed
        .order_by(UserPayment.payment_date_time.asc())
        .all()
    )
    for up in payments:
        raw  = up.use_of_funds or {}
        used = raw if isinstance(raw, dict) else json.loads(raw)
        for pno, amt in used.items():
            alloc_map.setdefault(str(pno), []).append(
                (up.payment_date_time.date(), dec_safe(amt))
            )

    today = datetime.utcnow().date()
    out   = []

    for itm in schedule:

        pno = str(itm.get("payment_number"))

        # capital can live under two keys, keep original logic intact
        cap = dec_safe(itm.get("due_payment_capital",
                               itm.get("due_payment_amount")))

        # late fees (non-exempt only)
        late_sum = sum(
            dec_safe(f.get("fee"))
            for f in itm.get("late_fee_days", [])
            if f.get("exempto") != "yes"
        )
        total_due = cap + late_sum

        allocations = alloc_map.get(pno, [])
        applied     = sum(a for _, a in allocations)
        balance     = total_due - applied

        # ---------- status logic (unchanged) ----------
        paid_on    = ""
        is_partial = False
        if total_due > 0 and applied >= total_due:
            status_bool = True
            status_txt  = "Paid"
            cumul = Decimal("0")
            for d, a in allocations:
                cumul += a
                if cumul >= total_due:
                    paid_on = d.isoformat()
                    break
        elif applied > 0:
            status_bool = False
            status_txt  = "Partial"
            is_partial  = True
            paid_on = allocations[-1][0].isoformat()
        else:
            status_bool = False
            status_txt  = "Open"

        # ---------- late flag ----------
        try:
            due_dt = datetime.strptime(
                itm.get("due_payment_date", ""), "%Y-%m-%d"
            ).date()
            late = (status_txt != "Paid") and due_dt < today
        except Exception:
            late = False

        # ---------- output record ----------
        out.append({
            # original schedule fields
            "payment_number":       itm.get("payment_number"),
            "due_payment_date":     itm.get("due_payment_date"),
            "due_payment_amount":   itm.get("due_payment_amount"),
            "due_payment_capital":  itm.get("due_payment_capital"),
            "due_payment_interest": itm.get("due_payment_interest"),
            "late_fee_days":        itm.get("late_fee_days", []),

            # totals
            "total_due": f"{total_due:,.2f}",
            "applied":   f"{applied:,.2f}",
            "balance":   f"{balance:,.2f}",

            # compatibility flag (True == fully paid)
            "payment_status": status_bool,

            # helpers
            "status":       status_txt,   # Paid / Partial / Open
            "is_partial":   is_partial,
            "late":         late,
            "paid_on_date": paid_on,
        })

    return jsonify(out), 200

import json
import os
import requests
from datetime import datetime
from flask import Flask, request, Response
from twilio.twiml.messaging_response import MessagingResponse

PROJECT_DETAILS = (
    "Project Overview - Farallon Residences Punta Cana\n"
    "Farallon Residences Punta Cana offers a unique opportunity to build your dream home in one of the Caribbean's most exclusive and naturally beautiful locations. "
    "This development provides both residential and commercial lots in a secure, fiduciary-backed community with a guaranteed 16% property value increase (plusvalia). "
    "Financing is available with flexible options - for example, weekly installments starting at US$138 - ensuring that your investment is both accessible and secure.\n\n"
    "Lot Details\n\n"
    "Residential Lots:\n- 527 lots available, starting from 242 m2. Price per meter US$130.00\ but will go up soon.n"
    "Commercial Lots:\n- 29 lots available, starting from 1,800 m2. Price per meter US$150.00 but will go up soon.\n\n"
    "Location & Key Amenities:\n"
    "Airport: 9 minutes away\nBlue Mall: 7 minutes away\nPunta Cana Village: 8 minutes away\nPlaya Blanca: 13 minutes away\n"
    "Playa Macao: 18 minutes away\nDowntown: 15 minutes away\nHospiten (Medical): 10 minutes away\nLakes: 17 minutes away\n\n"
    "Villa Construction Options:\n"
    "Villa Tipo 1 (106 m2): 2 Bedrooms, 2 Bathrooms, Combined Living & Dining Area, Kitchen, Laundry Area, Terrace, Carport for 2 vehicles, Patio\n"
    "Villa Tipo 2 (122 m2): 3 Bedrooms, 2 Bathrooms, Combined Living & Dining Area, Kitchen, Laundry Area, Terrace, Carport for 2 vehicles, Patio\n"
    "Villa Tipo 3 (202 m2): 3 Bedrooms, 2.5 Bathrooms, Combined Living & Dining Area, Kitchen, Maid's Room with Bathroom, Laundry Area, Second-Level Terrace, Covered Carport for 2 vehicles, Patio\n"
    "Villa Tipo 4 (222 m2): 3 Bedrooms, 3.5 Bathrooms, Combined Living & Dining Area, Kitchen, Maid's Room with Bathroom, Laundry Area, Walk-in Closet, Second-Level Terrace, Covered Carport for 2 vehicles, Patio\n\n"
    "Additional Project Features:\n"
    "Financing Options: Weekly installments from US$138\nProperty Value Guarantee: 16% guaranteed plusvalia\n"
    "Available interest free in 12 monthsly payments. Available on 10 years financing 120 payments at 18% annual interest with a 10% down.\n"
    "If customer wants to know the costs and monthly payments calculate this way normal mortgage calculation using 18% annual interest, the months they need and 10% of the property cost. The property cost less initial is the loan amount. If you do this, do not explain your calculation with math. Only give the answer please\n"
    "Remember the loans interest are calculated monthly. So if you calculate 18% interest your doing 1.5% a month. =-pago(1.5%...)\n"
    "Separation can be made with US300.00. Once separated a lot is no longer for sale and the user has a certain amount of time to finalize their purchase. The payment plan will be agreed with the broker.\n"
    "The project gives you the architect plans for free. You can build with any construction company you want.\n"
    "Security & Natural Surroundings: Located in an exclusive, safe area with a natural environment perfect for your new home or business investment.\n\n"
    "Contact Information:\nLocation: Boulevard Turistico La Otra Banda, Punta Cana\nPhone/Mobile: 849-515-0111 - This is the street that expands the circumvalacion Punta Cana."
    "Don't forget to reply in the same language the user sent the incoming message.."
)

def generate_temp_password(length=8):
    return ''.join(random.choices(string.ascii_letters + string.digits, k=length))

def transcribe_audio_file(local_path):
    """
    Calls your existing Flask /transcribe endpoint
    and returns the transcribed text.
    """
    print(f"=> [DEBUG] transcribe_audio_file() called with local_path={local_path}")
    url = "https://profitbuilderai.com/transcribe"  # Adjust if needed
    print(f"=> [DEBUG] Posting file {local_path} to {url}")
    try:
        with open(local_path, 'rb') as audio_file:
            files = {'audio_file': audio_file}
            resp = requests.post(url, files=files, timeout=60)
        if resp.status_code == 200:
            data = resp.json()
            transcribed_text = data.get("transcribed_text", "")
            print(f"=> [DEBUG] /transcribe returned text: {transcribed_text}")
            return transcribed_text
        else:
            print(f"=> [ERROR] /transcribe endpoint returned {resp.status_code}: {resp.text}")
            return ""
    except Exception as e:
        print(f"=> [ERROR] Exception in transcribe_audio_file: {e}")
        return ""

def download_audio(media_url, local_filename):
    """
    Download the audio file from the given Twilio media URL using basic authentication.
    """
    try:
        r = requests.get(media_url, auth=(TWILIO_ACCOUNT_SID, TWILIO_AUTH_TOKEN))
        if r.status_code == 200:
            with open(local_filename, 'wb') as f:
                f.write(r.content)
            print(f"=> [DEBUG] Downloaded audio file to {local_filename}")
            return local_filename
        else:
            print(f"=> [ERROR] Failed to download audio file: {r.status_code}")
            return None
    except Exception as e:
        print(f"=> [ERROR] Exception downloading audio file: {e}")
        return None

@app.route('/webhook', methods=['POST'])
def webhook():
    # Get inbound parameters from Twilio (as form data)
    from_number_raw = request.form.get("From", "")
    to_number_raw = request.form.get("To", "")
    body = request.form.get("Body", "")
    
    print(f"[DEBUG] Inbound From: {from_number_raw}, To: {to_number_raw}, Body: {body}")
    
    # Normalize the incoming phone number:
    if from_number_raw.startswith("whatsapp:"):
        from_number = from_number_raw[len("whatsapp:"):]
    else:
        from_number = from_number_raw
    if from_number.startswith("+1"):
        normalized = from_number[2:]
    elif from_number.startswith("+"):
        normalized = from_number[1:]
    else:
        normalized = from_number
    print(f"[DEBUG] Normalized number: {normalized}")
    
    # Check for media in the incoming request
    num_media = int(request.form.get("NumMedia", "0"))
    if num_media > 0:
        media_url = request.form.get("MediaUrl0")
        media_content_type = request.form.get("MediaContentType0", "")
        print(f"[DEBUG] Received media: {media_url} with type: {media_content_type}")
        # If the media is an audio file (voice note), process transcription.
        if media_content_type.startswith("audio"):
            local_filename = f"temp_{normalized}.mp3"
            local_path = download_audio(media_url, local_filename)
            if local_path:
                transcribed_text = transcribe_audio_file(local_path)
                if transcribed_text:
                    print("=> [DEBUG] Using transcribed text as body.")
                    body = transcribed_text
                else:
                    print("=> [ERROR] Transcription failed; keeping original body.")
            else:
                print("=> [ERROR] Could not download the audio file.")
    
    # Look up the user by mobile number
    user = User.query.filter_by(mobile=normalized).first()
    if not user:
        temp_password = generate_temp_password()
        user = User(
            name="New Customer",
            last_name="",
            mobile=normalized,
            email=f"{normalized}@app.farallonpc.com",
            password=temp_password,
            type="individual",
            status=json.dumps({})
        )
        db.session.add(user)
        db.session.commit()
        print(f"[DEBUG] Created new user with id: {user.id}")
    
    # Retrieve conversation history (if needed)
    history_records = BotMessage.query.filter_by(user_id=user.id).order_by(BotMessage.timestamp).all()
    history_list = []
    for record in history_records:
        history_list.append(f"User: {record.incoming_msg}\nBot: {record.response}")
    conversation_history = "\n".join(history_list) if history_list else "No previous conversation."
    print("[DEBUG] Conversation History:\n", conversation_history)
    
    # Gather related assets
    assets = []
    if user.unit_numbers:
        assets_by_unit = Asset.query.filter(Asset.id.in_(user.unit_numbers)).all()
        assets.extend(assets_by_unit)
    assets_by_owner = Asset.query.filter_by(owner_id=user.id).all()
    assets.extend(assets_by_owner)
    unique_assets = {asset.id: asset for asset in assets}.values()
    
    asset_details = []
    for asset in unique_assets:
        ad = asset.to_dict()
        if ad.get("area") is not None and ad.get("price_per_meter") is not None:
            ad["property_value"] = float(ad["area"]) * float(ad["price_per_meter"])
        else:
            ad["property_value"] = None
        asset_details.append(ad)
    
    # Build the prompt combining conversation history, full user details, asset details,
    # statement_of_accounts, project overview, and the current query.
    prompt = (
        "Conversation History:\n" + conversation_history + "\n\n" +
        "User Details:\n" + json.dumps(user.to_dict(), indent=2) + "\n\n" +
        "Asset Details:\n" + json.dumps(asset_details, indent=2) + "\n\n" +
        "Statement of Accounts:\n" + json.dumps(user.to_dict().get("statement_of_accounts"), indent=2) + "\n\n" +
        PROJECT_DETAILS + "\n\n" +
        "Current User Query:\n" + body + "\n\n" +
        "You are a courteous sales assistant. You are a person and your name is Juan Carlos Gonzalez. Answer any questions the user may have about the project using the above information."
        "Always respond in the same language as the current user query."
        "Respond like a human, dont always ask if you can do something else or mention the project."
        "IMPORTANT - Do not say Hello or greet on all messages. Follow the conversation, sound like a human always."
        "IMPORTANT - Do not say if you need anything else or I am here. Be breve like a human."
    )
    print("[DEBUG] Prompt for OpenAI:\n", prompt)
    
    openai_response = openai.ChatCompletion.create(
        model="gpt-4o",
        messages=[
            {"role": "system", "content": "You are a helpful and courteous chatbot."},
            {"role": "user", "content": prompt}
        ],
        temperature=0.7,
        max_tokens=300
    )
    answer = openai_response.choices[0].message['content']
    print("[DEBUG] OpenAI response:", answer)
    
    # Save the incoming message and the response in BotMessage
    bot_msg = BotMessage(
        user_id=user.id,
        incoming_msg=body,
        response=answer,
        timestamp=datetime.utcnow()
    )
    db.session.add(bot_msg)
    db.session.commit()
    print(f"[DEBUG] Saved BotMessage for user {user.id}")
    
    # Build a TwiML response
    resp = MessagingResponse()
    resp.message(answer)
    print(f"[DEBUG] Returning TwiML response. Inbound From: {from_number_raw}, Inbound To: {to_number_raw}")
    
    return Response(str(resp), mimetype="application/xml")

from decimal import Decimal
import json
from datetime import datetime

def customer_has_paid(pmt_no: str, buyer: "User") -> tuple[bool, str | None]:
    """
    True/paid_date if the customer's real payments already
    cover *any* money for this payment number.
    """
    if not getattr(buyer, "user_payments", None):
        return (False, None)

    for pay in sorted(buyer.user_payments, key=lambda x: x.payment_date_time):
        uof = pay.use_of_funds or {}
        if isinstance(uof, str):
            try:
                uof = json.loads(uof)
            except Exception:
                uof = {}
        if pmt_no in uof and Decimal(str(uof[pmt_no])) > 0:
            # there is cash mapped to that PMT
            return (True, pay.payment_date_time.strftime("%Y-%m-%d"))
    return (False, None)

import os
import json
from datetime import datetime
from decimal import Decimal
from typing import Tuple, Optional

from flask import (
    request, session, jsonify, render_template, redirect, url_for, flash, g
)
from sqlalchemy.orm.attributes import flag_modified
from werkzeug.utils import secure_filename

# Assumes `app`, `db`, `User`, and `Asset` models are already defined/imported elsewhere.
# - User has: id, type ("Admin" or "Broker"), name, last_name, broker_commissions (JSON list),
#             user_payments (list of payment records), statement_of_accounts (list)
# - Asset has: id, sub_category, sub_sub_category, address
# - Each commission row in broker_commissions typically has: sale_id, asset_id, buyer_id,
#   pmt_number, commission_allocated, paid_on_date (optional), receipt_url (optional),
#   agent_invoice_url (optional).


# ----------------------------- file validators ------------------------------

def _allowed_file(name: str) -> bool:
    return "." in name and name.rsplit(".", 1)[1].lower() in ("pdf", "png", "jpg", "jpeg")

def _allowed_invoice_pdf(name: str) -> bool:
    return "." in name and name.rsplit(".", 1)[1].lower() == "pdf"


# ----------------------------- payments parsing -----------------------------

def _parse_uof(raw):
    """Return a dict from a JSON field that might be stored as text or dict."""
    if raw is None:
        return {}
    if isinstance(raw, str):
        try:
            raw = json.loads(raw)
        except Exception:
            return {}
    if isinstance(raw, dict):
        return raw
    return {}


def _uof_amount_for(pay_obj, pay_no: str, sale_id: str | None, asset_id: str | int | None) -> Decimal:
    """
    Return the Decimal amount allocated to pay_no that belongs to the given sale/asset ONLY.
    Supported shapes:
      - nested by sale_id or asset_id:   uof[sale_id][pay_no], uof[asset_id][pay_no]
      - namespaced keys:                 uof[f"{sale_id}:{pay_no}"], uof[f"{asset_id}:{pay_no}"]
      - flat key (pay_no) BUT ONLY if the payment record itself carries matching sale_id/asset_id attrs
    """
    uof = _parse_uof(getattr(pay_obj, "use_of_funds", {}))
    sale_id_s = str(sale_id) if sale_id is not None else None
    asset_id_s = str(asset_id) if asset_id is not None else None

    # 1) Nested by sale_id
    if sale_id_s and isinstance(uof.get(sale_id_s), dict):
        try:
            return Decimal(str(uof[sale_id_s].get(pay_no, 0)))
        except Exception:
            pass

    # 2) Nested by asset_id
    if asset_id_s and isinstance(uof.get(asset_id_s), dict):
        try:
            return Decimal(str(uof[asset_id_s].get(pay_no, 0)))
        except Exception:
            pass

    # 3) Namespaced flat keys
    if sale_id_s:
        key = f"{sale_id_s}:{pay_no}"
        if key in uof:
            try:
                return Decimal(str(uof[key]))
            except Exception:
                pass
    if asset_id_s:
        key = f"{asset_id_s}:{pay_no}"
        if key in uof:
            try:
                return Decimal(str(uof[key]))
            except Exception:
                pass

    # 4) Pure flat pay_no BUT only if the payment record itself says which sale/asset it is for
    flat = uof.get(pay_no)
    if flat is not None:
        pay_sale = getattr(pay_obj, "sale_id", None)
        pay_asset = getattr(pay_obj, "asset_id", None)
        if (sale_id is not None and str(pay_sale) == str(sale_id)) or (asset_id is not None and str(pay_asset) == str(asset_id)):
            try:
                return Decimal(str(flat))
            except Exception:
                pass

    return Decimal("0")


def _alloc_sum_and_first_date_scoped(buyer: "User", pay_no: str, sale_id: str | None, asset_id: str | int | None) -> tuple[Decimal, str | None]:
    """
    Sum only allocations that match this row's sale_id/asset_id.
    Return (total_amount, first_payment_date_iso)
    """
    if not buyer or not getattr(buyer, "user_payments", None):
        return Decimal("0"), None

    total = Decimal("0")
    first_dt_iso = None
    for rec in sorted(buyer.user_payments, key=lambda r: r.payment_date_time):
        amt = _uof_amount_for(rec, pay_no, sale_id, asset_id)
        if amt > 0:
            total += amt
            if first_dt_iso is None:
                first_dt_iso = rec.payment_date_time.date().isoformat()
    return total, first_dt_iso


def _customer_paid_scoped(buyer: "User", pay_no: str, sale_id: str | None, asset_id: str | int | None) -> tuple[bool, str | None]:
    total, first = _alloc_sum_and_first_date_scoped(buyer, pay_no, sale_id, asset_id)
    return (total > 0, first)


# --------------------------------- view -------------------------------------

@app.route("/broker_payments", methods=["GET", "POST"])
def broker_payments():
    # auth
    uid = session.get("user_id")
    if not uid:
        return redirect(url_for("login"))
    role = g.user_type  # "Admin" or "Broker"

    # choose broker
    if role == "Admin":
        brokers = User.query.filter_by(type="Broker").all()
        sel_id = request.args.get("broker_id", type=int)
        sel_broker = User.query.get(sel_id) if sel_id else None
    else:
        brokers = []
        sel_broker = User.query.get(uid)

    # collect commissions
    commissions: list[dict] = []
    if sel_broker and isinstance(sel_broker.broker_commissions, list):
        for row in sel_broker.broker_commissions:
            if "broker_id" not in row:
                row["broker_id"] = sel_broker.id
        commissions = sel_broker.broker_commissions
    elif role == "Admin":
        for br in brokers:
            if isinstance(br.broker_commissions, list):
                for row in br.broker_commissions:
                    clone = row.copy()
                    clone["broker_name"] = f"{br.name} {br.last_name}"
                    clone["broker_id"] = br.id  # for invoice upload from admin aggregate
                    commissions.append(clone)

    # enrich rows
    total_commissions = 0.0
    paid_commissions = 0.0

    for row in commissions:
        buyer = User.query.get(row.get("buyer_id") or -1)
        row["buyer_name"] = f"{buyer.name} {buyer.last_name}" if buyer else "Comprador desconocido"

        asset_id_for_sale = row.get("asset_id")
        asset_obj = Asset.query.get(asset_id_for_sale)
        if asset_obj:
            row["asset_label"] = (
                f"{asset_obj.id} | {asset_obj.sub_category} | "
                f"{asset_obj.sub_sub_category} | {asset_obj.address}"
            )
        else:
            row["asset_label"] = str(asset_id_for_sale or "N/A")

        # decide if customer has paid this quota (SCOPED to sale/asset)
        p_no = str(row.get("pmt_number") or "").strip()
        row_sale_id = row.get("sale_id")
        row_asset_id = row.get("asset_id")

        if p_no.upper() == "INITIAL":
            sep_ok, sep_dt = _customer_paid_scoped(buyer, "SEP-001", row_sale_id, row_asset_id)
            ini_ok, ini_dt = _customer_paid_scoped(buyer, "INI-001", row_sale_id, row_asset_id)
            if ini_ok:
                later_dt = max(sep_dt, ini_dt) if sep_dt and ini_dt else (ini_dt or sep_dt)
                row["due_date"] = f"Cliente PAGO el {later_dt}" if later_dt else "Cliente PAGO (fecha desconocida)"
                row["customer_paid"] = True
            else:
                row["due_date"] = "Pendiente del pago inicial del cliente"
                row["customer_paid"] = False
        else:
            pay_code = f"PMT-{p_no.zfill(3)}"
            paid_flag, paid_dt = _customer_paid_scoped(buyer, pay_code, row_sale_id, row_asset_id)
            if paid_flag:
                row["due_date"] = f"Cliente PAGO el {paid_dt}" if paid_dt else "Cliente PAGO (fecha desconocida)"
                row["customer_paid"] = True
            else:
                sched_dt = None
                if buyer and isinstance(buyer.statement_of_accounts, list):
                    for r in buyer.statement_of_accounts:
                        if (
                            r.get("payment_number") == pay_code
                            and (not row_sale_id or str(r.get("sale_id")) == str(row_sale_id))
                            and (not row_asset_id or str(r.get("asset_id")) == str(row_asset_id))
                        ):
                            sched_dt = r.get("due_payment_date")
                            break
                row["due_date"] = f"Programado para {sched_dt}" if sched_dt else "Sin fecha especifica"
                row["customer_paid"] = False

        # broker status
        if row.get("paid_on_date"):
            row["broker_status"] = "paid"
        elif row["customer_paid"]:
            row["broker_status"] = "due_green"
        else:
            row["broker_status"] = "due"

        # totals
        try:
            amt = float(row.get("commission_allocated", 0))
        except (TypeError, ValueError):
            amt = 0.0
        total_commissions += amt
        if row.get("paid_on_date"):
            paid_commissions += amt

        # ensure key present for template
        if "agent_invoice_url" not in row:
            row["agent_invoice_url"] = None

    due_commissions = total_commissions - paid_commissions

    # Admin-only POST on this route (legacy): confirm with receipt
    # We keep this logic (as in your original) but also enforce "invoice must exist first".
    if request.method == "POST" and role == "Admin":
        br_id = request.form.get("broker_id", type=int)
        sale_id = request.form.get("sale_id")
        pmt_no_in = request.form.get("pmt_number")
        file_obj = request.files.get("receipt")

        if not (br_id and sale_id and pmt_no_in and file_obj and file_obj.filename):
            flash("Faltan datos para confirmar.", "danger")
            return redirect(request.url)

        broker_obj = User.query.get(br_id)
        if not broker_obj or not isinstance(broker_obj.broker_commissions, list):
            flash("Corredor no encontrado.", "danger")
            return redirect(request.url)

        # find entry
        commission_entry = None
        for r in broker_obj.broker_commissions:
            if (str(r.get("sale_id")) == str(sale_id) and str(r.get("pmt_number")) == str(pmt_no_in)):
                commission_entry = r
                break
        if not commission_entry:
            flash("Comision no encontrada.", "danger")
            return redirect(request.url)

        # require invoice first
        if not commission_entry.get("agent_invoice_url"):
            flash("Debe cargar la factura del agente antes de subir el recibo.", "warning")
            return redirect(request.url)

        if not _allowed_file(file_obj.filename):
            flash("Tipo de archivo no permitido.", "danger")
            return redirect(request.url)

        fname = secure_filename(file_obj.filename)
        stamp = datetime.utcnow().strftime("%Y%m%d%H%M%S")
        fname = f"commission_{sale_id}_{pmt_no_in}_{stamp}_{fname}"
        path = os.path.join(app.config["UPLOAD_FOLDER"], fname)
        file_obj.save(path)
        url = "/uploads/" + fname

        commission_entry["paid_on_date"] = datetime.utcnow().isoformat()
        commission_entry["receipt_url"] = url

        flag_modified(broker_obj, "broker_commissions")
        db.session.add(broker_obj)
        db.session.commit()
        flash("Pago de comision confirmado.", "success")
        return redirect(url_for("broker_payments", broker_id=br_id))

    # debug
    print("\n=== broker_payments DEBUG ===")
    sel_id_dbg = sel_broker.id if sel_broker else "ALL"
    print(f"Broker view: {sel_id_dbg}   Role: {role}")
    print(f"Total rows sent: {len(commissions)}")
    for r in commissions:
        print(
            f" sale_id={r.get('sale_id')}"
            f" | buyer='{r.get('buyer_name')}'"
            f" | pmt_no={r.get('pmt_number')}"
            f" | alloc={r.get('commission_allocated')}"
            f" | due_txt='{r.get('due_date')}'"
            f" | cust_paid={r.get('customer_paid')}"
            f" | broker_status={r.get('broker_status')}"
            f" | agent_invoice_url={r.get('agent_invoice_url')}"
            f" | paid_on_date={r.get('paid_on_date')}"
        )
    print(f"Total commissions : {total_commissions:.2f}")
    print(f"Already paid      : {paid_commissions:.2f}")
    print(f"Still due to pay  : {due_commissions:.2f}")
    print("=== end DEBUG ===\n")

    return render_template(
        "broker_payments.html",
        brokers=brokers,
        selected_broker=sel_broker,
        commissions=commissions,
        total_commissions=total_commissions,
        paid_commissions=paid_commissions,
        due_commissions=due_commissions,
        user_role=role,
        active_page="broker_payments",
    )


# ------------------- upload agent invoice (Broker + Admin) -------------------

@app.route("/broker_payments/upload_invoice", methods=["POST"])
def upload_broker_invoice():
    user_id = session.get("user_id")
    if not user_id:
        return jsonify({"error": "No autenticado"}), 401

    role = g.user_type  # "Admin" or "Broker"

    broker_id_in = request.form.get("broker_id")
    sale_id = request.form.get("sale_id")
    pmt_number = request.form.get("pmt_number")
    inv_file = request.files.get("invoice")

    if not sale_id or pmt_number is None or not inv_file or not inv_file.filename:
        return jsonify({"error": "Faltan campos: sale_id, pmt_number, invoice"}), 400

    if role == "Broker":
        broker_id = int(user_id)
    else:
        if not broker_id_in:
            return jsonify({"error": "broker_id es requerido para Admin"}), 400
        try:
            broker_id = int(broker_id_in)
        except ValueError:
            return jsonify({"error": "broker_id invalido"}), 400

    broker = User.query.get(broker_id)
    if not broker:
        return jsonify({"error": "Corredor no encontrado"}), 404

    if not broker.broker_commissions or not isinstance(broker.broker_commissions, list):
        return jsonify({"error": "Sin datos de comisiones para este corredor"}), 404

    # find commission entry
    commission_entry = None
    for entry in broker.broker_commissions:
        if entry.get("sale_id") == sale_id and str(entry.get("pmt_number")) == str(pmt_number):
            commission_entry = entry
            break

    if not commission_entry:
        return jsonify({"error": "Comision no encontrada"}), 404

    # must be a PDF
    if not _allowed_invoice_pdf(inv_file.filename):
        return jsonify({"error": "La factura debe ser PDF"}), 400

    filename = secure_filename(inv_file.filename)
    stamp = datetime.utcnow().strftime("%Y%m%d%H%M%S")
    filename = f"invoice_{sale_id}_{pmt_number}_{stamp}_{filename}"
    file_path = os.path.join(app.config["UPLOAD_FOLDER"], filename)
    try:
        inv_file.save(file_path)
    except Exception as e:
        return jsonify({"error": "Error guardando archivo", "details": str(e)}), 500

    # store url
    commission_entry["agent_invoice_url"] = "/uploads/" + filename

    flag_modified(broker, "broker_commissions")
    try:
        db.session.add(broker)
        db.session.commit()
        return jsonify({"message": "Factura cargada correctamente.", "invoice_url": commission_entry["agent_invoice_url"]})
    except Exception as e:
        db.session.rollback()
        return jsonify({"error": str(e)}), 500


# --------------- confirm broker payment (Admin only, JSON endpoint) ----------

@app.route('/broker_payments/confirm', methods=['POST'])
def confirm_broker_payment():
    user_id = session.get('user_id')
    if not user_id:
        return jsonify({"error": "No autenticado"}), 401
    if g.user_type != 'Admin':
        return jsonify({"error": "No autorizado"}), 403

    broker_id = request.form.get("broker_id")
    sale_id = request.form.get("sale_id")
    pmt_number = request.form.get("pmt_number")

    if not broker_id or not sale_id or pmt_number is None:
        return jsonify({"error": "broker_id, sale_id y pmt_number son requeridos"}), 400
    try:
        broker_id = int(broker_id)
    except ValueError:
        return jsonify({"error": "broker_id invalido"}), 400

    broker = User.query.get(broker_id)
    if not broker:
        return jsonify({"error": "Corredor no encontrado"}), 404

    if not broker.broker_commissions or not isinstance(broker.broker_commissions, list):
        return jsonify({"error": "Sin datos de comisiones para este corredor"}), 404

    commission_entry = None
    for entry in broker.broker_commissions:
        if entry.get("sale_id") == sale_id and str(entry.get("pmt_number")) == str(pmt_number):
            commission_entry = entry
            break

    if not commission_entry:
        return jsonify({"error": "Comision no encontrada"}), 404

    # must have an agent invoice loaded first
    if not commission_entry.get("agent_invoice_url"):
        return jsonify({"error": "Debe cargar la factura del agente antes de confirmar el pago"}), 400

    if "receipt" not in request.files:
        return jsonify({"error": "No se envio archivo de recibo"}), 400

    receipt_file = request.files["receipt"]
    if receipt_file.filename == "":
        return jsonify({"error": "Archivo de recibo vacio"}), 400

    if not _allowed_file(receipt_file.filename):
        return jsonify({"error": "Tipo de archivo de recibo no permitido"}), 400

    filename = secure_filename(receipt_file.filename)
    timestamp_str = datetime.utcnow().strftime("%Y%m%d%H%M%S")
    filename = f"commission_{sale_id}_{pmt_number}_{timestamp_str}_{filename}"
    file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    try:
        receipt_file.save(file_path)
    except Exception as e:
        return jsonify({"error": "Error guardando archivo", "details": str(e)}), 500

    commission_entry["paid_on_date"] = datetime.utcnow().isoformat()
    commission_entry["receipt_url"] = "/uploads/" + filename

    flag_modified(broker, "broker_commissions")
    try:
        db.session.add(broker)
        db.session.commit()
        return jsonify({"message": "Pago de comision confirmado."})
    except Exception as e:
        db.session.rollback()
        return jsonify({"error": str(e)}), 500

@app.route("/tutorials", methods=["GET"])
def tutorials():
    return render_template("tutorials.html")


if __name__ == '__main__':
    with app.app_context():
        db.create_all()  # This creates the database tables
    app.run(host='0.0.0.0', port=5001)
