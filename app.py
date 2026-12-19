import os
import re
import math
import base64
import hashlib
import io
import json
import secrets
from zipfile import BadZipFile
from decimal import Decimal, InvalidOperation
from threading import Lock
import urllib.error
import urllib.request
from sqlalchemy import inspect, text, or_
from datetime import datetime, timedelta
import datetime as dt
from zoneinfo import ZoneInfo
from functools import wraps
from types import SimpleNamespace

import pandas as pd
from openpyxl import load_workbook
from flask import Flask, render_template, request, redirect, url_for, session, flash, jsonify, g, has_request_context, get_template_attribute, send_file
from flask_sqlalchemy import SQLAlchemy
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
from closing_feature import SLOTS as CLOSING_SLOTS, parse_billing, parse_so, calculate
import time

BASE_DIR = os.path.abspath(os.path.dirname(__file__))
app = Flask(__name__)
app.secret_key = os.environ.get('SECRET_KEY', 'change-me-in-production')
app.config['SQLALCHEMY_DATABASE_URI'] = os.environ.get(
    'DATABASE_URL', 'sqlite:///' + os.path.join(BASE_DIR, 'sales.db')
).replace('postgres://', 'postgresql://', 1)
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
# Keep pooled PostgreSQL connections healthy on Render. pool_pre_ping checks a
# connection before SQLAlchemy reuses it, while pool_recycle avoids keeping
# long-lived SSL connections around indefinitely. These options are harmless
# for the local SQLite fallback as well.
app.config['SQLALCHEMY_ENGINE_OPTIONS'] = {
    'pool_pre_ping': True,
    'pool_recycle': 300,
}
app.config['MAX_CONTENT_LENGTH'] = 30 * 1024 * 1024
app.config['PERMANENT_SESSION_LIFETIME'] = timedelta(days=30)

db = SQLAlchemy(app)

# Billing mapping agreed for the dashboard.
DEVICE_GROUPS = {'mobile phones', 'tablet'}
MAC_GROUPS = {'computer'}
ACC_GROUPS = {'audio', 'computer accessories', 'mobile accessories', 'tablets accessories', 'wearable'}
# QVO compares pre-tax Billing.nett_amount with the tax-exclusive target.
QVO_TARGET_WITH_TAX = 50_000_000
QVO_THRESHOLD = QVO_TARGET_WITH_TAX / 1.11


def qvo_display_amount(value_no_tax, basis):
    """QVO billing is stored without PPN; convert only for display."""
    amount = float(value_no_tax or 0)
    return amount if basis == 'non_ppn' else amount * 1.11


def qvo_display_row(row, basis):
    display = dict(row)
    for key in ('sales_mtd', 'gap', 'avg_sales', 'recent_avg', 'projection', 'daily_needed',
                'pending', 'gap_after_pending', 'no_do_pending'):
        if key in display and display[key] is not None:
            display[key] = qvo_display_amount(display[key], basis)
    if 'history' in display:
        display['history'] = [
            dict(item, sales=qvo_display_amount(item['sales'], basis))
            for item in display['history']
        ]
    return display
WEEK_PCTS = {1: 0.75, 2: 0.90, 3: 1.00, 4: 1.00}
WEEK_END_DAY = {1: 7, 2: 14, 3: 21, 4: 31}
WEEK_START_DAY = {1: 1, 2: 8, 3: 15, 4: 22}
BO_TARGET_PER_SALESMAN = 25
# Dealer yang selalu tampil paling atas (dalam kategori/target yang sama) di Program Loyalty.
# 10028000 = PT SINAR ARTHA MAHAMAKMUR, 10028005 = PT UNIVERSAL GLOBAL SEJAHTERA
LOYALTY_PRIORITY_BPS = ['10028000', '10028005']

# Public Viewer is intentionally limited to these depots.
# Admin continues to see every depot available in Monthly Target / Billing.
VIEWER_ALLOWED_DEPOS = ['Cempaka', 'Serang', 'Cilegon']

# Only these email addresses can request an OTP and open the Stock page.
STOCK_ALLOWED_EMAILS = {
    'fanny.lolowang@erajaya.com',
    'isroudin.01@erajaya.com',
    'rafhyski.alhasan@erajaya.com',
    'zefanya.simorangkir@erajaya.com',
    'khaedarusman.01@erajaya.com',
    'benediktus.kristianto@erajaya.com',
}
STOCK_TIMEZONE = ZoneInfo('Asia/Jakarta')
STOCK_DEPOTS = [
    ('Cempaka', 'TAM DC CEMPAKA MAS'),
    ('Cilegon', 'TAM DC CILEGON'),
    ('Roxy', 'TAM DC ROXY'),
    ('Serang', 'TAM DC SERANG'),
    ('Tangerang', 'TAM DC TANGERANG'),
]

# Urutan tampilan salesman saja. Tim Apple tiap bulan dibaca dari Target Master
# (lihat apple_team_for / known_apple_salesmen); nama baru di Target Master
# otomatis ikut dan tampil setelah daftar ini (urut abjad).
SALESMAN_ORDER = [
    'Andy Varandy',
    'Michael Serafin Sidik',
    'Muhamad Fajri',
    'Edi Suyitno',
    'Zefanya Septania Simorangkir',
    'Edi Purnomo',
    'Rafhyski Alhasan',
    'Ikmah Novtianingrum',
    'Khaedarusman',
]

# Depo area TSH (Cempaka, Serang, Cilegon) dan struktur incentive berdasarkan depo.
AREA_DEPOS = ('Cempaka', 'Serang', 'Cilegon')
AREA_TSH = 'Benediktus Bayu Dwi Kristianto'
INCENTIVE_ASH_BY_DEPO = {
    'Cempaka': 'Fanny Anggraeni Lolowang',
    'Serang': 'Isroudin', 'Cilegon': 'Isroudin',
    'Roxy': 'Andika Polindira',
    'Tangerang': 'Miyarni',
}
INCENTIVE_TSH_BY_DEPO = {
    'Cempaka': AREA_TSH, 'Serang': AREA_TSH, 'Cilegon': AREA_TSH,
    'Roxy': 'Frenky Sidarta Hidayat', 'Tangerang': 'Frenky Sidarta Hidayat',
}
INCENTIVE_LOB = 'Aditya Saputra'

LOYALTY_TARGETS = {
    'CROWN': 5_000_000_000,
    'DIAMOND': 2_000_000_000,
    'PLATINUM': 1_000_000_000,
    'GOLD': 500_000_000,
    'SILVER': 350_000_000,
    'BRONZE': 50_000_000,
}

LOYALTY_REWARDS = {
    'CROWN': (.01, .009),
    'DIAMOND': (.01, .006),
    'PLATINUM': (.01, .004),
    'GOLD': (.0075, .0035),
    'SILVER': (.005, .0035),
    'BRONZE': (.005, None),
}

# Requested one-time Program mappings. Each BP is checked against Billing and
# Monthly Target before it is persisted; an unverified candidate is left out.
PROGRAM_GROUP_SEEDS = (
    ('legacy:10002175', 'PT BUMI ASIA JAYA', '10002175', 'Cempaka', 'Rafhyski Alhasan', 'CROWN', (
        ('10002175', 'PT BUMI ASIA JAYA', 'Cempaka'),
        ('10070968', 'PT BUMI ASIA JAYA', 'Roxy'),
        ('10070986', 'PT BUMI ASIA JAYA', 'Tangerang'),
    )),
    ('requested:satutempat', 'PT SATUTEMPAT IDEAL GEMILANG', '10045828', 'Cempaka', 'Rafhyski Alhasan', 'CROWN', (
        ('10045828', 'PT SATUTEMPAT IDEAL GEMILANG', 'Cempaka'),
        ('10004507', 'PT DISTRIBUTOR GADGET INDONESIA', 'Roxy'),
        ('10071615', 'PT DISTRIBUTOR GADGET INDONESIA', 'Tangerang'),
    )),
)

PPG_PAA_INITIAL_PARTICIPANTS = (
    ('10002175', 'PT BUMI ASIA JAYA', 'Cempaka', 'PPG', 500_000_000),
    ('10002353', 'PT GUDANG DIGITAL KOMERSIAL', 'Cempaka', 'PPG', 500_000_000),
    ('10005878', 'PT TUJUH BINTANG SINAR DUNIA', 'Cempaka', 'PPG', 500_000_000),
    ('10028000', 'PT SINAR ARTHA MAHAMAKMUR', 'Cempaka', 'PPG', 500_000_000),
    ('10028005', 'PT UNIVERSAL GLOBAL SEJAHTERA', 'Cempaka', 'PAA + PPG', 2_000_000_000),
    ('10034388', 'PT INDO MITRA SENTOSA', 'Cempaka', 'PPG', 500_000_000),
    ('10034424', 'PT LESTARI JAYA ELEKTRIK', 'Cempaka', 'PPG', 500_000_000),
    ('10038759', 'PT. REJEKI PAHALA MANDIRI', 'Cempaka', 'PPG', 500_000_000),
    ('10045828', 'PT. SATUTEMPAT IDEAL GEMILANG', 'Cempaka', 'PPG', 500_000_000),
    ('10066523', 'PT. MANSION BINTANG ELEKTRO', 'Cempaka', 'PPG', 500_000_000),
    ('10080178', 'PT DDD JAYA BERSAMA', 'Cempaka', 'PPG', 500_000_000),
    ('10072814', 'PT. DIGITAL KOMUNIKASI PINTAR', 'Cempaka', 'PPG', 500_000_000),
    ('10082481', 'CV AZ ZAHRA CELLULAR', 'Cilegon', 'PPG', 500_000_000),
)
PPG_PAA_DEPOT_ORDER = ('Cempaka', 'Serang', 'Cilegon')
PPG_PAA_PROGRAM_TYPES = ('PPG', 'PAA', 'PAA + PPG')

# Program Loyalty master supplied by the business team for Cempaka.
# Dealer/depo/salesman labels are resolved from Monthly Target by BP so an
# updated target master remains the single source for ownership metadata.
LOYALTY_CEMPAKA_BP = {
    '10028000': 'CROWN', '10072814': 'DIAMOND', '10028005': 'CROWN',
    '10002175': 'CROWN', '10002353': 'GOLD', '10005878': 'GOLD',
    '10082147': 'SILVER', '10045600': 'BRONZE', '10003006': 'BRONZE',
    '10066523': 'GOLD', '10044035': 'BRONZE', '10056785': 'BRONZE',
    '10080178': 'SILVER', '10006541': 'BRONZE', '10004520': 'BRONZE',
    '10073725': 'BRONZE', '10054986': 'SILVER', '10000677': 'BRONZE',
    '10005697': 'BRONZE', '10038759': 'GOLD', '10028075': 'BRONZE',
    '10027998': 'DIAMOND', '10034424': 'GOLD', '10034388': 'GOLD',
}


# Struktur incentive cadangan untuk bulan yang belum punya Target Master.
# Bulan dengan Target Master memakai incentive_org(month) (berdasarkan depo).
INCENTIVE_ORG = {
    'SC': {
        'Zefanya Septania Simorangkir': ['Zefanya Septania Simorangkir'],
        'Rafhyski Alhasan': ['Rafhyski Alhasan'],
        # Ikmah's incentive combines Serang + Cilegon because both depots belong
        # to the same SC coverage.
        'Ikmah Novtianingrum': ['Ikmah Novtianingrum'],
        'Andy Varandy': ['Andy Varandy'],
        'Michael Serafin Sidik': ['Michael Serafin Sidik'],
        'Muhamad Fajri': ['Muhamad Fajri'],
        'Edi Suyitno': ['Edi Suyitno'],
        'Edi Purnomo': ['Edi Purnomo'],
    },
    'ASH': {
        'Fanny Anggraeni Lolowang': [
            'Zefanya Septania Simorangkir',
            'Rafhyski Alhasan',
        ],
        'Isroudin': [
            'Ikmah Novtianingrum',
        ],
        'Andika Polindira': [
            'Andy Varandy',
            'Michael Serafin Sidik',
        ],
        'Miyarni': [
            'Muhamad Fajri',
            'Edi Suyitno',
            'Edi Purnomo',
        ],
    },
    'TSH': {
        'Benediktus Bayu Dwi Kristianto': [
            'Zefanya Septania Simorangkir',
            'Rafhyski Alhasan',
            'Ikmah Novtianingrum',
        ],
        'Frenky Sidarta Hidayat': [
            'Andy Varandy',
            'Michael Serafin Sidik',
            'Muhamad Fajri',
            'Edi Suyitno',
            'Edi Purnomo',
        ],
    },
    'LOB': {
        'Aditya Saputra': [
            'Zefanya Septania Simorangkir',
            'Rafhyski Alhasan',
            'Ikmah Novtianingrum',
            'Andy Varandy',
            'Michael Serafin Sidik',
            'Muhamad Fajri',
            'Edi Suyitno',
            'Edi Purnomo',
        ],
    },
}

INCENTIVE_SCHEME = {
    'SC': {
        'max': 5_000_000,
        'speed_each': 312_500,
        'sku_each': 250_000,
        'qvo': 1_250_000,
        'revenue': {'Device': 1_050_000, 'Macbook': 150_000, 'ACC': 300_000},
    },
    'ASH': {
        'max': 7_000_000,
        'speed_each': 437_500,
        'sku_each': 350_000,
        'qvo': 2_100_000,
        'revenue': {'Device': 1_225_000, 'Macbook': 175_000, 'ACC': 350_000},
    },
    'TSH': {
        'max': 8_500_000,
        'speed_each': 531_250,
        'sku_each': 425_000,
        'qvo': 2_975_000,
        'revenue': {'Device': 1_190_000, 'Macbook': 170_000, 'ACC': 340_000},
    },
    'LOB': {
        'max': 12_000_000,
        'speed_each': 600_000,
        'sku_each': 750_000,
        'qvo': 4_200_000,
        # LOB Apple revenue incentive does not have a separate Mac parameter.
        'revenue': {'Device': 1_800_000, 'ACC': 600_000},
    },
}

# SKU penetration targets use the recipient's total BO target at every level.
INCENTIVE_SKU_PCTS = {'2-3': 0.50, '4-6': 0.25, '7-10': 0.19, '>10': 0.06}


# Indonesia national public holidays for 2026.
# Time Gone rule requested: Sunday and national public holidays are not working days.
# Cuti bersama is intentionally NOT excluded unless you later decide to treat it as a non-working day.
NATIONAL_HOLIDAYS_2026 = {
    '2026-01-01',  # New Year
    '2026-01-16',  # Isra Mikraj
    '2026-02-17',  # Chinese New Year
    '2026-03-19',  # Nyepi
    '2026-03-21',  # Idul Fitri
    '2026-03-22',  # Idul Fitri (Sunday anyway)
    '2026-04-03',  # Good Friday
    '2026-04-05',  # Easter (Sunday anyway)
    '2026-05-01',  # Labour Day
    '2026-05-14',  # Ascension Day
    '2026-05-27',  # Idul Adha
    '2026-05-31',  # Vesak (Sunday anyway)
    '2026-06-01',  # Pancasila Day
    '2026-06-16',  # Islamic New Year
    '2026-08-17',  # Independence Day
    '2026-08-25',  # Prophet Muhammad's Birthday
    '2026-12-25',  # Christmas
}


def is_working_day(day):
    """Working day = Monday-Saturday, excluding national public holidays."""
    if day.weekday() == 6:  # Sunday
        return False
    return day.isoformat() not in NATIONAL_HOLIDAYS_2026


def working_day_progress(start, end, as_of):
    """
    Returns elapsed working days, total working days, and Time Gone %.
    as_of is normally latest billing date in the active filter scope.
    """
    total = 0
    elapsed = 0
    cur = start
    capped = min(max(as_of or start, start), end)

    while cur <= end:
        if is_working_day(cur):
            total += 1
            if cur <= capped:
                elapsed += 1
        cur += dt.timedelta(days=1)

    pct = (elapsed / total * 100) if total else 0
    return elapsed, total, pct

# Canonical display names and aliases from Billing Detail.
SALESMAN_ALIASES = {
    'zefanya septania simorangkir': 'Zefanya Septania Simorangkir',
    'rafhyski alhasan': 'Rafhyski Alhasan',
    'ikmah novtianingrum': 'Ikmah Novtianingrum',
    'michael serafin sidik': 'Michael Serafin Sidik',
    'michael serafin sidik deactive': 'Michael Serafin Sidik',
    'andy varandy': 'Andy Varandy',
    'andy varandy deactive': 'Andy Varandy',
    'edi purnomo': 'Edi Purnomo',
    'edi suyitno': 'Edi Suyitno',
    'muhamad fajri': 'Muhamad Fajri',
    'muhamad fajri deactive': 'Muhamad Fajri',
    'khaedarusman': 'Khaedarusman',
}

# Fallback only when a BP is not found in Monthly Target. Ikmah intentionally has no
# fallback because Serang/Cilegon must be distinguished by BP from the monthly target.
SALESMAN_DEPO_FALLBACK = {
    'Zefanya Septania Simorangkir': 'Cempaka',
    'Rafhyski Alhasan': 'Cempaka',
    'Michael Serafin Sidik': 'Roxy',
    'Andy Varandy': 'Roxy',
    'Edi Purnomo': 'Tangerang',
    'Edi Suyitno': 'Tangerang',
    'Muhamad Fajri': 'Tangerang',
}

COLOR_WORDS = {
    'black','white','blue','green','red','yellow','purple','pink','orange','gray','grey','silver','gold','starlight',
    'midnight','natural','titanium','desert','graphite','space','rose','coral','teal','ultramarine','indigo','lavender',
    'navy','beige','brown','cream','mint','cyan','magenta','violet','jetblack','cosmic','sky','light','dark',
    'sage','mist','deep','stone'
}

# Colour abbreviations that appear in Billing Detail article descriptions.
TABLET_COLOR_CODES = {'SB', 'SIL'}
MAC_COLOR_CODES = {'MDN', 'STL', 'SLV', 'SKY', 'SB', 'SL', 'BLS', 'CIT', 'IND'}
WATCH_COLOR_CODES = {'JB', 'SG', 'ST', 'MI', 'BK'}

# Multi-word marketing colour names found in accessories.
ACC_COLOR_PHRASES = {
    'RAPID RED',
    'BOLT BLACK',
    'SURGE STONE',
    'NITRO NAVY',
}


class User(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(80), unique=True, nullable=False)
    password_hash = db.Column(db.String(255), nullable=False)
    role = db.Column(db.String(20), nullable=False, default='viewer')


# Legacy manual target table is retained so upgrading does not break an existing DB.
class Target(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    month = db.Column(db.String(7), nullable=False)
    salesman = db.Column(db.String(160), nullable=False)
    device_target = db.Column(db.Float, default=0)
    macbook_target = db.Column(db.Float, default=0)
    acc_target = db.Column(db.Float, default=0)
    bo_target = db.Column(db.Integer, default=25)
    __table_args__ = (db.UniqueConstraint('month','salesman', name='uq_target_month_salesman'),)


class MonthlyTarget(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    month = db.Column(db.String(7), nullable=False, index=True)
    depo = db.Column(db.String(80), nullable=False, index=True)
    bp = db.Column(db.String(80), nullable=False, index=True)
    dealer = db.Column(db.String(255), nullable=False)
    salesman = db.Column(db.String(160), nullable=False, index=True)
    device_target = db.Column(db.Float, default=0)
    macbook_target = db.Column(db.Float, default=0)
    acc_target = db.Column(db.Float, default=0)
    bo_target = db.Column(db.Integer, default=1)
    qvo_target = db.Column(db.Integer, default=1)
    __table_args__ = (db.UniqueConstraint('month','bp', name='uq_monthly_target_month_bp'),)


class DealerAssignment(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    month = db.Column(db.String(7), nullable=False, index=True)
    bp = db.Column(db.String(80), nullable=False, index=True)
    dealer = db.Column(db.String(255), nullable=False)
    salesman = db.Column(db.String(160), nullable=False, index=True)
    depo = db.Column(db.String(80), nullable=False, index=True)
    valid_from = db.Column(db.Date, nullable=False)
    valid_to = db.Column(db.Date, nullable=False)
    __table_args__ = (
        db.UniqueConstraint('month', 'bp', 'valid_from', name='uq_assignment_start'),
        db.CheckConstraint('valid_from <= valid_to', name='ck_assignment_dates'),
    )


class ProgramGroup(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    seed_key = db.Column(db.String(100), unique=True)
    display_name = db.Column(db.String(255), nullable=False)
    representative_bp = db.Column(db.String(80), nullable=False)
    display_depo = db.Column(db.String(80), nullable=False)
    pic_salesman = db.Column(db.String(160), nullable=False)
    category = db.Column(db.String(20), nullable=False)
    active = db.Column(db.Boolean, nullable=False, default=True)
    seed_attempted = db.Column(db.Boolean, nullable=False, default=True)
    members = db.relationship('ProgramGroupMember', backref='group', cascade='all, delete-orphan', lazy='selectin')


class ProgramGroupMember(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    group_id = db.Column(db.Integer, db.ForeignKey('program_group.id'), nullable=False, index=True)
    bp = db.Column(db.String(80), nullable=False, unique=True, index=True)
    dealer_name = db.Column(db.String(255), nullable=False)
    depo = db.Column(db.String(80), nullable=False)
    salesman = db.Column(db.String(160), nullable=False, default='')


class ProgramGroupPeriod(db.Model):
    """Effective monthly Loyalty category and participation for an existing group."""
    id = db.Column(db.Integer, primary_key=True)
    group_id = db.Column(db.Integer, db.ForeignKey('program_group.id'), nullable=False, index=True)
    category = db.Column(db.String(20), nullable=False)
    valid_from = db.Column(db.Date, nullable=False)
    valid_until = db.Column(db.Date)
    active = db.Column(db.Boolean, nullable=False, default=True)
    __table_args__ = (
        db.UniqueConstraint('group_id', 'valid_from', name='uq_program_group_period_start'),
        db.CheckConstraint('valid_until IS NULL OR valid_from <= valid_until',
                           name='ck_program_group_period_dates'),
    )


class ProgramPpgPaaParticipant(db.Model):
    __tablename__ = 'program_ppg_paa_participant'
    id = db.Column(db.Integer, primary_key=True)
    bp_code = db.Column(db.String(80), nullable=False, unique=True, index=True)
    billing_bp_aliases = db.Column(db.String(255), nullable=False, default='')
    dealer_name = db.Column(db.String(255), nullable=False)
    depo = db.Column(db.String(80), nullable=False, index=True)
    program_type = db.Column(db.String(20), nullable=False)
    monthly_target = db.Column(db.Numeric(18, 2), nullable=False)
    valid_from = db.Column(db.Date, nullable=False)
    valid_until = db.Column(db.Date)
    active = db.Column(db.Boolean, nullable=False, default=True)
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    updated_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow, onupdate=datetime.utcnow)


class UploadLog(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    filename = db.Column(db.String(255), nullable=False)
    upload_mode = db.Column(db.String(20), nullable=False, default='routine')
    uploaded_at = db.Column(db.DateTime, default=datetime.utcnow)
    uploaded_by = db.Column(db.String(80))
    rows_read = db.Column(db.Integer, default=0)
    rows_added = db.Column(db.Integer, default=0)


class TargetUploadLog(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    month = db.Column(db.String(7), nullable=False)
    filename = db.Column(db.String(255), nullable=False)
    uploaded_at = db.Column(db.DateTime, default=datetime.utcnow)
    uploaded_by = db.Column(db.String(80))
    rows_read = db.Column(db.Integer, default=0)
    dealers_loaded = db.Column(db.Integer, default=0)


class Billing(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    row_hash = db.Column(db.String(64), unique=True, nullable=False)
    billing_date = db.Column(db.Date, nullable=False, index=True)
    salesman = db.Column(db.String(160), nullable=False, index=True)
    sold_to_code = db.Column(db.String(80), nullable=False, index=True)
    sold_to_name = db.Column(db.String(255), nullable=False)
    item_group = db.Column(db.String(160), nullable=False)
    article = db.Column(db.String(500), nullable=False)
    quantity = db.Column(db.Float, default=0)
    nett_amount = db.Column(db.Float, default=0)
    nett_amount_with_tax = db.Column(db.Float, default=0)
    category = db.Column(db.String(20), nullable=False)
    sku_key = db.Column(db.String(300))
    # Cust.Location dari Billing Detail = depo asal dealer di master customer SAP.
    cust_location = db.Column(db.String(120))
    # Nomor dokumen untuk menu Asisten (kosong untuk data yang diupload sebelum fitur ini).
    so_number = db.Column(db.String(40), index=True)
    billing_document = db.Column(db.String(40), index=True)
    po_customer = db.Column(db.String(80))
    delivery_no = db.Column(db.String(40))
    top_desc = db.Column(db.String(80))


# Tabel PJP lama (plan manual mingguan, Recommended, Carry Over) tidak dipakai lagi.
# Model dipertahankan agar tabel di database tetap utuh dan tidak ada data yang hilang.
class PJPWeeklyPlan(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    month = db.Column(db.String(7), nullable=False, index=True)
    week = db.Column(db.Integer, nullable=False, index=True)
    salesman = db.Column(db.String(160), nullable=False, index=True)
    depot = db.Column(db.String(80), nullable=False, default='Unmapped')
    status = db.Column(db.String(20), nullable=False, default='DRAFT')
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow, nullable=False)
    submitted_at = db.Column(db.DateTime)
    __table_args__ = (db.UniqueConstraint('month', 'week', 'salesman', name='uq_pjp_plan_week_salesman'),)


class PJPPlanItem(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    weekly_plan_id = db.Column(db.Integer, db.ForeignKey('pjp_weekly_plan.id'), nullable=False, index=True)
    plan_date = db.Column(db.Date, nullable=False, index=True)
    bp_code = db.Column(db.String(80), nullable=False, index=True)
    dealer_name = db.Column(db.String(255), nullable=False)
    activity_type = db.Column(db.String(20), nullable=False)
    note = db.Column(db.String(500))
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)


class AppSheetActivity(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    source_uid = db.Column(db.String(160), nullable=False)
    row_hash = db.Column(db.String(64), unique=True, nullable=False)
    activity_date = db.Column(db.Date, nullable=False, index=True)
    salesman = db.Column(db.String(160), nullable=False, index=True)
    bp_code = db.Column(db.String(80), nullable=False, index=True)
    dealer_name = db.Column(db.String(255), nullable=False)
    activity_type = db.Column(db.String(20), nullable=False)
    checkin_at = db.Column(db.DateTime, index=True)
    result = db.Column(db.Text)
    result_note = db.Column(db.Text)
    completed_at = db.Column(db.DateTime)
    duration = db.Column(db.String(40))
    location = db.Column(db.String(160))
    imported_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    __table_args__ = (
        db.Index('ix_app_sheet_activity_salesman_date_bp', 'salesman', 'activity_date', 'bp_code'),
    )


class PJPPlan(db.Model):
    """Plan PJP harian dari file PJP bulanan per depo."""
    id = db.Column(db.Integer, primary_key=True)
    plan_date = db.Column(db.Date, nullable=False, index=True)
    month = db.Column(db.String(7), nullable=False, index=True)
    salesman = db.Column(db.String(160), nullable=False, index=True)
    sales_id = db.Column(db.String(40))
    bp_code = db.Column(db.String(80), nullable=False, index=True)
    dealer_name = db.Column(db.String(255))
    frequency = db.Column(db.String(10))
    uploaded_by = db.Column(db.String(80))
    uploaded_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    __table_args__ = (db.UniqueConstraint('plan_date', 'salesman', 'bp_code', name='uq_pjp_plan_day_sales_bp'),)


class DealerLocation(db.Model):
    """Titik lokasi dealer dari check-in AppSheet semua salesman (semua brand), untuk depo & Maps."""
    id = db.Column(db.Integer, primary_key=True)
    bp_code = db.Column(db.String(80), unique=True, nullable=False, index=True)
    lat = db.Column(db.Float, nullable=False)
    lng = db.Column(db.Float, nullable=False)
    points = db.Column(db.Integer, default=0, nullable=False)
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow, nullable=False)


class PJPLeave(db.Model):
    """Cuti/Sakit/Izin salesman yang diinput Admin (per hari penuh)."""
    id = db.Column(db.Integer, primary_key=True)
    salesman = db.Column(db.String(160), nullable=False, index=True)
    start_date = db.Column(db.Date, nullable=False, index=True)
    end_date = db.Column(db.Date, nullable=False, index=True)
    kind = db.Column(db.String(10), nullable=False)
    note = db.Column(db.String(255))
    created_by = db.Column(db.String(80))
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)


class PJPRecommendationSummary(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    month = db.Column(db.String(7), nullable=False, index=True)
    salesman = db.Column(db.String(160), nullable=False, index=True)
    bp_code = db.Column(db.String(80), nullable=False, index=True)
    dealer_name = db.Column(db.String(255), nullable=False)
    last_order_date = db.Column(db.Date)
    active_months = db.Column(db.Integer, default=0)
    order_days = db.Column(db.Integer, default=0)
    total_revenue = db.Column(db.Float, default=0)
    average_monthly_revenue = db.Column(db.Float, default=0)
    preferred_weekday = db.Column(db.Integer)
    preferred_day_count = db.Column(db.Integer, default=0)
    preferred_strength = db.Column(db.Float, default=0)
    current_revenue = db.Column(db.Float, default=0)
    qvo_gap = db.Column(db.Float, default=0)
    source_latest_date = db.Column(db.Date)
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    __table_args__ = (db.UniqueConstraint('month', 'salesman', 'bp_code', name='uq_pjp_reco_month_sales_bp'),)


class StockSnapshot(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    stock_date = db.Column(db.Date, nullable=False, unique=True, index=True)
    source_name = db.Column(db.String(255), nullable=False)
    uploaded_by = db.Column(db.String(160), nullable=False)
    uploaded_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    source_rows = db.Column(db.Integer, default=0)
    app_rows = db.Column(db.Integer, default=0)


class StockItem(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    snapshot_id = db.Column(db.Integer, db.ForeignKey('stock_snapshot.id'), nullable=False, index=True)
    material = db.Column(db.String(80), nullable=False, index=True)
    description = db.Column(db.String(500), nullable=False, index=True)
    depot = db.Column(db.String(40), nullable=False, index=True)
    quantity = db.Column(db.Float, default=0)
    __table_args__ = (
        db.UniqueConstraint('snapshot_id', 'material', 'depot', name='uq_stock_snapshot_material_depot'),
    )


class PricelistItem(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    category = db.Column(db.String(30), nullable=False, index=True)
    model = db.Column(db.String(500), nullable=False, index=True)
    srp_promo = db.Column(db.Float, default=0)
    stp_promo = db.Column(db.Float, default=0)
    period = db.Column(db.String(100), nullable=False)
    # Harga pembanding periode sebelumnya: NULL = belum ada pembanding, 0 = produk baru.
    prev_srp_promo = db.Column(db.Float, nullable=True)
    prev_stp_promo = db.Column(db.Float, nullable=True)
    sort_order = db.Column(db.Integer, default=0)
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    updated_by = db.Column(db.String(160))
    __table_args__ = (
        db.UniqueConstraint('category', 'model', name='uq_pricelist_category_model'),
    )


class PricelistUploadLog(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    category = db.Column(db.String(30), nullable=False)
    filename = db.Column(db.String(255), nullable=False)
    rows_loaded = db.Column(db.Integer, default=0)
    uploaded_by = db.Column(db.String(160))
    uploaded_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)


def login_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if 'user_id' not in session:
            return redirect(url_for('login'))
        return fn(*args, **kwargs)
    return wrapper


def admin_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if 'user_id' not in session:
            return redirect(url_for('login'))
        user = db.session.get(User, session['user_id'])
        if not user or user.role != 'admin':
            flash('Menu ini hanya untuk Admin.', 'danger')
            return redirect(url_for('dashboard'))
        return fn(*args, **kwargs)
    return wrapper


def stock_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        user_id = session.get('user_id')
        if user_id:
            user = db.session.get(User, user_id)
            if user and user.role == 'admin':
                return fn(*args, **kwargs)
        if not stock_session_is_valid():
            clear_stock_session()
            return redirect(url_for('stock_login', next=request.path))
        return fn(*args, **kwargs)
    return wrapper


def clear_stock_session():
    for key in ('stock_email', 'stock_verified_date', 'stock_session_expires_at', 'stock_user_id'):
        session.pop(key, None)


def stock_session_is_valid():
    email = normalize_text(session.get('stock_email')).lower()
    verified_date = session.get('stock_verified_date')
    expires_raw = session.get('stock_session_expires_at')
    if (email not in STOCK_ALLOWED_EMAILS or not verified_date or not expires_raw
            or 'stock_user_id' not in session
            or session['stock_user_id'] != session.get('user_id')):
        return False
    now = datetime.now(STOCK_TIMEZONE)
    if not 9 <= now.hour < 18 or verified_date != now.date().isoformat():
        return False
    try:
        expires_at = datetime.fromisoformat(expires_raw)
        closing_time = now.replace(hour=18, minute=0, second=0, microsecond=0)
        return expires_at == closing_time and now < expires_at
    except (TypeError, ValueError):
        return False


def stock_actor():
    user_id = session.get('user_id')
    if user_id:
        user = db.session.get(User, user_id)
        if user and user.role == 'admin':
            return f'Admin: {user.username}'
    return normalize_text(session.get('stock_email')).lower()


def is_stock_admin():
    user_id = session.get('user_id')
    user = db.session.get(User, user_id) if user_id else None
    return bool(user and user.role == 'admin')


def stock_admin_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if not is_stock_admin():
            flash('Perbarui stock harian hanya dapat dilakukan oleh Admin.', 'danger')
            return redirect(url_for('stock'))
        return fn(*args, **kwargs)
    return wrapper


def normalize_col(s):
    return re.sub(r'[^a-z0-9]+', ' ', str(s).strip().lower()).strip()


def normalize_text(s):
    return re.sub(r'\s+', ' ', str(s or '').strip())


def canonical_salesman(name):
    clean = normalize_text(name)
    key = clean.lower()
    if key in ('', 'nan', 'none'):
        return ''
    if key in SALESMAN_ALIASES:
        return SALESMAN_ALIASES[key]
    return clean.title()


def canonical_depo(value):
    raw = normalize_text(value)
    key = raw.lower()
    for depo in ('Cempaka', 'Serang', 'Cilegon', 'Roxy', 'Tangerang'):
        if depo.lower() in key:
            return depo
    return raw.title() if raw else 'Unmapped'


def normalize_bp(value):
    if value is None:
        return ''
    s = str(value).strip()
    if s.lower() in ('nan', 'none', ''):
        return ''
    # Excel often exposes BP as 10046783.0; BP must be displayed without .0.
    if re.fullmatch(r'\d+\.0+', s):
        s = s.split('.')[0]
    # Scientific notation fallback for numeric BP cells.
    try:
        if re.fullmatch(r'\d+(?:\.\d+)?[eE][+-]?\d+', s):
            s = format(float(s), '.0f')
    except Exception:
        pass
    return s


BILLING_ALIASES = {
    'billing_date': ['billing date','billingdate','bill date'],
    'billing_document': ['billing document', 'billing document number', 'billing doc'],
    'bill_item_no': ['bill item no', 'billing item no', 'bill item number'],
    'salesman': ['salesman name','salesman','sales person','salesperson name'],
    'sold_to_code': ['sold to party code','sold-to party code','sold to code'],
    'sold_to_name': ['sold to party name','sold-to party name','sold to name'],
    'item_group': ['item group desc','item group description','item group'],
    'article': ['article description','article desc','article'],
    'quantity': ['quantity','qty'],
    # Achievement must use the pre-tax value from Billing Detail.
    'nett_amount': [
        'total net amount no tax', 'total nett amount no tax',
        'net amount no tax', 'nett amount no tax',
        'total net amount without tax', 'total nett amount without tax',
        'net value', 'nett value', 'total net value', 'total nett value',
        'amount', 'total amount', 'net amount', 'nett amount',
    ],
    'nett_amount_with_tax': [
        'total net amount with tax', 'total nett amount with tax',
        'net amount with tax', 'nett amount with tax',
    ],
}

# Kolom opsional: file lama tanpa kolom ini tetap bisa diupload.
OPTIONAL_BILLING_ALIASES = {
    'cust_location': ['cust.location', 'cust location', 'customer location'],
    'brand': ['brand name', 'brand'],
    # Dipakai menu Asisten (No SO, PO, DO, TOP).
    'so_number': ['so number', 'so no', 'sales order', 'sales order number'],
    'po_customer': ['po customer', 'po number', 'customer po'],
    'delivery_no': ['delivery no', 'delivery number', 'do number'],
    'top_desc': ['top description', 'top desc', 'term of payment'],
}

# Depo dealer yang dikenali dari Cust.Location (mis. "TAM DC SERANG").
CUST_LOCATION_DEPOS = ('Cempaka', 'Serang', 'Cilegon', 'Roxy', 'Tangerang')


def depo_from_cust_location(value):
    key = normalize_text(value).lower()
    for depo in CUST_LOCATION_DEPOS:
        if depo.lower() in key:
            return depo
    return None

TARGET_ALIASES = {
    'depo': ['depo', 'depot'],
    'bp': ['bp', 'sold to party code', 'sold to code'],
    'dealer': ['dealer name', 'dealer', 'sold to party name'],
    'salesman': ['sc name', 'salesman name', 'salesman'],
    'device_target': ['device total', 'device target', 'target device'],
    'acc_target': ['acc total', 'accessories total', 'acc target', 'target acc'],
    'macbook_target': ['mac total', 'macbook total', 'mac target', 'target mac'],
    'bo_target': ['target bo', 'bo target'],
    'qvo_target': ['target qvo', 'qvo target'],
}


def map_columns(columns, aliases, label='file'):
    normalized = {normalize_col(c): c for c in columns}
    mapped = {}
    for key, choices in aliases.items():
        for alias in choices:
            if normalize_col(alias) in normalized:
                mapped[key] = normalized[normalize_col(alias)]
                break
    missing = [k for k in aliases if k not in mapped]
    if missing:
        raise ValueError(f'Kolom wajib tidak ditemukan di {label}: ' + ', '.join(missing))
    return mapped


def classify(item_group):
    g = normalize_text(item_group).lower()
    if g in DEVICE_GROUPS:
        return 'Device'
    if g in MAC_GROUPS:
        return 'Macbook'
    if g in ACC_GROUPS:
        return 'ACC'
    return 'Other'


def _normalize_storage_token(token):
    """Normalize 512 GB -> 512GB and 1 tb -> 1TB."""
    m = re.fullmatch(r'(\d+(?:\.\d+)?)\s*(GB|TB)', normalize_text(token), flags=re.I)
    if not m:
        return normalize_text(token)
    return f'{m.group(1)}{m.group(2).upper()}'


def _strip_colour_tokens(text, colour_codes=None):
    """Remove colour words/codes while keeping product/model information."""
    colour_codes = {str(x).upper() for x in (colour_codes or set())}
    tokens = re.split(r'\s+', re.sub(r'[/,_]+', ' ', normalize_text(text)))
    cleaned = []

    for token in tokens:
        bare = token.strip('()[]{}.,')
        if bare.lower() in COLOR_WORDS:
            continue
        if bare.upper() in colour_codes:
            continue
        cleaned.append(_normalize_storage_token(token))

    return re.sub(r'\s+', ' ', ' '.join(cleaned)).strip()


def sku_from_article(article, item_group):
    """
    KPI SKU applies to Device + Macbook + ACC.

    Main rule:
      SKU = model/type + storage; colour differences are ignored.

    Category handling:
    - Mobile Phones / Tablet:
      Keep the model/specification and storage, remove colour names/codes.
      This preserves model markers such as M4/M5 that can appear after storage.
    - Computer / Macbook:
      SKU is Mac family + screen/model size + chip + primary storage.
      RAM/GPU and colour variations do not create another SKU.
    - ACC:
      Keep the product/model description and storage when present,
      while removing colour names/codes. For accessories without storage,
      the colour-free model description itself is the SKU.
    """
    group = normalize_text(item_group).lower()
    s = normalize_text(article)

    if not s or s.lower() in ('nan', 'none'):
        return None

    # DEVICE: Mobile Phones + Tablet.
    if group in DEVICE_GROUPS:
        # iPhone descriptions put the model before storage and the colour after it.
        # Stop at storage so new colour names cannot become part of the SKU.
        if group == 'mobile phones':
            normalized = re.sub(r'\s+', ' ', re.sub(r'[/,_]+', ' ', s)).strip()
            iphone = re.match(
                r'^(IPHONE\s+.+?)\s+(\d+(?:\.\d+)?\s*(?:GB|TB))\b',
                normalized,
                flags=re.I,
            )
            if iphone:
                model = iphone.group(1).upper()
                storage = _normalize_storage_token(iphone.group(2))
                return f'{model} {storage}'

        colour_codes = TABLET_COLOR_CODES if group == 'tablet' else set()
        base = _strip_colour_tokens(s, colour_codes)
        return base.upper() if base else None

    # MACBOOK / COMPUTER.
    if group in MAC_GROUPS:
        normalized = re.sub(r'\s+', ' ', re.sub(r'[/,_]+', ' ', s)).strip()
        upper = normalized.upper()

        # In Billing Detail the final GB/TB capacity is the primary SSD/storage.
        capacities = re.findall(r'\b\d+(?:\.\d+)?\s*(?:GB|TB)\b', normalized, flags=re.I)
        storage = _normalize_storage_token(capacities[-1]) if capacities else ''

        # Model family and display/model size.
        if upper.startswith('MB NEO'):
            model_match = re.match(r'\bMB\s+NEO\s+([0-9.]+)', upper)
            model = f"MB NEO {model_match.group(1)}" if model_match else 'MB NEO'
            chip = ''
        else:
            model_match = re.match(r'\b(MBA|MBP)\s+([0-9.]+)', upper)
            model = (
                f"{model_match.group(1)} {model_match.group(2)}"
                if model_match else upper.split()[0]
            )

            # Examples: M3, M5, M5 Pro, M5 Max.
            chip_match = re.search(r'\bM\d+\b(?:\s+(?:PRO|MAX))?', upper)
            chip = chip_match.group(0) if chip_match else ''

        key = ' '.join(x for x in (model, chip, storage) if x)
        if key:
            return re.sub(r'\s+', ' ', key).strip().upper()

        # Defensive fallback.
        fallback = _strip_colour_tokens(s, MAC_COLOR_CODES)
        return fallback.upper() if fallback else None

    # ACCESSORIES: Audio, Computer Accessories, Mobile Accessories,
    # Tablets Accessories, Wearable.
    if group in ACC_GROUPS:
        cleaned = s.upper()

        # Watch SKU = series/version + case size (sama seperti Type di Power BI).
        # Warna case, material, jenis/warna strap dan ukuran strap (SM/ML)
        # tidak membuat SKU baru. Berlaku umum untuk seri baru, contoh:
        #   APP WATCH S12 42 DB AL OL SB SM GPS  -> APP WATCH 12 42MM
        #   APP WATCH 11 46 JB AL BK SB SM GPS   -> APP WATCH 11 46MM
        #   APP WATCH ULTRA3 49 BK TI BK ALP S   -> APP WATCH ULTRA 3 49MM
        #   APP WATCH ULTRA 2 49 TI ORANGE OB    -> APP WATCH ULTRA 2 49MM
        # Ultra 2/3/4 dan SE tetap SKU terpisah per versi. Format yang tidak
        # cocok pola ini jatuh ke aturan lama di bawah (hapus warna).
        if group == 'wearable':
            watch = re.search(
                r'\bWATCH\s+(ULTRA\s*\d+|SE\s*\d*|S?\s*\d+)\s+(\d{2})(?:\s*MM)?\b',
                cleaned,
                flags=re.I,
            )
            if watch:
                series = re.sub(r'\s+', '', watch.group(1).upper())
                series = re.sub(r'^ULTRA(\d+)$', r'ULTRA \1', series)
                series = re.sub(r'^SE(\d+)$', r'SE \1', series)
                series = re.sub(r'^S(\d+)$', r'\1', series)
                return f'APP WATCH {series} {watch.group(2)}MM'

        # Varian case AirPods "with Wireless Charging Case" (di SAP terpotong
        # jadi "...Cas") tidak membuat SKU baru — sama seperti Type di Power BI.
        # Berlaku umum untuk seri baru, contoh:
        #   APP AirPods 5 with Wireless Charging Cas -> APP AIRPODS 5
        #   APP AirPods 5                            -> APP AIRPODS 5
        cleaned = re.sub(
            r'\s+WITH\s+WIRELESS\s+CHARGING(?:\s+CAS[E]?)?\b\.?',
            ' ',
            cleaned,
            flags=re.I,
        )

        # Remove known multi-word accessory colour names first.
        for phrase in ACC_COLOR_PHRASES:
            cleaned = re.sub(r'\b' + re.escape(phrase) + r'\b', ' ', cleaned, flags=re.I)

        colour_codes = WATCH_COLOR_CODES if group == 'wearable' else set()
        cleaned = _strip_colour_tokens(cleaned, colour_codes)
        return cleaned.upper() if cleaned else None

    return None


# ---------------------------------------------------------------------------
# Warna untuk menu Type Detail. Hanya untuk tampilan: SKU tetap dihitung
# tanpa warna (sku_from_article), jadi SKU Penetration dan insentif tidak berubah.
# ---------------------------------------------------------------------------
COLOR_CODE_NAMES = {
    'MDN': 'Midnight', 'MI': 'Midnight', 'STL': 'Starlight', 'ST': 'Starlight',
    'SLV': 'Silver', 'SL': 'Silver', 'SIL': 'Silver', 'SKY': 'Sky Blue',
    'JB': 'Jet Black', 'BK': 'Black', 'SG': 'Space Grey', 'SB': 'Space Black',
}
WATCH_CASE_MATERIALS = {'AL', 'TI', 'SS', 'ALU', 'STEEL'}


def colour_from_article(article, item_group):
    """Ambil nama warna dari Article Description Billing Detail ('' bila tidak ada)."""
    group = normalize_text(item_group).lower()
    s = normalize_text(article)
    if not s or s.lower() in ('nan', 'none'):
        return ''
    normalized = re.sub(r'\s+', ' ', re.sub(r'[/,_]+', ' ', s)).strip()

    def tidy(words):
        out = []
        for w in words:
            w = w.strip('()[]{}.,-')
            # Unit demo tidak membuat warna baru: "Burgundy Demo" = Burgundy.
            if w.upper() == 'DEMO':
                continue
            if w and w not in out:
                out.append(w)
        return ' '.join(x.title() for x in out)

    # iPhone: warna ada setelah kapasitas, mis. "IPHONE 17 PRO 256GB COSMIC ORANGE".
    if group == 'mobile phones':
        m = re.match(r'^IPHONE\s+.+?\s+\d+(?:\.\d+)?\s*(?:GB|TB)\b(.*)$', normalized, flags=re.I)
        if m:
            words = [w for w in m.group(1).split() if re.fullmatch(r'[A-Za-z]+', w.strip('()[]{}.,-') or '0')]
            return tidy(words)

    # Watch: warna case = kode pertama setelah ukuran case (lewati bahan AL/TI).
    if group == 'wearable':
        m = re.search(r'\bWATCH\s+(?:ULTRA\s*\d+|SE\s*\d*|S?\s*\d+)\s+\d{2}(?:\s*MM)?\s+(.*)$', normalized, flags=re.I)
        if m:
            for token in m.group(1).upper().split():
                if token in WATCH_CASE_MATERIALS:
                    continue
                if token in COLOR_CODE_NAMES:
                    return COLOR_CODE_NAMES[token]
                if token.lower() in COLOR_WORDS:
                    return token.title()
                # Kode warna yang belum dikenal ditampilkan apa adanya (mis. DB).
                return token if re.fullmatch(r'[A-Z]{2,3}', token) else ''
            return ''

    upper = normalized.upper()
    found = []
    if group in ACC_GROUPS:
        for phrase in ACC_COLOR_PHRASES:
            if re.search(r'\b' + re.escape(phrase) + r'\b', upper):
                found.append(phrase.title())
                upper = re.sub(r'\b' + re.escape(phrase) + r'\b', ' ', upper)
    codes = (TABLET_COLOR_CODES if group == 'tablet' else MAC_COLOR_CODES if group in MAC_GROUPS
             else WATCH_COLOR_CODES if group == 'wearable' else set())
    run = []
    for token in upper.split():
        bare = token.strip('()[]{}.,')
        if bare.lower() in COLOR_WORDS:
            run.append(bare.title())
            continue
        if bare in codes:
            # iPad: SB = Space Grey; MacBook/Watch: SB = Space Black.
            run.append('Space Grey' if (group == 'tablet' and bare == 'SB') else COLOR_CODE_NAMES.get(bare, bare))
            continue
        if run:
            found.append(' '.join(run)); run = []
    if run:
        found.append(' '.join(run))
    colour = ' / '.join(dict.fromkeys(found))
    return 'Sky Blue' if colour == 'Sky' else colour


def row_hash(vals):
    raw = '|'.join(str(v) for v in vals)
    return hashlib.sha256(raw.encode('utf-8', errors='ignore')).hexdigest()


def month_range(month):
    start = pd.to_datetime(month + '-01').date()
    end = (pd.Timestamp(start) + pd.offsets.MonthEnd(0)).date()
    return start, end


def to_num(value, default=0):
    if value is None or (isinstance(value, str) and not value.strip()):
        return default
    if isinstance(value, (int, float)) and not pd.isna(value):
        return float(value)
    text_value = normalize_text(value)
    if not text_value or text_value.lower() in ('nan', 'none', '-'):
        return default
    # Accept common Excel/export formats: Rp 1.234.567, 1.234.567,00,
    # and 1,234,567.00.
    cleaned = re.sub(r'[^0-9,.-]', '', text_value)
    if not cleaned or cleaned in ('-', '.', ','):
        return default
    if ',' in cleaned and '.' in cleaned:
        if cleaned.rfind(',') > cleaned.rfind('.'):
            cleaned = cleaned.replace('.', '').replace(',', '.')
        else:
            cleaned = cleaned.replace(',', '')
    elif ',' in cleaned:
        tail = cleaned.rsplit(',', 1)[1]
        cleaned = cleaned.replace(',', '.') if len(tail) in (1, 2) else cleaned.replace(',', '')
    elif cleaned.count('.') > 1:
        cleaned = cleaned.replace('.', '')
    try:
        return float(cleaned)
    except (TypeError, ValueError):
        return default


def billing_date_value(value):
    """Return a date from an Excel billing cell without creating a DataFrame."""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    parsed = pd.to_datetime(value, errors='coerce')
    return None if pd.isna(parsed) else parsed.date()


def _billing_rows_from(rows):
    """Find the Billing Detail header in an iterator of rows and yield mapped dicts."""
    column_indexes = None

    # Normally the header is the first row. Searching a few rows also
    # supports exports that contain a title line above the real header.
    for _ in range(30):
        candidate = next(rows, None)
        if candidate is None:
            break
        try:
            mapped = map_columns(candidate, BILLING_ALIASES, 'Billing Detail / sheet Export')
        except ValueError:
            continue
        header = list(candidate)
        column_indexes = {
            key: header.index(source_column)
            for key, source_column in mapped.items()
        }
        normalized_header = {normalize_col(c): i for i, c in enumerate(header)}
        for key, choices in OPTIONAL_BILLING_ALIASES.items():
            for alias in choices:
                index = normalized_header.get(normalize_col(alias))
                if index is not None:
                    column_indexes[key] = index
                    break
        break

    if column_indexes is None:
        raise ValueError('Header Billing Detail tidak ditemukan pada sheet Export.')

    for row in rows:
        yield {
            key: row[index] if index < len(row) else None
            for key, index in column_indexes.items()
        }


def _calamine_cell(value):
    """Make python-calamine values look exactly like openpyxl read_only values."""
    if value == '':
        return None
    if isinstance(value, float) and value.is_integer() and abs(value) < 1e15:
        return int(value)
    if isinstance(value, dt.date) and not isinstance(value, datetime):
        return datetime.combine(value, dt.time())
    return value


# Calamine memuat seluruh sheet ke memori (~80x ukuran file). Render free = 512 MB,
# jadi file di atas batas ini tetap dibaca openpyxl (lebih lambat, hemat memori).
CALAMINE_MAX_FILE_BYTES = 3 * 1024 * 1024


def _memory_mb():
    """(current RSS, peak RSS) proses ini dalam MB, untuk catatan log upload."""
    try:
        import resource
        peak = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss / 1024
    except Exception:
        peak = 0
    try:
        with open('/proc/self/statm') as fh:
            current = int(fh.read().split()[1]) * os.sysconf('SC_PAGE_SIZE') / 1024 / 1024
    except Exception:
        current = 0
    return round(current), round(peak)


def _open_billing_calamine(stream):
    """Open sheet Export with python-calamine (fast). Returns a row iterator or None."""
    try:
        from python_calamine import CalamineWorkbook
        stream.seek(0)
        data = stream.read()
        if len(data) > CALAMINE_MAX_FILE_BYTES:
            print(f'[upload memori] file {len(data) / 1048576:.1f} MB > batas calamine, pakai openpyxl', flush=True)
            return None
        workbook = CalamineWorkbook.from_filelike(io.BytesIO(data))
        del data
    except Exception as exc:  # library missing or file unreadable -> fallback to openpyxl
        print(f'[upload memori] python-calamine tidak dipakai, kembali ke openpyxl: {exc}', flush=True)
        return None
    if 'Export' not in workbook.sheet_names:
        raise ValueError('Sheet Export tidak ditemukan di Billing Detail.')
    sheet = workbook.get_sheet_by_name('Export')
    return (tuple(_calamine_cell(v) for v in row) for row in sheet.iter_rows())


def iter_billing_xlsx(stream):
    """Stream Billing Detail rows from sheet Export.

    Uses python-calamine (jauh lebih cepat untuk export Power BI 95 kolom);
    otomatis kembali ke openpyxl read-only bila calamine tidak tersedia/gagal.
    """
    started = time.time()
    count = 0
    rows = _open_billing_calamine(stream)
    reader = 'calamine' if rows is not None else 'openpyxl'
    workbook = None
    try:
        if rows is None:
            stream.seek(0)
            workbook = load_workbook(stream, read_only=True, data_only=True)
            if 'Export' not in workbook.sheetnames:
                raise ValueError('Sheet Export tidak ditemukan di Billing Detail.')
            rows = workbook['Export'].iter_rows(values_only=True)
        for item in _billing_rows_from(rows):
            count += 1
            yield item
        current, peak = _memory_mb()
        print(f'[upload memori] {reader}: {count} baris dibaca dalam {time.time() - started:.1f} detik; '
              f'memori sekarang {current} MB, puncak {peak} MB (batas Render 512 MB)', flush=True)
    finally:
        if workbook is not None:
            workbook.close()


def number_id(value):
    try:
        number = float(value or 0)
    except Exception:
        number = 0
    if number.is_integer():
        return f'{int(number):,}'.replace(',', '.')
    return f'{number:,.2f}'.replace(',', '_').replace('.', ',').replace('_', '.')


def normalize_stock_depot(value):
    raw = normalize_text(value).upper()
    for short_name, source_name in STOCK_DEPOTS:
        if raw == source_name.upper():
            return short_name
    return ''


def stock_column_map(columns, require_material_group=False):
    normalized = {normalize_col(column): column for column in columns}
    aliases = {
        'material': ['material'],
        'description': ['material description', 'material desc', 'description'],
        'depot': ['name 1', 'name1', 'depo', 'depot'],
        'quantity': ['unrestricted', 'stock', 'quantity', 'qty'],
    }
    if require_material_group:
        aliases['material_group'] = ['material group', 'materialgroup']
        aliases['storage_location'] = ['storage location', 'stor location', 'storage loc', 'sloc', 's loc']
    mapped = {}
    for key, choices in aliases.items():
        for choice in choices:
            found = normalized.get(normalize_col(choice))
            if found is not None:
                mapped[key] = found
                break
    missing = [key for key in aliases if key not in mapped]
    if missing:
        raise ValueError('Kolom stok tidak ditemukan: ' + ', '.join(missing))
    return mapped


def save_stock_snapshot(dataframe, stock_date, source_name, uploaded_by, require_material_group=False):
    cmap = stock_column_map(dataframe.columns, require_material_group=require_material_group)
    source_rows = len(dataframe)
    grouped = {}
    app_rows = 0

    for _, row in dataframe.iterrows():
        if require_material_group:
            material_group = normalize_text(row[cmap['material_group']]).upper()
            if not material_group.endswith('APP'):
                continue
            storage_location = normalize_bp(row[cmap['storage_location']])
            if storage_location != '1001':
                continue

        material = normalize_bp(row[cmap['material']])
        description = normalize_text(row[cmap['description']])
        depot = normalize_stock_depot(row[cmap['depot']])
        quantity = to_num(row[cmap['quantity']])
        if not material or not description or not depot:
            continue
        app_rows += 1
        key = (material, depot)
        record = grouped.setdefault(key, {'description': description, 'quantity': 0.0})
        record['quantity'] += quantity

    if not grouped:
        raise ValueError('Tidak ada data stock APP untuk lima Depo yang dapat disimpan.')

    existing = StockSnapshot.query.filter_by(stock_date=stock_date).first()
    if existing:
        StockItem.query.filter_by(snapshot_id=existing.id).delete(synchronize_session=False)
        db.session.delete(existing)
        db.session.flush()

    snapshot = StockSnapshot(
        stock_date=stock_date,
        source_name=source_name,
        uploaded_by=uploaded_by,
        source_rows=source_rows,
        app_rows=app_rows,
    )
    db.session.add(snapshot)
    db.session.flush()
    for (material, depot), record in grouped.items():
        db.session.add(StockItem(
            snapshot_id=snapshot.id,
            material=material,
            description=record['description'],
            depot=depot,
            quantity=record['quantity'],
        ))
    db.session.commit()
    return snapshot, len(grouped)


def send_stock_otp(recipient, code):
    sender = normalize_text(os.environ.get('OTP_SENDER_EMAIL'))
    api_key = normalize_text(os.environ.get('MAILJET_API_KEY'))
    secret_key = normalize_text(os.environ.get('MAILJET_SECRET_KEY'))
    if not sender or not api_key or not secret_key:
        raise RuntimeError('Pengaturan OTP Mailjet di Render belum lengkap.')

    payload = {
        'Messages': [{
            'From': {
                'Email': sender,
                'Name': normalize_text(os.environ.get('OTP_SENDER_NAME')) or 'Daily Monitoring Dashboard',
            },
            'To': [{'Email': recipient}],
            'Subject': 'Kode OTP Stock · Daily Monitoring Dashboard',
            'TextPart': (
                f'Kode OTP Anda: {code}\n\n'
                'Kode berlaku selama 10 menit. Jangan berikan kode ini kepada siapa pun.'
            ),
        }],
    }
    credentials = base64.b64encode(f'{api_key}:{secret_key}'.encode('utf-8')).decode('ascii')
    api_request = urllib.request.Request(
        'https://api.mailjet.com/v3.1/send',
        data=json.dumps(payload).encode('utf-8'),
        headers={
            'accept': 'application/json',
            'authorization': f'Basic {credentials}',
            'content-type': 'application/json',
        },
        method='POST',
    )
    try:
        with urllib.request.urlopen(api_request, timeout=20) as response:
            response_data = json.loads(response.read().decode('utf-8'))
            message_status = response_data.get('Messages', [{}])[0].get('Status')
            if response.status not in (200, 201, 202) or message_status != 'success':
                raise RuntimeError(f'Mailjet belum menerima email OTP (status: {message_status or response.status}).')
    except urllib.error.HTTPError as exc:
        try:
            detail = json.loads(exc.read().decode('utf-8')).get('message', '')
        except Exception:
            detail = ''
        raise RuntimeError(f'Mailjet menolak pengiriman ({exc.code}): {detail or exc.reason}') from exc
    except urllib.error.URLError as exc:
        raise RuntimeError(f'Tidak dapat terhubung ke Mailjet: {exc.reason}') from exc


def rupiah(x):
    try:
        n = float(x)
        return ('-' if n < 0 else '') + 'Rp {:,.0f}'.format(abs(n)).replace(',', '.')
    except Exception:
        return 'Rp 0'


def rupiah_short(x):
    try:
        n = float(x or 0)
    except Exception:
        n = 0
    prefix = '-' if n < 0 else ''
    amount = abs(n)
    if amount >= 1_000_000_000:
        txt = f'{amount/1_000_000_000:.2f}'.rstrip('0').rstrip('.').replace('.', ',')
        return f'{prefix}Rp {txt} M'
    if amount >= 1_000_000:
        txt = f'{amount/1_000_000:.1f}'.rstrip('0').rstrip('.').replace('.', ',')
        return f'{prefix}Rp {txt} Jt'
    if amount >= 1_000:
        txt = f'{amount/1_000:.1f}'.rstrip('0').rstrip('.').replace('.', ',')
        return f'{prefix}Rp {txt} Rb'
    return f'{prefix}Rp {amount:,.0f}'.replace(',', '.')


def percent_id(value):
    return f'{float(value or 0):.1f}'.replace('.', ',')


def date_id(value):
    if value is None:
        return '—'
    months = ('Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des')
    return f'{value.day} {months[value.month - 1]} {value.year}'


app.jinja_env.filters['rupiah'] = rupiah


@app.context_processor
def inject_current_month():
    # Dipakai template untuk menandai bulan/periode yang belum berjalan (abu-abu).
    return {'current_month_key': datetime.now(STOCK_TIMEZONE).strftime('%Y-%m')}

app.jinja_env.filters['rupiah_short'] = rupiah_short
app.jinja_env.filters['percent_id'] = percent_id
app.jinja_env.filters['date_id'] = date_id
app.jinja_env.filters['number_id'] = number_id


_schema_ready = False
_schema_lock = Lock()


@app.before_request
def ensure_db():
    if request.endpoint == 'ping':
        return
    # Run the existing compatibility checks once per worker, not per page.
    # Set ready only after success; failures can retry on the next request.
    global _schema_ready
    if _schema_ready:
        return
    with _schema_lock:
        if not _schema_ready:
            initialize_database_schema()
            _schema_ready = True


def initialize_database_schema():
    db.create_all()
    # db.create_all() creates this index for new databases, but does not add it
    # to an existing AppSheet table. Create it idempotently without recreating
    # the table or touching existing activity rows.
    appsheet_indexes = {idx['name'] for idx in inspect(db.engine).get_indexes('app_sheet_activity')}
    if 'ix_app_sheet_activity_salesman_date_bp' not in appsheet_indexes:
        db.Index(
            'ix_app_sheet_activity_salesman_date_bp',
            AppSheetActivity.salesman,
            AppSheetActivity.activity_date,
            AppSheetActivity.bp_code,
        ).create(bind=db.engine, checkfirst=True)
    # Jam check-in AppSheet untuk menu PJP. Data lama tetap ada (kolom kosong).
    appsheet_columns = {c['name'] for c in inspect(db.engine).get_columns('app_sheet_activity')}
    if 'checkin_at' not in appsheet_columns:
        db.session.execute(text('ALTER TABLE app_sheet_activity ADD COLUMN checkin_at TIMESTAMP'))
        db.session.commit()
    db.session.execute(text('CREATE INDEX IF NOT EXISTS ix_app_sheet_activity_checkin_at ON app_sheet_activity (checkin_at)'))
    db.session.commit()
    # db.create_all() does not add columns to an existing Render database.
    # Apply this small backward-compatible migration automatically.
    billing_columns = {c['name'] for c in inspect(db.engine).get_columns('billing')}
    if 'nett_amount_with_tax' not in billing_columns:
        db.session.execute(text(
            'ALTER TABLE billing ADD COLUMN nett_amount_with_tax FLOAT DEFAULT 0'
        ))
        db.session.commit()
    if 'cust_location' not in billing_columns:
        db.session.execute(text(
            'ALTER TABLE billing ADD COLUMN cust_location VARCHAR(120)'
        ))
        db.session.commit()
    # Cross Brand: simpan juga nilai Inc PPN dari file. Data lama tetap (kolom NULL = estimasi x 1,11).
    cross_brand_columns = {c['name'] for c in inspect(db.engine).get_columns('cross_brand_sales')}
    if 'amount_with_tax' not in cross_brand_columns:
        db.session.execute(text('ALTER TABLE cross_brand_sales ADD COLUMN amount_with_tax FLOAT'))
        db.session.commit()
    # Kolom nomor dokumen untuk menu Asisten. Data lama tetap utuh (kolom kosong).
    for column, ddl in (('so_number', 'VARCHAR(40)'), ('billing_document', 'VARCHAR(40)'),
                        ('po_customer', 'VARCHAR(80)'), ('delivery_no', 'VARCHAR(40)'),
                        ('top_desc', 'VARCHAR(80)')):
        if column not in billing_columns:
            db.session.execute(text(f'ALTER TABLE billing ADD COLUMN {column} {ddl}'))
            db.session.commit()
    for column in ('so_number', 'billing_document'):
        db.session.execute(text(f'CREATE INDEX IF NOT EXISTS ix_billing_{column} ON billing ({column})'))
    db.session.commit()
    upload_log_columns = {c['name'] for c in inspect(db.engine).get_columns('upload_log')}
    if 'upload_mode' not in upload_log_columns:
        db.session.execute(text(
            "ALTER TABLE upload_log ADD COLUMN upload_mode VARCHAR(20) DEFAULT 'routine'"
        ))
        db.session.commit()
    ppg_columns = {c['name'] for c in inspect(db.engine).get_columns('program_ppg_paa_participant')}
    if 'billing_bp_aliases' not in ppg_columns:
        db.session.execute(text(
            "ALTER TABLE program_ppg_paa_participant ADD COLUMN billing_bp_aliases VARCHAR(255) NOT NULL DEFAULT ''"
        ))
        db.session.commit()
    pricelist_columns = {c['name'] for c in inspect(db.engine).get_columns('pricelist_item')}
    for column in ('prev_srp_promo', 'prev_stp_promo'):
        if column not in pricelist_columns:
            db.session.execute(text(f'ALTER TABLE pricelist_item ADD COLUMN {column} FLOAT'))
            db.session.commit()
    if User.query.count() == 0:
        username = os.environ.get('ADMIN_USERNAME', 'admin')
        password = os.environ.get('ADMIN_PASSWORD', 'admin123')
        db.session.add(User(username=username, password_hash=generate_password_hash(password), role='admin'))
        db.session.commit()
    seed_program_groups()
    seed_program_group_periods()
    seed_program_ppg_paa()


def seed_program_ppg_paa():
    existing = {participant.bp_code: participant for participant in ProgramPpgPaaParticipant.query.all()}
    changed = False
    # Correct the original DDD seed only when Admin has not changed that row.
    # Billing Detail identifies DDD as BP 10080178; the old seed used 10071078.
    old_ddd = existing.get('10071078')
    if old_ddd and '10080178' not in existing:
        if (old_ddd.dealer_name == 'PT DDD JAYA BERSAMA'
                and old_ddd.depo == 'Cempaka' and old_ddd.program_type == 'PPG'
                and old_ddd.monthly_target == Decimal(500_000_000)
                and old_ddd.valid_from == dt.date(2026, 1, 1)
                and old_ddd.valid_until is None and old_ddd.active):
            old_ddd.bp_code = '10080178'
            old_ddd.billing_bp_aliases = '10071078'
            existing['10080178'] = old_ddd
            changed = True
        else:
            # Leave Admin-managed data untouched and avoid a second DDD row.
            existing['10080178'] = old_ddd
    for bp, dealer, depo, program_type, target in PPG_PAA_INITIAL_PARTICIPANTS:
        if bp not in existing:
            db.session.add(ProgramPpgPaaParticipant(
                bp_code=bp, dealer_name=dealer, depo=depo,
                program_type=program_type, monthly_target=target,
                valid_from=dt.date(2026, 1, 1), active=True,
                billing_bp_aliases='10071078' if bp == '10080178' else '',
            ))
            changed = True
    current_ddd = existing.get('10080178')
    if (current_ddd and current_ddd.dealer_name == 'PT DDD JAYA BERSAMA'
            and '10071078' not in existing
            and current_ddd.depo == 'Cempaka' and current_ddd.program_type == 'PPG'
            and current_ddd.monthly_target == Decimal(500_000_000)
            and current_ddd.valid_from == dt.date(2026, 1, 1)
            and current_ddd.valid_until is None and current_ddd.active
            and not current_ddd.billing_bp_aliases):
        current_ddd.billing_bp_aliases = '10071078'
        changed = True
    if changed:
        db.session.commit()


@app.route('/ping', methods=['GET'])
def ping():
    return 'OK', 200


@app.route('/login', methods=['GET','POST'])
def login():
    if request.method == 'GET' and session.get('user_id') and session.get('role') == 'admin':
        return redirect(url_for('dashboard'))

    if request.method == 'POST':
        username = request.form.get('username','').strip()
        password = request.form.get('password','')

        # Username login is case-insensitive:
        # Bayu / bayu / BAYU all resolve to the same account.
        user = User.query.filter(
            db.func.lower(User.username) == username.lower()
        ).first()

        if user and check_password_hash(user.password_hash, password):
            session['user_id'] = user.id
            session['username'] = user.username
            session['role'] = user.role
            return redirect(url_for('dashboard'))
        flash('Username atau password salah.', 'danger')
    return render_template('login.html')


@app.route('/logout')
def logout():
    # Clear Viewer/Admin session and open the login page.
    # This allows a public Viewer to switch to Admin intentionally.
    session.clear()
    return redirect(url_for('login'))


class TargetLookup(dict):
    """One monthly snapshot per BP, with a separately indexed ownership history."""
    def __init__(self, month, targets, assignments):
        super().__init__((normalize_bp(t.bp), t) for t in targets)
        self.assignments = {}
        for a in assignments:
            self.assignments.setdefault(normalize_bp(a.bp), []).append(a)
        start, end = month_range(month)
        # Legacy databases have no assignment table rows yet. Preserve their
        # monthly mapping until the first dated upload materializes history.
        for bp, t in self.items():
            if bp not in self.assignments:
                self.assignments[bp] = [SimpleNamespace(
                    bp=bp, dealer=t.dealer, salesman=t.salesman, depo=t.depo,
                    valid_from=start, valid_to=end)]
        for intervals in self.assignments.values():
            intervals.sort(key=lambda a: a.valid_from)
        # Depo tempat salesman punya dealer/target bulan ini (untuk dealer tanpa master).
        self.salesman_depos = {}
        for t in list(targets) + list(assignments):
            depo = canonical_depo(t.depo)
            if depo and depo != 'Unmapped':
                self.salesman_depos.setdefault(canonical_salesman(t.salesman), set()).add(depo)
        # Tim Apple bulan ini = salesman di Target Master bulan itu. Bulan tanpa
        # Target Master: salesman yang pernah tercatat di Target Master + riwayat lama.
        team = {canonical_salesman(t.salesman) for t in list(targets) + list(assignments)}
        team.discard('')
        self.team = frozenset(team) if team else known_apple_salesmen()

    def active(self, bp, date):
        return next((a for a in self.assignments.get(bp, [])
                     if a.valid_from <= date <= a.valid_to), None)


def target_lookup_for_month(month):
    # Request-local only: never retain stale assignments after a later upload.
    cache = g.setdefault('_target_lookups', {}) if has_request_context() else {}
    if month in cache:
        return cache[month]
    targets = MonthlyTarget.query.filter_by(month=month).all()
    assignments = DealerAssignment.query.filter_by(month=month).all()
    result = targets, TargetLookup(month, targets, assignments)
    cache[month] = result
    return result


# Depo salesman untuk bulan yang belum punya Target Master (riwayat penugasan).
# Format: (salesman, berlaku dari, berlaku sampai, depo-depo). None = tanpa batas.
SALESMAN_DEPO_HISTORY = (
    ('Michael Serafin Sidik', None, dt.date(2026, 3, 31), ('Cempaka',)),
    ('Michael Serafin Sidik', dt.date(2026, 4, 1), None, ('Roxy',)),
    ('Rafhyski Alhasan', None, None, ('Cempaka',)),
    ('Zefanya Septania Simorangkir', None, None, ('Cempaka',)),
    ('Isroudin', None, dt.date(2026, 1, 31), ('Serang',)),
    ('Ikmah Novtianingrum', None, dt.date(2026, 10, 31), ('Serang', 'Cilegon')),
    ('Khaedarusman', dt.date(2026, 11, 1), None, ('Serang', 'Cilegon')),
    ('Andy Varandy', None, None, ('Roxy',)),
)


def _request_cache(name, build):
    if has_request_context():
        cached = g.get(name)
        if cached is not None:
            return cached
    value = build()
    if has_request_context():
        setattr(g, name, value)
    return value


def known_apple_salesmen():
    """Salesman yang pernah tercatat di Target Master (bulan mana pun) + riwayat lama.

    Dipakai untuk bulan tanpa Target Master: salesman brand lain yang ikut
    memproses order Apple tidak pernah ada di Target Master, jadi tetap tersaring.
    """
    def build():
        names = {name for name, *_ in SALESMAN_DEPO_HISTORY}
        for (name,) in db.session.query(MonthlyTarget.salesman).distinct():
            names.add(canonical_salesman(name))
        for (name,) in db.session.query(DealerAssignment.salesman).distinct():
            names.add(canonical_salesman(name))
        names.discard('')
        return frozenset(names)
    return _request_cache('_known_apple_salesmen', build)


def order_salesmen(names):
    names = {n for n in names if n}
    return [s for s in SALESMAN_ORDER if s in names] + sorted(names - set(SALESMAN_ORDER))


def apple_team_for(month):
    return target_lookup_for_month(month)[1].team


def area_salesmen():
    """Semua salesman area TSH (Cempaka/Serang/Cilegon), sekarang maupun riwayat.

    Depo tiap transaksi tetap ditentukan aturan dashboard, jadi salesman yang
    sudah pindah depo (mis. Michael ke Roxy) tidak terhitung di area.
    """
    def build():
        names = {name for name, _, _, depos in SALESMAN_DEPO_HISTORY if set(depos) & set(AREA_DEPOS)}
        for name, depo in db.session.query(MonthlyTarget.salesman, MonthlyTarget.depo).distinct():
            if canonical_depo(depo) in AREA_DEPOS:
                names.add(canonical_salesman(name))
        names.discard('')
        return tuple(order_salesmen(names))
    return _request_cache('_area_salesmen', build)


def area_salesmen_for(month):
    """Salesman area pada bulan tertentu (Closing): Target Master bulan itu, atau riwayat."""
    _, lookup = target_lookup_for_month(month)
    team = {s for s, depos in lookup.salesman_depos.items() if s and depos & set(AREA_DEPOS)}
    if not team:
        start, end = month_range(month)
        team = {name for name, valid_from, valid_to, depos in SALESMAN_DEPO_HISTORY
                if set(depos) & set(AREA_DEPOS)
                and (valid_from is None or valid_from <= end) and (valid_to is None or valid_to >= start)}
    return frozenset(team)


def salesman_keys(names):
    """Nama salesman (huruf kecil) + alias Billing Detail, untuk filter query."""
    names = set(names)
    keys = {n.lower() for n in names}
    keys.update(alias for alias, name in SALESMAN_ALIASES.items() if name in names)
    return tuple(sorted(keys))


def incentive_org(month):
    """Struktur SC -> ASH -> TSH -> LOB bulan itu, dari salesman + depo di Target Master."""
    _, lookup = target_lookup_for_month(month)
    depos = {s: d for s, d in lookup.salesman_depos.items() if s}
    if not depos:
        return INCENTIVE_ORG
    org = {
        'SC': {},
        'ASH': {name: [] for name in dict.fromkeys(INCENTIVE_ASH_BY_DEPO.values())},
        'TSH': {name: [] for name in dict.fromkeys(INCENTIVE_TSH_BY_DEPO.values())},
        'LOB': {INCENTIVE_LOB: []},
    }
    for salesman in order_salesmen(depos):
        org['SC'][salesman] = [salesman]
        for level, mapping in (('ASH', INCENTIVE_ASH_BY_DEPO), ('TSH', INCENTIVE_TSH_BY_DEPO)):
            for leader in org[level]:
                if any(mapping.get(d) == leader for d in depos[salesman]):
                    org[level][leader].append(salesman)
        org['LOB'][INCENTIVE_LOB].append(salesman)
    for level in ('ASH', 'TSH', 'LOB'):
        org[level] = {k: v for k, v in org[level].items() if v}
    return org


def _bp_location_depos():
    """Depo lokasi dealer dari Cust.Location billing lain (cadangan bila baris ini kosong)."""
    cache = g.setdefault('_bp_location_depos', None) if has_request_context() else None
    if cache is not None:
        return cache
    result = {}
    for code, location in (db.session.query(Billing.sold_to_code, Billing.cust_location)
                           .filter(Billing.cust_location.isnot(None)).distinct()):
        depo = depo_from_cust_location(location)
        if depo:
            result.setdefault(normalize_bp(code), depo)
    # Cadangan berikutnya: depo dealer di Target Master (bulan terbaru).
    for bp, depo in (db.session.query(MonthlyTarget.bp, MonthlyTarget.depo)
                     .order_by(MonthlyTarget.month.desc())):
        depo = canonical_depo(depo)
        if depo and depo != 'Unmapped':
            result.setdefault(normalize_bp(bp), depo)
    if has_request_context():
        g._bp_location_depos = result
    return result


def salesman_depo_for(salesman, row, target_by_bp):
    """Depo untuk dealer tanpa Target Master: ikut depo salesman yang memproses.

    1. Depo salesman di Target Master bulan itu; kalau belum ada, riwayat penugasan.
    2. Salesman dengan satu depo -> depo itu, di mana pun lokasi dealernya.
    3. Salesman dengan beberapa depo (mis. Ikmah: Serang/Cilegon) atau salesman
       tak dikenal -> lokasi dealer (Cust.Location; bila kosong, lokasi dealer yang
       sama dari billing lain).
    """
    depos = set(getattr(target_by_bp, 'salesman_depos', {}).get(salesman, ()))
    if not depos:
        date = getattr(row, 'billing_date', None)
        for name, start, end, history_depos in SALESMAN_DEPO_HISTORY:
            if name == salesman and date and (start is None or date >= start) and (end is None or date <= end):
                depos.update(history_depos)
    if len(depos) == 1:
        return next(iter(depos))
    location = depo_from_cust_location(getattr(row, 'cust_location', None))
    if not location:
        location = _bp_location_depos().get(normalize_bp(getattr(row, 'sold_to_code', '')))
    if location and (not depos or location in depos):
        return location
    return 'Unmapped'


def resolve_billing_owner(row, target_by_bp):
    """
    Resolve a Billing row into the Apple dashboard ownership rules.

    MAPPED BP (MonthlyTarget or effective assignment for the selected month):
      - Owner/depo come from the assignment active on Billing Date.
      - The transaction is valid only when Billing.salesman matches that owner.
      - A cross-salesman billing row is ignored by returning an empty owner.

    UNMAPPED BP:
      - The transaction remains valid when Billing.salesman is part of the
        Apple team of that month (TargetLookup.team).
      - Billing from anyone outside the locked Apple team is ignored.
    """
    bp = normalize_bp(row.sold_to_code)
    target = target_by_bp.get(bp)
    billing_salesman = canonical_salesman(row.salesman)
    team = getattr(target_by_bp, 'team', None) or known_apple_salesmen()

    assignment = (target_by_bp.active(bp, row.billing_date)
                  if isinstance(target_by_bp, TargetLookup) else target)
    mapped = target is not None or (
        isinstance(target_by_bp, TargetLookup) and bp in target_by_bp.assignments)
    if mapped:
        # A gap in an existing assignment history is not an unmapped dealer.
        if assignment is None:
            return '', 'Unmapped', normalize_text(row.sold_to_name), target
        target_owner = canonical_salesman(assignment.salesman)

        # A mapped dealer must belong to the locked Apple team.
        if target_owner not in team:
            return '', assignment.depo, assignment.dealer, target

        # Cross-salesman billing must not contribute to the mapped dealer,
        # salesman achievement, BO, QVO, SKU, Speed Distribution or incentive.
        if billing_salesman != target_owner:
            return '', assignment.depo, assignment.dealer, target

        return target_owner, assignment.depo, assignment.dealer, target

    # Unmapped dealers are allowed only when the Billing salesman is part of
    # the locked Apple team.
    if billing_salesman not in team:
        return '', 'Unmapped', normalize_text(row.sold_to_name), None

    # BP belum ada di Target Master: pencapaian milik salesman yang memproses,
    # dan masuk depo salesman itu (bukan lokasi dealer). Lihat salesman_depo_for.
    return (
        billing_salesman,
        salesman_depo_for(billing_salesman, row, target_by_bp),
        normalize_text(row.sold_to_name),
        None,
    )


def matches_scope(salesman, depo, salesman_filters, depo_filters, team=None):
    owner = canonical_salesman(salesman)

    # Safety gate: no non-Apple/raw Billing salesman may create dashboard rows.
    if owner not in (team or known_apple_salesmen()):
        return False
    if salesman_filters and owner not in salesman_filters:
        return False
    if depo_filters and depo not in depo_filters:
        return False
    return True


def scoped_dealer_totals(dealers):
    """Count an owner/BP once, even when its mapped area changed this month."""
    grouped = {}
    for d in dealers:
        key = (d['salesman'], d['bp'])
        g = grouped.setdefault(key, dict(salesman=d['salesman'], bp=d['bp'], dealer=d['dealer'],
            depos=set(), Device=0.0, Macbook=0.0, ACC=0.0, skus=set()))
        g['depos'].add(d['depo'])
        for category in ('Device', 'Macbook', 'ACC'):
            g[category] += d[category]
        g['skus'].update(d['skus'])
    return grouped


def dashboard_sku_targets():
    """Target SKU Penetration per salesman di dashboard = rumus Incentive
    (persentase dari target BO 25 + pembulatan perusahaan): 12 / 6 / 5 / 1."""
    return {
        bucket: business_round(BO_TARGET_PER_SALESMAN * pct)
        for bucket, pct in INCENTIVE_SKU_PCTS.items()
    }


def business_round(value):
    """
    Company rounding rule:
      fractional 0.00 - 0.59 -> round down
      fractional 0.60 - 0.99 -> round up

    Examples: 22.50 -> 22, 18.75 -> 19.
    """
    value = float(value or 0)
    floor_value = math.floor(value)
    fraction = value - floor_value
    # Treat tiny floating-point errors at the 0.60 boundary as equal.
    round_up = fraction >= 0.60 or math.isclose(
        fraction, 0.60, rel_tol=0.0, abs_tol=1e-12
    )
    return floor_value + (1 if round_up else 0)


def weekly_targets(bo_target):
    """
    Dashboard Speed Distribution target:
    use round-up (ceil), so with monthly BO target 25:
      Week 1 = 19
      Week 2 = 23
      Week 3 = 25
      Week 4 = 25
    """
    return {
        w: int(math.ceil((bo_target or 0) * WEEK_PCTS[w]))
        for w in range(1, 5)
    }


def incentive_weekly_targets(bo_target):
    """
    Incentive Speed Distribution target:
    keep the agreed company rounding rule:
      0.00-0.59 down, 0.60-0.99 up.

    With monthly BO target 25:
      Cycle 1 = 19
      Cycle 2 = 22
      Cycle 3 = 25
      Cycle 4 = 25
    """
    return {
        w: business_round((bo_target or 0) * WEEK_PCTS[w])
        for w in range(1, 5)
    }


def is_bo_amounts(device_amount=0, macbook_amount=0):
    """
    BO rule:
    - Device saja = BO
    - Macbook saja = BO
    - Device + ACC = BO
    - Macbook + ACC = BO
    - Device + Macbook (+/- ACC) = BO
    - ACC saja = bukan BO

    ACC tidak menjadi syarat BO; dealer qualify selama ada Device dan/atau Macbook.
    """
    return (float(device_amount or 0) + float(macbook_amount or 0)) >= 1


def sku_bucket(n):
    if n == 1:
        return '1'
    if 2 <= n <= 3:
        return '2-3'
    if 4 <= n <= 6:
        return '4-6'
    if 7 <= n <= 10:
        return '7-10'
    if n > 10:
        return '>10'
    return '0'


def incentive_status(actual, target, active=True):
    if not active:
        return 'Pending'
    if target and actual >= target:
        return 'Achieved'
    return 'Not Achieved'


def incentive_pct(actual, target):
    return (actual / target * 100) if target else 0


def incentive_billing_for_month(month):
    # All recipients in one page share ONE fetch, with only consumed columns.
    cache = g.setdefault('_incentive_billing', {}) if has_request_context() else {}
    if month not in cache:
        start, end = month_range(month)
        cache[month] = db.session.query(
            Billing.billing_date, Billing.sold_to_code, Billing.salesman,
            Billing.sold_to_name, Billing.category, Billing.nett_amount,
            Billing.article, Billing.item_group,
        ).filter(Billing.billing_date >= start, Billing.billing_date <= end).all()
    return cache[month]


def build_incentive_metrics(month, member_salesmen):
    """
    Aggregate target + actual by the SC names covered by one incentive recipient.
    Dealer-based KPIs use (salesman, BP) as the unique dealer key.

    Mapped BP ownership follows MonthlyTarget for the selected month and only
    matching Billing.salesman rows are valid. Unmapped BP rows are accepted only
    when Billing.salesman belongs to the Apple team of the month. Dealer keys remain
    (salesman, BP) so unmapped ownership stays explicit in hierarchy calculations.
    """
    start, end = month_range(month)
    member_salesmen = {canonical_salesman(x) for x in member_salesmen}

    monthly_targets, target_by_bp = target_lookup_for_month(month)
    target_rows = [
        t for t in monthly_targets
        if canonical_salesman(t.salesman) in member_salesmen
    ]

    revenue_target = {'Device': 0.0, 'Macbook': 0.0, 'ACC': 0.0}
    bo_target = 0
    for t in target_rows:
        revenue_target['Device'] += float(t.device_target or 0)
        revenue_target['Macbook'] += float(t.macbook_target or 0)
        revenue_target['ACC'] += float(t.acc_target or 0)
        bo_target += int(t.bo_target or 0)

    # Target BO dikunci 25 per salesman (sama dengan dashboard). Kelebihan baris
    # BO di Target Master diabaikan. Untuk level yang membawahi beberapa SC,
    # target = 25 x jumlah SC yang punya target di bulan ini.
    salesmen_with_target = {canonical_salesman(t.salesman) for t in target_rows}
    bo_target = BO_TARGET_PER_SALESMAN * (len(salesmen_with_target) or len(member_salesmen))

    billing_rows = incentive_billing_for_month(month)

    dealer = {}
    relevant_billing = []

    # Start with target dealers so BP ownership is stable even with no sales.
    for t in target_rows:
        bp = normalize_bp(t.bp)
        if not bp:
            continue
        target_owner = canonical_salesman(t.salesman)
        dealer[(target_owner, bp)] = {
            'Device': 0.0, 'Macbook': 0.0, 'ACC': 0.0,
            'skus': set(),
        }

    for r in billing_rows:
        owner, depo, dealer_name, target = resolve_billing_owner(r, target_by_bp)
        owner = canonical_salesman(owner)
        if owner not in member_salesmen:
            continue

        relevant_billing.append((r, owner, depo))
        bp = normalize_bp(r.sold_to_code)
        if not bp:
            continue
        dealer_key = (owner, bp)
        d = dealer.setdefault(dealer_key, {
            'Device': 0.0, 'Macbook': 0.0, 'ACC': 0.0,
            'skus': set(),
        })

        if r.category in ('Device', 'Macbook', 'ACC'):
            d[r.category] += float(r.nett_amount or 0)
            current_sku = sku_from_article(r.article, r.item_group)
            if current_sku:
                d['skus'].add(current_sku)

    revenue_actual = {'Device': 0.0, 'Macbook': 0.0, 'ACC': 0.0}
    bo_actual = 0
    qvo_actual = 0
    sku_bins = {'1': 0, '2-3': 0, '4-6': 0, '7-10': 0, '>10': 0}

    for dealer_key, d in dealer.items():
        for cat in revenue_actual:
            revenue_actual[cat] += d[cat]

        total_sales = d['Device'] + d['Macbook'] + d['ACC']
        if is_bo_amounts(d['Device'], d['Macbook']):
            bo_actual += 1
        if total_sales >= QVO_THRESHOLD:
            qvo_actual += 1

        bucket = sku_bucket(len(d['skus']))
        if bucket in sku_bins:
            sku_bins[bucket] += 1

    latest_date = max(
        [r.billing_date for r, _, _ in relevant_billing],
        default=None
    )

    # Speed Distribution: cumulative unique BO by cycle cut-off.
    speed_targets = incentive_weekly_targets(bo_target)
    speed_actual = {}
    speed_active = {}

    for cycle in range(1, 5):
        active = bool(latest_date and latest_date.day >= WEEK_START_DAY[cycle])
        speed_active[cycle] = active

        if not active:
            speed_actual[cycle] = 0
            continue

        cutoff_day = min(WEEK_END_DAY[cycle], end.day, latest_date.day)
        cutoff = start.replace(day=cutoff_day)
        bo_by_owner_bp = {}

        for r, owner, depo in relevant_billing:
            if r.billing_date > cutoff:
                continue
            bp = normalize_bp(r.sold_to_code)
            if not bp:
                continue
            vals = bo_by_owner_bp.setdefault(
                (owner, bp),
                {'Device': 0.0, 'Macbook': 0.0},
            )
            if r.category == 'Device':
                vals['Device'] += float(r.nett_amount or 0)
            elif r.category == 'Macbook':
                vals['Macbook'] += float(r.nett_amount or 0)

        speed_actual[cycle] = sum(
            1 for vals in bo_by_owner_bp.values()
            if is_bo_amounts(vals['Device'], vals['Macbook'])
        )

    qvo_target = business_round(bo_target * 0.50)

    sc_count = len(member_salesmen)
    sku_targets = {
        bucket: business_round(bo_target * pct)
        for bucket, pct in INCENTIVE_SKU_PCTS.items()
    }

    return {
        'bo_target': bo_target,
        'bo_actual': bo_actual,
        'speed_targets': speed_targets,
        'speed_actual': speed_actual,
        'speed_active': speed_active,
        'qvo_target': qvo_target,
        'qvo_actual': qvo_actual,
        'sku_targets': sku_targets,
        'sku_actual': sku_bins,
        'revenue_target': revenue_target,
        'revenue_actual': revenue_actual,
        'latest_date': latest_date,
        'sc_count': sc_count,
    }


def calculate_incentive(level, person, month):
    level = level.upper()
    scheme = INCENTIVE_SCHEME[level]
    members = incentive_org(month)[level][person]
    metrics = build_incentive_metrics(month, members)

    detail = []
    earned = 0

    # Speed Distribution: 4 independent binary parameters.
    for cycle in range(1, 5):
        target = metrics['speed_targets'][cycle]
        actual = metrics['speed_actual'][cycle]
        active = metrics['speed_active'][cycle]
        status = incentive_status(actual, target, active)
        payout = scheme['speed_each'] if status == 'Achieved' else 0
        earned += payout
        detail.append({
            'kpi': 'Speed Distribution',
            'parameter': f'Cycle {cycle}',
            'target': target,
            'achievement': actual if active else None,
            'pct': incentive_pct(actual, target) if active else None,
            'status': status,
            'payout': payout,
            'format': 'count',
        })

    # Productivity / SKU: 4 independent binary parameters.
    for bucket in ('2-3', '4-6', '7-10', '>10'):
        target = metrics['sku_targets'][bucket]
        actual = metrics['sku_actual'][bucket]
        status = incentive_status(actual, target, True)
        payout = scheme['sku_each'] if status == 'Achieved' else 0
        earned += payout
        detail.append({
            'kpi': 'SKU Penetration',
            'parameter': f'SKU {bucket}',
            'target': target,
            'achievement': actual,
            'pct': incentive_pct(actual, target),
            'status': status,
            'payout': payout,
            'format': 'count',
        })

    # QVO: Apple parameter is 50% of total monthly BO target for every level,
    # including LOB.
    qvo_target = metrics['qvo_target']
    qvo_actual = metrics['qvo_actual']
    qvo_status = incentive_status(qvo_actual, qvo_target, True)
    qvo_payout = scheme['qvo'] if qvo_status == 'Achieved' else 0
    earned += qvo_payout
    detail.append({
        'kpi': 'QVO',
        'parameter': '50% of Total BO Target',
        'target': qvo_target,
        'achievement': qvo_actual,
        'pct': incentive_pct(qvo_actual, qvo_target),
        'status': qvo_status,
        'payout': qvo_payout,
        'format': 'count',
    })

    # Revenue: category parameters differ by level.
    for category, max_payout in scheme['revenue'].items():
        target = metrics['revenue_target'][category]
        actual = metrics['revenue_actual'][category]
        status = incentive_status(actual, target, True)
        payout = max_payout if status == 'Achieved' else 0
        earned += payout
        detail.append({
            'kpi': 'Revenue',
            'parameter': category,
            'target': target,
            'achievement': actual,
            'pct': incentive_pct(actual, target),
            'status': status,
            'payout': payout,
            'format': 'rupiah',
        })

    return {
        'level': level,
        'person': person,
        'members': members,
        'sc_count': metrics['sc_count'],
        'earned': earned,
        'max_incentive': scheme['max'],
        'earned_pct': incentive_pct(earned, scheme['max']),
        'detail': detail,
        'latest_date': metrics['latest_date'],
    }



def previous_month_keys(month, count=8):
    """Return up to `count` completed calendar months immediately before month."""
    start, _ = month_range(month)
    cursor = pd.Timestamp(start) - pd.offsets.MonthBegin(1)
    keys = []
    for _ in range(count):
        keys.append(cursor.strftime('%Y-%m'))
        cursor = cursor - pd.offsets.MonthBegin(1)
    return list(reversed(keys))


def historical_dealer_sales(month, bps, history_count=8):
    """Monthly historical sales by BP using the same ownership validity rules as dashboard."""
    bps = {normalize_bp(bp) for bp in bps if normalize_bp(bp)}
    months = previous_month_keys(month, history_count)
    if not bps or not months:
        return months, {}
    start, _ = month_range(months[0])
    _, end = month_range(months[-1])
    history_filter = (
        Billing.billing_date >= start,
        Billing.billing_date <= end,
        Billing.category.in_(('Device', 'Macbook', 'ACC')),
    )
    # Fetch unique BP codes first so legacy .0/scientific notation retains the
    # exact existing normalize_bp behavior, without downloading its transactions.
    raw_bps = [raw for (raw,) in db.session.query(Billing.sold_to_code)
               .filter(*history_filter).distinct()
               if normalize_bp(raw) in bps]
    if not raw_bps:
        return months, {bp: {m: 0.0 for m in months} for bp in bps}
    rows = db.session.query(
        Billing.billing_date, Billing.sold_to_code, Billing.salesman,
        Billing.sold_to_name, Billing.category, Billing.nett_amount,
    ).filter(*history_filter, Billing.sold_to_code.in_(raw_bps)).yield_per(500)
    lookup_cache = {}
    monthly = {bp: {m: 0.0 for m in months} for bp in bps}
    for r in rows:
        bp = normalize_bp(r.sold_to_code)
        if bp not in bps or r.category not in ('Device', 'Macbook', 'ACC'):
            continue
        m = r.billing_date.strftime('%Y-%m')
        if m not in monthly[bp]:
            continue
        if m not in lookup_cache:
            _, lookup_cache[m] = target_lookup_for_month(m)
        owner, _, _, _ = resolve_billing_owner(r, lookup_cache[m])
        if not owner:
            continue
        monthly[bp][m] += float(r.nett_amount or 0)
    return months, monthly


def qvo_trend(values):
    if not values:
        return 'Stable', 70.0
    recent = values[-3:] if len(values) >= 3 else values
    previous = values[-6:-3] if len(values) >= 6 else values[:-len(recent)]
    recent_avg = sum(recent) / len(recent) if recent else 0
    previous_avg = sum(previous) / len(previous) if previous else recent_avg
    if previous_avg <= 0:
        if recent_avg > 0:
            return 'Up', 100.0
        return 'Stable', 70.0
    change = (recent_avg - previous_avg) / previous_avg
    if change >= .10:
        return 'Up', 100.0
    if change <= -.10:
        return 'Down', 30.0
    return 'Stable', 70.0


def qvo_consistency(values):
    if not values:
        return 0.0
    avg = sum(values) / len(values)
    if avg <= 0:
        return 0.0
    variance = sum((v - avg) ** 2 for v in values) / len(values)
    cv = math.sqrt(variance) / avg
    return max(0.0, min(100.0, 100.0 - cv * 55.0))


def build_qvo_potential(month, current_dealers, history_count=8):
    """Create ranked QVO potential rows from current MTD + prior completed months."""
    candidates = []
    normalized = []
    for d in current_dealers:
        bp = normalize_bp(d.get('bp'))
        if not bp:
            continue
        sales_mtd = float(d.get('sales_mtd', 0) or 0)
        if sales_mtd >= QVO_THRESHOLD:
            continue
        normalized.append(dict(d, bp=bp, sales_mtd=sales_mtd))
    months, history = historical_dealer_sales(month, [d['bp'] for d in normalized], history_count)
    for d in normalized:
        vals = [float(history.get(d['bp'], {}).get(m, 0) or 0) for m in months]
        history_count_actual = len(months)
        qvo_months = [m for m, v in zip(months, vals) if v >= QVO_THRESHOLD]
        qvo_achieved = len(qvo_months)
        avg_sales = sum(vals) / history_count_actual if history_count_actual else 0
        recent_vals = vals[-2:] if vals else []
        recent_avg = sum(recent_vals) / len(recent_vals) if recent_vals else 0
        trend, trend_score = qvo_trend(vals)
        consistency = qvo_consistency(vals)
        gap = max(QVO_THRESHOLD - d['sales_mtd'], 0)
        gap_score = max(0.0, min(100.0, (1 - gap / QVO_THRESHOLD) * 100))
        history_score = qvo_achieved / history_count_actual * 100 if history_count_actual else 0
        recent_score = max(0.0, min(100.0, recent_avg / QVO_THRESHOLD * 100))
        consistency_trend = consistency * .60 + trend_score * .40
        score = gap_score * .40 + history_score * .25 + recent_score * .20 + consistency_trend * .15

        # Watchlist berbasis recency: QVO minimal 2 dari 3 bulan terakhir,
        # atau minimal 4 dari 8 bulan histori.
        recent_qvo = sum(1 for v in vals[-3:] if v >= QVO_THRESHOLD)
        historical_strong = recent_qvo >= 2 or qvo_achieved >= 4
        recent_drop = bool(vals) and (
            d['sales_mtd'] == 0 or
            (avg_sales > 0 and d['sales_mtd'] < avg_sales * .30 and trend == 'Down')
        )
        if historical_strong and recent_drop:
            action = 'Watchlist'
        elif gap <= 10_000_000 and (qvo_achieved >= 1 or avg_sales >= QVO_THRESHOLD * .75 or score >= 60):
            action = 'Push Now'
        elif gap <= 20_000_000 or score >= 45:
            action = 'Follow Up'
        else:
            action = 'Low Priority'

        history_rows = []
        for m, value in zip(months, vals):
            label = pd.to_datetime(m + '-01').strftime('%b %Y')
            history_rows.append({
                'month': m,
                'label': label,
                'sales': value,
                'qvo': value >= QVO_THRESHOLD,
            })
        last_qvo = qvo_months[-1] if qvo_months else None
        candidates.append({
            'bp': d['bp'],
            'dealer': d.get('dealer') or d['bp'],
            'salesman': canonical_salesman(d.get('salesman')),
            'depo': d.get('depo') or 'Unmapped',
            'sales_mtd': d['sales_mtd'],
            'gap': gap,
            'avg_sales': avg_sales,
            'recent_avg': recent_avg,
            'history_qvo': qvo_achieved,
            'history_total': history_count_actual,
            'history_label': f'{qvo_achieved} / {history_count_actual}',
            'recent_qvo': recent_qvo,
            'last_qvo': last_qvo,
            'last_qvo_label': pd.to_datetime(last_qvo + '-01').strftime('%B %Y') if last_qvo else 'Belum pernah',
            'trend': trend,
            'consistency': consistency,
            'score': round(score, 1),
            'action': action,
            'history': history_rows,
        })
    # Urutan prioritas: dealer yang paling sering QVO dulu, lalu kontribusi
    # histori (total/rata-rata pembelian 8 bulan), lalu gap terkecil.
    candidates.sort(key=lambda x: (-x['history_qvo'], -x['avg_sales'], x['gap'], x['dealer']))
    return candidates, months


def qvo_analysis_scope(month, requested_depos=None, requested_salesmen=None):
    """Build current dealer scope for QVO Analysis while preserving dashboard ownership rules."""
    requested_depos = [normalize_text(x) for x in (requested_depos or []) if normalize_text(x)]
    requested_salesmen = [canonical_salesman(x) for x in (requested_salesmen or []) if canonical_salesman(x)]
    start, end = month_range(month)
    monthly_targets, lookup = target_lookup_for_month(month)
    billing_rows = Billing.query.filter(Billing.billing_date >= start, Billing.billing_date <= end).all()

    mapping_rows = list(monthly_targets) + [a for intervals in lookup.assignments.values() for a in intervals]
    target_depos_by_salesman, target_salesmen_by_depo = {}, {}
    for t in mapping_rows:
        owner = canonical_salesman(t.salesman)
        depo = normalize_text(t.depo)
        if owner not in lookup.team or not depo or depo == 'Unmapped':
            continue
        target_depos_by_salesman.setdefault(owner, set()).add(depo)
        target_salesmen_by_depo.setdefault(depo, set()).add(owner)
    all_depos = sorted(target_salesmen_by_depo)
    if session.get('role') == 'admin':
        depos = all_depos
        depo_filters = requested_depos or VIEWER_ALLOWED_DEPOS.copy()
    else:
        depos = [d for d in VIEWER_ALLOWED_DEPOS if d in set(all_depos)]
        depo_filters = [d for d in requested_depos if d in VIEWER_ALLOWED_DEPOS] or VIEWER_ALLOWED_DEPOS.copy()
    selected_salesmen = [s for s in requested_salesmen if s in lookup.team]
    if selected_salesmen and not requested_depos:
        mapped = set()
        for s in selected_salesmen:
            mapped.update(target_depos_by_salesman.get(s, set()))
        if session.get('role') != 'admin':
            mapped &= set(VIEWER_ALLOWED_DEPOS)
        if mapped:
            depo_filters = [d for d in (all_depos if session.get('role') == 'admin' else VIEWER_ALLOWED_DEPOS) if d in mapped]
    if selected_salesmen:
        salesman_filters = selected_salesmen
    else:
        mapped = set()
        for d in depo_filters:
            mapped.update(target_salesmen_by_depo.get(d, set()))
        salesman_filters = order_salesmen(mapped)
    salesmen = order_salesmen(target_depos_by_salesman)
    full_operational_scope = set(depo_filters) == set(VIEWER_ALLOWED_DEPOS)

    current = {}
    for t in monthly_targets:
        if not matches_scope(t.salesman, t.depo, salesman_filters, depo_filters):
            continue
        owner = canonical_salesman(t.salesman)
        bp = normalize_bp(t.bp)
        current[(owner, bp)] = {
            'salesman': owner, 'bp': bp, 'dealer': t.dealer, 'depo': t.depo, 'sales_mtd': 0.0,
            'device': 0.0, 'macbook': 0.0, 'acc': 0.0,
        }
    for r in billing_rows:
        owner, depo, dealer_name, target = resolve_billing_owner(r, lookup)
        if not owner:
            continue
        # Salesman yang pegang beberapa depo (mis. Serang + Cilegon): dealer tanpa
        # depo jelas tetap tampil bila semua depo salesman itu sedang dipilih.
        ikmah_unmapped = (
            target is None and depo == 'Unmapped'
            and len(target_depos_by_salesman.get(owner, ())) > 1
            and target_depos_by_salesman[owner].issubset(set(depo_filters))
        )
        if depo == 'Unmapped' and (full_operational_scope or ikmah_unmapped or (session.get('role') == 'admin' and bool(selected_salesmen))):
            in_scope = not salesman_filters or owner in salesman_filters
        else:
            in_scope = matches_scope(owner, depo, salesman_filters, depo_filters)
        if not in_scope:
            continue
        bp = normalize_bp(r.sold_to_code)
        key = (owner, bp)
        rec = current.setdefault(key, {
            'salesman': owner, 'bp': bp, 'dealer': dealer_name, 'depo': depo, 'sales_mtd': 0.0,
            'device': 0.0, 'macbook': 0.0, 'acc': 0.0,
        })
        if depo != 'Unmapped':
            rec['depo'] = depo
        if r.category in ('Device', 'Macbook', 'ACC'):
            amount = float(r.nett_amount or 0)
            rec['sales_mtd'] += amount
            rec[r.category.lower()] += amount
    return list(current.values()), depos, salesmen, depo_filters, salesman_filters


# ---------------------------------------------------------------------------
# PJP — Permanent Journey Plan
# Plan = upload file PJP bulanan per depo. Realisasi = export AppSheet.
# Kepatuhan PJP hanya dihitung dari Visit; Call adalah metrik terpisah.
# Hitungan detail (kepatuhan, EC, prioritas) dikerjakan di template dari JSON.
# ---------------------------------------------------------------------------
PJP_LEAVE_KINDS = ('Cuti', 'Sakit', 'Izin')
PJP_ACTIVITY_TYPES = ('Visit', 'Call', 'Sakit', 'Izin')
PJP_PLAN_COLUMNS = {
    'date': ('tanggal pjp', 'tgl pjp', 'tanggal', 'date'),
    'sales_id': ('sales id', 'uniq sc', 'id sales'),
    'salesman': ('sales name', 'nama sales', 'salesman', 'nama salesman'),
    'bp': ('bp code', 'kode bp', 'bp'),
    'dealer': ('dealer name', 'nama dealer', 'dealer'),
    'frequency': ('frekuensi', 'frequency', 'freq'),
}
PJP_BILLING_HISTORY_DAYS = 180


def _pjp_read_frame(file):
    name = str(getattr(file, 'filename', '') or '').lower()
    if name.endswith(('.xlsx', '.xlsm', '.xls')):
        return pd.read_excel(file)
    if name.endswith('.csv'):
        return pd.read_csv(file)
    raise ValueError('Format file harus Excel (.xlsx) atau CSV.')


def _pjp_cell(raw, column):
    if not column:
        return ''
    value = raw.get(column)
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ''
    return normalize_text(value)


def _pjp_fix_year(day, today):
    """Koreksi tahun salah ketik (mis. 2027 untuk plan Des 2026): pilih tahun terdekat dari hari ini."""
    best = day
    for year in (today.year - 1, today.year, today.year + 1):
        try:
            candidate = day.replace(year=year)
        except ValueError:
            continue
        if abs((candidate - today).days) < abs((best - today).days):
            best = candidate
    return best


def pjp_import_plan(file, uploaded_by):
    """Simpan file plan PJP. Plan salesman+bulan yang ada di file diganti seluruhnya."""
    frame = _pjp_read_frame(file)
    cols = {normalize_col(c): c for c in frame.columns}
    pick = {key: next((cols[c] for c in choices if c in cols), None) for key, choices in PJP_PLAN_COLUMNS.items()}
    missing = [label for key, label in (('date', 'Tanggal PJP'), ('salesman', 'Sales Name'), ('bp', 'BP Code'))
               if not pick[key]]
    if missing:
        raise ValueError('Kolom file PJP kurang: ' + ', '.join(missing))
    today = datetime.now(STOCK_TIMEZONE).date()
    rows, fixed = {}, 0
    for _, raw in frame.iterrows():
        value = pd.to_datetime(raw.get(pick['date']), errors='coerce', dayfirst=True)
        salesman = canonical_salesman(raw.get(pick['salesman']))
        bp = normalize_bp(raw.get(pick['bp']))
        if pd.isna(value) or not salesman or not bp:
            continue
        original = value.date()
        day = _pjp_fix_year(original, today)
        fixed += day != original
        rows[(day, salesman, bp)] = PJPPlan(
            plan_date=day, month=day.strftime('%Y-%m'), salesman=salesman, bp_code=bp,
            sales_id=_pjp_cell(raw, pick['sales_id'])[:40], dealer_name=_pjp_cell(raw, pick['dealer'])[:255],
            frequency=_pjp_cell(raw, pick['frequency']).upper()[:10], uploaded_by=uploaded_by,
        )
    if not rows:
        raise ValueError('Tidak ada baris plan yang valid di file.')
    scope = sorted({(p.salesman, p.month) for p in rows.values()})
    for salesman, month in scope:
        PJPPlan.query.filter_by(salesman=salesman, month=month).delete(synchronize_session=False)
    db.session.add_all(rows.values())
    db.session.commit()
    return len(rows), fixed, scope


PJP_LATLNG = re.compile(r'^\s*(-?\d+(?:\.\d+)?)\s*,\s*(-?\d+(?:\.\d+)?)\s*$')


def _pjp_latlng(value):
    m = PJP_LATLNG.match(value or '')
    if not m:
        return None
    lat, lng = float(m.group(1)), float(m.group(2))
    return (lat, lng) if -90 <= lat <= 90 and -180 <= lng <= 180 and (lat, lng) != (0.0, 0.0) else None


def _pjp_save_dealer_locations(points):
    """Gabungkan median titik per dealer dari file ini ke tabel DealerLocation."""
    if not points:
        return
    existing = {}
    bps = list(points)
    for i in range(0, len(bps), 500):
        existing.update({r.bp_code: r for r in DealerLocation.query.filter(DealerLocation.bp_code.in_(bps[i:i + 500]))})
    for bp, pts in points.items():
        lat = sorted(p[0] for p in pts)[len(pts) // 2]
        lng = sorted(p[1] for p in pts)[len(pts) // 2]
        row = existing.get(bp)
        if row is None:
            db.session.add(DealerLocation(bp_code=bp, lat=lat, lng=lng, points=len(pts)))
        else:
            total = (row.points or 0) + len(pts)
            row.lat = (row.lat * (row.points or 0) + lat * len(pts)) / total
            row.lng = (row.lng * (row.points or 0) + lng * len(pts)) / total
            row.points = total


def pjp_import_appsheet(file):
    """Import export AppSheet: Visit/Call beserta jam check-in/out, durasi, lokasi, dan Sakit/Izin.

    Hanya salesman tim Apple yang disimpan. Data lama tanpa jam check-in untuk
    salesman+tanggal yang sama diganti dengan data baru agar tidak terhitung ganda.
    """
    frame = _pjp_read_frame(file)
    cols = {normalize_col(c): c for c in frame.columns}
    required = ['tgl kunjungan', 'uniq sc', 'nama sales', 'aktivitas', 'nama dealer']
    missing = [c for c in required if c not in cols]
    if missing:
        raise ValueError('Kolom AppSheet kurang: ' + ', '.join(missing))
    team = known_apple_salesmen()
    parsed, dealer_points = {}, {}
    for _, raw in frame.iterrows():
        checkin = pd.to_datetime(raw.get(cols['tgl kunjungan']), errors='coerce')
        if pd.isna(checkin):
            continue  # termasuk baris catatan "Applied filters" di akhir export
        activity = _pjp_cell(raw, cols['aktivitas']).title()
        salesman = canonical_salesman(raw.get(cols['nama sales']))
        dealer = _pjp_cell(raw, cols['nama dealer'])
        match = re.match(r'^(\d+)\s+(.*)$', dealer)
        bp = normalize_bp(match.group(1)) if match else ''
        # Lokasi dealer diambil dari semua salesman (semua brand); detail visit hanya tim Apple.
        point = _pjp_latlng(_pjp_cell(raw, cols.get('lokasi'))) if bp and activity == 'Visit' else None
        if point:
            dealer_points.setdefault(bp, []).append(point)
        if activity not in PJP_ACTIVITY_TYPES or salesman not in team:
            continue
        if activity in ('Visit', 'Call') and not bp:
            continue
        checkout = pd.to_datetime(raw.get(cols.get('tgl selesai kunjungan')), errors='coerce') \
            if cols.get('tgl selesai kunjungan') else pd.NaT
        checkin = checkin.to_pydatetime().replace(tzinfo=None)
        checkout = None if pd.isna(checkout) else checkout.to_pydatetime().replace(tzinfo=None)
        uid = _pjp_cell(raw, cols['uniq sc'])
        row_hash_value = hashlib.sha256('|'.join(
            ['v2', uid, salesman, checkin.isoformat(), activity, bp]).encode('utf-8', 'ignore')).hexdigest()
        parsed[row_hash_value] = dict(
            source_uid=uid[:160], row_hash=row_hash_value, activity_date=checkin.date(), checkin_at=checkin,
            completed_at=checkout, salesman=salesman, bp_code=bp,
            dealer_name=(match.group(2) if match else dealer)[:255] or activity, activity_type=activity,
            result=_pjp_cell(raw, cols.get('hasil visit')), result_note=_pjp_cell(raw, cols.get('keterangan hasil visit')),
            duration=_pjp_cell(raw, cols.get('durasi kunjungan'))[:40], location=_pjp_cell(raw, cols.get('lokasi'))[:160],
        )
    _pjp_save_dealer_locations(dealer_points)
    if not parsed:
        db.session.commit()
        return len(frame), 0, 0
    names = {p['salesman'] for p in parsed.values()}
    dates = {p['activity_date'] for p in parsed.values()}
    replaced = AppSheetActivity.query.filter(
        AppSheetActivity.checkin_at.is_(None), AppSheetActivity.salesman.in_(names),
        AppSheetActivity.activity_date.in_(dates),
    ).delete(synchronize_session=False)
    hashes, existing = list(parsed), set()
    for i in range(0, len(hashes), 500):
        existing.update(h for (h,) in db.session.query(AppSheetActivity.row_hash)
                        .filter(AppSheetActivity.row_hash.in_(hashes[i:i + 500])))
    added = [AppSheetActivity(**p) for h, p in parsed.items() if h not in existing]
    db.session.add_all(added)
    db.session.commit()
    return len(frame), len(added), replaced


def _pjp_minutes(activity):
    if activity.checkin_at and activity.completed_at:
        return round((activity.completed_at - activity.checkin_at).total_seconds() / 60, 1)
    m = re.fullmatch(r'(\d+):(\d{2}):(\d{2})', activity.duration or '')
    return round(int(m.group(1)) * 60 + int(m.group(2)) + int(m.group(3)) / 60, 1) if m else None


def build_pjp_data(month):
    start, end = month_range(month)
    win_start = start - dt.timedelta(days=start.weekday())  # Senin minggu pertama
    win_end = end + dt.timedelta(days=6)                     # minggu terakhir utuh
    today = datetime.now(STOCK_TIMEZONE).date()
    targets, lookup = target_lookup_for_month(month)
    plans = PJPPlan.query.filter(PJPPlan.plan_date >= win_start, PJPPlan.plan_date <= win_end).all()
    team = {p.salesman for p in plans} | (set(lookup.team) & set(area_salesmen_for(month)))
    acts = AppSheetActivity.query.filter(
        AppSheetActivity.activity_date >= win_start, AppSheetActivity.activity_date <= win_end,
        AppSheetActivity.salesman.in_(list(team) or ['']),
    ).order_by(AppSheetActivity.activity_date, AppSheetActivity.checkin_at, AppSheetActivity.id).all()
    in_month = [a.activity_date for a in acts if start <= a.activity_date <= end]
    as_of = max(in_month) if in_month else start

    # Billing salesman yang sama (untuk EC, aktual bulan ini, BO/QVO, order terakhir).
    sales_by_key = {}
    bills, totals, last_order = {}, {}, {}
    if team:
        for day, raw_sales, code, category, amount in db.session.query(
                Billing.billing_date, Billing.salesman, Billing.sold_to_code, Billing.category,
                db.func.sum(Billing.nett_amount)).filter(
                Billing.billing_date >= start - dt.timedelta(days=PJP_BILLING_HISTORY_DAYS),
                Billing.billing_date <= win_end,
                db.func.lower(db.func.trim(Billing.salesman)).in_(salesman_keys(team)),
                Billing.category.in_(('Device', 'Macbook', 'ACC'))).group_by(
                Billing.billing_date, Billing.salesman, Billing.sold_to_code, Billing.category):
            s = sales_by_key.setdefault(raw_sales, canonical_salesman(raw_sales))
            bp, amount = normalize_bp(code), float(amount or 0)
            if amount <= 0:
                continue
            key = f'{s}|{bp}'
            if win_start <= day <= win_end:
                bills[f'{key}|{day.isoformat()}'] = bills.get(f'{key}|{day.isoformat()}', 0) + amount
            if start <= day <= end:
                rec = totals.setdefault(key, {'Device': 0.0, 'Macbook': 0.0, 'ACC': 0.0})
                rec[category] += amount
            if day <= end and (key not in last_order or day > last_order[key]):
                last_order[key] = day

    # Nama dealer dan depo per dealer.
    names = {}
    for t in targets:
        names.setdefault(normalize_bp(t.bp), normalize_text(t.dealer))
    for a in acts:
        if a.bp_code:
            names[a.bp_code] = normalize_text(a.dealer_name) or names.get(a.bp_code, a.bp_code)
    for p in plans:
        if p.dealer_name:
            names[p.bp_code] = p.dealer_name
    locations = _bp_location_depos()

    def salesman_depos(s):
        depos = set(lookup.salesman_depos.get(s, ()))
        if not depos:
            for name, valid_from, valid_to, history in SALESMAN_DEPO_HISTORY:
                if name == s and (valid_from is None or valid_from <= end) and (valid_to is None or valid_to >= start):
                    depos.update(history)
        return depos

    depo_cache = {}

    def known_depo(bp):
        target = lookup.get(bp)
        depo = canonical_depo(target.depo) if target is not None else locations.get(bp)
        return depo if depo and depo != 'Unmapped' else None

    # Lokasi dealer = median titik check-in AppSheet (4 bulan terakhir). Dipakai untuk menebak depo
    # dealer tanpa Target Master/Cust.Location milik salesman yang memegang lebih dari satu depo.
    points = {}
    for bp, loc in db.session.query(AppSheetActivity.bp_code, AppSheetActivity.location).filter(
            AppSheetActivity.activity_date >= start - dt.timedelta(days=120), AppSheetActivity.activity_date <= win_end,
            AppSheetActivity.location.isnot(None), AppSheetActivity.bp_code != ''):
        m = re.match(r'^\s*(-?\d+(?:\.\d+)?)\s*,\s*(-?\d+(?:\.\d+)?)\s*$', loc or '')
        if m:
            points.setdefault(normalize_bp(bp), []).append((float(m.group(1)), float(m.group(2))))
    coords = {bp: (sorted(p[0] for p in pts)[len(pts) // 2], sorted(p[1] for p in pts)[len(pts) // 2])
              for bp, pts in points.items()}
    # Lokasi dari check-in semua salesman (semua brand) diutamakan karena cakupannya lebih luas.
    coords.update({r.bp_code: (r.lat, r.lng) for r in DealerLocation.query.all()})
    reference = [(coords[bp], known_depo(bp)) for bp in coords if known_depo(bp)]

    def geo_depo(bp, allowed):
        point = coords.get(bp)
        if not point:
            return None
        nearest = sorted(((point[0] - ref[0]) ** 2 + (point[1] - ref[1]) ** 2, depo)
                         for ref, depo in reference if depo in allowed)[:3]
        votes = {}
        for _, depo in nearest:
            votes[depo] = votes.get(depo, 0) + 1
        return max(votes, key=lambda d: (votes[d], -[x[1] for x in nearest].index(d))) if votes else None

    def dealer_depo(s, bp):
        key = (s, bp)
        if key not in depo_cache:
            own = salesman_depos(s)
            depo = known_depo(bp)
            if not depo or (own and depo not in own):
                if len(own) == 1:
                    depo = next(iter(own))
                else:
                    allowed = own or set(AREA_DEPOS)
                    depo = geo_depo(bp, allowed) or depo or ''  # tidak diketahui: hanya ikut 'Semua depo'
            depo_cache[key] = depo
        return depo_cache[key]

    dealer_keys = {(p.salesman, p.bp_code) for p in plans} | {(a.salesman, a.bp_code) for a in acts if a.bp_code}
    target_by_key = {}
    for t in targets:
        owner, bp = canonical_salesman(t.salesman), normalize_bp(t.bp)
        if owner in team:
            target_by_key[f'{owner}|{bp}'] = float(t.device_target or 0) + float(t.macbook_target or 0) + float(t.acc_target or 0)
            dealer_keys.add((owner, bp))
    dinfo = {}
    for s, bp in dealer_keys:
        key = f'{s}|{bp}'
        rec = totals.get(key, {'Device': 0.0, 'Macbook': 0.0, 'ACC': 0.0})
        actual = rec['Device'] + rec['Macbook'] + rec['ACC']
        dinfo[key] = {
            'target': round(target_by_key.get(key, 0)), 'actual': round(actual),
            'bo': is_bo_amounts(rec['Device'], rec['Macbook']), 'qvo': actual >= QVO_THRESHOLD,
            'lastOrder': last_order[key].isoformat() if key in last_order else None,
            'depo': dealer_depo(s, bp),
        }
        names.setdefault(bp, bp)

    visits = []
    for a in acts:
        out = a.completed_at
        visits.append({
            'd': a.activity_date.isoformat(), 't': a.checkin_at.strftime('%H:%M') if a.checkin_at else '',
            's': a.salesman, 'a': a.activity_type, 'bp': a.bp_code or '',
            'o': out.strftime('%H:%M') if out else '', 'od': out.date().isoformat() if out else '',
            'dur': _pjp_minutes(a), 'h': a.result or '', 'k': a.result_note or '', 'loc': a.location or '',
            'depo': dealer_depo(a.salesman, a.bp_code) if a.bp_code else '',
        })
    leaves = PJPLeave.query.filter(PJPLeave.end_date >= win_start, PJPLeave.start_date <= win_end,
                                   PJPLeave.salesman.in_(list(team) or [''])).order_by(PJPLeave.start_date).all()
    active = {p.salesman for p in plans} | {a.salesman for a in acts} | {s for s, _ in dealer_keys}
    salesmen = []
    for s in order_salesmen(active & team):
        depos = sorted({dealer_depo(s2, bp) for s2, bp in dealer_keys if s2 == s} - {''})
        salesmen.append({'id': s, 'name': s, 'depos': depos})
    latest_billing = db.session.query(db.func.max(Billing.billing_date)).scalar()
    return {
        'month': month, 'monthStart': start.isoformat(), 'monthEnd': end.isoformat(),
        'asOf': as_of.isoformat(), 'today': today.isoformat(),
        'billingAsOf': latest_billing.isoformat() if latest_billing else None,
        'qvo': QVO_THRESHOLD, 'holidays': sorted(NATIONAL_HOLIDAYS_2026),
        'salesmen': salesmen, 'dealers': names,
        'plans': [{'d': p.plan_date.isoformat(), 's': p.salesman, 'bp': p.bp_code, 'f': p.frequency or '-',
                   'depo': dealer_depo(p.salesman, p.bp_code)} for p in plans],
        'visits': visits, 'bills': {k: round(v) for k, v in bills.items()}, 'dinfo': dinfo,
        'locs': {bp: f'{coords[bp][0]:.6f},{coords[bp][1]:.6f}' for _, bp in dealer_keys if bp in coords},
        'leave': [{'id': l.id, 's': l.salesman, 'a': l.start_date.isoformat(), 'b': l.end_date.isoformat(),
                   'j': l.kind, 'k': l.note or ''} for l in leaves],
    }


def _pjp_month_param(value):
    if value and re.fullmatch(r'\d{4}-(0[1-9]|1[0-2])', value):
        return value
    return datetime.now(STOCK_TIMEZONE).strftime('%Y-%m')


@app.route('/pjp', methods=['GET', 'POST'])
@login_required
def pjp():
    month = _pjp_month_param(request.values.get('month'))
    tab = request.values.get('tab') if request.values.get('tab') in ('today', 'mon', 'leave') else ''
    is_admin = session.get('role') == 'admin'
    if request.method == 'POST':
        if not is_admin:
            flash('Hanya Admin yang dapat mengubah data PJP.', 'danger')
            return redirect(url_for('pjp', month=month, tab=tab))
        action = request.form.get('action')
        try:
            if action == 'upload_plan':
                files = [f for f in request.files.getlist('plan_file') if f and f.filename]
                if not files:
                    raise ValueError('Pilih file plan PJP terlebih dahulu.')
                notes, months = [], set()
                for f in files:
                    count, fixed, scope = pjp_import_plan(f, session.get('username'))
                    months.update(m for _, m in scope)
                    who = ', '.join(sorted({s for s, _ in scope}))
                    notes.append(f'{f.filename}: {count} plan ({who})' + (f', {fixed} tanggal dikoreksi tahunnya' if fixed else ''))
                month = sorted(months)[0] if len(months) == 1 else month
                flash('Plan PJP tersimpan. ' + ' · '.join(notes), 'success')
            elif action == 'import':
                upload = request.files.get('appsheet_file')
                if not upload or not upload.filename:
                    raise ValueError('Pilih file export AppSheet terlebih dahulu.')
                read, added, replaced = pjp_import_appsheet(upload)
                flash(f'AppSheet diproses: {added} aktivitas baru dari {read} baris'
                      + (f', {replaced} data lama tanpa jam diganti' if replaced else '') + '.', 'success')
            elif action == 'leave_save':
                salesman = canonical_salesman(request.form.get('salesman'))
                start_date = dt.date.fromisoformat(request.form.get('start_date', ''))
                end_date = dt.date.fromisoformat(request.form.get('end_date', ''))
                kind = request.form.get('kind')
                if not salesman or kind not in PJP_LEAVE_KINDS:
                    raise ValueError('Salesman dan jenis wajib diisi.')
                if end_date < start_date:
                    raise ValueError('Tanggal selesai harus sama atau setelah tanggal mulai.')
                leave_id = request.form.get('leave_id')
                record = db.session.get(PJPLeave, int(leave_id)) if leave_id else PJPLeave(created_by=session.get('username'))
                if record is None:
                    raise ValueError('Data cuti tidak ditemukan.')
                record.salesman, record.start_date, record.end_date = salesman, start_date, end_date
                record.kind, record.note = kind, normalize_text(request.form.get('note'))[:255]
                db.session.add(record)
                db.session.commit()
                flash(f'{kind} {salesman} {start_date:%d/%m}–{end_date:%d/%m} tersimpan.', 'success')
            elif action == 'leave_delete':
                record = db.session.get(PJPLeave, int(request.form.get('leave_id', 0)))
                if record:
                    db.session.delete(record)
                    db.session.commit()
                    flash('Data cuti/sakit dihapus.', 'success')
            else:
                raise ValueError('Aksi tidak dikenal.')
        except Exception as exc:
            db.session.rollback()
            flash(f'Gagal menyimpan: {exc}', 'danger')
        return redirect(url_for('pjp', month=month, tab=tab or 'mon'))

    months = sorted({m for (m,) in db.session.query(PJPPlan.month).distinct()} | {_pjp_month_param(None), month}, reverse=True)
    return render_template('pjp.html', data=build_pjp_data(month), month=month, months=months,
                           is_admin=is_admin, tab=tab, focus_date=request.values.get('d', ''))


_closing_cache = {}
_closing_cache_lock = Lock()
_CLOSING_CACHE_SECONDS = 2 * 60 * 60


def _closing_state(key, month):
    """Small bounded, worker-local cache; the cookie contains only an opaque key."""
    now = time.monotonic()
    with _closing_cache_lock:
        for stale in [k for k, v in _closing_cache.items()
                      if now - v['touched'] > _CLOSING_CACHE_SECONDS]:
            _closing_cache.pop(stale, None)
        state = _closing_cache.get(key)
        if state is None or state['month'] != month:
            state = dict(month=month, baseline=None, slots={}, result=None, touched=now)
            _closing_cache[key] = state
        state['touched'] = now
        if len(_closing_cache) > 16:
            candidates = (k for k in _closing_cache if k != key)
            oldest = min(candidates, key=lambda k: _closing_cache[k]['touched'])
            _closing_cache.pop(oldest, None)
        return state


@app.route('/closing', methods=['GET', 'POST'])
def closing():
    key = session.setdefault('closing_cache_key', secrets.token_urlsafe(24))
    month = request.form.get('month') or request.args.get('month') or datetime.now().strftime('%Y-%m')
    if not re.fullmatch(r'\d{4}-(0[1-9]|1[0-2])', month):
        month = datetime.now().strftime('%Y-%m')
    state = _closing_state(key, month)
    error = None
    # Salesman area bulan ini (Target Master bulan itu, atau riwayat penugasan).
    closing_team = area_salesmen_for(month)
    if request.method == 'POST':
        # Satu slot bisa berisi beberapa file (mis. SO/DO 30 Okt + DO 31 Okt BC22).
        # File baru ditambahkan ke slot; file dengan isi sama diganti, bukan dihitung dua kali.
        incoming = {name: [f for f in request.files.getlist(name) if f and f.filename]
                    for name in request.files}
        incoming = {name: files for name, files in incoming.items() if files}
        clear_slot = request.form.get('clear_slot', '')
        if not incoming and not clear_slot:
            error = 'Pilih Billing Baseline atau file SO/DO untuk diupload.'
        elif any(not f.filename.lower().endswith('.xlsx') for files in incoming.values() for f in files):
            error = 'Gunakan file Excel .xlsx.'
        else:
            try:
                baseline = state['baseline']
                slots = dict(state['slots'])
                stamp = datetime.now(STOCK_TIMEZONE).strftime('%d/%m/%Y %H:%M')
                if clear_slot == 'billing':
                    baseline = None
                elif clear_slot in slots:
                    slots.pop(clear_slot)
                if 'billing' in incoming:
                    upload = incoming['billing'][-1]
                    parsed = parse_billing(io.BytesIO(upload.read()), month,
                                           classify, canonical_salesman, canonical_depo,
                                           team=closing_team)
                    baseline = dict(parsed=parsed, filename=secure_filename(upload.filename), uploaded_at=stamp)
                for slot in CLOSING_SLOTS:
                    if slot not in incoming:
                        continue
                    files = list(slots.get(slot, {}).get('files', []))
                    for upload in incoming[slot]:
                        content = upload.read()
                        digest = hashlib.sha1(content).hexdigest()
                        parsed = parse_so(io.BytesIO(content), slot, month, canonical_salesman,
                                          team=closing_team)
                        files = [f for f in files if f['digest'] != digest]
                        files.append(dict(digest=digest, filename=secure_filename(upload.filename),
                                          uploaded_at=stamp, parsed=parsed))
                    rows = [row for f in files for row in f['parsed']['rows']]
                    merged = dict(rows=rows, row_count=len(rows),
                                  so_count=len({row['so'] for row in rows}))
                    slots[slot] = dict(files=files, parsed=merged, uploaded_at=stamp,
                                       filename=', '.join(f['filename'] for f in files))
                result = None
                if baseline and slots:
                    start, end = month_range(month)
                    targets = MonthlyTarget.query.filter_by(month=month).all()
                    billing_rows = Billing.query.filter(
                        Billing.billing_date >= start, Billing.billing_date <= end,
                        db.func.lower(db.func.trim(Billing.salesman)).in_(salesman_keys(closing_team))
                    ).with_entities(Billing.billing_date, Billing.salesman, Billing.sold_to_code,
                                    Billing.sold_to_name, Billing.article, Billing.item_group,
                                    Billing.quantity, Billing.nett_amount,
                                    Billing.nett_amount_with_tax).all()
                    result = calculate(baseline['parsed'], {k: v['parsed'] for k, v in slots.items()},
                                       targets, billing_rows, classify, canonical_salesman, canonical_depo,
                                       team=closing_team)
                with _closing_cache_lock:
                    state.update(baseline=baseline, slots=slots, result=result, touched=time.monotonic())
            except (ValueError, OSError, KeyError, TypeError, BadZipFile) as exc:
                error = str(exc)
    status = {'billing': state['baseline'], **state['slots']}
    return render_template('closing.html', month=month, result=state['result'],
                           status=status, slots=CLOSING_SLOTS, error=error)


# ---------------------------------------------------------------------------
# Dealer Achievement Detail: dimuat bertahap.
# Halaman dashboard hanya merender DEALER_PAGE_SIZE dealer pertama. Daftar
# lengkap hasil hitungan halaman itu disimpan sementara di memori (per token)
# supaya tombol "Muat lagi" tidak perlu menghitung ulang / query ulang ke DB.
# Jika token sudah kedaluwarsa (mis. setelah restart), endpoint menghitung
# ulang dengan filter yang sama.
# ---------------------------------------------------------------------------
DEALER_PAGE_SIZE = 20
DEALER_CACHE_TTL_SECONDS = 30 * 60
DEALER_CACHE_MAX_ENTRIES = 24
_dealer_detail_cache = {}
_dealer_detail_cache_lock = Lock()


def _dealer_cache_owner():
    return (session.get('role') or 'viewer', session.get('user_id'))


def _store_dealer_detail(rows):
    token = secrets.token_urlsafe(16)
    now = time.time()
    with _dealer_detail_cache_lock:
        for key in [k for k, v in _dealer_detail_cache.items() if v['expires'] < now]:
            _dealer_detail_cache.pop(key, None)
        while len(_dealer_detail_cache) >= DEALER_CACHE_MAX_ENTRIES:
            oldest = min(_dealer_detail_cache, key=lambda k: _dealer_detail_cache[k]['expires'])
            _dealer_detail_cache.pop(oldest, None)
        _dealer_detail_cache[token] = {
            'rows': rows,
            'owner': _dealer_cache_owner(),
            'expires': now + DEALER_CACHE_TTL_SECONDS,
        }
    return token


def _load_dealer_detail(token):
    if not token:
        return None
    with _dealer_detail_cache_lock:
        entry = _dealer_detail_cache.get(token)
        if not entry or entry['expires'] < time.time() or entry['owner'] != _dealer_cache_owner():
            return None
        return entry['rows']


def _dealer_rows_for_tab(rows, tab):
    if not tab or tab == '__ALL__':
        return rows
    return [d for d in rows if d['salesman'] == tab]


def _last_upload_label():
    """Jam upload Billing Detail terakhir (WIB) untuk label di toolbar dashboard. Hanya membaca UploadLog."""
    try:
        last = db.session.query(db.func.max(UploadLog.uploaded_at)).filter(
            UploadLog.upload_mode == 'routine').scalar()
    except Exception:
        return ''
    if not last:
        return ''
    if last.tzinfo is None:
        last = last.replace(tzinfo=dt.timezone.utc)
    local = last.astimezone(ZoneInfo('Asia/Jakarta'))
    return f"{local.day} {['Jan','Feb','Mar','Apr','Mei','Jun','Jul','Agu','Sep','Okt','Nov','Des'][local.month - 1]} {local:%H.%M}"


def _dealer_rows_filtered(rows, args):
    """Cari / filter depo / urutkan Dealer Achievement Detail (desktop) dari baris yang sudah dihitung."""
    q = (args.get('dd_q') or '').strip().lower()
    depo = (args.get('dd_depo') or '').strip()
    sort = (args.get('dd_sort') or '').strip()
    out = rows
    if q:
        out = [d for d in out if q in str(d.get('dealer', '')).lower() or q in str(d.get('bp', '')).lower()]
    if depo:
        out = [d for d in out if str(d.get('depo', '')) == depo]

    def target(d):
        return float(d.get('device_target') or 0) + float(d.get('macbook_target') or 0) + float(d.get('acc_target') or 0)

    if sort == 'total':
        out = sorted(out, key=lambda d: (-float(d.get('total') or 0), d.get('dealer', '')))
    elif sort == 'ach':
        out = sorted(out, key=lambda d: (-(float(d.get('total') or 0) / target(d)) if target(d) else 1, d.get('dealer', '')))
    elif sort == 'gap':
        out = sorted(out, key=lambda d: (-(target(d) - float(d.get('total') or 0)) if target(d) else 1, d.get('dealer', '')))
    elif sort == 'sku':
        out = sorted(out, key=lambda d: (-int(d.get('sku') or 0), -float(d.get('total') or 0)))
    return out


@app.route('/')
def dashboard():
    context = _dashboard_context()
    dealer_detail = context['dealer_detail']
    mobile_salesman = context['table'][0]['salesman'] if context['table'] else '__ALL__'
    mobile_rows = _dealer_rows_for_tab(dealer_detail, mobile_salesman)
    context.update(
        dealer_token=_store_dealer_detail(dealer_detail),
        dealer_page_size=DEALER_PAGE_SIZE,
        dealer_desktop_rows=dealer_detail[:DEALER_PAGE_SIZE],
        dealer_desktop_total=len(dealer_detail),
        dealer_mobile_salesman=mobile_salesman,
        dealer_mobile_rows=mobile_rows[:DEALER_PAGE_SIZE],
        dealer_mobile_total=len(mobile_rows),
        last_upload_at=_last_upload_label(),
    )
    return render_template('dashboard.html', **context)


@app.route('/dashboard/dealers')
def dashboard_dealers():
    token = request.args.get('token', '')
    rows = _load_dealer_detail(token)
    if rows is None:
        # Token kedaluwarsa: hitung ulang dengan filter dashboard yang sama
        # (month, depo, salesman ikut dikirim di query string).
        rows = _dashboard_context()['dealer_detail']
        token = _store_dealer_detail(rows)

    tab = request.args.get('tab', '__ALL__')
    selected = _dealer_rows_for_tab(rows, tab)
    total = len(selected)

    if request.args.get('format') == 'data':
        # Dipakai fitur Download JPG: seluruh dealer untuk salesman terpilih.
        return jsonify(token=token, total=total, rows=selected)

    if request.args.get('view') != 'mobile':
        selected = _dealer_rows_filtered(selected, request.args)
        total = len(selected)

    try:
        offset = max(0, int(request.args.get('offset', 0)))
    except (TypeError, ValueError):
        offset = 0
    try:
        limit = int(request.args.get('limit', DEALER_PAGE_SIZE))
    except (TypeError, ValueError):
        limit = DEALER_PAGE_SIZE
    limit = min(max(1, limit), 100)

    page = selected[offset:offset + limit]
    view = 'mobile' if request.args.get('view') == 'mobile' else 'desktop'
    macro = get_template_attribute(
        '_dealer_detail_rows.html', 'dealer_card' if view == 'mobile' else 'dealer_row'
    )
    html = ''.join(str(macro(d)) for d in page)
    return jsonify(
        token=token, view=view, tab=tab, html=html,
        offset=offset, shown=offset + len(page), total=total,
        has_more=offset + len(page) < total,
    )


def _type_detail(lines, tab):
    """Kelompokkan baris billing per SKU: total, rincian warna, dan dealer yang ambil."""
    types = {}
    for sku, cat, colour, owner, depo, bp, dealer, qty, value, day in lines:
        if tab and tab != '__ALL__' and owner != tab:
            continue
        t = types.setdefault(sku, {'type': sku, 'cat': cat, 'qty': 0.0, 'value': 0.0, 'last': None,
                                   'colours': {}, 'dealers': {}})
        t['qty'] += qty
        t['value'] += value
        if day and (t['last'] is None or day > t['last']):
            t['last'] = day
        if colour:
            c = t['colours'].setdefault(colour, {'name': colour, 'qty': 0.0, 'value': 0.0})
            c['qty'] += qty
            c['value'] += value
        key = (bp, owner, depo, colour)
        row = t['dealers'].setdefault(key, {'bp': bp, 'dealer': dealer, 'salesman': owner,
                                            'depo': 'Tanpa Depo' if depo == 'Unmapped' else depo,
                                            'colour': colour, 'qty': 0.0, 'value': 0.0, 'dates': set()})
        row['qty'] += qty
        row['value'] += value
        if day:
            row['dates'].add(day.isoformat())

    out = []
    for t in types.values():
        # Lewati tipe yang bersih nol (mis. terjual lalu diretur penuh).
        if abs(t['qty']) < 1e-9 and abs(t['value']) < 1:
            continue
        dealers = [dict(r, dates=sorted(r['dates'])) for r in t['dealers'].values()
                   if abs(r['qty']) > 1e-9 or abs(r['value']) >= 1]
        dealers.sort(key=lambda r: (-r['qty'], -r['value'], r['dealer']))
        out.append({
            'type': t['type'], 'cat': t['cat'], 'qty': t['qty'], 'value': t['value'],
            'last': t['last'].isoformat() if t['last'] else '',
            'dealer_count': len({(r['bp'], r['salesman']) for r in dealers}),
            'colours': sorted((c for c in t['colours'].values() if abs(c['qty']) > 1e-9),
                              key=lambda c: (-c['qty'], c['name'])),
            'dealers': dealers,
        })
    out.sort(key=lambda t: (-t['value'], t['type']))
    return out


@app.route('/dashboard/types')
def dashboard_types():
    """Type Detail: tipe yang terjual sesuai filter dashboard, dimuat saat tab dibuka."""
    lines = _dashboard_context().get('type_lines') or []
    return jsonify(types=_type_detail(lines, request.args.get('tab', '__ALL__')))


def _category_items_list(items):
    """Ubah dict item MacBook/ACC jadi list urut nilai terbesar (tanggal jadi list ISO)."""
    return sorted(
        ({'type': it['type'], 'qty': it['qty'], 'value': it['value'],
          'dates': sorted(it.get('dates') or ())} for it in items.values()),
        key=lambda item: (-item['value'], item['type'].lower()),
    )


@app.route('/dashboard/dealer-items')
def dashboard_dealer_items():
    """Rincian item MacBook / ACC satu dealer, dimuat saat angka di tabel diklik."""
    cat = request.args.get('cat', '').lower()
    field = {'macbook': 'macbook_items', 'acc': 'acc_items'}.get(cat)
    if not field:
        return jsonify(error='Kategori tidak dikenal'), 400
    token = request.args.get('token', '')
    rows = _load_dealer_detail(token)
    if rows is None:
        rows = _dashboard_context()['dealer_detail']
        token = _store_dealer_detail(rows)

    bp = str(request.args.get('bp', '')).strip()
    salesman = str(request.args.get('salesman', '')).strip().lower()
    depo = str(request.args.get('depo', '')).strip().lower()
    matches = [d for d in rows if str(d.get('bp') or '').strip() == bp]
    if salesman:
        matches = [d for d in matches if str(d.get('salesman') or '').strip().lower() == salesman] or matches
    if depo and len(matches) > 1:
        def depo_label(d):
            v = str(d.get('depo') or '').strip()
            return ('tanpa depo' if v == 'Unmapped' else v).lower()
        matches = [d for d in matches if depo_label(d) == depo] or matches
    if not matches:
        return jsonify(token=token, items=[], dealer='', bp=bp)
    d = matches[0]
    return jsonify(token=token, items=d.get(field) or [], dealer=d.get('dealer') or '',
                   bp=d.get('bp') or bp, salesman=d.get('salesman') or '', depo=d.get('depo') or '')


# Kolom Billing yang benar-benar dipakai dashboard (hemat transfer Neon).
DASHBOARD_BILLING_COLUMNS = (
    Billing.billing_date, Billing.salesman, Billing.sold_to_code, Billing.sold_to_name,
    Billing.item_group, Billing.article, Billing.quantity, Billing.nett_amount,
    Billing.category, Billing.cust_location,
)

# Cache hasil hitungan dashboard di memori worker. Kunci = role + filter URL +
# id upload Billing/Target terakhir, jadi cache otomatis basi setelah upload.
DASHBOARD_CACHE_TTL_SECONDS = 6 * 60 * 60
DASHBOARD_CACHE_MAX_ENTRIES = 32
DASHBOARD_CACHE_IGNORED_ARGS = {'token', 'offset', 'limit', 'tab', 'view', 'format'}
_dashboard_cache = {}
_dashboard_cache_lock = Lock()


def _dashboard_cache_key():
    billing_upload = db.session.query(db.func.max(UploadLog.id)).filter(
        or_(UploadLog.upload_mode.is_(None), UploadLog.upload_mode != 'cross_brand')).scalar()
    target_upload = db.session.query(db.func.max(TargetUploadLog.id)).scalar()
    args = tuple(sorted(
        (key, tuple(sorted(request.args.getlist(key))))
        for key in request.args if key not in DASHBOARD_CACHE_IGNORED_ARGS
    ))
    return (session.get('role') or 'viewer', args, billing_upload, target_upload)


def _dashboard_context():
    if 'user_id' not in session:
        session['username'] = 'Viewer'
        session['role'] = 'viewer'
    key = _dashboard_cache_key()
    now = time.time()
    with _dashboard_cache_lock:
        hit = _dashboard_cache.get(key)
        if hit and hit['expires'] > now:
            context = dict(hit['context'])
        else:
            context = None
    if context is None:
        context = _dashboard_context_uncached()
        with _dashboard_cache_lock:
            for stale in [k for k, v in _dashboard_cache.items() if v['expires'] <= now]:
                _dashboard_cache.pop(stale, None)
            while len(_dashboard_cache) >= DASHBOARD_CACHE_MAX_ENTRIES:
                oldest = min(_dashboard_cache, key=lambda k: _dashboard_cache[k]['expires'])
                _dashboard_cache.pop(oldest, None)
            _dashboard_cache[key] = {'context': context, 'expires': now + DASHBOARD_CACHE_TTL_SECONDS}
        context = dict(context)
    # Log upload kecil dan berisi objek database: selalu dibaca segar.
    context['uploads'] = UploadLog.query.order_by(UploadLog.uploaded_at.desc()).limit(6).all()
    context['target_uploads'] = TargetUploadLog.query.order_by(TargetUploadLog.uploaded_at.desc()).limit(6).all()
    return context


def _dashboard_context_uncached():
    # Public Viewer mode:
    # anyone with the dashboard URL may view reports without logging in.
    # Admin-only routes still require a real authenticated admin session.
    if 'user_id' not in session:
        session['username'] = 'Viewer'
        session['role'] = 'viewer'
    latest = db.session.query(db.func.max(Billing.billing_date)).scalar()
    latest_target_month = db.session.query(db.func.max(MonthlyTarget.month)).scalar()
    default_month = latest.strftime('%Y-%m') if latest else (latest_target_month or datetime.now().strftime('%Y-%m'))
    month = request.args.get('month', default_month)
    qvo_basis_requested = request.args.get('qvo_basis', '')
    qvo_basis = 'non_ppn' if qvo_basis_requested == 'non_ppn' else 'with_ppn'

    # Multi-select Depo.
    # IMPORTANT: Viewer restriction is enforced in backend, not only hidden in HTML,
    # so a Viewer cannot expose another depo by editing the URL manually.
    requested_depos = [
        normalize_text(x)
        for x in request.args.getlist('depo')
        if normalize_text(x)
    ]

    if session.get('role') == 'admin':
        # Dashboard awal selalu menampilkan tiga depo operasional utama.
        depo_filters = requested_depos or VIEWER_ALLOWED_DEPOS.copy()
    else:
        allowed = set(VIEWER_ALLOWED_DEPOS)
        depo_filters = [d for d in requested_depos if d in allowed]

        # No valid selection means "All Viewer Depo", not "All Company Depo".
        # Therefore Viewer always remains scoped to Cempaka + Serang + Cilegon.
        if not depo_filters:
            depo_filters = VIEWER_ALLOWED_DEPOS.copy()

    # Multi-select Salesman. No selection means All Salesman.
    requested_salesmen = [
        canonical_salesman(x)
        for x in request.args.getlist('salesman')
        if canonical_salesman(x)
    ]
    start, end = month_range(month)

    monthly_targets, target_by_bp = target_lookup_for_month(month)
    billing_rows = db.session.query(*DASHBOARD_BILLING_COLUMNS).filter(
        Billing.billing_date >= start, Billing.billing_date <= end).all()

    # Build period-specific Depo <-> Salesman mapping from Monthly Target.
    # The target file for the selected month is the source of truth.
    target_depos_by_salesman = {}
    target_salesmen_by_depo = {}
    mapping_rows = list(monthly_targets) + [a for intervals in target_by_bp.assignments.values() for a in intervals]
    for t in mapping_rows:
        s = canonical_salesman(t.salesman)
        d = normalize_text(t.depo)
        if s not in target_by_bp.team or not d or d == 'Unmapped':
            continue
        target_depos_by_salesman.setdefault(s, set()).add(d)
        target_salesmen_by_depo.setdefault(d, set()).add(s)

    all_depos = sorted(target_salesmen_by_depo.keys())

    if session.get('role') == 'admin':
        depos = all_depos
    else:
        available = set(all_depos)
        depos = [d for d in VIEWER_ALLOWED_DEPOS if d in available]

    requested_set = {
        s for s in requested_salesmen
        if s in target_by_bp.team
    }

    # Cascading Salesman -> Depo:
    # when one or more salesmen are selected, the active Depo scope follows
    # the Depo values assigned to them in Monthly Target for this month.
    if mapping_rows and requested_set and not requested_depos:
        mapped_depos = set()
        for salesman in requested_set:
            mapped_depos.update(target_depos_by_salesman.get(salesman, set()))

        if session.get('role') != 'admin':
            mapped_depos &= set(VIEWER_ALLOWED_DEPOS)

        if mapped_depos:
            ordered_depos = all_depos if session.get('role') == 'admin' else VIEWER_ALLOWED_DEPOS
            depo_filters = [d for d in ordered_depos if d in mapped_depos]

    # Full operational scope is only the default three-depo Apple viewer scope.
    full_operational_scope = set(depo_filters) == set(VIEWER_ALLOWED_DEPOS)

    # Salesman dropdown contains every locked Apple salesman mapped in the
    # Monthly Target for the active month.  It is intentionally NOT narrowed
    # by the current Depo selection, so the user can select (for example)
    # Michael while Cempaka is currently active and the Depo filter can then
    # cascade to Roxy.
    salesman_options = set()
    if mapping_rows:
        salesman_options.update(target_depos_by_salesman.keys())
    else:
        # Before a target is uploaded, fall back to valid locked billing owners.
        for r in billing_rows:
            owner, _, _, _ = resolve_billing_owner(r, target_by_bp)
            if owner:
                salesman_options.add(owner)

    # Do not allow unexpected/raw billing names to create dashboard rows/options.
    salesmen = order_salesmen(salesman_options)

    # Explicit salesman selection wins and already cascades Depo above.
    if requested_set:
        salesman_filters = [s for s in salesmen if s in requested_set]
    elif mapping_rows and depo_filters:
        # Default / Depo-only state:
        # immediately select every locked Apple salesman mapped to the active
        # Depo scope in Monthly Target. Therefore the initial Viewer/Admin
        # dashboard state Cempaka + Serang + Cilegon shows Zefanya + Rafhyski
        # + Ikmah instead of "All Salesman".
        mapped_salesmen = set()
        for d in depo_filters:
            mapped_salesmen.update(target_salesmen_by_depo.get(d, set()))
        salesman_filters = order_salesmen(mapped_salesmen)
    else:
        salesman_filters = []

    # BO belongs to the salesman, not to a depo mapping. Calculate it from all
    # billing rows in the selected month before applying any depo filter, so a
    # BP remains part of the salesman's BO whether it is mapped or UNMAPPED.
    # The (salesman, BP) key also prevents the same BP from being counted twice.
    bo_billing = []
    bo_dealer_names = {}
    bo_amounts_by_owner_bp = {}
    for r in billing_rows:
        owner, owner_depo, owner_dealer, _ = resolve_billing_owner(r, target_by_bp)
        if not owner or (salesman_filters and owner not in salesman_filters):
            continue
        # Viewer authorization remains narrower than admin; BO can include an
        # unmapped BP, but must not reveal a mapped dealer outside allowed areas.
        if session.get('role') != 'admin' and owner_depo not in VIEWER_ALLOWED_DEPOS + ['Unmapped']:
            continue
        bp = normalize_bp(r.sold_to_code)
        if not bp:
            continue
        bo_billing.append((r, owner))
        meta = bo_dealer_names.setdefault((owner, bp), {'salesman': owner, 'bp': bp,
                                                       'depo': owner_depo, 'dealer': owner_dealer})
        meta['depo'] = ', '.join(sorted(set(meta['depo'].split(', ')) | {owner_depo}))
        amounts = bo_amounts_by_owner_bp.setdefault(
            (owner, bp), {'device': 0.0, 'macbook': 0.0}
        )
        if r.category == 'Device':
            amounts['device'] += float(r.nett_amount or 0)
        elif r.category == 'Macbook':
            amounts['macbook'] += float(r.nett_amount or 0)

    bo_actual_by_salesman = {}
    bo_dealer_keys = set()
    for (owner, bp), amounts in bo_amounts_by_owner_bp.items():
        if is_bo_amounts(amounts['device'], amounts['macbook']):
            bo_dealer_keys.add((owner, bp))
            bo_actual_by_salesman[owner] = bo_actual_by_salesman.get(owner, 0) + 1

    # Target rows in the active scope.
    scoped_targets = [
        t for t in monthly_targets
        if matches_scope(t.salesman, t.depo, salesman_filters, depo_filters)
    ]

    # Saat ketiga depo operasional utama ditampilkan bersama, achievement harus
    # mengikuti Salesman Name pada Billing Detail. Jangan membuang transaksi
    # hanya karena BP belum ada di Target Master atau metadata depo BP berbeda.
    # Filter depo tetap dipakai saat pengguna memilih sebagian depo supaya
    # pembagian Serang/Cilegon (khususnya untuk Ikmah) tetap akurat.

    # Dealer master starts with all monthly target dealers so zero-achievement dealers remain visible.
    dealer = {}
    for t in scoped_targets:
        bp = normalize_bp(t.bp)
        key = (canonical_salesman(t.salesman), bp, t.depo)
        dealer[key] = {
            'salesman': t.salesman, 'depo': t.depo, 'bp': bp, 'dealer': t.dealer,
            'Device': 0.0, 'Macbook': 0.0, 'ACC': 0.0, 'skus': set(), 'last_date': None,
            'device_items': {}, 'macbook_items': {}, 'acc_items': {},
            'device_target': float(t.device_target or 0), 'macbook_target': float(t.macbook_target or 0),
            'acc_target': float(t.acc_target or 0), 'bo_target': int(t.bo_target or 0), 'qvo_target': int(t.qvo_target or 0),
            'is_target': True, 'has_target_allocation': True
        }

    def billing_in_dashboard_scope(owner, depo, target):
        # Salesman yang pegang beberapa depo (mis. Serang + Cilegon): dealer tanpa
        # depo jelas tetap tampil bila semua depo salesman itu sedang dipilih.
        ikmah_unmapped_combined_scope = (
            target is None and depo == 'Unmapped'
            and len(target_depos_by_salesman.get(owner, ())) > 1
            and target_depos_by_salesman[owner].issubset(set(depo_filters))
        )
        if depo == 'Unmapped' and (full_operational_scope or ikmah_unmapped_combined_scope
                                  or (session.get('role') == 'admin' and bool(requested_set))):
            return owner in target_by_bp.team and (not salesman_filters or owner in salesman_filters)
        return matches_scope(owner, depo, salesman_filters, depo_filters, target_by_bp.team)

    scoped_billing = []
    type_lines = []
    for r in billing_rows:
        owner, depo, dealer_name, target = resolve_billing_owner(r, target_by_bp)

        # Invalid cross-salesman mapped rows and non-Apple unmapped rows return
        # an empty owner from resolve_billing_owner and are ignored everywhere.
        if not owner:
            continue

        if not billing_in_dashboard_scope(owner, depo, target):
            continue
        scoped_billing.append((r, owner, depo))
        bp = normalize_bp(r.sold_to_code)
        dealer_key = (canonical_salesman(owner), bp, depo)
        allocated_target = target if (target and canonical_salesman(target.salesman) == owner
                                      and target.depo == depo) else None
        d = dealer.setdefault(dealer_key, {
            'salesman': owner, 'depo': depo, 'bp': bp, 'dealer': dealer_name,
            'Device': 0.0, 'Macbook': 0.0, 'ACC': 0.0, 'skus': set(), 'last_date': None,
            'device_items': {}, 'macbook_items': {}, 'acc_items': {},
            'device_target': float(allocated_target.device_target or 0) if allocated_target else 0,
            'macbook_target': float(allocated_target.macbook_target or 0) if allocated_target else 0,
            'acc_target': float(allocated_target.acc_target or 0) if allocated_target else 0,
            'bo_target': int(allocated_target.bo_target or 0) if allocated_target else 0,
            'qvo_target': int(allocated_target.qvo_target or 0) if allocated_target else 0,
            'is_target': bp in target_by_bp.assignments,
            'has_target_allocation': bool(allocated_target)
        })
        if r.category in ('Device','Macbook','ACC'):
            d[r.category] += float(r.nett_amount or 0)
        if r.category == 'Device':
            item_name = normalize_text(r.article) or '(Tanpa deskripsi)'
            item = d['device_items'].setdefault(item_name, {
                'type': item_name, 'qty': 0.0, 'value': 0.0,
            })
            item['qty'] += float(r.quantity or 0)
            item['value'] += float(r.nett_amount or 0)
        elif r.category in ('Macbook', 'ACC'):
            # Rincian item MacBook/ACC untuk pop-up di Dealer Achievement Detail.
            bucket = d['macbook_items' if r.category == 'Macbook' else 'acc_items']
            item_name = normalize_text(r.article) or '(Tanpa deskripsi)'
            item = bucket.setdefault(item_name, {
                'type': item_name, 'qty': 0.0, 'value': 0.0, 'dates': set(),
            })
            item['qty'] += float(r.quantity or 0)
            item['value'] += float(r.nett_amount or 0)
            if r.billing_date:
                item['dates'].add(r.billing_date.isoformat())
        # Recalculate SKU from Article Description on every dashboard load.
        # KPI SKU includes Device + Macbook + ACC. Historical stored sku_key
        # values are intentionally ignored so the latest normalization rule
        # automatically corrects old billing data.
        if r.category in ('Device', 'Macbook', 'ACC'):
            current_sku = sku_from_article(r.article, r.item_group)
            if current_sku:
                d['skus'].add(current_sku)
        if d['last_date'] is None or r.billing_date > d['last_date']:
            d['last_date'] = r.billing_date
        # Bahan menu Type Detail: satu baris per transaksi, dikelompokkan saat tab dibuka.
        if r.category in ('Device', 'Macbook', 'ACC'):
            type_lines.append((
                sku_from_article(r.article, r.item_group) or (normalize_text(r.article) or '(Tanpa deskripsi)').upper(),
                r.category, colour_from_article(r.article, r.item_group),
                owner, depo, bp, d['dealer'],
                float(r.quantity or 0), float(r.nett_amount or 0), r.billing_date,
            ))

    # Salesman target totals from Monthly Target.
    salesman_target = {}
    for t in scoped_targets:
        s = salesman_target.setdefault(t.salesman, {'device':0.0,'macbook':0.0,'acc':0.0,'bo':0,'qvo':0,'dealers':0})
        s['device'] += float(t.device_target or 0)
        s['macbook'] += float(t.macbook_target or 0)
        s['acc'] += float(t.acc_target or 0)
        s['bo'] += int(t.bo_target or 0)
        s['qvo'] += int(t.qvo_target or 0)
        s['dealers'] += 1

    salesman_actual = {}
    sku_detail = []
    dealer_detail = []
    active_dealers = 0
    owner_dealers = scoped_dealer_totals(dealer.values())
    for dealer_key, d in dealer.items():
        bp = d['bp']
        total = d['Device'] + d['Macbook'] + d['ACC']
        owner_total = owner_dealers[(d['salesman'], bp)]
        bo = is_bo_amounts(owner_total['Device'], owner_total['Macbook'])
        qvo = sum(owner_total[k] for k in ('Device', 'Macbook', 'ACC')) >= QVO_THRESHOLD
        sku_count = len(owner_total['skus'])
        bucket = sku_bucket(sku_count)
        if total != 0:
            active_dealers += 1
        s = salesman_actual.setdefault(d['salesman'], {
            'device':0.0,'macbook':0.0,'acc':0.0,'bo':0,'qvo':0,
            'sku_bins':{'1':0,'2-3':0,'4-6':0,'7-10':0,'>10':0}
        })
        s['device'] += d['Device']; s['macbook'] += d['Macbook']; s['acc'] += d['ACC']
        dealer_detail.append({
            'salesman': d['salesman'], 'depo': d['depo'], 'bp': bp, 'dealer': d['dealer'],
            'device': d['Device'], 'macbook': d['Macbook'], 'acc': d['ACC'], 'total': total,
            'device_target': d['device_target'], 'macbook_target': d['macbook_target'], 'acc_target': d['acc_target'],
            'bo': bo, 'qvo': qvo, 'sku': sku_count,
            'sku_list': sorted(owner_total['skus']),
            'device_items': sorted(
                d['device_items'].values(),
                key=lambda item: (-item['value'], item['type'].lower()),
            ),
            'macbook_items': _category_items_list(d['macbook_items']),
            'acc_items': _category_items_list(d['acc_items']),
            'is_target': d['is_target'], 'has_target_allocation': d['has_target_allocation']
        })

    active_dealers = 0
    for d in owner_dealers.values():
        s = salesman_actual[d['salesman']]
        total = sum(d[k] for k in ('Device', 'Macbook', 'ACC'))
        if total != 0:
            active_dealers += 1
        s['bo'] += int(is_bo_amounts(d['Device'], d['Macbook']))
        s['qvo'] += int(total >= QVO_THRESHOLD)
        if (d['salesman'], d['bp']) in bo_dealer_keys:
            count = len(d['skus'])
            bucket = sku_bucket(count)
            if bucket in s['sku_bins']:
                s['sku_bins'][bucket] += 1
            if count:
                sku_detail.append(dict(salesman=d['salesman'], depo=', '.join(sorted(d['depos'])),
                    bp=d['bp'], dealer=d['dealer'], sku_count=count, bucket=bucket, sku_list=sorted(d['skus'])))

    # Replace the depo-scoped BO subtotal with the salesman-owned BO total.
    # Revenue, QVO, SKU, and dealer detail intentionally remain depo-scoped.
    for salesman, actual_bo in bo_actual_by_salesman.items():
        if salesman not in salesmen:
            continue
        s = salesman_actual.setdefault(salesman, {
            'device':0.0,'macbook':0.0,'acc':0.0,'bo':0,'qvo':0,
            'sku_bins':{'1':0,'2-3':0,'4-6':0,'7-10':0,'>10':0}
        })
        s['bo'] = actual_bo

    all_people_found = set(salesman_target) | set(salesman_actual)
    all_people = order_salesmen(all_people_found)
    table = []
    for salesman in all_people:
        a = salesman_actual.get(salesman, {'device':0,'macbook':0,'acc':0,'bo':0,'qvo':0,'sku_bins':{'1':0,'2-3':0,'4-6':0,'7-10':0,'>10':0}})
        t = salesman_target.get(salesman, {'device':0,'macbook':0,'acc':0,'bo':0,'qvo':0,'dealers':0})
        total = a['device'] + a['macbook'] + a['acc']
        target_total = t['device'] + t['macbook'] + t['acc']
        # Target BO dikunci 25 per salesman (tidak lagi dijumlah dari Target Master),
        # sehingga target mingguan Speed Distribution sama: 19 / 23 / 25 / 25.
        bo_target = BO_TARGET_PER_SALESMAN
        current_week = min(4, max(1, ((max([r.billing_date.day for r,owner in bo_billing if owner == salesman], default=1)-1)//7)+1))
        current_speed_target = weekly_targets(bo_target)[current_week]
        device_pct = a['device']/t['device']*100 if t['device'] else 0
        mac_pct = a['macbook']/t['macbook']*100 if t['macbook'] else 0
        acc_pct = a['acc']/t['acc']*100 if t['acc'] else 0
        bo_pct = a['bo']/bo_target*100 if bo_target else 0
        sales_pct = total/target_total*100 if target_total else 0
        bins = a['sku_bins']
        sku_target_map = dashboard_sku_targets()
        sku_score = sum(min(bins[b], t) for b, t in sku_target_map.items())
        sku_pct = sku_score/sum(sku_target_map.values())*100 if sum(sku_target_map.values()) else 0
        health = 'Green' if a['bo'] >= current_speed_target else ('Amber' if a['bo'] >= max(1, math.ceil(current_speed_target*0.9)) else 'Red')
        table.append({
            'salesman':salesman,'device':a['device'],'macbook':a['macbook'],'acc':a['acc'],'total':total,
            'device_target':t['device'],'macbook_target':t['macbook'],'acc_target':t['acc'],'target_total':target_total,
            'device_pct':device_pct,'macbook_pct':mac_pct,'acc_pct':acc_pct,'sales_pct':sales_pct,
            'bo':a['bo'],'bo_target':bo_target,'bo_pct':bo_pct,'qvo':a['qvo'],'qvo_target':t['qvo'],
            'sku_bins':bins,'sku_score':sku_score,'sku_pct':sku_pct,'health':health,
            'overall_score':(bo_pct*0.45)+(sku_pct*0.30)+(min(sales_pct,150)*0.25)
        })

    leaderboard = sorted(table, key=lambda x:(x['overall_score'],x['bo'],x['qvo'],x['total']), reverse=True)
    for idx, x in enumerate(leaderboard,1): x['rank']=idx
    rank_map = {x['salesman']:x['rank'] for x in leaderboard}
    for x in table: x['rank']=rank_map.get(x['salesman'])
    table.sort(key=lambda x:x['rank'] or 999)

    # Speed Distribution per salesman and per week, cumulative BO. Future weeks are left blank.
    latest_in_scope = max([r.billing_date for r,_,_ in scoped_billing], default=None)

    # Time Gone follows the latest billing date in the active scope.
    working_days_elapsed, working_days_total, timegone_pct = working_day_progress(
        start, end, latest_in_scope or start
    )

    speed_rows = []
    for x in table:
        wk_targets = weekly_targets(x['bo_target'])
        weekly = {}
        # Speed Distribution follows the same salesman-owned BO rule and must
        # therefore include both mapped and UNMAPPED BP rows.
        person_rows = [(r, owner) for r, owner in bo_billing if owner == x['salesman']]
        for w in range(1,5):
            is_active = bool(latest_in_scope and latest_in_scope.day >= WEEK_START_DAY[w])
            if not is_active:
                weekly[w] = {'target':wk_targets[w], 'actual':None, 'pct':None, 'status':'Future'}
                continue
            cutoff_day = min(WEEK_END_DAY[w], end.day, latest_in_scope.day)
            cutoff = start.replace(day=cutoff_day)
            bo_by_bp = {}
            for r,owner in person_rows:
                if r.billing_date > cutoff:
                    continue
                bp = normalize_bp(r.sold_to_code)
                vals = bo_by_bp.setdefault(bp, {'device':0.0,'macbook':0.0})
                if r.category == 'Device': vals['device'] += float(r.nett_amount or 0)
                elif r.category == 'Macbook': vals['macbook'] += float(r.nett_amount or 0)
            actual = sum(1 for v in bo_by_bp.values() if is_bo_amounts(v['device'], v['macbook']))
            pct = actual/wk_targets[w]*100 if wk_targets[w] else 0
            weekly[w] = {'target':wk_targets[w], 'actual':actual, 'pct':pct, 'status':'On Track' if actual>=wk_targets[w] else 'Need Push'}
        speed_rows.append({'salesman':x['salesman'],'weeks':weekly})

    sku_rows = [{'salesman':x['salesman'], **x['sku_bins']} for x in table]

    cards = {
        'sales': sum(x['total'] for x in table),
        'sales_target': sum(x['target_total'] for x in table),
        'device': sum(x['device'] for x in table), 'device_target':sum(x['device_target'] for x in table),
        'macbook': sum(x['macbook'] for x in table), 'macbook_target':sum(x['macbook_target'] for x in table),
        'acc': sum(x['acc'] for x in table), 'acc_target':sum(x['acc_target'] for x in table),
        'bo': sum(x['bo'] for x in table), 'bo_target':sum(x['bo_target'] for x in table),
        'qvo': sum(x['qvo'] for x in table), 'qvo_target':sum(x['qvo_target'] for x in table),
        'dealers': active_dealers, 'target_dealers':len(scoped_targets), 'salesmen':len(table)
    }
    cards['sales_pct'] = cards['sales']/cards['sales_target']*100 if cards['sales_target'] else 0
    cards['device_pct'] = cards['device']/cards['device_target']*100 if cards['device_target'] else 0
    cards['macbook_pct'] = cards['macbook']/cards['macbook_target']*100 if cards['macbook_target'] else 0
    cards['acc_pct'] = cards['acc']/cards['acc_target']*100 if cards['acc_target'] else 0
    cards['bo_rate'] = cards['bo']/cards['bo_target']*100 if cards['bo_target'] else 0
    cards['qvo_rate'] = cards['qvo']/cards['qvo_target']*100 if cards['qvo_target'] else 0
    # Compare the same billing-day window in the preceding calendar month.
    previous_mtd = {'sales': 0.0, 'device': 0.0, 'macbook': 0.0, 'acc': 0.0}
    mtd_growth = {key: None for key in previous_mtd}
    previous_mtd_by_depo = {}  # periode yang sama bulan lalu, per depo (kartu Achievement per Depo)
    previous_sales_by_day = {}  # Achievement bulan lalu per tanggal (grafik kartu Achievement)
    previous_cutoff = None
    if latest_in_scope:
        previous_end = start - timedelta(days=1)
        previous_start = previous_end.replace(day=1)
        previous_cutoff = previous_end.replace(day=min(latest_in_scope.day, previous_end.day))
        previous_month = previous_start.strftime('%Y-%m')
        previous_targets, previous_target_by_bp = target_lookup_for_month(previous_month)
        previous_rows = db.session.query(*DASHBOARD_BILLING_COLUMNS).filter(
            Billing.billing_date >= previous_start,
            Billing.billing_date <= previous_cutoff,
        ).all()
        visible_people = {row['salesman'] for row in table}
        # Tanpa pilihan salesman (All Salesman), pembanding bulan lalu dihitung per depo,
        # siapa pun pemegang depo saat itu. Jadi pergantian salesman (mis. Serang/Cilegon:
        # Ikmah s/d Okt, Khaedarusman mulai Nov) tidak membuat bulan lalu terbaca 0.
        # Bila salesman dipilih, tetap dibandingkan dengan penjualan salesman itu sendiri.
        compare_by_depo = not requested_set
        previous_team = getattr(previous_target_by_bp, 'team', None) or known_apple_salesmen()
        previous_depos_by_owner = {}
        for t in list(previous_targets) + [a for intervals in previous_target_by_bp.assignments.values() for a in intervals]:
            t_owner, t_depo = canonical_salesman(t.salesman), normalize_text(t.depo)
            if t_depo and t_depo != 'Unmapped':
                previous_depos_by_owner.setdefault(t_owner, set()).add(t_depo)

        def previous_in_scope(owner, depo):
            if not owner or owner not in previous_team:
                return False
            if depo == 'Unmapped':
                owner_depos = previous_depos_by_owner.get(owner, set())
                return full_operational_scope or (
                    len(owner_depos) > 1 and owner_depos.issubset(set(depo_filters)))
            return not depo_filters or depo in depo_filters

        for row in previous_rows:
            owner, depo, _, target = resolve_billing_owner(row, previous_target_by_bp)
            if compare_by_depo:
                if not previous_in_scope(owner, depo):
                    continue
            elif owner not in visible_people or not billing_in_dashboard_scope(owner, depo, target):
                continue
            if row.category in ('Device', 'Macbook', 'ACC'):
                amount = float(row.nett_amount or 0)
                previous_mtd['sales'] += amount
                previous_mtd[row.category.lower() if row.category != 'ACC' else 'acc'] += amount
                previous_mtd_by_depo[depo or 'Unmapped'] = previous_mtd_by_depo.get(depo or 'Unmapped', 0.0) + amount
                if row.billing_date:
                    day = row.billing_date.day
                    previous_sales_by_day[day] = previous_sales_by_day.get(day, 0.0) + amount
        for key, previous_value in previous_mtd.items():
            if previous_value != 0:
                mtd_growth[key] = (cards[key] - previous_value) / previous_value * 100

    # Grafik kartu Achievement: Achievement (Device + MacBook + ACC) kumulatif per tanggal,
    # bulan ini vs bulan lalu (tanggal yang sama). Scope sama dengan kartu: billing salesman yang tampil.
    achievement_trend = None
    if latest_in_scope:
        trend_people = {row['salesman'] for row in table}
        sales_by_day = {}
        for r, owner, _trend_depo in scoped_billing:
            if r.category in ('Device', 'Macbook', 'ACC') and owner in trend_people and r.billing_date:
                day = r.billing_date.day
                sales_by_day[day] = sales_by_day.get(day, 0.0) + float(r.nett_amount or 0)
        trend_current, trend_previous, run_current, run_previous = [], [], 0.0, 0.0
        for day in range(1, latest_in_scope.day + 1):
            run_current += sales_by_day.get(day, 0.0)
            run_previous += previous_sales_by_day.get(day, 0.0)
            trend_current.append(run_current)
            trend_previous.append(run_previous)
        achievement_trend = {
            'days': list(range(1, latest_in_scope.day + 1)),
            'current': trend_current,
            'previous': trend_previous,
            'has_previous': run_previous > 0,
            'month_label': QVO_MONTHS_ID[latest_in_scope.month - 1],
        }
    # Achievement is sourced from Billing independently of Monthly Target.
    # Keep the target state explicit so templates can show Not yet instead of Rp0.
    target_available = bool(scoped_targets)

    # Use the same filtered MTD revenue and billing cutoff as Sales Achievement.
    projection_elapsed = working_days_elapsed if latest_in_scope else 0
    projection_rows = [dict(salesman=x['salesman'], **sales_projection(
        x['total'], x['target_total'], projection_elapsed, working_days_total,
        target_available and x['target_total'] > 0,
    )) for x in table]
    projection_summary = sales_projection(
        cards['sales'], cards['sales_target'], projection_elapsed, working_days_total,
        target_available and cards['sales_target'] > 0,
    )

    # Tabel Sales Achievement: salesman yang memegang lebih dari satu depo
    # (mis. Khaedarusman: Serang + Cilegon) dipecah jadi satu baris per depo,
    # lalu semua baris diurutkan dari target Grand Total terbesar.
    # `table` sengaja tidak diubah karena dipakai Speed Distribution, SKU,
    # Distribution Quality, kartu KPI, dropdown HP, dan JPG dealer.
    split_actual = {}
    for d in dealer.values():
        b = split_actual.setdefault((d['salesman'], d['depo'] or 'Unmapped'),
                                    {'device': 0.0, 'macbook': 0.0, 'acc': 0.0})
        b['device'] += d['Device']
        b['macbook'] += d['Macbook']
        b['acc'] += d['ACC']
    split_target = {}
    for t in scoped_targets:
        b = split_target.setdefault((t.salesman, t.depo or 'Unmapped'),
                                    {'device': 0.0, 'macbook': 0.0, 'acc': 0.0})
        b['device'] += float(t.device_target or 0)
        b['macbook'] += float(t.macbook_target or 0)
        b['acc'] += float(t.acc_target or 0)

    def _sales_row(base, depo, actual, target, projection=None):
        total = actual['device'] + actual['macbook'] + actual['acc']
        target_total = target['device'] + target['macbook'] + target['acc']
        return dict(
            salesman=base['salesman'], depo=depo,
            device=actual['device'], macbook=actual['macbook'], acc=actual['acc'], total=total,
            device_target=target['device'], macbook_target=target['macbook'],
            acc_target=target['acc'], target_total=target_total,
            device_pct=actual['device'] / target['device'] * 100 if target['device'] else 0,
            macbook_pct=actual['macbook'] / target['macbook'] * 100 if target['macbook'] else 0,
            acc_pct=actual['acc'] / target['acc'] * 100 if target['acc'] else 0,
            sales_pct=total / target_total * 100 if target_total else 0,
            projection=projection or sales_projection(
                total, target_total, projection_elapsed, working_days_total,
                target_available and target_total > 0,
            ),
        )

    # BO/QVO per (salesman, depo) untuk baris yang dipecah: aturannya sama dengan
    # Achievement per Depo (satu dealer dihitung sekali, di depo transaksi terakhir).
    split_quality = {}
    split_dealer = {}
    for d in dealer.values():
        key = (d['salesman'], d['bp'])
        x = split_dealer.setdefault(key, {'device': 0.0, 'macbook': 0.0, 'acc': 0.0,
                                          'depo': d['depo'], 'last': None})
        x['device'] += d['Device']
        x['macbook'] += d['Macbook']
        x['acc'] += d['ACC']
        if d['last_date'] is not None and (x['last'] is None or d['last_date'] > x['last']):
            x['last'] = d['last_date']
            x['depo'] = d['depo']
    for (owner, _bp), x in split_dealer.items():
        q = split_quality.setdefault((owner, x['depo'] or 'Unmapped'),
                                     {'bo': 0, 'qvo': 0, 'bo_target': 0, 'qvo_target': 0})
        q['bo'] += int(is_bo_amounts(x['device'], x['macbook']))
        q['qvo'] += int(x['device'] + x['macbook'] + x['acc'] >= QVO_THRESHOLD)
    for t in scoped_targets:
        q = split_quality.setdefault((t.salesman, t.depo or 'Unmapped'),
                                     {'bo': 0, 'qvo': 0, 'bo_target': 0, 'qvo_target': 0})
        q['bo_target'] += int(t.bo_target or 0)
        q['qvo_target'] += int(t.qvo_target or 0)
    zero_quality = {'bo': 0, 'qvo': 0, 'bo_target': 0, 'qvo_target': 0}

    zero_split = {'device': 0.0, 'macbook': 0.0, 'acc': 0.0}
    depo_rank = {name: i for i, name in enumerate(VIEWER_ALLOWED_DEPOS)}
    sales_rows = []
    for x, p in zip(table, projection_rows):
        person_depos = {depo for (owner, depo) in set(split_actual) | set(split_target)
                        if owner == x['salesman']}
        # Hanya dipecah bila ada >= 2 depo nyata; transaksi tanpa depo saja
        # tidak membuat salesman satu-depo ikut terpecah.
        if len(person_depos - {'Unmapped'}) <= 1:
            sales_rows.append(dict(x, depo=None, projection=p))
            continue
        for depo in sorted(person_depos, key=lambda d: (d == 'Unmapped', depo_rank.get(d, 99), d)):
            actual = split_actual.get((x['salesman'], depo), zero_split)
            target = split_target.get((x['salesman'], depo), zero_split)
            if not any(actual.values()) and not any(target.values()):
                continue
            row = _sales_row(x, depo, actual, target)
            row['depo_quality'] = split_quality.get((x['salesman'], depo), zero_quality)
            sales_rows.append(row)
    sales_rows.sort(key=lambda r: (-r['target_total'], -r['total'], r['salesman']))

    # Achievement per Depo: sumber dan rumus sama dengan kartu KPI dan
    # Sales Projection, sehingga total semua depo = angka kartu Achievement.
    depo_salesmen = {x['salesman'] for x in table}
    depo_stats = {}

    def _depo_bucket(name):
        return depo_stats.setdefault(name or 'Unmapped', {
            'device': 0.0, 'macbook': 0.0, 'acc': 0.0,
            'device_target': 0.0, 'macbook_target': 0.0, 'acc_target': 0.0,
            'bo': 0, 'qvo': 0, 'bo_target': 0, 'qvo_target': 0,
        })

    for d in dealer.values():
        if d['salesman'] not in depo_salesmen:
            continue
        b = _depo_bucket(d['depo'])
        b['device'] += d['Device']
        b['macbook'] += d['Macbook']
        b['acc'] += d['ACC']
    for t in scoped_targets:
        if t.salesman not in depo_salesmen:
            continue
        b = _depo_bucket(t.depo)
        b['device_target'] += float(t.device_target or 0)
        b['macbook_target'] += float(t.macbook_target or 0)
        b['acc_target'] += float(t.acc_target or 0)
        b['bo_target'] += int(t.bo_target or 0)
        b['qvo_target'] += int(t.qvo_target or 0)

    # BO/QVO per depo: satu dealer (salesman, BP) dihitung sekali, di depo
    # tempat transaksi terakhirnya bulan ini (kalau pindah depo di tengah bulan).
    depo_dealer = {}
    for d in dealer.values():
        if d['salesman'] not in depo_salesmen:
            continue
        key = (d['salesman'], d['bp'])
        x = depo_dealer.setdefault(key, {'device': 0.0, 'macbook': 0.0, 'acc': 0.0,
                                         'depo': d['depo'], 'last': None})
        x['device'] += d['Device']
        x['macbook'] += d['Macbook']
        x['acc'] += d['ACC']
        if d['last_date'] is not None and (x['last'] is None or d['last_date'] > x['last']):
            x['last'] = d['last_date']
            x['depo'] = d['depo']
    for x in depo_dealer.values():
        b = _depo_bucket(x['depo'])
        b['bo'] += int(is_bo_amounts(x['device'], x['macbook']))
        b['qvo'] += int(x['device'] + x['macbook'] + x['acc'] >= QVO_THRESHOLD)

    def _depo_pct(actual, target):
        return actual / target * 100 if target else None

    depo_order = ([d for d in VIEWER_ALLOWED_DEPOS if d in depo_stats]
                  + sorted(d for d in depo_stats if d not in VIEWER_ALLOWED_DEPOS and d != 'Unmapped')
                  + (['Unmapped'] if 'Unmapped' in depo_stats else []))
    depo_achievement = []
    for name in depo_order:
        b = depo_stats[name]
        sales = b['device'] + b['macbook'] + b['acc']
        sales_target = b['device_target'] + b['macbook_target'] + b['acc_target']
        if not sales and not sales_target:
            continue
        depo_achievement.append({
            'depo': name,
            'label': 'Tanpa Depo' if name == 'Unmapped' else name,
            'sales': sales, 'sales_target': sales_target,
            'sales_pct': _depo_pct(sales, sales_target),
            'device_pct': _depo_pct(b['device'], b['device_target']),
            'macbook_pct': _depo_pct(b['macbook'], b['macbook_target']),
            'acc_pct': _depo_pct(b['acc'], b['acc_target']),
            'categories': [
                {
                    'key': key, 'label': label,
                    'actual': b[key], 'target': b[key + '_target'],
                    'pct': _depo_pct(b[key], b[key + '_target']),
                    'gap': b[key] - b[key + '_target'] if b[key + '_target'] else None,
                    'projection': sales_projection(
                        b[key], b[key + '_target'], projection_elapsed, working_days_total,
                        target_available and b[key + '_target'] > 0,
                    ),
                }
                for key, label in (('device', 'Device'), ('macbook', 'MacBook'), ('acc', 'Accessories'))
            ],
            'gap': sales - sales_target if sales_target else None,
            'prev_sales': previous_mtd_by_depo.get(name, 0.0),
            'mtd_growth': ((sales - previous_mtd_by_depo[name]) / previous_mtd_by_depo[name] * 100
                           if previous_mtd_by_depo.get(name) else None),
            'bo': b['bo'], 'bo_target': b['bo_target'], 'bo_pct': _depo_pct(b['bo'], b['bo_target']),
            'qvo': b['qvo'], 'qvo_target': b['qvo_target'], 'qvo_pct': _depo_pct(b['qvo'], b['qvo_target']),
            'projection': sales_projection(
                sales, sales_target, projection_elapsed, working_days_total,
                target_available and sales_target > 0,
            ),
        })

    visible_people = {x['salesman'] for x in table}
    quality_bo_dealers = [bo_dealer_names[key] for key, amounts in bo_amounts_by_owner_bp.items()
                          if key[0] in visible_people and is_bo_amounts(amounts['device'], amounts['macbook'])]
    quality_qvo_dealers = [dict(salesman=d['salesman'], bp=d['bp'], dealer=d['dealer'],
                               depo=', '.join(sorted(d['depos']))) for d in owner_dealers.values()
                          if d['salesman'] in visible_people
                          and sum(d[k] for k in ('Device', 'Macbook', 'ACC')) >= QVO_THRESHOLD]
    dealer_no_purchase = [dict(d, target=d['device_target'] + d['macbook_target'] + d['acc_target'])
                          for d in dealer_detail if d['salesman'] in visible_people and d['has_target_allocation']
                          and dealer[(d['salesman'], d['bp'], d['depo'])]['last_date'] is None]
    if dealer_no_purchase:
        dealer_bps = {d['bp'] for d in dealer_no_purchase}
        historical_purchase_dates = dict(db.session.query(
            Billing.sold_to_code, db.func.max(Billing.billing_date)
        ).filter(
            Billing.sold_to_code.in_(dealer_bps), Billing.billing_date < start,
            Billing.category.in_(('Device', 'Macbook', 'ACC')),
        ).group_by(Billing.sold_to_code).all())
        for d in dealer_no_purchase:
            d['last_purchase'] = historical_purchase_dates.get(d['bp'])
    no_purchase_target_total = sum(d['target'] for d in dealer_no_purchase)
    qvo_current_dealers = [
        dict(
            salesman=d['salesman'], bp=d['bp'], dealer=d['dealer'],
            depo=', '.join(sorted(d['depos'])),
            sales_mtd=sum(d[k] for k in ('Device', 'Macbook', 'ACC')),
        )
        for d in owner_dealers.values() if d['salesman'] in visible_people
    ]
    qvo_all_candidates, qvo_history_months = build_qvo_potential(month, qvo_current_dealers)
    # Dashboard QVO Potential means actionable dealers only. Low Priority remains available in QVO Analysis.
    # Send With-PPN values once; the card switches display basis in the browser.
    qvo_potential = [qvo_display_row(r, 'with_ppn') for r in qvo_all_candidates
                     if r['action'] != 'Low Priority']
    # Backward-compatible alias for older partial templates.
    qvo_opportunities = qvo_potential
    dealer_no_purchase.sort(key=lambda d: (-d['target'], d['dealer']))
    quality_bo_dealers.sort(key=lambda d: (d['salesman'], d['dealer']))
    quality_qvo_dealers.sort(key=lambda d: (d['salesman'], d['dealer']))
    projection_timegone = projection_elapsed / working_days_total * 100 if working_days_total else 0


    # Detail dealer untuk sel Distribution Quality (BO/QVO) dan Speed Distribution (W1–W4).
    # Aturan sama dengan angka heatmap: BO per (salesman, BP) dari bo_billing,
    # QVO dari owner_dealers, minggu BO memakai cut-off yang sama dengan Speed.
    week_cutoffs = {}
    if latest_in_scope:
        for w in range(1, 5):
            if latest_in_scope.day >= WEEK_START_DAY[w]:
                week_cutoffs[w] = start.replace(day=min(WEEK_END_DAY[w], end.day, latest_in_scope.day))
    dist = {}
    for r, owner in sorted(bo_billing, key=lambda x: x[0].billing_date):
        if owner not in visible_people:
            continue
        bp = normalize_bp(r.sold_to_code)
        meta = bo_dealer_names.get((owner, bp), {})
        x = dist.setdefault((owner, bp), dict(
            salesman=owner, bp=bp, dealer=meta.get('dealer') or normalize_text(r.sold_to_name),
            depo=meta.get('depo') or '', bo_value=0.0, total=0.0, bo_date=None, events=[]))
        amount = float(r.nett_amount or 0)
        if r.category in ('Device', 'Macbook'):
            x['bo_value'] += amount
            x['events'].append((r.billing_date, amount))
            if x['bo_date'] is None and is_bo_amounts(x['bo_value'], 0):
                x['bo_date'] = r.billing_date
        if r.category in ('Device', 'Macbook', 'ACC'):
            x['total'] += amount
    distribution_dealers = []
    qvo_keys = {(d['salesman'], d['bp']) for d in quality_qvo_dealers}
    for d in owner_dealers.values():
        if (d['salesman'], d['bp']) in qvo_keys:
            x = dist.setdefault((d['salesman'], d['bp']), dict(
                salesman=d['salesman'], bp=d['bp'], dealer=d['dealer'], depo='',
                bo_value=0.0, total=0.0, bo_date=None, events=[]))
            x['depo'] = ', '.join(sorted(d['depos']))
            x['total'] = sum(d[k] for k in ('Device', 'Macbook', 'ACC'))
    for key, x in dist.items():
        weeks = [w for w, cutoff in sorted(week_cutoffs.items())
                 if is_bo_amounts(sum(a for day, a in x['events'] if day <= cutoff), 0)]
        bo = key in bo_dealer_keys
        qvo = key in qvo_keys
        if not (bo or qvo or weeks):
            continue
        distribution_dealers.append(dict(
            salesman=x['salesman'], bp=x['bp'], dealer=x['dealer'], depo=x['depo'],
            bo=bo, qvo=qvo, bo_value=x['bo_value'], total=x['total'],
            bo_date=x['bo_date'].isoformat() if x['bo_date'] else None, weeks=weeks,
        ))
    distribution_dealers.sort(key=lambda d: (-d['total'], d['dealer']))

    # Client-side filter mapping for instant bidirectional Depo <-> Salesman UI.
    filter_salesman_depos = {
        s: [d for d in all_depos if d in target_depos_by_salesman.get(s, set())]
        for s in salesmen
    }
    filter_depo_salesmen = {
        d: order_salesmen(target_salesmen_by_depo.get(d, set()))
        for d in all_depos
    }

    # Urutan Dealer Achievement Detail untuk monitoring: BO + QVO dulu, lalu
    # BO saja, QVO saja, lalu belum BO/QVO; di dalam kelompok, Total Sales terbesar.
    dealer_detail.sort(key=lambda d: (
        0 if d['bo'] and d['qvo'] else 1 if d['bo'] else 2 if d['qvo'] else 3,
        -d['total'], d['dealer'],
    ))

    return dict(
        month=month,
        depo_filter=(depo_filters[0] if len(depo_filters) == 1 else ''),
        depo_filters=depo_filters, salesman_filters=salesman_filters,
        depos=depos, salesmen=salesmen,
        filter_salesman_depos=filter_salesman_depos,
        filter_depo_salesmen=filter_depo_salesmen,
        cards=cards, table=table, leaderboard=leaderboard,
        speed_rows=speed_rows, sku_rows=sku_rows, sku_detail=sku_detail, dealer_detail=dealer_detail,
        type_lines=type_lines,
        sku_targets=dashboard_sku_targets(),
        qvo_threshold=qvo_display_amount(QVO_THRESHOLD, 'with_ppn'),
        qvo_basis=qvo_basis, qvo_basis_requested=qvo_basis_requested,
        latest_in_scope=latest_in_scope,
        target_available=target_available,
        projection_rows=projection_rows, projection_summary=projection_summary,
        sales_rows=sales_rows,
        projection_timegone=projection_timegone,
        depo_achievement=depo_achievement,
        quality_bo_dealers=quality_bo_dealers, quality_qvo_dealers=quality_qvo_dealers,
        dealer_no_purchase=dealer_no_purchase, qvo_opportunities=qvo_opportunities,
        no_purchase_target_total=no_purchase_target_total,
        previous_mtd=previous_mtd, mtd_growth=mtd_growth, previous_cutoff=previous_cutoff,
        achievement_trend=achievement_trend,
        qvo_potential=qvo_potential, qvo_history_months=qvo_history_months,
        distribution_dealers=distribution_dealers,
        speed_week_cutoffs={w: c.isoformat() for w, c in week_cutoffs.items()},
        qvo_threshold_non_ppn=QVO_THRESHOLD,
        timegone_pct=timegone_pct,
        working_days_elapsed=working_days_elapsed,
        working_days_total=working_days_total
    )


QVO_NEAR_GAP = 10_000_000
QVO_MONTHS_ID = ('Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des')
QVO_PROJECTION_PUSH_RATIO = 0.70


def qvo_month_label(month_key, with_year=True):
    year, number = month_key.split('-')
    label = QVO_MONTHS_ID[int(number) - 1]
    return f'{label} {year}' if with_year else label


def qvo_projection(sales_mtd, elapsed, total):
    """Proyeksi akhir bulan per dealer dari run-rate MTD (hari kerja), non-PPN."""
    remaining = max(total - elapsed, 0)
    gap = max(QVO_THRESHOLD - sales_mtd, 0)
    daily_needed = gap / remaining if remaining and gap else None
    if sales_mtd <= 0:
        return {'projection': None, 'projection_status': 'Not yet', 'daily_needed': daily_needed}
    if not elapsed or not total:
        return {'projection': None, 'projection_status': 'Need to push', 'daily_needed': daily_needed}
    projection = sales_mtd / elapsed * total
    if projection >= QVO_THRESHOLD:
        status = 'On track'
    elif projection >= QVO_THRESHOLD * QVO_PROJECTION_PUSH_RATIO:
        status = 'Need to push'
    else:
        status = 'Unlikely'
    return {'projection': projection, 'projection_status': status, 'daily_needed': daily_needed}


def qvo_bp_key(value):
    return normalize_bp(value).lstrip('0')


def qvo_closing_pending(month):
    """Pending SO per (salesman, BP) dari menu Closing pada session ini.

    Closing menyimpan hasilnya di cache memori per session (tanpa database), jadi
    data hanya tersedia jika SO/DO bulan yang sama sudah diupload di menu Closing.
    Pending dihitung sama dengan Estimated Closing: SO belum Billing dan DO tersedia.
    SO tanpa DO dicatat terpisah dan tidak mengurangi gap.
    """
    key = session.get('closing_cache_key')
    if not key:
        return None
    with _closing_cache_lock:
        state = _closing_cache.get(key)
        if not state or state.get('month') != month or not state.get('result'):
            return None
        result = state['result']
        uploaded = [CLOSING_SLOTS[slot][0] for slot in CLOSING_SLOTS if slot in state.get('slots', {})]
        stamps = [info.get('uploaded_at') for info in state.get('slots', {}).values() if info.get('uploaded_at')]
    by_dealer, no_do_by_dealer = {}, {}
    for row in result['detail'].get('pending', []):
        k = (canonical_salesman(row.get('salesman')), qvo_bp_key(row.get('bp')))
        by_dealer[k] = by_dealer.get(k, 0.0) + float(row.get('nett') or 0)
    for row in result['detail'].get('no_do', []):
        k = (canonical_salesman(row.get('salesman')), qvo_bp_key(row.get('bp')))
        no_do_by_dealer[k] = no_do_by_dealer.get(k, 0.0) + float(row.get('nett') or 0)
    return {'by_dealer': by_dealer, 'no_do_by_dealer': no_do_by_dealer,
            'slots': uploaded, 'uploaded_at': stamps[-1] if stamps else ''}


@app.route('/qvo-analysis')
def qvo_analysis():
    if 'user_id' not in session:
        session['username'] = 'Viewer'
        session['role'] = 'viewer'
    latest_any = db.session.query(db.func.max(Billing.billing_date)).scalar()
    latest_target_month = db.session.query(db.func.max(MonthlyTarget.month)).scalar()
    default_month = latest_any.strftime('%Y-%m') if latest_any else (latest_target_month or datetime.now().strftime('%Y-%m'))
    month = request.args.get('month', default_month)
    qvo_basis = 'non_ppn' if request.args.get('qvo_basis') == 'non_ppn' else 'with_ppn'
    current, depos, salesmen, depo_filters, salesman_filters = qvo_analysis_scope(
        month, request.args.getlist('depo'), request.args.getlist('salesman')
    )
    rows, history_months = build_qvo_potential(month, current)

    # Hari kerja mengikuti tanggal billing terakhir pada bulan terpilih.
    start, end = month_range(month)
    latest = db.session.query(db.func.max(Billing.billing_date)).filter(
        Billing.billing_date >= start, Billing.billing_date <= end,
    ).scalar()
    if latest:
        elapsed_days, total_days, _ = working_day_progress(start, end, latest)
    else:
        _, total_days, _ = working_day_progress(start, end, start)
        elapsed_days = 0
    remaining_days = max(total_days - elapsed_days, 0)

    # Proyeksi + komposisi belanja MTD per dealer (semua nilai masih non-PPN).
    current_by_key = {(c['salesman'], c['bp']): c for c in current}
    for r in rows:
        r.update(qvo_projection(r['sales_mtd'], elapsed_days, total_days))
        src = current_by_key.get((r['salesman'], r['bp']), {})
        parts = [(label, float(src.get(key, 0) or 0))
                 for key, label in (('device', 'Device'), ('macbook', 'MacBook'), ('acc', 'ACC'))]
        positive_total = sum(v for _, v in parts if v > 0)
        r['mix_label'] = (' · '.join(f'{label} {round(v / positive_total * 100)}%'
                                     for label, v in parts if v > 0)
                          if positive_total > 0 else '')

    # Gap setelah SO yang sudah DO tetapi belum Billing (dari menu Closing).
    closing_pending = qvo_closing_pending(month)
    for r in rows:
        if closing_pending is None:
            r.update(pending=None, gap_after_pending=None, no_do_pending=None)
            continue
        k = (r['salesman'], qvo_bp_key(r['bp']))
        pending = closing_pending['by_dealer'].get(k, 0.0)
        r['pending'] = pending
        r['gap_after_pending'] = max(QVO_THRESHOLD - r['sales_mtd'] - pending, 0)
        r['no_do_pending'] = closing_pending['no_do_by_dealer'].get(k, 0.0)
        if pending > 0 and r['gap_after_pending'] == 0:
            r['projection_status'] = 'Covered by SO'

    potential_raw = [r for r in rows if r['action'] != 'Low Priority']

    # Tanggal belanja terakhir untuk dealer Watchlist (satu query).
    watch_raw = [r for r in potential_raw if r['action'] == 'Watchlist']
    if watch_raw:
        last_by_bp = {}
        last_rows = db.session.query(
            Billing.sold_to_code, db.func.max(Billing.billing_date)
        ).filter(
            Billing.sold_to_code.in_({r['bp'] for r in watch_raw}),
            Billing.billing_date <= end,
            Billing.category.in_(('Device', 'Macbook', 'ACC')),
        ).group_by(Billing.sold_to_code).all()
        for raw_bp, last_date in last_rows:
            bp = normalize_bp(raw_bp)
            if last_date and (bp not in last_by_bp or last_date > last_by_bp[bp]):
                last_by_bp[bp] = last_date
        reference = latest or end
        for r in watch_raw:
            last_date = last_by_bp.get(r['bp'])
            r['last_purchase_label'] = date_id(last_date) if last_date else ''
            r['days_since_purchase'] = (reference - last_date).days if last_date else None

    # Per salesman: jumlah potential, yang sudah QVO bulan ini, dan sebaran depo.
    qvo_now_by_salesman = {}
    for c in current:
        if c['sales_mtd'] >= QVO_THRESHOLD:
            qvo_now_by_salesman[c['salesman']] = qvo_now_by_salesman.get(c['salesman'], 0) + 1
    by_salesman = []
    for salesman in order_salesmen({r['salesman'] for r in potential_raw} | set(qvo_now_by_salesman)):
        subset = [r for r in potential_raw if r['salesman'] == salesman]
        qvo_now = qvo_now_by_salesman.get(salesman, 0)
        if not subset and not qvo_now:
            continue
        depo_counts = {}
        for r in subset:
            depo_counts[r['depo']] = depo_counts.get(r['depo'], 0) + 1
        by_salesman.append({
            'salesman': salesman,
            'count': len(subset),
            'qvo_now': qvo_now,
            'depo_label': ' · '.join(f'{d} {n}' for d, n in sorted(depo_counts.items(), key=lambda x: -x[1]))
                          if len(depo_counts) > 1 else '',
            'push': sum(r['action'] == 'Push Now' for r in subset),
            'watchlist': sum(r['action'] == 'Watchlist' for r in subset),
            'avg_score': sum(r['score'] for r in subset) / len(subset) if subset else 0,
        })
    by_salesman.sort(key=lambda x: (-x['count'], x['salesman']))

    # Gap ke QVO: populasi sama dengan Potential; dealer belum belanja dipisah.
    def amount_label(value):
        return rupiah_short(qvo_display_amount(value, qvo_basis))
    active_raw = [r for r in potential_raw if r['sales_mtd'] > 0]
    gap_bands = [
        {'label': f'≤ {amount_label(5_000_000)}', 'tone': 'near',
         'count': sum(r['gap'] <= 5_000_000 for r in active_raw)},
        {'label': f'{amount_label(5_000_000)}–{amount_label(10_000_000)}', 'tone': 'near',
         'count': sum(5_000_000 < r['gap'] <= 10_000_000 for r in active_raw)},
        {'label': f'{amount_label(10_000_000)}–{amount_label(20_000_000)}', 'tone': 'mid',
         'count': sum(10_000_000 < r['gap'] <= 20_000_000 for r in active_raw)},
        {'label': f'> {amount_label(20_000_000)}', 'tone': 'far',
         'count': sum(r['gap'] > 20_000_000 for r in active_raw)},
        {'label': 'Belum belanja', 'tone': 'idle',
         'count': len(potential_raw) - len(active_raw)},
    ]

    potential_count = len(potential_raw)
    conversion = []
    for m in history_months:
        count = sum(any(h['month'] == m and h['qvo'] for h in r['history']) for r in potential_raw)
        conversion.append({
            'month': m,
            'label': qvo_month_label(m, with_year=False),
            'full_label': qvo_month_label(m),
            'count': count,
            'pct': count / potential_count * 100 if potential_count else 0,
        })

    summary = {
        'potential': potential_count,
        'near': sum(r['gap'] <= QVO_NEAR_GAP for r in active_raw),
        'near_label': amount_label(QVO_NEAR_GAP),
        'qvo_now': sum(qvo_now_by_salesman.values()),
        'remaining_days': remaining_days,
        'elapsed_days': elapsed_days,
        'total_days': total_days,
        'covered_by_so': sum(1 for r in potential_raw
                             if (r.get('pending') or 0) > 0 and r.get('gap_after_pending') == 0),
        'with_pending': sum(1 for r in potential_raw if (r.get('pending') or 0) > 0),
    }

    rows = [qvo_display_row(r, qvo_basis) for r in rows]
    potential_rows = [r for r in rows if r['action'] != 'Low Priority']
    watchlist_rows = [r for r in potential_rows if r['action'] == 'Watchlist']
    return render_template(
        'qvo_analysis.html', month=month, month_label=qvo_month_label(month),
        rows=rows, potential_rows=potential_rows,
        top_rows=potential_rows[:10], recovery=watchlist_rows,
        by_salesman=by_salesman, gap_bands=gap_bands, conversion=conversion,
        history_range=(f'{conversion[0]["label"]}–{conversion[-1]["label"]}' if conversion else ''),
        summary=summary, latest=latest, closing_pending=closing_pending,
        qvo_threshold=qvo_display_amount(QVO_THRESHOLD, qvo_basis),
        qvo_basis=qvo_basis, depos=depos, salesmen=salesmen,
        depo_filters=depo_filters, salesman_filters=salesman_filters,
    )

def sales_projection(achievement, target, elapsed, total_days, has_target=True):
    """Projection uses unrounded MTD values and the shared working-day calendar."""
    elapsed = min(max(elapsed, 0), max(total_days, 0))
    remaining = max(total_days - elapsed, 0)
    valid_target = has_target and target > 0
    gap = max(target - achievement, 0) if valid_target else None
    closing = achievement / elapsed * total_days if elapsed and total_days else None
    return {
        'gap_vs_timegone': achievement - target * elapsed / total_days
        if valid_target and total_days else None,
        'target_daily': gap / remaining if gap is not None and remaining else None,
        'est_closing': closing,
        'est_closing_pct': closing / target * 100
        if closing is not None and valid_target else None,
        'remaining_days': remaining,
        'elapsed_days': elapsed,
        'total_days': total_days,
    }


def program_name_key(value):
    return re.sub(r'[^a-z0-9]+', ' ', normalize_text(value).lower()).strip()


def program_bp_metadata(bps):
    """Read the latest known dealer/depo and billing name in two batch queries."""
    bps = {normalize_bp(bp) for bp in bps if normalize_bp(bp)}
    if not bps:
        return {}
    metadata = {bp: {} for bp in bps}
    targets = MonthlyTarget.query.filter(MonthlyTarget.bp.in_(bps)).order_by(
        MonthlyTarget.month.desc(), MonthlyTarget.id.desc()
    ).all()
    for row in targets:
        bp = normalize_bp(row.bp)
        if bp in metadata and 'depo' not in metadata[bp]:
            metadata[bp].update(dealer=normalize_text(row.dealer), depo=normalize_text(row.depo),
                                salesman=canonical_salesman(row.salesman))
    latest_billing_ids = db.session.query(db.func.max(Billing.id)).filter(
        Billing.sold_to_code.in_(bps)
    ).group_by(Billing.sold_to_code)
    billing = db.session.query(Billing.sold_to_code, Billing.sold_to_name, Billing.salesman).filter(
        Billing.id.in_(latest_billing_ids)
    ).all()
    for row in billing:
        bp = normalize_bp(row.sold_to_code)
        if bp in metadata and 'billing_dealer' not in metadata[bp]:
            metadata[bp]['billing_dealer'] = normalize_text(row.sold_to_name)
            metadata[bp].setdefault('salesman', canonical_salesman(row.salesman))
    return metadata


def seed_program_groups():
    """Create persistent Program master rows without overwriting admin changes."""
    legacy_bps = set(LOYALTY_CEMPAKA_BP)
    requested_bps = {bp for seed in PROGRAM_GROUP_SEEDS for bp, _, _ in seed[6]}
    metadata = program_bp_metadata(legacy_bps | requested_bps)
    groups = {g.seed_key: g for g in ProgramGroup.query.filter(ProgramGroup.seed_key.isnot(None)).all()}
    for seed_key, *_ in PROGRAM_GROUP_SEEDS:
        group = groups.get(seed_key)
        if group and group.pic_salesman == 'Rafi':
            group.pic_salesman = 'Rafhyski Alhasan'
    linked_bps = {m.bp for m in ProgramGroupMember.query.all()}
    for bp, category in LOYALTY_CEMPAKA_BP.items():
        seed_key = 'legacy:' + bp
        if seed_key in groups or bp in linked_bps:
            continue
        meta = metadata.get(bp, {})
        special = bp == '10002175'
        group = ProgramGroup(
            seed_key=seed_key,
            display_name='PT BUMI ASIA JAYA' if special else (meta.get('dealer') or meta.get('billing_dealer') or bp),
            representative_bp=bp, display_depo='Cempaka' if special else (meta.get('depo') or 'Cempaka'),
            pic_salesman='Rafhyski Alhasan' if special else (meta.get('salesman') or ''),
            category=category, seed_attempted=not special,
        )
        group.members.append(ProgramGroupMember(bp=bp,
            dealer_name=meta.get('billing_dealer') or meta.get('dealer') or group.display_name,
            depo=meta.get('depo') or 'Cempaka', salesman=meta.get('salesman') or ''))
        db.session.add(group)
        groups[seed_key] = group
        linked_bps.add(bp)

    for seed_key, name, representative_bp, display_depo, pic, category, candidates in PROGRAM_GROUP_SEEDS:
        group = groups.get(seed_key)
        if group is None:
            representative = metadata.get(representative_bp, {})
            if not ((not representative.get('depo') or representative['depo'].lower() == display_depo.lower())
                    and program_name_key(name) in {
                        program_name_key(representative.get('dealer')),
                        program_name_key(representative.get('billing_dealer')),
                    }):
                continue
            group = ProgramGroup(seed_key=seed_key, display_name=name,
                representative_bp=representative_bp, display_depo=display_depo,
                pic_salesman=pic, category=category, seed_attempted=False)
            db.session.add(group)
            groups[seed_key] = group
        if group.seed_attempted or not group.active:
            continue
        for bp, expected_name, expected_depo in candidates:
            if bp in linked_bps:
                continue
            meta = metadata.get(bp, {})
            name_matches = program_name_key(expected_name) in {
                program_name_key(meta.get('dealer')),
                program_name_key(meta.get('billing_dealer')),
            }
            if (meta.get('depo') and meta['depo'].lower() != expected_depo.lower()) or not name_matches:
                continue
            group.members.append(ProgramGroupMember(bp=bp,
                dealer_name=meta.get('billing_dealer') or meta.get('dealer') or expected_name,
                depo=expected_depo, salesman=meta.get('salesman') or ''))
            linked_bps.add(bp)
        group.seed_attempted = True
    db.session.commit()


def seed_program_group_periods():
    """Backfill legacy groups once; retain their current category as historical baseline."""
    existing_ids = {group_id for (group_id,) in db.session.query(ProgramGroupPeriod.group_id).distinct()}
    missing = ProgramGroup.query.filter(ProgramGroup.id.notin_(existing_ids)).all() if existing_ids else ProgramGroup.query.all()
    if not missing:
        return
    for group in missing:
        db.session.add(ProgramGroupPeriod(
            group_id=group.id, category=group.category,
            valid_from=dt.date(1900, 1, 1), active=group.active,
        ))
    db.session.commit()


def ppg_paa_quarter_months(year, quarter):
    first_month = (quarter - 1) * 3 + 1
    month_names = ('Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
                   'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember')
    return [dict(key=f'{year}-{number:02d}', label=f'{month_names[number - 1]} {year}',
                 start=month_range(f'{year}-{number:02d}')[0],
                 end=month_range(f'{year}-{number:02d}')[1])
            for number in range(first_month, first_month + 3)]


def ppg_paa_participant_in_month(participant, month):
    return (participant.valid_from <= month['end'] and
            (participant.valid_until is None or participant.valid_until >= month['start']))


def build_ppg_paa_report(year, quarter, selected_depo=''):
    months = ppg_paa_quarter_months(year, quarter)
    eligible = ProgramPpgPaaParticipant.query.filter(
        ProgramPpgPaaParticipant.valid_from <= months[-1]['end'],
        or_(ProgramPpgPaaParticipant.valid_until.is_(None),
            ProgramPpgPaaParticipant.valid_until >= months[0]['start']),
    ).all()
    depot_key = lambda name: (PPG_PAA_DEPOT_ORDER.index(name) if name in PPG_PAA_DEPOT_ORDER
                              else len(PPG_PAA_DEPOT_ORDER), name.casefold())
    depos = sorted({p.depo for p in eligible}, key=depot_key)
    if selected_depo not in depos:
        selected_depo = ''
    shown = [p for p in eligible if not selected_depo or p.depo == selected_depo]
    billing_owner_by_bp = {p.bp_code: p.bp_code for p in shown}
    for participant in shown:
        for alias in (participant.billing_bp_aliases or '').split(','):
            alias = alias.strip()
            if re.fullmatch(r'\d{1,20}', alias):
                billing_owner_by_bp.setdefault(alias, participant.bp_code)
    monthly_sales = {}
    historical_sales = {}
    latest_billing = None
    if billing_owner_by_bp:
        billing_year = db.extract('year', Billing.billing_date)
        billing_month = db.extract('month', Billing.billing_date)
        billing_rows = db.session.query(
            Billing.sold_to_code, billing_year, billing_month,
            db.func.sum(Billing.nett_amount_with_tax),
            db.func.max(Billing.billing_date),
        ).filter(
            Billing.sold_to_code.in_(list(billing_owner_by_bp)),
            Billing.billing_date >= months[0]['start'],
            Billing.billing_date <= months[-1]['end'],
        ).group_by(Billing.sold_to_code, billing_year, billing_month).all()
        for bp, sales_year, sales_month, amount, last_date in billing_rows:
            key = (billing_owner_by_bp[bp], f'{int(sales_year)}-{int(sales_month):02d}')
            monthly_sales[key] = monthly_sales.get(key, 0.0) + float(amount or 0)
            latest_billing = max(latest_billing, last_date) if latest_billing else last_date
        history_rows = db.session.query(
            Billing.sold_to_code, db.func.sum(Billing.nett_amount_with_tax),
        ).filter(
            Billing.sold_to_code.in_(list(billing_owner_by_bp)),
            Billing.billing_date < months[0]['start'],
        ).group_by(Billing.sold_to_code).all()
        for bp, amount in history_rows:
            owner_bp = billing_owner_by_bp[bp]
            historical_sales[owner_bp] = historical_sales.get(owner_bp, 0.0) + float(amount or 0)

    groups = []
    rank = 0
    for depo in depos:
        if selected_depo and depo != selected_depo:
            continue
        rows = []
        for p in sorted((p for p in shown if p.depo == depo),
                        key=lambda p: (p.program_type != 'PAA + PPG',
                                       -historical_sales.get(p.bp_code, 0.0),
                                       p.dealer_name.casefold(), p.bp_code)):
            rank += 1
            target = float(p.monthly_target)
            cells = []
            for month in months:
                if not ppg_paa_participant_in_month(p, month):
                    cells.append(None)
                    continue
                amount = monthly_sales.get((p.bp_code, month['key']), 0.0)
                pct = amount / target * 100 if target else 0.0
                # Heatmap: hijau = target tercapai, merah = belum.
                status = 'green' if pct >= 100 else 'red'
                cells.append(dict(achievement=amount, pct=pct,
                                  bar_width=min(max(pct, 0), 100), status=status))
            rows.append(dict(number=rank, participant=p, target=target, months=cells))
        if rows:
            groups.append(dict(depo=depo, rows=rows))
    return months, groups, depos, selected_depo, latest_billing


def program_ppg_paa_view():
    reporting_month = request.args.get('month') or datetime.now().strftime('%Y-%m')
    try:
        reporting_date = dt.date.fromisoformat(reporting_month + '-01')
    except ValueError:
        reporting_date = datetime.now().date()
        reporting_month = reporting_date.strftime('%Y-%m')
    year = request.args.get('ppg_year', type=int) or reporting_date.year
    if not 2000 <= year <= 2100:
        year = reporting_date.year
    quarter = request.args.get('ppg_quarter', type=int) or ((reporting_date.month - 1) // 3 + 1)
    if quarter not in (1, 2, 3, 4):
        quarter = (reporting_date.month - 1) // 3 + 1
    months, groups, depos, selected_depo, latest = build_ppg_paa_report(
        year, quarter, normalize_text(request.args.get('ppg_depo'))
    )
    participants = (ProgramPpgPaaParticipant.query.order_by(
        ProgramPpgPaaParticipant.depo, ProgramPpgPaaParticipant.dealer_name).all()
        if session.get('role') == 'admin' else [])
    zero = {'target': 0, 'achievement': 0, 'pct': 0}
    return render_template(
        'program.html', month=reporting_month, latest=latest,
        loyalty_month_label=reporting_date.strftime('%B %Y'),
        loyalty_year=None, loyalty_quarter=None, loyalty_months=[],
        depos=[], salesmen=[], depo_filter=normalize_text(request.args.get('depo')),
        salesman_filter=normalize_text(request.args.get('salesman')),
        program_loyalty=[], program_ppg_paa=[], loyalty_totals=zero,
        ppg_paa_totals=zero, loyalty_reward_notes=[], loyalty_categories=[], admin_groups=[],
        active_tab='ppg-paa', ppg_year=year, ppg_quarter=quarter,
        ppg_months=months, ppg_groups=groups, ppg_depos=depos, ppg_depo=selected_depo,
        ppg_participants=participants, ppg_program_types=PPG_PAA_PROGRAM_TYPES,
    )


# ---------------------------------------------------------------------------
# Program > Ranking Dealer (YTD)
# ---------------------------------------------------------------------------
RANKING_DEPOS = ('Cempaka', 'Serang', 'Cilegon')
RANKING_CATEGORIES = ('Device', 'Macbook', 'ACC')
# TNT Cell dan CV Az Zahra Cellular (Cilegon) = 1 toko yang pindah BP, digabung.
RANKING_MERGE_NAMES = (('TNT CELL', '10082481'),)
_ranking_cache = {'key': None, 'rows': None, 'latest': None, 'at': 0.0}
RANKING_CACHE_SECONDS = 30 * 60  # juga refresh berkala bila Target Master berubah
_ranking_cache_lock = Lock()


def _ranking_dealer_key(bp, name):
    upper = normalize_text(name).upper()
    for needle, target_bp in RANKING_MERGE_NAMES:
        if needle in upper:
            return target_bp
    return bp


def build_dealer_ranking(year):
    """Ranking dealer YTD (non-PPN, Device + MacBook + ACC).

    Memakai aturan kepemilikan yang sama dengan dashboard/QVO (resolve_billing_owner):
    transaksi cross-salesman atau salesman di luar tim Apple tidak dihitung.
    Hasil di-cache per worker dan otomatis dihitung ulang setelah ada upload baru.
    """
    start, end = dt.date(year, 1, 1), dt.date(year, 12, 31)
    base_filter = (
        Billing.billing_date >= start,
        Billing.billing_date <= end,
        Billing.category.in_(RANKING_CATEGORIES),
    )
    count, max_id, latest = db.session.query(
        db.func.count(Billing.id), db.func.max(Billing.id), db.func.max(Billing.billing_date),
    ).filter(*base_filter).one()
    cache_key = (year, count, max_id)
    with _ranking_cache_lock:
        if (_ranking_cache['key'] == cache_key
                and time.time() - _ranking_cache['at'] < RANKING_CACHE_SECONDS):
            return _ranking_cache['rows'], _ranking_cache['latest']

    rows = db.session.query(
        Billing.billing_date, Billing.sold_to_code, Billing.salesman,
        Billing.sold_to_name, Billing.category, Billing.nett_amount, Billing.cust_location,
    ).filter(*base_filter).order_by(Billing.billing_date).yield_per(500)
    lookup_cache = {}
    dealers = {}
    for r in rows:
        bp = normalize_bp(r.sold_to_code)
        if not bp or r.category not in RANKING_CATEGORIES:
            continue
        m = r.billing_date.strftime('%Y-%m')
        if m not in lookup_cache:
            _, lookup_cache[m] = target_lookup_for_month(m)
        owner, depo, dealer_name, _ = resolve_billing_owner(r, lookup_cache[m])
        if not owner:
            continue
        # Hanya depo kosong yang dicari dari lokasi dealer; depo lain (mis. Roxy/Agres)
        # tetap di luar area sehingga tidak ikut ranking.
        if depo == 'Unmapped':
            depo = _bp_location_depos().get(bp) or depo
        key = _ranking_dealer_key(bp, r.sold_to_name)
        item = dealers.setdefault(key, {
            'bp': key, 'dealer': '', 'depo': '', 'Device': 0.0, 'Macbook': 0.0, 'ACC': 0.0,
            'total': 0.0, 'monthly': {},
        })
        amount = float(r.nett_amount or 0)
        item[r.category] += amount
        item['total'] += amount
        item['monthly'][m] = item['monthly'].get(m, 0.0) + amount
        # Nama & depo ikut transaksi terbaru (rows urut tanggal); nama BP utama didahulukan.
        if bp == key or not item['dealer']:
            item['dealer'] = normalize_text(dealer_name or r.sold_to_name)
        if depo:
            item['depo'] = depo
    result = []
    for item in dealers.values():
        item['active_months'] = sum(1 for v in item.pop('monthly').values() if v > 0)
        result.append(item)
    result.sort(key=lambda x: x['total'], reverse=True)
    with _ranking_cache_lock:
        _ranking_cache.update(key=cache_key, rows=result, latest=latest, at=time.time())
    return result, latest


def program_ranking_view():
    today = datetime.now(STOCK_TIMEZONE).date()
    year = request.args.get('rank_year', type=int) or today.year
    if not 2000 <= year <= 2100:
        year = today.year
    selected_depo = normalize_text(request.args.get('rank_depo'))
    if selected_depo not in RANKING_DEPOS:
        selected_depo = ''
    all_rows, latest = build_dealer_ranking(year)
    rows = [r for r in all_rows if r['depo'] in RANKING_DEPOS
            and (not selected_depo or r['depo'] == selected_depo)]
    ranked = [dict(r, rank=i) for i, r in enumerate(rows, 1)]
    totals = {k: sum(r[k] for r in ranked) for k in ('Device', 'Macbook', 'ACC', 'total')}
    month_count = latest.month if latest and latest.year == year else (12 if year < today.year else today.month)
    reporting_month = today.strftime('%Y-%m')
    zero = {'target': 0, 'achievement': 0, 'pct': 0}
    return render_template(
        'program.html', month=reporting_month, latest=None,
        loyalty_month_label=today.strftime('%B %Y'),
        loyalty_year=None, loyalty_quarter=None, loyalty_months=[],
        depos=[], salesmen=[], depo_filter=normalize_text(request.args.get('depo')),
        salesman_filter=normalize_text(request.args.get('salesman')),
        program_loyalty=[], program_ppg_paa=[], loyalty_totals=zero,
        ppg_paa_totals=zero, loyalty_reward_notes=[], loyalty_categories=[], admin_groups=[],
        active_tab='ranking', ppg_year=None, ppg_quarter=None, ppg_months=[],
        ppg_groups=[], ppg_depos=[], ppg_depo='', ppg_participants=[],
        ppg_program_types=PPG_PAA_PROGRAM_TYPES,
        rank_year=year, rank_depo=selected_depo, rank_depos=RANKING_DEPOS,
        rank_rows=ranked, rank_totals=totals, rank_latest=latest, rank_month_count=month_count,
    )


@app.route('/program')
def program():
    """Program Loyalty is one target per persistent group, summed across its BPs."""
    if request.args.get('tab') == 'ppg-paa':
        return program_ppg_paa_view()
    if request.args.get('tab') == 'ranking':
        return program_ranking_view()
    month = request.args.get('month') or datetime.now(STOCK_TIMEZONE).strftime('%Y-%m')
    try:
        reporting_date = dt.date.fromisoformat(month + '-01')
    except ValueError:
        reporting_date = datetime.now(STOCK_TIMEZONE).date().replace(day=1)
        month = reporting_date.strftime('%Y-%m')
    loyalty_year = request.args.get('loyalty_year', type=int) or reporting_date.year
    if not 2000 <= loyalty_year <= 2100:
        loyalty_year = reporting_date.year
    loyalty_quarter = request.args.get('loyalty_quarter', type=int) or ((reporting_date.month - 1) // 3 + 1)
    if loyalty_quarter not in (1, 2, 3, 4):
        loyalty_quarter = (reporting_date.month - 1) // 3 + 1
    months = ppg_paa_quarter_months(loyalty_year, loyalty_quarter)
    quarter_start, quarter_end = months[0]['start'], months[-1]['end']
    depo_filter = normalize_text(request.args.get('depo'))
    salesman_filter = normalize_text(request.args.get('salesman'))
    active_periods = ProgramGroupPeriod.query.filter(
        ProgramGroupPeriod.valid_from <= quarter_end,
        or_(ProgramGroupPeriod.valid_until.is_(None), ProgramGroupPeriod.valid_until >= quarter_start),
        ProgramGroupPeriod.active.is_(True),
    ).all()
    periods_by_group = {}
    for period in active_periods:
        periods_by_group.setdefault(period.group_id, []).append(period)
    groups = (ProgramGroup.query.filter(ProgramGroup.id.in_(periods_by_group))
              .order_by(ProgramGroup.display_name).all() if periods_by_group else [])
    depos = sorted({member.depo for group in groups for member in group.members if member.depo})
    salesmen = sorted({group.pic_salesman for group in groups if group.pic_salesman})
    shown_groups = [group for group in groups
                    if (not depo_filter or any(member.depo == depo_filter for member in group.members))
                    and (not salesman_filter or group.pic_salesman == salesman_filter)]
    all_bps = {member.bp for group in shown_groups for member in group.members}
    monthly_by_bp = {}
    if all_bps:
        billing_year = db.extract('year', Billing.billing_date)
        billing_month = db.extract('month', Billing.billing_date)
        billing_rows = db.session.query(
            Billing.sold_to_code, billing_year, billing_month,
            db.func.sum(Billing.nett_amount_with_tax),
        ).filter(
            Billing.sold_to_code.in_(all_bps),
            Billing.billing_date >= quarter_start,
            Billing.billing_date <= quarter_end,
        ).group_by(Billing.sold_to_code, billing_year, billing_month).all()
        for bp, year, month_number, amount in billing_rows:
            key = (normalize_bp(bp), f'{int(year)}-{int(month_number):02d}')
            monthly_by_bp[key] = monthly_by_bp.get(key, 0.0) + float(amount or 0)

    program_loyalty = []
    for group in shown_groups:
        effective = [next((period for period in periods_by_group[group.id]
                           if period.valid_from <= item['start']
                           and (period.valid_until is None or period.valid_until >= item['start'])), None)
                     for item in months]
        last_period = next((period for period in reversed(effective) if period), None)
        if last_period is None:
            continue
        category = last_period.category
        members = sorted(group.members, key=lambda member: (
            member.bp != group.representative_bp, member.depo, member.bp
        ))
        target_value = LOYALTY_TARGETS.get(category)
        if target_value is None:
            continue
        cells = []
        for item, period in zip(months, effective):
            if period is None:
                cells.append(None)
                continue
            cell_target = LOYALTY_TARGETS[period.category]
            amount = sum(monthly_by_bp.get((member.bp, item['key']), 0) for member in members)
            pct = amount / cell_target * 100 if cell_target else 0
            # Heatmap: hijau = target tercapai, merah = belum.
            status = 'green' if pct >= 100 else 'red'
            cells.append(dict(achievement=amount, pct=pct, target=cell_target,
                              category=period.category, status=status,
                              bar_width=min(max(pct, 0), 100)))
        context_index = next((index for index, item in enumerate(months)
                              if item['key'] == month), len(months) - 1)
        context_cell = cells[context_index]
        monthly_achievement = context_cell['achievement'] if context_cell else 0.0
        quarterly_achievement = sum(cell['achievement'] for cell in cells if cell)
        # When a category changes within the quarter, honor each month's
        # effective target. A single-category quarter keeps the configured
        # three-month target, including newly added participants.
        cell_categories = {cell['category'] for cell in cells if cell}
        quarterly_target = (sum(cell['target'] for cell in cells if cell)
                            if len(cell_categories) > 1 else target_value * 3)
        monthly_gap = monthly_achievement - context_cell['target'] if context_cell else None
        quarterly_gap = quarterly_achievement - quarterly_target
        monthly_rate, loyalty_rate = LOYALTY_REWARDS[category]
        program_loyalty.append({
            'id': group.id,
            'depo': group.display_depo,
            'bp': group.representative_bp,
            'dealer': group.display_name,
            'category': category,
            'salesman': group.pic_salesman,
            'target': target_value,
            'quarterly_target': quarterly_target,
            'achievement': monthly_achievement,
            'quarterly_achievement': quarterly_achievement,
            'pct': monthly_achievement / target_value * 100 if target_value else 0,
            'quarterly_pct': quarterly_achievement / quarterly_target * 100 if quarterly_target else 0,
            'reward_monthly_estimate': monthly_achievement * monthly_rate,
            'reward_loyalty_estimate': quarterly_achievement * loyalty_rate if loyalty_rate is not None else None,
            'below_target': monthly_achievement < target_value,
            'months': cells, 'monthly_gap': monthly_gap, 'quarterly_gap': quarterly_gap,
            'members': [dict(bp=member.bp, dealer=member.dealer_name, depo=member.depo,
                             salesman=member.salesman,
                             achievement=monthly_by_bp.get((member.bp, months[context_index]['key']), 0),
                             quarterly_achievement=sum(monthly_by_bp.get((member.bp, item['key']), 0)
                                                       for item, period in zip(months, effective) if period))
                        for member in members],
        })
    # Urutan: target terbesar dulu; dalam target yang sama, dealer prioritas
    # (LOYALTY_PRIORITY_BPS) tampil paling atas sesuai urutan daftar, sisanya A-Z.
    priority_rank = {normalize_bp(bp): index for index, bp in enumerate(LOYALTY_PRIORITY_BPS)}
    program_loyalty.sort(key=lambda row: (
        -row['target'], priority_rank.get(normalize_bp(row['bp']), len(priority_rank)), row['dealer']
    ))
    for number, row in enumerate(program_loyalty, 1):
        row['number'] = number
    loyalty_target = sum(row['target'] for row in program_loyalty)
    loyalty_achievement = sum(row['achievement'] for row in program_loyalty)
    loyalty_totals = {
        'target': loyalty_target,
        'achievement': loyalty_achievement,
        'pct': loyalty_achievement / loyalty_target * 100 if loyalty_target else 0,
    }
    reward_notes = [dict(category=category, target=target,
                         quarterly_target=target * 3,
                         reward_monthly=LOYALTY_REWARDS[category][0],
                         reward_loyalty=LOYALTY_REWARDS[category][1])
                    for category, target in LOYALTY_TARGETS.items()]
    zero_totals = {'target': 0, 'achievement': 0, 'pct': 0}
    admin_groups = (ProgramGroup.query.order_by(ProgramGroup.display_name).all()
                    if session.get('role') == 'admin' else [])
    admin_group_periods = {}
    if admin_groups:
        for period in ProgramGroupPeriod.query.order_by(ProgramGroupPeriod.valid_from.desc()).all():
            admin_group_periods.setdefault(period.group_id, []).append(period)
    return render_template(
        'program.html', month=month, latest=None,
        loyalty_month_label=reporting_date.strftime('%B %Y'),
        loyalty_year=loyalty_year, loyalty_quarter=loyalty_quarter, loyalty_months=months,
        depos=depos, salesmen=salesmen,
        depo_filter=depo_filter, salesman_filter=salesman_filter,
        program_loyalty=program_loyalty, program_ppg_paa=[], loyalty_totals=loyalty_totals,
        ppg_paa_totals=zero_totals, loyalty_reward_notes=reward_notes,
        loyalty_categories=list(LOYALTY_TARGETS), loyalty_targets=LOYALTY_TARGETS,
        loyalty_default_change_date=(month_range(month)[1] + dt.timedelta(days=1)).isoformat(),
        loyalty_default_end_date=month_range(month)[1].isoformat(),
        admin_groups=admin_groups, admin_group_periods=admin_group_periods,
        active_tab='loyalty', ppg_year=None, ppg_quarter=None, ppg_months=[],
        ppg_groups=[], ppg_depos=[], ppg_depo='', ppg_participants=[],
        ppg_program_types=PPG_PAA_PROGRAM_TYPES,
    )


@app.route('/program/dealers/search')
@admin_required
def program_dealer_search():
    query = normalize_text(request.args.get('q'))
    if len(query) < 2:
        return jsonify([])
    pattern = '%' + query.replace('%', r'\%').replace('_', r'\_') + '%'
    target_rows = MonthlyTarget.query.filter(or_(
        MonthlyTarget.bp.ilike(pattern), MonthlyTarget.dealer.ilike(pattern)
    )).order_by(MonthlyTarget.month.desc(), MonthlyTarget.id.desc()).limit(40).all()
    billing_rows = db.session.query(Billing.sold_to_code, Billing.sold_to_name, Billing.salesman).filter(or_(
        Billing.sold_to_code.ilike(pattern), Billing.sold_to_name.ilike(pattern)
    )).order_by(Billing.billing_date.desc(), Billing.id.desc()).limit(40).all()
    result = {}
    for row in target_rows:
        bp = normalize_bp(row.bp)
        result.setdefault(bp, dict(bp=bp, dealer=normalize_text(row.dealer),
                                   depo=normalize_text(row.depo), salesman=canonical_salesman(row.salesman)))
    for row in billing_rows:
        bp = normalize_bp(row.sold_to_code)
        result.setdefault(bp, dict(bp=bp, dealer=normalize_text(row.sold_to_name),
                                   depo='', salesman=canonical_salesman(row.salesman)))
    return jsonify(list(result.values())[:20])


def loyalty_bp_metadata(bp, as_of):
    """Resolve one BP at the requested effective date from the existing dealer master."""
    month = as_of.strftime('%Y-%m')
    assignment = DealerAssignment.query.filter(
        DealerAssignment.bp == bp, DealerAssignment.month == month,
        DealerAssignment.valid_from <= as_of, DealerAssignment.valid_to >= as_of,
    ).first()
    if assignment:
        return dict(dealer=normalize_text(assignment.dealer),
                    depo=normalize_text(assignment.depo),
                    salesman=canonical_salesman(assignment.salesman), source='Dealer Assignment')
    # A gap in an existing dated assignment is ambiguous; do not borrow a future owner.
    if DealerAssignment.query.filter_by(bp=bp, month=month).first():
        return None
    target = MonthlyTarget.query.filter_by(bp=bp, month=month).first()
    if target is None:
        target = MonthlyTarget.query.filter(
            MonthlyTarget.bp == bp, MonthlyTarget.month <= month,
        ).order_by(MonthlyTarget.month.desc()).first()
    if target:
        return dict(dealer=normalize_text(target.dealer), depo=normalize_text(target.depo),
                    salesman=canonical_salesman(target.salesman), source=f'Monthly Target {target.month}')
    return None


def loyalty_apply_change(group, bp, category, valid_from, valid_until, active):
    """Tambah peserta (group None) atau periode baru (group ada) Program Loyalty.
    Validasi sama untuk form manual dan upload Excel. Tidak commit; return (group, None) atau (None, pesan error)."""
    if category not in LOYALTY_TARGETS:
        return None, 'Program/Category Loyalty tidak valid.'
    if (valid_from.day != 1 or (valid_until and
            (valid_until < valid_from or
             valid_until != month_range(valid_until.strftime('%Y-%m'))[1]))):
        return None, 'Valid From harus tanggal 1 dan Valid Until harus akhir bulan.'
    if group is None:
        if not re.fullmatch(r'\d{1,20}', bp or ''):
            return None, 'BP Code tidak valid.'
        existing_member = ProgramGroupMember.query.filter_by(bp=bp).first()
        if existing_member:
            return None, (f'BP sudah menjadi anggota {existing_member.group.display_name}; '
                          'edit group tersebut agar achievement tidak ganda.')
        meta = loyalty_bp_metadata(bp, valid_from)
        if not meta or not all(meta.get(key) for key in ('dealer', 'depo', 'salesman')):
            return None, 'BP belum memiliki Dealer, Depo, dan PIC yang jelas di Monthly Target/assignment pada Valid From.'
        dealer_key = program_name_key(meta['dealer'])
        related_group = next((other for other in ProgramGroup.query.all()
                              if dealer_key == program_name_key(other.display_name)
                              or any(dealer_key == program_name_key(member.dealer_name)
                                     for member in other.members)), None)
        if related_group:
            return None, f'Dealer sudah terkait dengan {related_group.display_name}; periksa group BP sebelum membuat peserta baru.'
        group = ProgramGroup(display_name=meta['dealer'], representative_bp=bp,
                             display_depo=meta['depo'], pic_salesman=meta['salesman'],
                             category=category, active=active, seed_attempted=True)
        group.members.append(ProgramGroupMember(bp=bp, dealer_name=meta['dealer'],
                                                depo=meta['depo'], salesman=meta['salesman']))
        db.session.add(group)
        db.session.flush()
    else:
        periods = ProgramGroupPeriod.query.filter_by(group_id=group.id).order_by(
            ProgramGroupPeriod.valid_from).all()
        if any(p.valid_from == valid_from for p in periods):
            return None, 'Periode dengan Valid From tersebut sudah ada; histori tidak ditimpa.'
        previous = next((p for p in reversed(periods) if p.valid_from < valid_from), None)
        following = next((p for p in periods if p.valid_from > valid_from), None)
        if following and (valid_until is None or valid_until >= following.valid_from):
            return None, 'Periode baru bertumpuk dengan perubahan Program yang sudah terjadwal.'
        if previous and (previous.valid_until is None or previous.valid_until >= valid_from):
            if previous.valid_until and valid_until and valid_until < previous.valid_until:
                return None, 'Periode baru tidak boleh memotong sebagian periode lama.'
            previous.valid_until = valid_from - dt.timedelta(days=1)
        if not following:
            group.category = category
            group.active = active
    db.session.add(ProgramGroupPeriod(
        group_id=group.id, category=category, valid_from=valid_from,
        valid_until=valid_until, active=active,
    ))
    db.session.flush()
    return group, None


def ppg_bp_master(bp):
    """Dealer & pilihan depo untuk BP Program PPG (dipakai lookup form dan upload Excel)."""
    latest = MonthlyTarget.query.filter_by(bp=bp).order_by(MonthlyTarget.month.desc()).first()
    known_depos = (db.session.query(MonthlyTarget.depo).filter_by(bp=bp).distinct().all()
                   + db.session.query(DealerAssignment.depo).filter_by(bp=bp).distinct().all())
    depo_options = sorted({normalize_text(depo) for (depo,) in known_depos if normalize_text(depo)})
    if latest:
        dealer_name = normalize_text(latest.dealer)
        source = f'Monthly Target {latest.month}'
    else:
        billing = Billing.query.filter_by(sold_to_code=bp).order_by(Billing.billing_date.desc()).first()
        dealer_name = normalize_text(billing.sold_to_name) if billing else ''
        source = 'Billing terbaru' if billing else ''
    return dealer_name, depo_options, source


def ppg_apply_change(participant, bp, aliases, dealer_name, depo, program_type, monthly_target,
                     valid_from, valid_until, active):
    """Tambah (participant None) atau perbarui peserta Program PPG. Tidak commit.
    Return (participant, None) atau (None, pesan error)."""
    if (not re.fullmatch(r'\d{1,20}', bp or '')
            or any(not re.fullmatch(r'\d{1,20}', alias) for alias in aliases)
            or bp in aliases or len(aliases) != len(set(aliases))
            or len(','.join(aliases)) > 255 or not dealer_name or not depo
            or program_type not in PPG_PAA_PROGRAM_TYPES
            or not monthly_target.is_finite() or monthly_target <= 0
            or monthly_target > Decimal('9999999999999999')
            or (valid_until and valid_until < valid_from)):
        return None, 'Lengkapi data peserta Program PPG dengan nilai yang valid.'
    all_codes = set(aliases) | {bp}
    for other in ProgramPpgPaaParticipant.query.all():
        if participant and other.id == participant.id:
            continue
        if all_codes & ({other.bp_code} | set((other.billing_bp_aliases or '').split(','))):
            return None, 'BP sudah terdaftar di master Program PPG.'
    if not active:
        today = datetime.now(STOCK_TIMEZONE).date()
        end_date = today if today >= valid_from else valid_from - timedelta(days=1)
        valid_until = min(valid_until, end_date) if valid_until else end_date
    if participant is None:
        participant = ProgramPpgPaaParticipant()
        db.session.add(participant)
    participant.bp_code = bp
    participant.billing_bp_aliases = ','.join(aliases)
    participant.dealer_name = dealer_name
    participant.depo = depo
    participant.program_type = program_type
    participant.monthly_target = monthly_target
    participant.valid_from = valid_from
    participant.valid_until = valid_until
    participant.active = active
    db.session.flush()
    return participant, None


# ===== Upload Excel Program (Loyalty & PPG) =====
PROGRAM_UPLOAD_MAX_ROWS = 1000


def _program_cell_text(value):
    if value is None:
        return ''
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return normalize_text(str(value))


def _program_cell_date(value):
    """Tanggal dari sel Excel: tipe tanggal, atau teks 2026-10-01 / 01/10/2026 / 01-10-2026."""
    if value is None or _program_cell_text(value) == '':
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    text_value = _program_cell_text(value)
    for fmt in ('%Y-%m-%d', '%d/%m/%Y', '%d-%m-%Y', '%Y/%m/%d', '%d.%m.%Y'):
        try:
            return datetime.strptime(text_value.split(' ')[0], fmt).date()
        except ValueError:
            continue
    raise ValueError(text_value)


def _program_cell_active(value):
    key = _program_cell_text(value).upper()
    if key in ('', 'Y', 'YA', 'YES', 'TRUE', '1', 'AKTIF', 'ACTIVE'):
        return True
    if key in ('N', 'T', 'TIDAK', 'NO', 'FALSE', '0', 'NONAKTIF', 'INACTIVE'):
        return False
    raise ValueError(key)


def _program_cell_money(value):
    if isinstance(value, (int, float, Decimal)) and not isinstance(value, bool):
        return Decimal(str(value))
    raw = _program_cell_text(value).upper().replace('RP', '').replace(' ', '')
    if not raw:
        raise InvalidOperation
    if re.fullmatch(r'\d{1,3}(\.\d{3})+(,\d+)?', raw):      # format Indonesia 5.000.000,00
        raw = raw.replace('.', '').replace(',', '.')
    elif re.fullmatch(r'\d{1,3}(,\d{3})+(\.\d+)?', raw):    # format 5,000,000.00
        raw = raw.replace(',', '')
    return Decimal(raw)


def _program_header_key(value):
    return re.sub(r'[^a-z0-9]', '', _program_cell_text(value).lower())


def _read_program_upload(file_storage, columns):
    """Baca sheet pertama file upload. columns = {key: [nama header yang diterima]}.
    Return (rows, error). rows = list of (nomor_baris_excel, {key: nilai})."""
    if not file_storage or not file_storage.filename:
        return None, 'Pilih file Excel (.xlsx) terlebih dahulu.'
    if not file_storage.filename.lower().endswith(('.xlsx', '.xlsm')):
        return None, 'File harus berformat .xlsx (pakai template dari tombol Download template).'
    try:
        workbook = load_workbook(io.BytesIO(file_storage.read()), read_only=True, data_only=True)
    except (BadZipFile, OSError, ValueError, KeyError):
        return None, 'File Excel tidak bisa dibaca. Simpan ulang sebagai .xlsx lalu coba lagi.'
    try:
        sheet = workbook.worksheets[0]
        iterator = sheet.iter_rows(values_only=True)
        header = next(iterator, None) or ()
        accepted = {_program_header_key(name): key for key, names in columns.items() for name in names}
        index = {}
        for i, cell in enumerate(header):
            key = accepted.get(_program_header_key(cell))
            if key and key not in index:
                index[key] = i
        missing = [columns[key][0] for key in columns if key not in index and not key.endswith('?')]
        if missing:
            return None, 'Kolom wajib tidak ditemukan di baris judul: ' + ', '.join(missing) + '.'
        rows = []
        for number, values in enumerate(iterator, start=2):
            values = values or ()
            record = {key: (values[i] if i < len(values) else None) for key, i in index.items()}
            if all(_program_cell_text(v) == '' for v in record.values()):
                continue
            rows.append((number, record))
            if len(rows) > PROGRAM_UPLOAD_MAX_ROWS:
                return None, f'Maksimal {PROGRAM_UPLOAD_MAX_ROWS} baris per upload.'
        if not rows:
            return None, 'File tidak berisi baris data.'
        return rows, None
    finally:
        workbook.close()


def _program_template_response(filename, headers, example, notes, choices_title, choices):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Peserta'
    sheet.append(headers)
    sheet.append(example)
    for cell in sheet[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', fgColor='D9F99D')
    for column, header in zip('ABCDEFGHIJ', headers):
        sheet.column_dimensions[column].width = max(14, len(header) + 4)
        if 'Valid' in header:
            for row in range(2, 202):
                sheet[f'{column}{row}'].number_format = 'yyyy-mm-dd'
        if header in ('BP Code', 'BP Billing tambahan'):
            for row in range(2, 202):
                sheet[f'{column}{row}'].number_format = '@'
    info = workbook.create_sheet('Petunjuk')
    info.column_dimensions['A'].width = 28
    info.column_dimensions['B'].width = 70
    info.append(['Catatan', ''])
    info['A1'].font = Font(bold=True)
    for line in notes:
        info.append(['', line])
    info.append([])
    info.append([choices_title, 'Keterangan'])
    info[f'A{info.max_row}'].font = Font(bold=True)
    for name, note in choices:
        info.append([name, note])
    buffer = io.BytesIO()
    workbook.save(buffer)
    buffer.seek(0)
    return send_file(buffer, as_attachment=True, download_name=filename,
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


def _program_flash_errors(errors):
    flash(f'Upload dibatalkan: {len(errors)} baris bermasalah, tidak ada data yang disimpan. '
          'Perbaiki file lalu upload ulang.', 'danger')
    for message in errors[:12]:
        flash(message, 'danger')
    if len(errors) > 12:
        flash(f'…dan {len(errors) - 12} baris lain.', 'danger')


LOYALTY_UPLOAD_COLUMNS = {
    'bp': ['BP Code', 'BP', 'Kode BP'],
    'category': ['Program', 'Category', 'Kategori'],
    'valid_from': ['Valid From', 'Mulai'],
    'valid_until?': ['Valid Until', 'Sampai'],
    'active?': ['Active', 'Aktif', 'Status'],
}


@app.route('/program/loyalty/template')
@admin_required
def program_loyalty_template():
    today = datetime.now(STOCK_TIMEZONE).date()
    return _program_template_response(
        'template-program-loyalty.xlsx',
        ['BP Code', 'Program', 'Valid From', 'Valid Until', 'Active'],
        ['10012345', next(iter(LOYALTY_TARGETS)), today.replace(day=1), None, 'Y'],
        ['Satu baris = satu peserta / periode. Hapus baris contoh sebelum upload.',
         'Dealer, Depo, dan PIC diambil otomatis dari Monthly Target pada Valid From.',
         'Valid From wajib tanggal 1. Valid Until boleh kosong (seterusnya) atau tanggal akhir bulan.',
         'Active: Y atau N (kosong = Y).',
         'BP yang belum jadi peserta → ditambah. BP yang sudah jadi peserta → dibuat periode baru.',
         'Kalau ada satu baris salah, tidak ada yang disimpan; daftar error tampil di halaman Program.'],
        'Program', [(name, f'Target / bulan Rp {int(target):,}'.replace(',', '.'))
                    for name, target in LOYALTY_TARGETS.items()])


@app.route('/program/loyalty/upload', methods=['POST'])
@admin_required
def program_loyalty_upload():
    return_url = url_for('program', month=request.form.get('month', ''),
                         depo=request.form.get('depo_filter', ''),
                         salesman=request.form.get('salesman_filter', ''),
                         loyalty_year=request.form.get('loyalty_year', ''),
                         loyalty_quarter=request.form.get('loyalty_quarter', ''), manage='1')
    rows, error = _read_program_upload(request.files.get('file'), LOYALTY_UPLOAD_COLUMNS)
    if error:
        flash(error, 'danger')
        return redirect(return_url)
    errors, seen, created, periods = [], {}, 0, 0
    for number, record in rows:
        bp = normalize_bp(record.get('bp'))
        category = _program_cell_text(record.get('category')).upper()
        try:
            valid_from = _program_cell_date(record.get('valid_from'))
            valid_until = _program_cell_date(record.get('valid_until?'))
        except ValueError:
            errors.append(f'Baris {number}: format tanggal tidak dikenali (pakai 2026-10-01 atau 01/10/2026).')
            continue
        try:
            active = _program_cell_active(record.get('active?'))
        except ValueError:
            errors.append(f'Baris {number}: kolom Active harus Y atau N.')
            continue
        if not valid_from:
            errors.append(f'Baris {number}: Valid From wajib diisi.')
            continue
        if bp in seen:
            errors.append(f'Baris {number}: BP {bp} dobel dengan baris {seen[bp]}.')
            continue
        seen[bp] = number
        member = ProgramGroupMember.query.filter_by(bp=bp).first() if bp else None
        _group, row_error = loyalty_apply_change(member.group if member else None, bp, category,
                                                 valid_from, valid_until, active)
        if row_error:
            errors.append(f'Baris {number} (BP {bp or "-"}): {row_error}')
        elif member:
            periods += 1
        else:
            created += 1
    if errors:
        db.session.rollback()
        _program_flash_errors(errors)
        return redirect(return_url)
    db.session.commit()
    flash(f'Upload Program Loyalty berhasil: {created} peserta baru, {periods} periode baru disimpan.', 'success')
    return redirect(return_url)


PPG_UPLOAD_COLUMNS = {
    'bp': ['BP Code', 'BP', 'Kode BP'],
    'aliases?': ['BP Billing tambahan', 'BP Billing', 'Alias BP'],
    'dealer?': ['Dealer', 'Nama Dealer'],
    'depo?': ['Depo'],
    'program': ['Program', 'Program Type', 'Jenis Program'],
    'target': ['Target / Bulan', 'Target/Bulan', 'Target Bulan', 'Monthly Target', 'Target'],
    'valid_from': ['Valid From', 'Mulai'],
    'valid_until?': ['Valid Until', 'Sampai'],
    'active?': ['Active', 'Aktif', 'Status'],
}


@app.route('/program/ppg-paa/template')
@admin_required
def program_ppg_paa_template():
    today = datetime.now(STOCK_TIMEZONE).date()
    return _program_template_response(
        'template-program-ppg.xlsx',
        ['BP Code', 'BP Billing tambahan', 'Dealer', 'Depo', 'Program', 'Target / Bulan',
         'Valid From', 'Valid Until', 'Active'],
        ['10012345', '', '', '', PPG_PAA_PROGRAM_TYPES[0], 100000000, today.replace(month=1, day=1), None, 'Y'],
        ['Satu baris = satu peserta. Hapus baris contoh sebelum upload.',
         'Dealer & Depo boleh kosong: diambil dari master. Bila BP pernah di beberapa depo, Depo wajib diisi.',
         'BP Billing tambahan opsional, pisahkan dengan koma.',
         'Target / Bulan diisi angka rupiah tanpa titik, mis. 100000000.',
         'Active: Y atau N (kosong = Y). BP yang sudah jadi peserta → datanya diperbarui.',
         'Kalau ada satu baris salah, tidak ada yang disimpan; daftar error tampil di halaman Program.'],
        'Program', [(name, '') for name in PPG_PAA_PROGRAM_TYPES])


@app.route('/program/ppg-paa/upload', methods=['POST'])
@admin_required
def program_ppg_paa_upload():
    return_url = url_for('program', tab='ppg-paa',
                         ppg_year=request.form.get('ppg_year', ''),
                         ppg_quarter=request.form.get('ppg_quarter', ''),
                         ppg_depo=request.form.get('ppg_depo', ''),
                         month=request.form.get('month', ''),
                         depo=request.form.get('depo_filter', ''),
                         salesman=request.form.get('salesman_filter', ''))
    rows, error = _read_program_upload(request.files.get('file'), PPG_UPLOAD_COLUMNS)
    if error:
        flash(error, 'danger')
        return redirect(return_url)
    program_types = {re.sub(r'\s+', ' ', name).upper(): name for name in PPG_PAA_PROGRAM_TYPES}
    errors, seen, created, updated = [], {}, 0, 0
    for number, record in rows:
        bp = normalize_bp(record.get('bp'))
        aliases = [normalize_bp(v) for v in _program_cell_text(record.get('aliases?')).split(',') if v.strip()]
        dealer_name = _program_cell_text(record.get('dealer?'))
        depo = _program_cell_text(record.get('depo?'))
        program_type = program_types.get(re.sub(r'\s*\+\s*', ' + ', _program_cell_text(record.get('program')).upper()), '')
        try:
            monthly_target = _program_cell_money(record.get('target'))
        except (InvalidOperation, ValueError):
            errors.append(f'Baris {number}: Target / Bulan harus angka rupiah.')
            continue
        try:
            valid_from = _program_cell_date(record.get('valid_from'))
            valid_until = _program_cell_date(record.get('valid_until?'))
        except ValueError:
            errors.append(f'Baris {number}: format tanggal tidak dikenali (pakai 2026-10-01 atau 01/10/2026).')
            continue
        try:
            active = _program_cell_active(record.get('active?'))
        except ValueError:
            errors.append(f'Baris {number}: kolom Active harus Y atau N.')
            continue
        if not valid_from:
            errors.append(f'Baris {number}: Valid From wajib diisi.')
            continue
        if not program_type:
            errors.append(f'Baris {number}: Program harus salah satu dari {", ".join(PPG_PAA_PROGRAM_TYPES)}.')
            continue
        if bp in seen:
            errors.append(f'Baris {number}: BP {bp} dobel dengan baris {seen[bp]}.')
            continue
        seen[bp] = number
        if re.fullmatch(r'\d{1,20}', bp) and (not dealer_name or not depo):
            master_dealer, depo_options, _source = ppg_bp_master(bp)
            dealer_name = dealer_name or master_dealer
            if not depo:
                if len(depo_options) == 1:
                    depo = depo_options[0]
                elif depo_options:
                    errors.append(f'Baris {number} (BP {bp}): BP pernah di beberapa depo '
                                  f'({", ".join(depo_options)}); isi kolom Depo.')
                    continue
            if not dealer_name or not depo:
                errors.append(f'Baris {number} (BP {bp}): Dealer/Depo tidak ditemukan di master; isi manual di file.')
                continue
        participant = ProgramPpgPaaParticipant.query.filter_by(bp_code=bp).first() if bp else None
        _saved, row_error = ppg_apply_change(participant, bp, aliases, dealer_name, depo, program_type,
                                             monthly_target, valid_from, valid_until, active)
        if row_error:
            errors.append(f'Baris {number} (BP {bp or "-"}): {row_error}')
        elif participant:
            updated += 1
        else:
            created += 1
    if errors:
        db.session.rollback()
        _program_flash_errors(errors)
        return redirect(return_url)
    db.session.commit()
    flash(f'Upload Program PPG berhasil: {created} peserta baru, {updated} peserta diperbarui.', 'success')
    return redirect(return_url)


@app.route('/program/loyalty/lookup')
@admin_required
def program_loyalty_lookup():
    bp = normalize_bp(request.args.get('bp'))
    try:
        as_of = dt.date.fromisoformat(request.args.get('valid_from', ''))
    except ValueError:
        return jsonify({'found': False, 'message': 'Isi Valid From terlebih dahulu.'}), 400
    if not re.fullmatch(r'\d{1,20}', bp):
        return jsonify({'found': False, 'message': 'BP Code tidak valid.'}), 400
    meta = loyalty_bp_metadata(bp, as_of)
    if not meta or not all(meta.get(key) for key in ('dealer', 'depo', 'salesman')):
        return jsonify({'found': False, 'message':
                        'BP belum memiliki dealer, depo, dan PIC yang jelas di master pada tanggal tersebut.'})
    member = ProgramGroupMember.query.filter_by(bp=bp).first()
    return jsonify({'found': True, **meta,
                    'existing_group': member.group.display_name if member else ''})


@app.route('/program/ppg-paa/lookup')
@admin_required
def program_ppg_paa_lookup():
    bp = normalize_bp(request.args.get('bp'))
    if not re.fullmatch(r'\d{1,20}', bp):
        return jsonify({'found': False}), 400
    dealer_name, depo_options, source = ppg_bp_master(bp)
    return jsonify({'found': bool(dealer_name), 'dealer_name': dealer_name,
                    'depo': depo_options[0] if len(depo_options) == 1 else '',
                    'depo_options': depo_options, 'source': source})


@app.route('/program/ppg-paa/manage', methods=['POST'])
@admin_required
def manage_program_ppg_paa():
    return_url = url_for('program', tab='ppg-paa',
                         ppg_year=request.form.get('ppg_year', ''),
                         ppg_quarter=request.form.get('ppg_quarter', ''),
                         ppg_depo=request.form.get('ppg_depo', ''),
                         month=request.form.get('month', ''),
                         depo=request.form.get('depo_filter', ''),
                         salesman=request.form.get('salesman_filter', ''))
    action = request.form.get('action')
    participant_id = request.form.get('participant_id', type=int)
    participant = db.session.get(ProgramPpgPaaParticipant, participant_id) if participant_id else None
    if action == 'deactivate':
        if not participant:
            flash('Peserta Program PPG tidak ditemukan.', 'danger')
        else:
            participant.active = False
            today = datetime.now(STOCK_TIMEZONE).date()
            end_date = today if today >= participant.valid_from else participant.valid_from - timedelta(days=1)
            participant.valid_until = min(participant.valid_until, end_date) if participant.valid_until else end_date
            db.session.commit()
            flash('Peserta dinonaktifkan; laporan historis tetap tersedia.', 'success')
        return redirect(return_url)
    if action not in ('create', 'update') or (action == 'update' and not participant):
        flash('Aksi Program PPG tidak valid.', 'danger')
        return redirect(return_url)

    bp = normalize_bp(request.form.get('bp_code'))
    alias_raw = request.form.get('billing_bp_aliases', participant.billing_bp_aliases if participant else '')
    aliases = [normalize_bp(value) for value in alias_raw.split(',') if value.strip()]
    dealer_name = normalize_text(request.form.get('dealer_name'))
    depo = normalize_text(request.form.get('depo'))
    program_type = normalize_text(request.form.get('program_type')).upper()
    try:
        monthly_target = Decimal(normalize_text(request.form.get('monthly_target')))
        valid_from = dt.date.fromisoformat(request.form.get('valid_from', ''))
        until_raw = normalize_text(request.form.get('valid_until'))
        valid_until = dt.date.fromisoformat(until_raw) if until_raw else None
    except (InvalidOperation, TypeError, ValueError):
        flash('Target atau tanggal Program PPG tidak valid.', 'danger')
        return redirect(return_url)
    active = request.form.get('active') == '1'
    _saved, error = ppg_apply_change(participant if action == 'update' else None, bp, aliases,
                                     dealer_name, depo, program_type, monthly_target,
                                     valid_from, valid_until, active)
    if error:
        db.session.rollback()
        flash(error, 'danger')
        return redirect(return_url)
    db.session.commit()
    flash('Master Program PPG berhasil disimpan.', 'success')
    return redirect(return_url)


@app.route('/program/manage', methods=['GET', 'POST'])
@admin_required
def manage_program():
    """Manage Loyalty participation without rewriting earlier monthly categories."""
    action = normalize_text(request.form.get('action')).lower()
    month = request.values.get('month') or datetime.now().strftime('%Y-%m')
    return_url = url_for('program', month=month, depo=request.values.get('depo_filter', ''),
                         salesman=request.values.get('salesman_filter', ''),
                         loyalty_year=request.values.get('loyalty_year', ''),
                         loyalty_quarter=request.values.get('loyalty_quarter', ''), manage='1')
    if request.method == 'GET':
        return redirect(return_url)
    return_to_program = lambda: redirect(return_url)
    group_id = request.form.get('group_id', type=int)
    group = db.session.get(ProgramGroup, group_id) if group_id else None
    category = normalize_text(request.form.get('category')).upper()
    if action == 'deactivate':
        if not group:
            flash('Peserta Program Loyalty tidak ditemukan.', 'danger')
            return return_to_program()
        try:
            valid_until = dt.date.fromisoformat(request.form.get('valid_until', ''))
        except ValueError:
            flash('Isi Valid Until yang benar untuk menonaktifkan peserta.', 'danger')
            return return_to_program()
        if valid_until != month_range(valid_until.strftime('%Y-%m'))[1]:
            flash('Valid Until harus tanggal terakhir bulan agar laporan bulanan tetap jelas.', 'danger')
            return return_to_program()
        periods = ProgramGroupPeriod.query.filter_by(group_id=group.id).order_by(
            ProgramGroupPeriod.valid_from).all()
        period = next((p for p in periods if p.active and p.valid_from <= valid_until
                       and (p.valid_until is None or p.valid_until >= valid_until)), None)
        if not period or any(p.valid_from > valid_until for p in periods):
            flash('Periode aktif tidak ditemukan atau masih ada perubahan terjadwal setelah tanggal ini.', 'danger')
            return return_to_program()
        period.valid_until = valid_until
        group.active = False
        db.session.commit()
        flash('Peserta dinonaktifkan; laporan sebelum Valid Until tetap tersedia.', 'success')
        return return_to_program()

    if action == 'correct_category':
        # Koreksi salah input: kategori periode yang sudah ada ditimpa (tanpa membuat periode baru).
        if not group:
            flash('Peserta Program Loyalty tidak ditemukan.', 'danger')
            return return_to_program()
        if category not in LOYALTY_TARGETS:
            flash('Program/Category Loyalty tidak valid.', 'danger')
            return return_to_program()
        period_id = request.form.get('period_id', type=int)
        periods = ProgramGroupPeriod.query.filter_by(group_id=group.id).order_by(
            ProgramGroupPeriod.valid_from).all()
        period = next((p for p in periods if p.id == period_id), None)
        if not period:
            flash('Periode yang akan dikoreksi tidak ditemukan.', 'danger')
            return return_to_program()
        if period.category == category:
            flash('Kategori periode tersebut sudah ' + category + '.', 'danger')
            return return_to_program()
        old_category = period.category
        period.category = category
        if period is periods[-1]:
            group.category = category
        db.session.commit()
        flash(f'Kategori {group.display_name} periode mulai {period.valid_from:%d/%m/%Y} dikoreksi: '
              f'{old_category} → {category}.', 'success')
        return return_to_program()

    if action == 'delete':
        # Koreksi salah input: hapus peserta yang tidak seharusnya ditambahkan (beserta periode & anggota BP).
        if not group:
            flash('Peserta Program Loyalty tidak ditemukan.', 'danger')
            return return_to_program()
        if group.seed_key:
            flash('Peserta bawaan sistem tidak bisa dihapus; gunakan Ganti kategori periode atau Nonaktifkan.', 'danger')
            return return_to_program()
        name = group.display_name
        ProgramGroupPeriod.query.filter_by(group_id=group.id).delete(synchronize_session=False)
        db.session.delete(group)
        db.session.commit()
        flash(f'Peserta {name} dihapus dari Program Loyalty. Tambahkan ulang bila perlu dengan kategori yang benar.', 'success')
        return return_to_program()

    if action not in ('create', 'update') or (action == 'update' and not group):
        flash('Aksi Program Loyalty tidak valid.', 'danger')
        return return_to_program()
    if category not in LOYALTY_TARGETS:
        flash('Program/Category Loyalty tidak valid.', 'danger')
        return return_to_program()
    try:
        valid_from = dt.date.fromisoformat(request.form.get('valid_from', ''))
        until_raw = normalize_text(request.form.get('valid_until'))
        valid_until = dt.date.fromisoformat(until_raw) if until_raw else None
    except ValueError:
        flash('Tanggal Valid From/Until tidak valid.', 'danger')
        return return_to_program()
    active = request.form.get('active') == '1'
    bp = normalize_bp(request.form.get('bp_code')) if action == 'create' else ''
    _saved, error = loyalty_apply_change(group if action == 'update' else None, bp, category,
                                         valid_from, valid_until, active)
    if error:
        db.session.rollback()
        flash(error, 'danger')
        return return_to_program()
    db.session.commit()
    flash('Peserta dan periode Program Loyalty berhasil disimpan.', 'success')
    return return_to_program()


PRICELIST_CATEGORIES = {
    'iphone': 'iPhone',
    'mac': 'Mac/MacBook',
    'ipad': 'iPad',
    'acc': 'ACC',
}


def pricelist_price(value):
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        number = float(value)
    elif isinstance(value, str) and re.fullmatch(r'[0-9][0-9.,\s]*', value.strip()):
        number = float(re.sub(r'[^0-9]', '', value))
    else:
        return None
    return int(number) if math.isfinite(number) and number > 0 and number.is_integer() else None


PRICELIST_NORMAL_PRICE = 'Harga Normal'


def validate_pricelist_row(raw):
    if not isinstance(raw, dict):
        return None
    month_pattern = r'(?:Jan|Feb|Mar|Apr|May|Mei|Jun|Jul|Aug|Agu|Sep|Sept|Oct|Okt|Nov|Dec|Des)'
    period_patterns = (
        rf'\d{{1,2}}\s*[-–—]\s*\d{{1,2}}\s*{month_pattern}',
        rf'\d{{1,2}}\s*{month_pattern}\s*[-–—]\s*\d{{1,2}}(?:\s*{month_pattern})?',
        rf'{month_pattern}\s*\d{{1,2}}\s*[-–—]\s*\d{{1,2}}(?:\s*{month_pattern})?',
    )
    model = normalize_text(raw.get('model'))
    period = normalize_text(raw.get('period'))
    srp_promo = pricelist_price(raw.get('srp_promo'))
    stp_promo = pricelist_price(raw.get('stp_promo'))
    # Tipe baru yang belum ada promo: Period = "Harga Normal" (tanpa tanggal).
    if period.casefold() == PRICELIST_NORMAL_PRICE.casefold():
        if (not model or len(model) > 500 or srp_promo is None or stp_promo is None
                or any(re.fullmatch(r'\d[\d.,]*', token) and len(re.sub(r'\D', '', token)) >= 7
                       for token in model.split())):
            return None
        return {'model': model, 'period': PRICELIST_NORMAL_PRICE,
                'srp_promo': srp_promo, 'stp_promo': stp_promo}
    period_valid = any(re.fullmatch(pattern, period, re.IGNORECASE) for pattern in period_patterns)
    period_days = [int(day) for day in re.findall(r'\d{1,2}', period)]
    model_has_price = any(
        re.fullmatch(r'\d[\d.,]*', token) and len(re.sub(r'\D', '', token)) >= 7
        for token in model.split()
    )
    if (not model or not period or len(model) > 500 or len(period) > 100
            or model_has_price or not period_valid or len(period_days) != 2
            or any(day < 1 or day > 31 for day in period_days)
            or srp_promo is None or stp_promo is None):
        return None
    return {'model': model, 'period': period,
            'srp_promo': srp_promo, 'stp_promo': stp_promo}


@app.route('/pricelist')
def pricelist():
    if 'user_id' not in session:
        session['username'] = 'Viewer'
        session['role'] = 'viewer'
    grouped = {key: [] for key in PRICELIST_CATEGORIES}
    rows = PricelistItem.query.order_by(PricelistItem.category, PricelistItem.sort_order, PricelistItem.id).all()
    for row in rows:
        if row.category in grouped:
            grouped[row.category].append(row)
    latest_uploads = {
        key: PricelistUploadLog.query.filter_by(category=key).order_by(PricelistUploadLog.uploaded_at.desc()).first()
        for key in PRICELIST_CATEGORIES
    }
    # Info periode berlaku + waktu update terakhir per kategori (ditampilkan di atas tabel).
    month_short = ('Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des')
    category_meta = {}
    for key in PRICELIST_CATEGORIES:
        items = grouped[key]
        periods = []
        for item in items:
            period = normalize_text(item.period)
            if period and period.casefold() != PRICELIST_NORMAL_PRICE.casefold() and period not in periods:
                periods.append(period)
        stamps = [item.updated_at for item in items if item.updated_at]
        if latest_uploads[key] and latest_uploads[key].uploaded_at:
            stamps.append(latest_uploads[key].uploaded_at)
        updated = None
        if stamps:
            local = max(stamps).replace(tzinfo=dt.timezone.utc).astimezone(STOCK_TIMEZONE)
            updated = f"{local.day} {month_short[local.month - 1]} {local.year}, {local:%H.%M} WIB"
        category_meta[key] = {'periods': periods, 'updated': updated}
    return render_template(
        'pricelist.html', grouped=grouped, category_labels=PRICELIST_CATEGORIES,
        latest_uploads=latest_uploads, category_meta=category_meta,
    )


def pricelist_manual_admin_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        user = db.session.get(User, session['user_id']) if session.get('user_id') else None
        if not user or user.role != 'admin':
            return jsonify(success=False, error='Akses hanya untuk Admin.'), 403
        return fn(*args, **kwargs)
    return wrapper


def pricelist_item_json(item):
    return {key: getattr(item, key) for key in
            ('id', 'category', 'model', 'srp_promo', 'stp_promo', 'period',
             'prev_srp_promo', 'prev_stp_promo')}


def pricelist_previous_prices(old, row):
    """Harga pembanding untuk catatan naik/turun di halaman Pricelist.

    old = baris lama dengan model yang sama (None kalau produk baru).
    Upload ulang di periode promo yang sama (koreksi) mempertahankan pembanding lama,
    supaya catatan naik/turun tidak hilang.
    """
    if old is None:
        return 0, 0
    same_promo_period = (row['period'].casefold() != PRICELIST_NORMAL_PRICE.casefold()
                         and normalize_text(old.period).casefold() == row['period'].casefold())
    if same_promo_period and old.prev_srp_promo is not None:
        return old.prev_srp_promo, old.prev_stp_promo
    return old.srp_promo, old.stp_promo


@app.route('/pricelist/manual/add', methods=['POST'])
@app.route('/pricelist/manual/edit/<int:item_id>', methods=['POST'])
@pricelist_manual_admin_required
def pricelist_manual_save(item_id=None):
    payload = request.get_json(silent=True)
    if not isinstance(payload, dict):
        return jsonify(success=False, error='Data harus berupa objek JSON.'), 400
    item = db.session.get(PricelistItem, item_id) if item_id is not None else None
    if item_id is not None and item is None:
        return jsonify(success=False, error='Produk tidak ditemukan. Muat ulang Pricelist.'), 404
    category = item.category if item else normalize_text(payload.get('category')).lower()
    if category not in PRICELIST_CATEGORIES:
        return jsonify(success=False, error='Kategori pricelist tidak valid.'), 400
    row = validate_pricelist_row(payload)
    if row is None:
        return jsonify(success=False, error='Model dan Period wajib valid; harga harus bilangan bulat positif. Gunakan period seperti 27 Sep–3 Oct.'), 422
    existing = PricelistItem.query.filter_by(category=category).all()
    if any(other.id != item_id and normalize_text(other.model).casefold() == row['model'].casefold()
           for other in existing):
        return jsonify(success=False, error='Model sudah ada pada kategori ini. Edit produk tersebut.'), 409
    warnings = []
    if row['stp_promo'] > row['srp_promo']:
        warnings.append('STP Promo lebih tinggi dari SRP Promo; periksa sumber')
    high = {'iphone': 60000000, 'ipad': 90000000, 'mac': 150000000, 'acc': 30000000}[category]
    if max(row['srp_promo'], row['stp_promo']) > high:
        warnings.append('Harga di atas kisaran umum kategori')
    if item and item.stp_promo and abs(row['stp_promo'] - item.stp_promo) / item.stp_promo > 0.30:
        warnings.append('Harga berubah lebih dari 30% dari data lama')
    try:
        if item is None:
            item = PricelistItem(category=category,
                                sort_order=max((x.sort_order or 0 for x in existing), default=-1) + 1)
            # Produk tambahan manual ditandai "Baru" kalau kategori sudah punya pricelist.
            if existing:
                item.prev_srp_promo, item.prev_stp_promo = 0, 0
            db.session.add(item)
        elif (row['srp_promo'] != round(item.srp_promo or 0)
              or row['stp_promo'] != round(item.stp_promo or 0)):
            # Harga diedit: harga sebelum edit jadi pembanding.
            item.prev_srp_promo, item.prev_stp_promo = item.srp_promo, item.stp_promo
        for key, value in row.items():
            setattr(item, key, value)
        item.updated_at = datetime.utcnow()
        item.updated_by = session.get('username')
        db.session.commit()
        return jsonify(success=True, item=pricelist_item_json(item), warnings=warnings)
    except Exception:
        db.session.rollback()
        app.logger.exception('Manual Pricelist gagal disimpan')
        return jsonify(success=False, error='Produk gagal disimpan. Data lama tetap aman; coba muat ulang jika ada perubahan bersamaan.'), 500


@app.route('/pricelist/manual/delete/<int:item_id>', methods=['POST'])
@pricelist_manual_admin_required
def pricelist_manual_delete(item_id):
    item = db.session.get(PricelistItem, item_id)
    if item is None:
        return jsonify(success=False, error='Produk tidak ditemukan. Muat ulang Pricelist.'), 404
    try:
        db.session.delete(item)
        db.session.commit()
        return jsonify(success=True, id=item_id)
    except Exception:
        db.session.rollback()
        app.logger.exception('Manual Pricelist gagal dihapus')
        return jsonify(success=False, error='Produk gagal dihapus; coba kembali.'), 500


@app.route('/pricelist/upload-image', methods=['POST'])
@admin_required
def upload_pricelist_image():
    payload = request.get_json(silent=True) or {}
    category = normalize_text(payload.get('category')).lower()
    source = normalize_text(payload.get('source') or 'image').lower()
    filename = secure_filename(normalize_text(payload.get('filename')) or
                               ({'paste': 'paste-table', 'excel': 'pricelist.xlsx'}.get(source, 'pricelist.jpg')))
    rows = payload.get('rows') or []
    # mode 'update' = hanya ganti/tambah model yang ada di file, model lain tetap.
    # mode 'replace' = ganti seluruh pricelist kategori (perilaku lama, default untuk kompatibilitas).
    mode = normalize_text(payload.get('mode') or 'replace').lower()
    if mode not in ('replace', 'update'):
        return jsonify({'ok': False, 'message': 'Mode simpan pricelist tidak valid.'}), 400
    if category not in PRICELIST_CATEGORIES:
        return jsonify({'ok': False, 'message': 'Kategori pricelist tidak valid.'}), 400
    if source not in ('image', 'paste', 'excel'):
        return jsonify({'ok': False, 'message': 'Sumber pricelist tidak valid.'}), 400
    if source == 'image' and not filename.lower().endswith(('.jpg', '.jpeg')):
        return jsonify({'ok': False, 'message': 'Format gambar harus JPG/JPEG.'}), 400
    if source == 'excel' and not filename.lower().endswith(('.xlsx', '.xls', '.csv')):
        return jsonify({'ok': False, 'message': 'Format file harus Excel (.xlsx/.xls) atau CSV.'}), 400
    if not isinstance(rows, list) or not rows:
        return jsonify({'ok': False, 'message': 'Tidak ada baris pricelist yang berhasil dibaca.'}), 400
    cleaned = {}
    invalid = []
    conflicts = []
    duplicate = 0
    for index, raw in enumerate(rows, 1):
        if not isinstance(raw, dict):
            invalid.append(index)
            continue
        item = validate_pricelist_row(raw)
        if item is None:
            invalid.append(index)
            continue
        model = item['model']
        key = model.casefold()
        if key in cleaned:
            duplicate += 1
            old = cleaned[key]
            if any(old[field] != item[field] for field in ('period', 'srp_promo', 'stp_promo')):
                conflicts.append(index)
            continue
        cleaned[key] = item

    if invalid or conflicts or not cleaned:
        return jsonify({
            'ok': False, 'message': 'Perbaiki baris tidak valid atau duplikat yang berbeda sebelum menyimpan.',
            'invalid': invalid, 'duplicate_conflicts': conflicts,
            'duplicate': duplicate, 'rows_loaded': 0, 'rows_skipped': 0,
        }), 422

    try:
        now = datetime.utcnow()
        old_items = PricelistItem.query.filter_by(category=category).all()
        old_by_model = {normalize_text(old.model).casefold(): old for old in old_items}
        rows_replaced = len(old_items)
        previous = {}
        for key, row in cleaned.items():
            # Kategori belum pernah punya pricelist: belum ada pembanding (NULL).
            previous[key] = pricelist_previous_prices(old_by_model.get(key), row) if old_items else (None, None)
        updated_count = added_count = kept_count = 0
        if mode == 'update':
            # Update sebagian: model yang sama diganti harga & period-nya, model baru ditambah
            # di urutan paling akhir (halaman tetap mengelompokkan per seri), model lain tidak disentuh.
            next_order = max((old.sort_order or 0 for old in old_items), default=-1) + 1
            for key, row in cleaned.items():
                prev_srp, prev_stp = previous[key]
                old = old_by_model.get(key)
                if old is not None:
                    for field, value in row.items():
                        setattr(old, field, value)
                    old.prev_srp_promo, old.prev_stp_promo = prev_srp, prev_stp
                    old.updated_at = now
                    old.updated_by = session.get('username')
                    updated_count += 1
                else:
                    db.session.add(PricelistItem(
                        category=category, sort_order=next_order,
                        updated_at=now, updated_by=session.get('username'),
                        prev_srp_promo=prev_srp, prev_stp_promo=prev_stp, **row,
                    ))
                    next_order += 1
                    added_count += 1
            kept_count = len(old_items) - updated_count
            expected_rows = len(old_items) + added_count
        else:
            PricelistItem.query.filter_by(category=category).delete(synchronize_session=False)
            for sort_order, (key, row) in enumerate(cleaned.items()):
                prev_srp, prev_stp = previous[key]
                db.session.add(PricelistItem(
                    category=category, sort_order=sort_order,
                    updated_at=now, updated_by=session.get('username'),
                    prev_srp_promo=prev_srp, prev_stp_promo=prev_stp, **row,
                ))
            expected_rows = len(cleaned)
        db.session.add(PricelistUploadLog(
            category=category, filename=filename, rows_loaded=len(cleaned),
            uploaded_by=session.get('username'), uploaded_at=now,
        ))
        db.session.flush()
        rows_loaded = PricelistItem.query.filter_by(category=category).count()
        if rows_loaded != expected_rows:
            raise RuntimeError('Jumlah baris pricelist setelah simpan tidak sesuai.')
        db.session.commit()
    except Exception:
        db.session.rollback()
        app.logger.exception('Pricelist gagal disimpan')
        return jsonify({'ok': False, 'message': 'Pricelist gagal disimpan; data lama tetap aman.'}), 500
    label = PRICELIST_CATEGORIES[category]
    if mode == 'update':
        message = (f'Pricelist {label}: {updated_count} produk diperbarui, {added_count} produk baru, '
                   f'{kept_count} produk lain tetap (total {rows_loaded}).')
    else:
        message = f'{rows_loaded} produk {label} berhasil menggantikan pricelist sebelumnya.'
    return jsonify({
        'ok': True, 'mode': mode, 'message': message,
        'rows_loaded': rows_loaded, 'rows_replaced': rows_replaced, 'rows_skipped': 0,
        'rows_updated': updated_count, 'rows_added': added_count, 'rows_kept': kept_count,
        'duplicate': duplicate, 'invalid': [], 'redirect': url_for('pricelist'),
    })


@app.route('/incentive')
def incentive():
    # Public Viewer may access SC incentive only.
    # Admin may access SC / ASH / TSH / LOB.
    if 'user_id' not in session:
        session['username'] = 'Viewer'
        session['role'] = 'viewer'

    latest = db.session.query(db.func.max(Billing.billing_date)).scalar()
    latest_target_month = db.session.query(db.func.max(MonthlyTarget.month)).scalar()
    default_month = (
        latest.strftime('%Y-%m')
        if latest else (latest_target_month or datetime.now().strftime('%Y-%m'))
    )

    month = request.args.get('month', default_month)
    requested_level = request.args.get('level', 'SC').upper()

    org = incentive_org(month)
    if session.get('role') == 'admin':
        level = requested_level if requested_level in org else 'SC'
        allowed_levels = ['SC', 'ASH', 'TSH', 'LOB']
        available_people = list(org[level].keys())
    else:
        # Viewer is restricted to SC incentive only for Cempaka + Serang + Cilegon
        # (SC di bawah TSH area bulan itu). Backend enforcement prevents access
        # through URL manipulation.
        level = 'SC'
        allowed_levels = ['SC']
        available_people = [
            name for name in org.get('TSH', {}).get(AREA_TSH, [])
            if name in org['SC']
        ]

    person = request.args.get('name', '').strip()
    if person not in available_people:
        person = ''

    people_to_calculate = [person] if person else available_people
    rows = [
        calculate_incentive(level, name, month)
        for name in people_to_calculate
    ]

    # Compact summary totals by KPI.
    for r in rows:
        r['summary'] = {
            'Speed Distribution': 0,
            'SKU': 0,
            'QVO': 0,
            'Revenue': 0,
        }
        for d in r['detail']:
            if d['kpi'] == 'Speed Distribution':
                r['summary']['Speed Distribution'] += d['payout']
            elif d['kpi'] == 'SKU Penetration':
                r['summary']['SKU'] += d['payout']
            elif d['kpi'] == 'QVO':
                r['summary']['QVO'] += d['payout']
            elif d['kpi'] == 'Revenue':
                r['summary']['Revenue'] += d['payout']

    rows.sort(key=lambda x: (-x['earned'], x['person']))

    grand_earned = sum(x['earned'] for x in rows)
    grand_max = sum(x['max_incentive'] for x in rows)

    return render_template(
        'incentive.html',
        month=month,
        level=level,
        allowed_levels=allowed_levels,
        person=person,
        available_people=available_people,
        rows=rows,
        grand_earned=grand_earned,
        grand_max=grand_max,
        grand_pct=incentive_pct(grand_earned, grand_max),
    )


@app.route('/upload', methods=['POST'])
@admin_required
def upload():
    f = request.files.get('file')
    return_month = request.form.get('month', datetime.now().strftime('%Y-%m'))
    upload_mode = normalize_text(request.form.get('upload_mode') or 'routine').lower()
    if upload_mode not in ('routine', 'historical'):
        upload_mode = 'routine'
    if not f or not f.filename:
        flash('Pilih file Billing Detail terlebih dahulu.', 'danger')
        return redirect(url_for('dashboard', month=return_month))
    if not f.filename.lower().endswith(('.xlsx','.xls')):
        flash('Format Billing Detail harus Excel (.xlsx/.xls).', 'danger')
        return redirect(url_for('dashboard', month=return_month))

    try:
        if not f.filename.lower().endswith('.xlsx'):
            raise ValueError('Upload ringan hanya mendukung format .xlsx. Simpan ulang file .xls sebagai .xlsx.')

        rows_read = 0
        first_date = None
        last_date = None
        batch = []
        added = 0
        skipped_duplicates = 0
        replaced = 0
        batch_size = 250 if upload_mode == 'historical' else 500

        def flush_billing_batch(rows):
            nonlocal added, skipped_duplicates
            if not rows:
                return

            # Keep duplicate tracking bounded to the current batch only.
            unique_rows = {}
            for record in rows:
                if record['row_hash'] in unique_rows:
                    skipped_duplicates += 1
                else:
                    unique_rows[record['row_hash']] = record

            records = list(unique_rows.values())
            hashes = list(unique_rows.keys())
            if not records:
                rows.clear()
                return

            # Query only this bounded hash set. UNIQUE(row_hash) remains the final
            # database safety layer without a workbook-sized Python seen set.
            existing_hashes = {
                value for (value,) in db.session.query(Billing.row_hash)
                .filter(Billing.row_hash.in_(hashes)).all()
            }
            insert_rows = [record for record in records if record['row_hash'] not in existing_hashes]
            skipped_duplicates += len(records) - len(insert_rows)

            if insert_rows:
                db.session.bulk_insert_mappings(Billing, insert_rows)
                db.session.flush()
                added += len(insert_rows)
            rows.clear()

        def billing_record(rr, billing_date):
            salesman_raw = normalize_text(rr['salesman'])
            billing_document = normalize_text(rr['billing_document'])
            bill_item_no = normalize_text(rr['bill_item_no'])
            code_raw = normalize_text(rr['sold_to_code'])
            code = normalize_bp(code_raw)
            name = normalize_text(rr['sold_to_name'])
            group = normalize_text(rr['item_group'])
            article = normalize_text(rr['article'])
            qty = to_num(rr['quantity'])
            amount = to_num(rr['nett_amount'])
            amount_with_tax = to_num(rr['nett_amount_with_tax'])
            if not salesman_raw or not code or salesman_raw.lower() == 'nan':
                return None

            h = row_hash([
                billing_document, bill_item_no, billing_date.isoformat(),
                salesman_raw, code_raw, name, group, article, qty, amount, amount_with_tax,
            ])
            return {
                'row_hash': h, 'billing_date': billing_date, 'salesman': salesman_raw,
                'sold_to_code': code, 'sold_to_name': name, 'item_group': group,
                'article': article, 'quantity': qty, 'nett_amount': amount,
                'nett_amount_with_tax': amount_with_tax,
                'category': classify(group), 'sku_key': sku_from_article(article, group),
                'cust_location': normalize_text(rr.get('cust_location'))[:120] or None,
                'so_number': normalize_bp(rr.get('so_number'))[:40] or None,
                'billing_document': normalize_bp(billing_document)[:40] or None,
                'po_customer': normalize_text(rr.get('po_customer'))[:80] or None,
                'delivery_no': normalize_bp(rr.get('delivery_no'))[:40] or None,
                'top_desc': normalize_text(rr.get('top_desc'))[:80] or None,
            }

        if upload_mode == 'historical':
            # TRUE ONE-PASS historical backfill.
            # The month is determined from the first valid Billing Date, the whole
            # month is replaced once, and the workbook is then streamed only once.
            # This avoids reopening/scanning a large .xlsx twice on Render.
            active_start, _ = month_range(return_month)
            historical_month = None
            historical_start = None
            historical_end = None
            month_replaced = False

            for rr in iter_billing_xlsx(f.stream):
                rows_read += 1
                billing_date = billing_date_value(rr['billing_date'])
                if not billing_date:
                    continue

                record = billing_record(rr, billing_date)
                if record is None:
                    continue

                row_month = billing_date.strftime('%Y-%m')
                if historical_month is None:
                    historical_month = row_month
                    historical_start, historical_end = month_range(historical_month)

                    if historical_start >= active_start:
                        raise ValueError(
                            'Historical Billing / Backfill harus berasal dari bulan sebelum periode dashboard aktif. '
                            'Gunakan Upload Billing rutin untuk bulan berjalan.'
                        )

                    # Replace the selected historical month inside the same DB
                    # transaction. Any later validation/error rolls this delete back.
                    replaced = Billing.query.filter(
                        Billing.billing_date >= historical_start,
                        Billing.billing_date <= historical_end,
                    ).delete(synchronize_session=False)
                    db.session.flush()
                    month_replaced = True

                elif row_month != historical_month:
                    raise ValueError(
                        'Historical Billing / Backfill harus berisi tepat satu bulan. '
                        f'File dimulai di {historical_month}, tetapi ditemukan baris {row_month}. '
                        'Pisahkan file per bulan lalu upload satu per satu.'
                    )

                first_date = billing_date if first_date is None else min(first_date, billing_date)
                last_date = billing_date if last_date is None else max(last_date, billing_date)
                batch.append(record)
                if len(batch) >= batch_size:
                    flush_billing_batch(batch)

            flush_billing_batch(batch)

            if historical_month is None or not month_replaced or first_date is None or last_date is None:
                raise ValueError('Tidak ada baris Billing Detail valid yang dapat diimpor.')

        else:
            # Routine Billing keeps snapshot replacement by the exact uploaded date
            # range. It uses a lightweight discovery pass, then a streaming insert pass.
            for rr in iter_billing_xlsx(f.stream):
                rows_read += 1
                billing_date = billing_date_value(rr['billing_date'])
                salesman_raw = normalize_text(rr['salesman'])
                code = normalize_bp(rr['sold_to_code'])
                if not billing_date or not salesman_raw or not code or salesman_raw.lower() == 'nan':
                    continue
                first_date = billing_date if first_date is None else min(first_date, billing_date)
                last_date = billing_date if last_date is None else max(last_date, billing_date)

            if first_date is None or last_date is None:
                raise ValueError('Tidak ada baris Billing Detail valid yang dapat diimpor.')

            replaced = Billing.query.filter(
                Billing.billing_date >= first_date,
                Billing.billing_date <= last_date,
            ).delete(synchronize_session=False)
            db.session.flush()

            for rr in iter_billing_xlsx(f.stream):
                billing_date = billing_date_value(rr['billing_date'])
                if not billing_date:
                    continue
                record = billing_record(rr, billing_date)
                if record is None:
                    continue
                batch.append(record)
                if len(batch) >= batch_size:
                    flush_billing_batch(batch)

            flush_billing_batch(batch)

        if not added:
            raise ValueError('Tidak ada baris Billing Detail valid yang dapat diimpor.')

        db.session.add(UploadLog(
            filename=secure_filename(f.filename), upload_mode=upload_mode, uploaded_by=session.get('username'),
            rows_read=rows_read, rows_added=added
        ))
        db.session.commit()

        mode_label = 'Historical Backfill' if upload_mode == 'historical' else 'Billing'
        flash(
            f'{mode_label} berhasil: {added} baris No Tax disinkronkan untuk '
            f'{first_date.strftime("%d %b %Y")}–{last_date.strftime("%d %b %Y")}. '
            f'{replaced} baris lama diganti. {skipped_duplicates} duplikat dilewati.',
            'success'
        )
    except Exception as e:
        db.session.rollback()
        flash(f'Upload Billing gagal: {e}', 'danger')
    return redirect(url_for('dashboard', month=return_month))


TARGET_VALUES = ('device_target', 'macbook_target', 'acc_target', 'bo_target', 'qvo_target')


def assignment_record(a):
    return {key: getattr(a, key) for key in
            ('bp', 'dealer', 'salesman', 'depo', 'valid_from', 'valid_to')}


def read_target_workbook(source, month):
    """Read all sheets; dates describe ownership, values describe ONE BP target."""
    start, end = month_range(month)
    grouped, rows_read, sheet_counts = {}, 0, []
    def date_value(value, default):
        if pd.isna(value) or str(value).strip() == '':
            return default
        if isinstance(value, (int, float)):
            value = pd.Timestamp('1899-12-30') + pd.to_timedelta(value, unit='D')
        if isinstance(value, str) and re.fullmatch(r'\d{4}-\d{2}-\d{2}', value.strip()):
            date = dt.date.fromisoformat(value.strip())
        else:
            date = pd.to_datetime(value, dayfirst=True, errors='raise').date()
        if not start <= date <= end:
            raise ValueError(f'Tanggal effective {date} harus dalam bulan {month}.')
        return date
    with pd.ExcelFile(source) as workbook:
        for sheet in workbook.sheet_names:
            # Judul kolom tidak harus di baris 1 (file ASH punya judul laporan di atas
            # tabel): cari baris judul di 30 baris pertama.
            raw = workbook.parse(sheet, header=None)
            if raw.dropna(how='all').empty:
                continue
            wanted = [{normalize_col(a) for a in aliases} for aliases in TARGET_ALIASES.values()]
            df, first_row = None, 2
            for i in range(min(30, len(raw))):
                names = {normalize_col(v) for v in raw.iloc[i] if not pd.isna(v) and str(v).strip()}
                if all(names & w for w in wanted):
                    df = raw.iloc[i + 1:].reset_index(drop=True)
                    df.columns = [str(v) if not pd.isna(v) and str(v).strip() else f'_kolom_{j}'
                                  for j, v in enumerate(raw.iloc[i])]
                    first_row = i + 2
                    break
            if df is None:
                df = workbook.parse(sheet)
            if df.dropna(how='all').empty:
                continue
            columns = {}
            for col in df.columns:
                columns.setdefault(normalize_col(col), col)
            cmap = {}
            for key, aliases in TARGET_ALIASES.items():
                for alias in aliases:
                    if normalize_col(alias) in columns:
                        cmap[key] = columns[normalize_col(alias)]
                        break
            missing = set(TARGET_ALIASES) - set(cmap)
            if missing:
                raise ValueError(f'Sheet {sheet}: kolom wajib belum ada: ' + ', '.join(sorted(missing)))
            from_col = columns.get(normalize_col('Effective From'))
            to_col = columns.get(normalize_col('Effective To'))
            rows_read += int(df[cmap['bp']].notna().sum())
            bps = set()
            for rownum, (_, rr) in enumerate(df.iterrows(), first_row):
                bp = normalize_bp(rr[cmap['bp']])
                if not bp:
                    continue
                owner = canonical_salesman(rr[cmap['salesman']])
                raw_dealer = rr[cmap['dealer']]
                dealer = '' if pd.isna(raw_dealer) else normalize_text(raw_dealer)
                raw_depo = rr[cmap['depo']]
                if not owner or not dealer or pd.isna(raw_depo) or not normalize_text(raw_depo):
                    raise ValueError(f'Sheet {sheet}, baris {rownum}, BP {bp}: nama dealer/salesman/depo kosong.')
                raw_from = rr[from_col] if from_col is not None else None
                raw_to = rr[to_col] if to_col is not None else None
                explicit = any(v is not None and not pd.isna(v) and str(v).strip()
                               for v in (raw_from, raw_to))
                valid_from, valid_to = date_value(raw_from, start), date_value(raw_to, end)
                if valid_from > valid_to:
                    raise ValueError(f'Sheet {sheet}, BP {bp}: Effective From melebihi Effective To.')
                values = {k: to_num(rr[cmap[k]]) for k in TARGET_VALUES}
                for k in ('bo_target', 'qvo_target'):
                    values[k] = int(round(values[k]))
                entry = dict(bp=bp, dealer=dealer, salesman=owner, depo=canonical_depo(raw_depo),
                             valid_from=valid_from, valid_to=valid_to)
                group = grouped.setdefault(bp, {'values': None, 'assignments': [], 'explicit': False})
                # Blank/zero repeat rows may carry only a new assignment.
                if any(values.values()):
                    if group['values'] is not None and any(
                        not math.isclose(values[k], group['values'][k], rel_tol=0, abs_tol=.01)
                        for k in TARGET_VALUES
                    ):
                        raise ValueError(f'BP {bp}: target bulanan berbeda antar baris. Ulangi nilai target yang sama atau kosongkan target pada baris assignment tambahan.')
                    group['values'] = values
                if entry not in group['assignments']:
                    group['assignments'].append(entry)
                group['explicit'] = group['explicit'] or explicit
                bps.add(bp)
            sheet_counts.append((sheet, len(bps)))
    if not grouped:
        raise ValueError('Tidak ada dealer/BP valid yang dapat dibaca.')
    for bp, group in grouped.items():
        intervals = sorted(group['assignments'], key=lambda a: a['valid_from'])
        for left, right in zip(intervals, intervals[1:]):
            if left['valid_to'] >= right['valid_from']:
                raise ValueError(f'BP {bp}: tanggal assignment bertumpuk. Isi Effective From/To tanpa overlap.')
        group['assignments'] = intervals
        group['values'] = group['values'] or dict.fromkeys(TARGET_VALUES, 0)
    return grouped, rows_read, sheet_counts


def merge_assignment_history(bp, existing, incoming, explicit):
    """Overlay only dated ranges; never reinterpret earlier dates as new owner."""
    if existing and not explicit:
        latest = max(existing, key=lambda a: a['valid_to'])
        proposed = incoming[-1]
        if (latest['salesman'], latest['depo']) != (proposed['salesman'], proposed['depo']):
            raise ValueError(f'BP {bp}: owner/depo berubah. Isi Effective From/To agar histori sebelum perpindahan tetap tersimpan.')
        return existing
    history = list(existing)
    for new in incoming:
        kept = []
        for old in history:
            if old['valid_to'] < new['valid_from'] or old['valid_from'] > new['valid_to']:
                kept.append(old)
                continue
            if old['valid_from'] < new['valid_from']:
                kept.append(dict(old, valid_to=new['valid_from'] - timedelta(days=1)))
            if old['valid_to'] > new['valid_to']:
                kept.append(dict(old, valid_from=new['valid_to'] + timedelta(days=1)))
        history = kept + [new]
    return sorted(history, key=lambda a: a['valid_from'])


def prepare_target_snapshot(month, grouped, lookup):
    history = {bp: [assignment_record(a) for a in intervals]
               for bp, intervals in lookup.assignments.items()}
    targets = []
    for bp, group in grouped.items():
        merged = merge_assignment_history(bp, history.get(bp, []),
                                          group['assignments'], group['explicit'])
        history[bp] = merged
        current = max(merged, key=lambda a: a['valid_to'])
        targets.append(dict(month=month, bp=bp, dealer=current['dealer'],
                            salesman=current['salesman'], depo=current['depo'], **group['values']))
    return targets, [dict(month=month, **a) for intervals in history.values() for a in intervals]


@app.route('/upload-target', methods=['POST'])
@admin_required
def upload_target():
    f = request.files.get('target_file')
    target_month = request.form.get('target_month', datetime.now().strftime('%Y-%m'))
    if not f or not f.filename:
        flash('Pilih file Target Bulanan terlebih dahulu.', 'danger')
        return redirect(url_for('dashboard', month=target_month))
    if not f.filename.lower().endswith(('.xlsx','.xls')):
        flash('Format Target harus Excel (.xlsx/.xls).', 'danger')
        return redirect(url_for('dashboard', month=target_month))
    try:
        grouped, rows_read, sheet_counts = read_target_workbook(f, target_month)
        _, lookup = target_lookup_for_month(target_month)
        target_records, assignment_records = prepare_target_snapshot(target_month, grouped, lookup)

        # Monthly target is a snapshot: re-uploading a month cleanly replaces that month.
        MonthlyTarget.query.filter_by(month=target_month).delete(synchronize_session=False)
        DealerAssignment.query.filter_by(month=target_month).delete(synchronize_session=False)
        db.session.bulk_insert_mappings(MonthlyTarget, target_records)
        db.session.bulk_insert_mappings(DealerAssignment, assignment_records)
        db.session.add(TargetUploadLog(
            month=target_month, filename=secure_filename(f.filename), uploaded_by=session.get('username'),
            rows_read=rows_read, dealers_loaded=len(target_records)
        ))
        db.session.commit()
        details = ', '.join(f'{name}: {count} BP' for name, count in sheet_counts)
        flash(f'Target {target_month} berhasil: {len(target_records)} dealer/BP unik dimuat dari {len(sheet_counts)} sheet ({details}).', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'Upload Target gagal: {e}', 'danger')
    return redirect(url_for('dashboard', month=target_month))


@app.route('/admin/targets')
@admin_required
def targets():
    month = request.args.get('month', datetime.now().strftime('%Y-%m'))
    rows = MonthlyTarget.query.filter_by(month=month).order_by(MonthlyTarget.depo, MonthlyTarget.salesman, MonthlyTarget.bp).all()
    summary = {}
    for t in rows:
        key = (t.depo,t.salesman)
        x = summary.setdefault(key, {'depo':t.depo,'salesman':t.salesman,'dealers':0,'device':0,'macbook':0,'acc':0,'bo':0,'qvo':0})
        x['dealers'] += 1; x['device'] += t.device_target or 0; x['macbook'] += t.macbook_target or 0; x['acc'] += t.acc_target or 0; x['bo'] += t.bo_target or 0; x['qvo'] += t.qvo_target or 0
    return render_template('targets.html', month=month, summary=sorted(summary.values(), key=lambda x:(x['depo'],x['salesman'])), target_count=len(rows))


@app.route('/admin/users', methods=['GET','POST'])
@admin_required
def users():
    if request.method == 'POST':
        username = request.form.get('username','').strip()
        password = request.form.get('password','')
        role = request.form.get('role','viewer')
        if not username or not password:
            flash('Username dan password wajib diisi.', 'danger')
        elif User.query.filter_by(username=username).first():
            flash('Username sudah ada.', 'danger')
        else:
            db.session.add(User(username=username,password_hash=generate_password_hash(password),role=role))
            db.session.commit()
            flash('User berhasil dibuat.', 'success')
    return render_template('users.html', users=User.query.order_by(User.username).all())


@app.route('/stock/login', methods=['GET', 'POST'])
def stock_login():
    user_id = session.get('user_id')
    if user_id:
        user = db.session.get(User, user_id)
        if user and user.role == 'admin':
            return redirect(url_for('stock'))

    current_email = normalize_text(session.get('stock_email')).lower()
    if stock_session_is_valid():
        return redirect(url_for('stock'))
    if current_email:
        clear_stock_session()

    if request.method == 'POST':
        email = normalize_text(request.form.get('email')).lower()
        if email not in STOCK_ALLOWED_EMAILS:
            flash('Email ini tidak terdaftar untuk mengakses halaman Stock.', 'danger')
            return render_template('stock_login.html', email=email)

        now = datetime.utcnow()
        last_sent_raw = session.get('stock_otp_sent_at')
        if last_sent_raw:
            try:
                last_sent = datetime.fromisoformat(last_sent_raw)
                seconds_left = 60 - int((now - last_sent).total_seconds())
                if seconds_left > 0:
                    flash(f'Tunggu {seconds_left} detik sebelum meminta OTP baru.', 'danger')
                    return render_template('stock_login.html', email=email)
            except Exception:
                pass

        code = f'{secrets.randbelow(900000) + 100000:06d}'
        try:
            send_stock_otp(email, code)
        except Exception as exc:
            flash(f'OTP belum dapat dikirim: {exc}', 'danger')
            return render_template('stock_login.html', email=email)

        session['stock_otp_email'] = email
        session['stock_otp_hash'] = generate_password_hash(code)
        session['stock_otp_expires_at'] = (now + timedelta(minutes=10)).isoformat()
        session['stock_otp_sent_at'] = now.isoformat()
        session['stock_otp_attempts'] = 0
        flash('Kode OTP telah dikirim ke email Anda.', 'success')
        return redirect(url_for('stock_verify'))

    return render_template('stock_login.html', email='')


@app.route('/stock/verify', methods=['GET', 'POST'])
def stock_verify():
    email = normalize_text(session.get('stock_otp_email')).lower()
    otp_hash = session.get('stock_otp_hash')
    expires_raw = session.get('stock_otp_expires_at')
    if email not in STOCK_ALLOWED_EMAILS or not otp_hash or not expires_raw:
        return redirect(url_for('stock_login'))

    if request.method == 'POST':
        try:
            expires_at = datetime.fromisoformat(expires_raw)
        except Exception:
            expires_at = datetime.utcnow() - timedelta(seconds=1)
        if datetime.utcnow() > expires_at:
            flash('Kode OTP sudah kedaluwarsa. Silakan minta kode baru.', 'danger')
            return redirect(url_for('stock_login'))

        attempts = int(session.get('stock_otp_attempts', 0)) + 1
        session['stock_otp_attempts'] = attempts
        if attempts > 5:
            session.pop('stock_otp_hash', None)
            flash('Terlalu banyak percobaan. Silakan minta OTP baru.', 'danger')
            return redirect(url_for('stock_login'))

        code = re.sub(r'\D', '', request.form.get('code', ''))
        if len(code) != 6 or not check_password_hash(otp_hash, code):
            flash('Kode OTP tidak benar.', 'danger')
            return render_template('stock_verify.html', email=email)

        now_jakarta = datetime.now(STOCK_TIMEZONE)
        if not 9 <= now_jakarta.hour < 18:
            flash('Akses Stock tersedia pukul 09:00–18:00 WIB.', 'danger')
            return redirect(url_for('stock_login'))

        session.permanent = True
        session['stock_email'] = email
        session['stock_verified_date'] = now_jakarta.date().isoformat()
        session['stock_session_expires_at'] = now_jakarta.replace(hour=18, minute=0, second=0, microsecond=0).isoformat()
        session['stock_user_id'] = session.get('user_id')
        for key in ('stock_otp_email', 'stock_otp_hash', 'stock_otp_expires_at', 'stock_otp_sent_at', 'stock_otp_attempts'):
            session.pop(key, None)
        return redirect(url_for('stock'))

    return render_template('stock_verify.html', email=email)


@app.route('/stock/logout')
def stock_logout():
    clear_stock_session()
    for key in ('stock_otp_email', 'stock_otp_hash', 'stock_otp_expires_at', 'stock_otp_sent_at', 'stock_otp_attempts'):
        session.pop(key, None)
    return redirect(url_for('stock_login'))


@app.route('/stock')
@stock_required
def stock():
    snapshots = StockSnapshot.query.order_by(StockSnapshot.stock_date.desc()).all()
    requested_date = request.args.get('date', '').strip()
    selected = None
    if requested_date:
        try:
            selected = StockSnapshot.query.filter_by(stock_date=pd.to_datetime(requested_date).date()).first()
        except Exception:
            selected = None
    if selected is None and snapshots:
        selected = snapshots[0]

    cempaka_rows = []
    r5_rows = []
    totals = {short_name: 0.0 for short_name, _ in STOCK_DEPOTS}
    if selected:
        matrix = {}
        items = StockItem.query.filter_by(snapshot_id=selected.id).all()
        for item in items:
            key = (item.material, item.description)
            row = matrix.setdefault(key, {
                'material': item.material,
                'description': item.description,
                **{short_name: 0.0 for short_name, _ in STOCK_DEPOTS},
            })
            row[item.depot] += float(item.quantity or 0)
            totals[item.depot] += float(item.quantity or 0)

        r5_rows = sorted(matrix.values(), key=lambda row: (row['description'].casefold(), row['material']))
        for row in r5_rows:
            row['grand_total'] = sum(row[short_name] for short_name, _ in STOCK_DEPOTS)
        r5_rows = [row for row in r5_rows if row['grand_total'] != 0]
        cempaka_rows = [row for row in r5_rows if row['Cempaka'] != 0]

    totals['grand_total'] = sum(totals[short_name] for short_name, _ in STOCK_DEPOTS)
    return render_template(
        'stock.html',
        snapshots=snapshots,
        selected=selected,
        cempaka_rows=cempaka_rows,
        r5_rows=r5_rows,
        totals=totals,
        stock_email=stock_actor(),
        stock_is_admin=is_stock_admin(),
        today=datetime.now().strftime('%Y-%m-%d'),
    )


@app.route('/stock/upload', methods=['POST'])
@stock_required
@stock_admin_required
def stock_upload():
    file = request.files.get('stock_file')
    stock_date_raw = request.form.get('stock_date', '').strip()
    if not file or not file.filename:
        flash('Pilih file Excel stock terlebih dahulu.', 'danger')
        return redirect(url_for('stock'))
    if not file.filename.lower().endswith(('.xlsx', '.xls')):
        flash('File stock harus berformat Excel (.xlsx atau .xls).', 'danger')
        return redirect(url_for('stock'))
    try:
        stock_date = pd.to_datetime(stock_date_raw).date()
        dataframe = pd.read_excel(file, sheet_name=0)
        snapshot, stored_rows = save_stock_snapshot(
            dataframe,
            stock_date,
            secure_filename(file.filename),
            stock_actor(),
            require_material_group=True,
        )
        flash(
            f'Stock {snapshot.stock_date.strftime("%d %b %Y")} berhasil: '
            f'{snapshot.app_rows} baris APP Storage Location 1001 diproses menjadi {stored_rows} posisi stock.',
            'success',
        )
    except Exception as exc:
        db.session.rollback()
        flash(f'Upload stock gagal: {exc}', 'danger')
    return redirect(url_for('stock', date=stock_date_raw))


@app.route('/stock/paste', methods=['POST'])
@stock_required
@stock_admin_required
def stock_paste():
    pasted = request.form.get('stock_paste', '').strip()
    stock_date_raw = request.form.get('stock_date', '').strip()
    if not pasted:
        flash('Paste data stock terlebih dahulu.', 'danger')
        return redirect(url_for('stock'))
    try:
        stock_date = pd.to_datetime(stock_date_raw).date()
        first_cells = [normalize_col(value) for value in pasted.splitlines()[0].split('\t')]
        has_header = 'material' in first_cells and any(value in first_cells for value in ('name 1', 'name1', 'depo', 'depot'))
        if has_header:
            dataframe = pd.read_csv(io.StringIO(pasted), sep='\t', dtype=str)
        else:
            dataframe = pd.read_csv(
                io.StringIO(pasted),
                sep='\t',
                dtype=str,
                header=None,
                names=['Material', 'Material Description', 'Name1', 'Unrestricted'],
            )
        snapshot, stored_rows = save_stock_snapshot(
            dataframe,
            stock_date,
            'Copy-paste',
            stock_actor(),
            require_material_group=False,
        )
        flash(
            f'Stock {snapshot.stock_date.strftime("%d %b %Y")} berhasil disimpan dari copy-paste: '
            f'{snapshot.app_rows} baris diproses menjadi {stored_rows} posisi stock.',
            'success',
        )
    except Exception as exc:
        db.session.rollback()
        flash(f'Paste stock gagal: {exc}', 'danger')
    return redirect(url_for('stock', date=stock_date_raw))


@app.route('/api/dealers')
@login_required
def api_dealers():
    # Retained for backward compatibility; V2 dashboard already receives dealer data server-side.
    return jsonify([])


# ---------------------------------------------------------------------------
# Cross Brand: belanja dealer semua brand per depo.
# Data dari Billing Detail SEMUA brand (upload terpisah), disimpan ringkas:
# satu baris per bulan x BP x brand. Tidak menyentuh tabel Billing Apple.
# ---------------------------------------------------------------------------
CROSS_BRAND_COLUMNS = ('APPLE', 'SAMSUNG', 'XIAOMI', 'TECNO')
CROSS_BRAND_OTHER = 'LAINNYA'
CROSS_BRAND_LABELS = {'APPLE': 'Apple', 'SAMSUNG': 'Samsung', 'XIAOMI': 'Xiaomi',
                      'TECNO': 'Tecno', CROSS_BRAND_OTHER: 'Lainnya'}


class CrossBrandSales(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    month = db.Column(db.String(7), nullable=False, index=True)
    bp = db.Column(db.String(80), nullable=False, index=True)
    dealer = db.Column(db.String(255), nullable=False)
    brand = db.Column(db.String(60), nullable=False)
    cust_depo = db.Column(db.String(80))
    amount = db.Column(db.Float, default=0)          # tanpa PPN (Total Net Amount No Tax)
    amount_with_tax = db.Column(db.Float)            # dengan PPN dari file; NULL = bulan diupload sebelum kolom ini ada
    qty = db.Column(db.Float, default=0)
    last_date = db.Column(db.Date)
    __table_args__ = (db.UniqueConstraint('month', 'bp', 'brand', name='uq_cross_brand_month_bp_brand'),)


def cross_brand_column(brand):
    brand = normalize_text(brand).upper()
    return brand if brand in CROSS_BRAND_COLUMNS else CROSS_BRAND_OTHER


CROSS_BRAND_MONTH_NAMES = ('Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli',
                           'Agustus', 'September', 'Oktober', 'November', 'Desember')


def cross_brand_month_label(month):
    return f'{CROSS_BRAND_MONTH_NAMES[int(month[5:7]) - 1]} {month[:4]}'


def import_cross_brand_file(f):
    """Import one all-brand Billing Detail file (exactly one month) and commit it.

    Returns (month, rows_read, groups, brands). Re-uploading a month replaces it.
    """
    month = None
    grouped = {}
    rows_read = 0
    has_with_tax = False
    for rr in iter_billing_xlsx(f.stream):
        rows_read += 1
        billing_date = billing_date_value(rr['billing_date'])
        bp = normalize_bp(rr['sold_to_code'])
        if not billing_date or not bp:
            continue
        row_month = billing_date.strftime('%Y-%m')
        if month is None:
            month = row_month
        elif row_month != month:
            raise ValueError(f'File harus berisi satu bulan saja (ditemukan {month} dan {row_month}).')
        brand = normalize_text(rr.get('brand')).upper() or CROSS_BRAND_OTHER
        g_ = grouped.setdefault((bp, brand), {
            'dealer': normalize_text(rr['sold_to_name']) or bp,
            'cust_depo': depo_from_cust_location(rr.get('cust_location')),
            'amount': 0.0, 'amount_with_tax': 0.0, 'qty': 0.0, 'last_date': billing_date,
        })
        g_['amount'] += to_num(rr['nett_amount'])
        with_tax = to_num(rr.get('nett_amount_with_tax'))
        g_['amount_with_tax'] += with_tax
        if with_tax:
            has_with_tax = True
        g_['qty'] += to_num(rr['quantity'])
        g_['last_date'] = max(g_['last_date'], billing_date)
        if not g_['cust_depo']:
            g_['cust_depo'] = depo_from_cust_location(rr.get('cust_location'))
    if month is None or not grouped:
        raise ValueError('Tidak ada baris Billing Detail valid yang dapat diimpor.')
    if not has_with_tax:
        # File tanpa kolom With Tax: tampilan Inc PPN memakai estimasi x 1,11.
        for values in grouped.values():
            values['amount_with_tax'] = None
    CrossBrandSales.query.filter_by(month=month).delete(synchronize_session=False)
    db.session.bulk_insert_mappings(CrossBrandSales, [
        dict(month=month, bp=bp, brand=brand, **values)
        for (bp, brand), values in grouped.items()
    ])
    db.session.add(UploadLog(filename=secure_filename(f.filename), upload_mode='cross_brand',
                             uploaded_by=session.get('username'), rows_read=rows_read,
                             rows_added=len(grouped)))
    db.session.commit()
    return month, rows_read, len(grouped), sorted({brand for _, brand in grouped})


@app.route('/cross-brand/upload', methods=['POST'])
@admin_required
def cross_brand_upload():
    files = [f for f in request.files.getlist('file') if f and f.filename]
    if not files or any(not f.filename.lower().endswith('.xlsx') for f in files):
        flash('Pilih file Billing Detail semua brand (.xlsx), boleh beberapa file sekaligus.', 'danger')
        return redirect(url_for('cross_brand'))
    last_month = None
    ok = 0
    # Each file is committed on its own: one bad file never cancels the others.
    for f in files:
        name = f.filename
        try:
            month, rows_read, groups, brands = import_cross_brand_file(f)
            last_month = month
            ok += 1
            flash(f'{name} → {cross_brand_month_label(month)} berhasil: {rows_read} baris diringkas '
                  f'menjadi {groups} data dealer x brand ({", ".join(brands)}).', 'success')
        except Exception as exc:
            db.session.rollback()
            flash(f'{name} gagal: {exc}', 'danger')
    if len(files) > 1:
        flash(f'Selesai: {ok} dari {len(files)} file berhasil diupload.',
              'success' if ok == len(files) else 'warning')
    return redirect(url_for('cross_brand', months=last_month) if last_month else url_for('cross_brand'))


def _cross_brand_started(year, months, now):
    return [f'{year}-{m:02d}' for m in months if (year, m) <= (now.year, now.month)]


CROSS_BRAND_PRESETS = (
    ('Q1', (1, 2, 3)), ('Q2', (4, 5, 6)), ('Q3', (7, 8, 9)), ('Q4', (10, 11, 12)),
    ('S1', (1, 2, 3, 4, 5, 6)), ('S2', (7, 8, 9, 10, 11, 12)), ('YTD', tuple(range(1, 13))),
)


def cross_brand_selected_months(args, available, now):
    """Bulan terpilih (total, bukan rata-rata). Parameter baru: months=YYYY-MM (boleh berulang).
    Link lama period=YYYY-MM / YYYY-Qn / YYYY-Sn / YYYY-YTD tetap diterjemahkan ke bulan."""
    months = sorted({m for m in args.getlist('months') if re.fullmatch(r'\d{4}-(0[1-9]|1[0-2])', m)})
    if months:
        return months
    period = args.get('period') or args.get('month') or ''
    if re.fullmatch(r'\d{4}-(0[1-9]|1[0-2])', period):
        return [period]
    m = re.fullmatch(r'(\d{4})-(Q[1-4]|S[12]|YTD)', period)
    if m:
        preset = dict(CROSS_BRAND_PRESETS)[m.group(2)]
        months = _cross_brand_started(int(m.group(1)), preset, now)
        if months:
            return months
    return [available[0] if available else now.strftime('%Y-%m')]


def cross_brand_period_label(months):
    """Contoh: 'Desember 2026', 'Okt–Des 2026 (3 bulan)', 'Jan, Apr, Jul 2026 (3 bulan)'."""
    if len(months) == 1:
        return cross_brand_month_label(months[0])
    short = lambda m: CROSS_BRAND_MONTH_NAMES[int(m[5:7]) - 1][:3]
    index = [int(m[:4]) * 12 + int(m[5:7]) for m in months]
    consecutive = all(b - a == 1 for a, b in zip(index, index[1:]))
    same_year = len({m[:4] for m in months}) == 1
    if consecutive:
        text_value = (f'{short(months[0])}–{short(months[-1])} {months[0][:4]}' if same_year
                      else f'{short(months[0])} {months[0][:4]} – {short(months[-1])} {months[-1][:4]}')
    elif same_year:
        text_value = ', '.join(short(m) for m in months) + f' {months[0][:4]}'
    else:
        text_value = ', '.join(f'{short(m)} {m[:4]}' for m in months)
    return f'{text_value} ({len(months)} bulan)'


def cross_brand_month_choices(available, now):
    """Daftar bulan untuk dipilih (per tahun, terbaru dulu) + tombol cepat Q/S/YTD per tahun."""
    years = sorted({m[:4] for m in available} | {str(now.year)}, reverse=True)
    choices = []
    for year in years:
        months = _cross_brand_started(int(year), range(1, 13), now)
        presets = [(name, [m for m in _cross_brand_started(int(year), preset, now)])
                   for name, preset in CROSS_BRAND_PRESETS]
        choices.append({
            'year': year,
            'months': [(m, cross_brand_month_label(m), m in available) for m in reversed(months)],
            'presets': [(name, ms) for name, ms in presets if ms],
        })
    return choices


@app.route('/cross-brand')
def cross_brand():
    if 'user_id' not in session:
        session['username'] = 'Viewer'
        session['role'] = 'viewer'
    is_admin = session.get('role') == 'admin'
    now = datetime.now(STOCK_TIMEZONE)
    available = [m for (m,) in db.session.query(CrossBrandSales.month).distinct()
                 .order_by(CrossBrandSales.month.desc()).all()]
    # Periode = total bulan yang dipilih (bukan rata-rata). Link lama (period/month) tetap diterima.
    period_months = cross_brand_selected_months(request.args, available, now)
    period_label = cross_brand_period_label(period_months)
    missing = [cross_brand_month_label(m) for m in period_months if m not in available]
    basis = request.args.get('basis')
    basis = basis if basis in ('with_ppn', 'non_ppn') else 'with_ppn'
    estimated_months = set()

    rows = (CrossBrandSales.query.filter(CrossBrandSales.month.in_(period_months))
            .order_by(CrossBrandSales.month).all())

    # Depo dealer: Target Master bulan itu, lalu Cust.Location dari Billing.
    # Untuk periode gabungan, bulan terakhir dealer belanja yang menentukan depo.
    dealers = {}
    for r in rows:
        col = cross_brand_column(r.brand)
        if col == CROSS_BRAND_OTHER:
            continue  # Brand di luar Apple/Samsung/Xiaomi/Tecno tidak ditampilkan.
        _, lookup = target_lookup_for_month(r.month)
        # TNT Cell = CV Az Zahra Cellular (1 toko pindah BP): sama dengan Ranking Dealer.
        key = _ranking_dealer_key(r.bp, r.dealer)
        target = lookup.get(key) or lookup.get(r.bp)
        depo = (target.depo if target else None) or r.cust_depo or 'Unmapped'
        own_name = r.dealer if r.bp == key else None
        d = dealers.get(key)
        if d is None:
            d = dealers[key] = {'bp': key, 'dealer': own_name or r.dealer, 'depo': depo, 'depo_month': r.month,
                                'brands': {}, 'total': 0.0, 'aliases': set(), 'alias_names': set()}
            if target and lookup.get(key):
                d['dealer'] = target.dealer or d['dealer']
        elif r.month > d['depo_month']:
            d['depo'], d['depo_month'] = depo, r.month
            if target and lookup.get(key) and target.dealer:
                d['dealer'] = target.dealer
            elif own_name:
                d['dealer'] = own_name
        if own_name and d['dealer'] != own_name and not lookup.get(key):
            d['dealer'] = own_name
        if r.bp != key:
            d['aliases'].update({r.bp, r.dealer or ''})
            if r.dealer:
                d['alias_names'].add(r.dealer)
        amount = float(r.amount or 0)
        if basis == 'with_ppn':
            if r.amount_with_tax is None:
                if amount:
                    estimated_months.add(r.month)
                amount = amount * 1.11
            else:
                amount = float(r.amount_with_tax)
        b = d['brands'].setdefault(col, {'amount': 0.0, 'qty': 0.0})
        b['amount'] += amount
        b['qty'] += float(r.qty or 0)
        d['total'] += amount

    present = {d['depo'] for d in dealers.values()}
    allowed = [x for x in VIEWER_ALLOWED_DEPOS] if not is_admin else (
        [x for x in VIEWER_ALLOWED_DEPOS if x in present]
        + sorted(x for x in present if x not in VIEWER_ALLOWED_DEPOS))
    depo = request.args.get('depo') or (allowed[0] if allowed else '')
    if depo not in allowed:
        depo = allowed[0] if allowed else ''

    columns = list(CROSS_BRAND_COLUMNS)

    table = []
    totals = {c: {'amount': 0.0, 'qty': 0.0} for c in columns}
    for d in dealers.values():
        if d['depo'] != depo:
            continue
        cells = {}
        for c in columns:
            b = d['brands'].get(c, {'amount': 0.0, 'qty': 0.0})
            amount, qty = b['amount'], b['qty']
            totals[c]['amount'] += amount
            totals[c]['qty'] += qty
            cells[c] = {
                'amount': amount,
                'asp': amount / qty if qty else None,
                'bought': b['amount'] > 0,
            }
        table.append(dict(d, total=d['total'], cells=cells))
    table.sort(key=lambda x: (-x['total'], x['dealer']))
    for t in totals.values():
        t['asp'] = t['amount'] / t['qty'] if t['qty'] else None

    summary = {
        'dealers': sum(1 for t in table if t['total'] > 0),
        'apple': sum(1 for t in table if t['cells']['APPLE']['bought']),
        'total': sum(t['total'] for t in table),
    }
    summary['non_apple'] = summary['dealers'] - summary['apple']
    summary['brands'] = {c: sum(1 for t in table if t['cells'][c]['bought']) for c in columns}
    latest = max((r.last_date for r in rows if r.last_date), default=None)
    last_upload = (UploadLog.query.filter_by(upload_mode='cross_brand')
                   .order_by(UploadLog.uploaded_at.desc()).first())
    return render_template(
        'cross_brand.html', period_label=period_label, period_months=period_months,
        month_choices=cross_brand_month_choices(available, now), missing_months=missing,
        basis=basis, estimated_months=[cross_brand_month_label(m) for m in sorted(estimated_months)],
        month=period_months[-1], depo=depo, depos=allowed,
        columns=columns, labels=CROSS_BRAND_LABELS, table=table, totals=totals,
        summary=summary, is_admin=is_admin, last_upload=last_upload, latest=latest,
    )


# ---------------------------------------------------------------------------
# Budget: Target Budget (upload tahunan) dan Rofo (= total Target Master bulan
# itu; bulan tanpa Target Master diisi lewat upload) vs Achievement billing.
# Per bulan × depo, khusus salesman TSH, nilai tanpa PPN — sama dengan dashboard.
# ---------------------------------------------------------------------------
# Salesman area TSH, termasuk riwayat: Michael (Cempaka s/d Mar 2026), Isroudin (Serang Jan 2026).
# Depo tiap transaksi mengikuti aturan dashboard (resolve_billing_owner / salesman_depo_for),
# jadi Michael setelah pindah ke Roxy dan modern channel (Agres, Andy) tidak terhitung.
# Salesman area dibaca otomatis: area_salesmen() (Target Master + riwayat lama).
BUDGET_DEPOS = ('Cempaka', 'Serang', 'Cilegon')
# Koreksi depo dealer KHUSUS menu Budget (achievement saja; Rofo, dashboard,
# Closing dan Incentive tetap mengikuti Target Master). Format: 'BP': 'Depo'.
BUDGET_DEALER_DEPO_OVERRIDE = {
    '10076476': 'Serang',  # Plaza Cell: lokasi Serang, di Target Master Agu–Okt 2026 tercatat Cilegon
}
BUDGET_MONTH_LABELS = ('Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des')
BUDGET_MONTH_NAMES = {
    'jan': 1, 'januari': 1, 'january': 1, 'feb': 2, 'februari': 2, 'february': 2,
    'mar': 3, 'maret': 3, 'march': 3, 'apr': 4, 'april': 4, 'mei': 5, 'may': 5,
    'jun': 6, 'juni': 6, 'june': 6, 'jul': 7, 'juli': 7, 'july': 7,
    'agu': 8, 'agt': 8, 'ags': 8, 'agustus': 8, 'aug': 8, 'august': 8,
    'sep': 9, 'sept': 9, 'september': 9, 'okt': 10, 'oktober': 10, 'oct': 10, 'october': 10,
    'nov': 11, 'november': 11, 'des': 12, 'desember': 12, 'dec': 12, 'december': 12,
}
BUDGET_ALIASES = {
    'year': ['tahun', 'year'],
    'month': ['bulan', 'month', 'periode'],
    'depo': ['depo', 'depot'],
    'budget': ['budget', 'target budget'],
    'rofo': ['rofo', 'target rofo', 'rolling forecast'],
}
BUDGET_CACHE_SECONDS = 6 * 60 * 60
_budget_cache = {}
_budget_cache_lock = Lock()


class BudgetPlan(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    year = db.Column(db.Integer, nullable=False, index=True)
    month = db.Column(db.Integer, nullable=False)
    depo = db.Column(db.String(80), nullable=False)
    kind = db.Column(db.String(10), nullable=False)  # 'budget' atau 'rofo'
    amount = db.Column(db.Float, nullable=False, default=0)
    uploaded_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    uploaded_by = db.Column(db.String(160))
    __table_args__ = (db.UniqueConstraint('year', 'month', 'depo', 'kind', name='uq_budget_plan_cell'),)


def _budget_month_value(value, fallback_year=None):
    """Bulan dari angka (1–12), nama (Jan/Januari/Okt) atau tanggal Excel; kembalikan (tahun, bulan)."""
    if isinstance(value, (datetime, dt.date)) or isinstance(value, pd.Timestamp):
        return value.year, value.month
    if isinstance(value, (int, float)) and not pd.isna(value) and float(value).is_integer() and 1 <= int(value) <= 12:
        return fallback_year, int(value)
    text_value = normalize_text(value).lower()
    if re.fullmatch(r'\d{1,2}(\.0+)?', text_value) and 1 <= int(float(text_value)) <= 12:
        return fallback_year, int(float(text_value))
    m = re.fullmatch(r'(\d{4})[-/](\d{1,2})', text_value)
    if m and 1 <= int(m.group(2)) <= 12:
        return int(m.group(1)), int(m.group(2))
    word = re.sub(r'[^a-z]', '', text_value)
    if word in BUDGET_MONTH_NAMES:
        return fallback_year, BUDGET_MONTH_NAMES[word]
    return fallback_year, None


def _budget_header_month(value):
    """Header kolom bulan pada format lebar: 1–12, 'Jan'/'Januari', '2026-01' atau tanggal."""
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return None, None
    year, month = _budget_month_value(value, None)
    return (year, month) if month else (None, None)


def _budget_amount(value):
    if value is None or (not isinstance(value, str) and pd.isna(value)) or not normalize_text(value):
        return None
    return to_num(value, 0)


def parse_budget_upload(stream, filename='', default_year=None):
    """Baca file Budget/Rofo dalam dua bentuk dan kembalikan (cells, info).

    - Format panjang: Tahun | Bulan | Depo | Budget | Rofo.
    - Format lebar: [Brand] | Depo | 1..12 (atau Jan..Des) | [Grand Total].
      Hanya baris APPLE (jika ada kolom Brand) dan depo Cempaka/Serang/Cilegon;
      baris total/ringkasan dilewati. Dibaca sebagai Budget, atau Rofo bila
      nama sheet/file mengandung kata "rofo". Tahun: kolom Tahun → nama file →
      tahun yang sedang dipilih.
    """
    try:
        sheets = pd.read_excel(stream, sheet_name=None, header=None, dtype=object)
    except Exception as exc:
        raise ValueError(f'File Excel tidak dapat dibaca ({exc}).') from None
    name_year = re.search(r'(20\d{2})', filename or '')
    file_year = int(name_year.group(1)) if name_year else default_year
    cells, errors = {}, []
    skipped = set()
    used_format = set()

    def put(key, value, where):
        if key in cells:
            errors.append(f'{where}: {key[2]} bulan {key[1]} {key[0]} muncul lebih dari sekali')
            return
        cells[key] = value

    for sheet_name, raw in sheets.items():
        raw = raw.dropna(how='all').dropna(axis=1, how='all')
        if raw.empty:
            continue
        rows = raw.values.tolist()
        header_index, layout = None, None
        for i, row in enumerate(rows[:20]):
            names = {normalize_col(v): j for j, v in enumerate(row)
                     if v is not None and not (not isinstance(v, str) and pd.isna(v))}
            has = lambda key: next((names[normalize_col(a)] for a in BUDGET_ALIASES[key] if normalize_col(a) in names), None)
            if has('depo') is not None and has('month') is not None and (has('budget') is not None or has('rofo') is not None):
                header_index, layout = i, 'long'
                break
            month_cols = [j for j, v in enumerate(row) if _budget_header_month(v)[1]]
            if has('depo') is not None and len(month_cols) >= 6:
                header_index, layout = i, 'wide'
                break
        if layout is None:
            continue
        used_format.add(layout)
        header = rows[header_index]
        index = {normalize_col(v): j for j, v in enumerate(header)
                 if v is not None and not (not isinstance(v, str) and pd.isna(v))}
        col = lambda key: next((index[normalize_col(a)] for a in BUDGET_ALIASES[key] if normalize_col(a) in index), None)
        c_year, c_depo = col('year'), col('depo')
        c_brand = index.get('brand')
        kind_wide = 'rofo' if 'rofo' in f'{sheet_name} {filename}'.lower() else 'budget'
        for offset, row in enumerate(rows[header_index + 1:], start=header_index + 2):
            where = f'sheet {sheet_name} baris {offset}'
            depo_raw = row[c_depo] if c_depo is not None and c_depo < len(row) else None
            depo_text = normalize_text(depo_raw) if depo_raw is not None and not (
                not isinstance(depo_raw, str) and pd.isna(depo_raw)) else ''
            if not depo_text:
                continue
            if c_brand is not None:
                brand = normalize_text(row[c_brand]).lower() if row[c_brand] is not None and not (
                    not isinstance(row[c_brand], str) and pd.isna(row[c_brand])) else ''
                if 'apple' not in brand or 'total' in brand:
                    continue
            depo = canonical_depo(depo_text)
            if depo not in BUDGET_DEPOS:
                skipped.add(depo_text)
                continue
            row_year = None
            if c_year is not None and row[c_year] is not None and not (
                    not isinstance(row[c_year], str) and pd.isna(row[c_year])):
                row_year = int(to_num(row[c_year], 0)) or None
            if layout == 'long':
                year, month = _budget_month_value(row[col('month')], row_year or file_year)
                if not month:
                    errors.append(f'{where}: Bulan tidak valid')
                    continue
                if not year or not 2000 <= year <= 2100:
                    errors.append(f'{where}: Tahun tidak ditemukan')
                    continue
                for kind in ('budget', 'rofo'):
                    j = col(kind)
                    value = _budget_amount(row[j]) if j is not None and j < len(row) else None
                    if value is not None:
                        put((year, month, depo, kind), value, where)
            else:
                for j, head in enumerate(header):
                    head_year, month = _budget_header_month(head)
                    if not month or j >= len(row):
                        continue
                    value = _budget_amount(row[j])
                    if value is None:
                        continue
                    year = head_year or row_year or file_year
                    if not year or not 2000 <= year <= 2100:
                        errors.append(f'{where}: Tahun tidak ditemukan (beri kolom Tahun atau tahun di nama file)')
                        break
                    put((year, month, depo, kind_wide), value, where)
    if errors:
        raise ValueError('Periksa file: ' + '; '.join(errors[:8]) + ('…' if len(errors) > 8 else '') + '.')
    if not used_format:
        raise ValueError('Tabel tidak dikenali. Perlu kolom Depo dan kolom bulan (1–12 / Jan–Des), '
                         'atau kolom Tahun | Bulan | Depo | Budget | Rofo.')
    if not cells:
        raise ValueError('Tidak ada angka Budget/Rofo untuk Cempaka, Serang atau Cilegon (brand Apple).')
    return cells, dict(skipped=sorted(skipped), formats=sorted(used_format))


def _budget_salesman_keys():
    return salesman_keys(area_salesmen())


def _budget_cache_key(year):
    billing_upload = db.session.query(db.func.max(UploadLog.id)).filter(
        or_(UploadLog.upload_mode.is_(None), UploadLog.upload_mode != 'cross_brand')).scalar()
    target_upload = db.session.query(db.func.max(TargetUploadLog.id)).scalar()
    plan_stamp = db.session.query(db.func.max(BudgetPlan.uploaded_at), db.func.count(BudgetPlan.id)).filter(
        BudgetPlan.year == year).one()
    return (year, billing_upload, target_upload, tuple(plan_stamp))


def build_budget_data(year):
    """Budget, Rofo dan Achievement per bulan × depo untuk satu tahun."""
    area = set(area_salesmen())
    empty = lambda: {d: 0.0 for d in BUDGET_DEPOS}
    budget = {m: empty() for m in range(1, 13)}
    rofo_manual = {m: {} for m in range(1, 13)}
    has_budget = {m: set() for m in range(1, 13)}
    for p in BudgetPlan.query.filter_by(year=year).all():
        if p.depo not in BUDGET_DEPOS or not 1 <= p.month <= 12:
            continue
        if p.kind == 'budget':
            budget[p.month][p.depo] = float(p.amount or 0)
            has_budget[p.month].add(p.depo)
        elif p.kind == 'rofo':
            rofo_manual[p.month][p.depo] = float(p.amount or 0)

    # Rofo = total Target Master (Device + MacBook + ACC) salesman TSH per depo.
    rofo_tm = {m: empty() for m in range(1, 13)}
    tm_months = set()
    targets = db.session.query(
        MonthlyTarget.month, MonthlyTarget.depo, MonthlyTarget.salesman,
        MonthlyTarget.device_target, MonthlyTarget.macbook_target, MonthlyTarget.acc_target,
    ).filter(MonthlyTarget.month.like(f'{year}-%')).all()
    for t in targets:
        try:
            month = int(str(t.month)[5:7])
        except ValueError:
            continue
        if canonical_salesman(t.salesman) not in area:
            continue
        depo = canonical_depo(t.depo)
        if depo not in BUDGET_DEPOS:
            continue
        tm_months.add(month)
        rofo_tm[month][depo] += float(t.device_target or 0) + float(t.macbook_target or 0) + float(t.acc_target or 0)

    # Achievement: aturan pemilik/depo sama dengan dashboard (resolve_billing_owner),
    # diringkas per tanggal × dealer di database supaya transfer data kecil.
    start, end = dt.date(year, 1, 1), dt.date(year, 12, 31)
    amount = db.func.sum(Billing.nett_amount).label('amount')
    rows = db.session.query(
        Billing.billing_date, Billing.salesman, Billing.sold_to_code, Billing.sold_to_name,
        Billing.cust_location, amount,
    ).filter(
        Billing.billing_date >= start, Billing.billing_date <= end,
        Billing.category.in_(('Device', 'Macbook', 'ACC')),
        db.func.lower(db.func.trim(Billing.salesman)).in_(_budget_salesman_keys()),
    ).group_by(Billing.billing_date, Billing.salesman, Billing.sold_to_code,
               Billing.sold_to_name, Billing.cust_location).all()
    achievement = {m: empty() for m in range(1, 13)}
    other = {m: 0.0 for m in range(1, 13)}
    lookups = {}
    latest = None
    for r in rows:
        month_key = r.billing_date.strftime('%Y-%m')
        if month_key not in lookups:
            _, lookups[month_key] = target_lookup_for_month(month_key)
        owner, depo, _, target = resolve_billing_owner(r, lookups[month_key])
        billing_salesman = canonical_salesman(r.salesman)
        if not owner and target is None and billing_salesman not in lookups[month_key].team \
                and billing_salesman in area:
            # Salesman area di luar tim dashboard (mis. Isroudin): aturan depo yang sama.
            owner, depo = billing_salesman, salesman_depo_for(billing_salesman, r, lookups[month_key])
        if canonical_salesman(owner) not in area:
            continue
        depo = BUDGET_DEALER_DEPO_OVERRIDE.get(normalize_bp(r.sold_to_code), depo)
        value = float(r.amount or 0)
        if depo in BUDGET_DEPOS:
            achievement[r.billing_date.month][depo] += value
        elif depo == 'Unmapped':
            other[r.billing_date.month] += value  # depo belum diketahui: hanya masuk total
        else:
            continue  # salesman area yang sedang bertugas di depo lain (mis. Michael di Roxy)
        if latest is None or r.billing_date > latest:
            latest = r.billing_date

    months = []
    for m in range(1, 13):
        use_tm = m in tm_months
        rofo = rofo_tm[m] if use_tm else {d: rofo_manual[m].get(d, 0.0) for d in BUDGET_DEPOS}
        if latest is None or m > latest.month:
            status = 'future'
        elif m == latest.month:
            status = 'mtd'
        else:
            status = 'done'
        months.append(dict(
            month=m, label=BUDGET_MONTH_LABELS[m - 1], status=status,
            rofo_source='Target Master' if use_tm else ('Upload' if rofo_manual[m] else ''),
            has_budget=sorted(has_budget[m]), other=other[m],
            depos={d: dict(budget=budget[m][d], rofo=rofo[d], achievement=achievement[m][d])
                   for d in BUDGET_DEPOS},
        ))
    return dict(year=year, depos=list(BUDGET_DEPOS), months=months,
                latest=latest.isoformat() if latest else None,
                cutoff=latest.month if latest else 0)


@app.route('/budget')
@login_required
def budget():
    now = datetime.now(STOCK_TIMEZONE)
    try:
        year = int(request.args.get('year', now.year))
    except (TypeError, ValueError):
        year = now.year
    year = min(max(year, 2020), 2100)
    key = _budget_cache_key(year)
    clock = time.time()
    with _budget_cache_lock:
        hit = _budget_cache.get(key)
        data = hit['data'] if hit and hit['expires'] > clock else None
    if data is None:
        data = build_budget_data(year)
        with _budget_cache_lock:
            for stale in [k for k, v in _budget_cache.items() if v['expires'] <= clock or k[0] == year]:
                _budget_cache.pop(stale, None)
            _budget_cache[key] = {'data': data, 'expires': clock + BUDGET_CACHE_SECONDS}
    plan_years = {y for (y,) in db.session.query(BudgetPlan.year).distinct()}
    years = sorted(plan_years | {now.year, now.year + 1, year})
    last_plan = (BudgetPlan.query.filter_by(year=year)
                 .order_by(BudgetPlan.uploaded_at.desc()).first())
    return render_template('budget.html', data=data, year=year, years=years,
                           is_admin=session.get('role') == 'admin', last_plan=last_plan)


@app.route('/budget/upload', methods=['POST'])
@admin_required
def budget_upload():
    upload = request.files.get('budget_file')
    year = request.form.get('year') or ''
    if not upload or not upload.filename:
        flash('Pilih file Excel Budget/Rofo.', 'danger')
        return redirect(url_for('budget', year=year))
    if not upload.filename.lower().endswith(('.xlsx', '.xls')):
        flash('Gunakan file Excel (.xlsx).', 'danger')
        return redirect(url_for('budget', year=year))
    try:
        try:
            default_year = int(year)
        except (TypeError, ValueError):
            default_year = datetime.now(STOCK_TIMEZONE).year
        cells, info = parse_budget_upload(io.BytesIO(upload.read()), upload.filename, default_year)
        stamp = datetime.utcnow()
        actor = session.get('username') or ''
        existing = {(p.year, p.month, p.depo, p.kind): p for p in BudgetPlan.query.filter(
            BudgetPlan.year.in_({k[0] for k in cells})).all()}
        for (y, m, depo, kind), value in cells.items():
            plan = existing.get((y, m, depo, kind))
            if plan is None:
                plan = BudgetPlan(year=y, month=m, depo=depo, kind=kind)
                db.session.add(plan)
            plan.amount = value
            plan.uploaded_at = stamp
            plan.uploaded_by = actor
        db.session.commit()
        parts = []
        for kind, label in (('budget', 'Budget'), ('rofo', 'Rofo')):
            keys = [k for k in cells if k[3] == kind]
            if not keys:
                continue
            per_depo = ', '.join(f'{d} {sum(1 for k in keys if k[2] == d)} bulan'
                                 for d in BUDGET_DEPOS if any(k[2] == d for k in keys))
            total = sum(cells[k] for k in keys)
            parts.append(f'{label} {", ".join(str(y) for y in sorted({k[0] for k in keys}))}: '
                         f'{per_depo} (total {rupiah(total)})')
        note = f' Dilewati (bukan depo TSH): {", ".join(info["skipped"])}.' if info['skipped'] else ''
        flash('Upload berhasil. ' + '; '.join(parts) + '.' + note, 'success')
        year = year or min(k[0] for k in cells)
    except ValueError as exc:
        db.session.rollback()
        flash(f'Upload Budget gagal: {exc}', 'danger')
    return redirect(url_for('budget', year=year))


@app.route('/budget/template')
@admin_required
def budget_template():
    try:
        year = int(request.args.get('year', datetime.now(STOCK_TIMEZONE).year))
    except (TypeError, ValueError):
        year = datetime.now(STOCK_TIMEZONE).year
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = 'Budget'
    ws.append(['Tahun', 'Bulan', 'Depo', 'Budget', 'Rofo'])
    for cell in ws[1]:
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='0B2545')
    for m in range(1, 13):
        for depo in BUDGET_DEPOS:
            ws.append([year, m, depo, None, None])
    for column, width in zip('ABCDE', (8, 7, 11, 20, 20)):
        ws.column_dimensions[column].width = width
    for row in ws.iter_rows(min_row=2, min_col=4, max_col=5):
        for cell in row:
            cell.number_format = '#,##0'
    note = wb.create_sheet('Petunjuk')
    for line in ('Isi angka tanpa PPN, total semua kategori per depo per bulan.',
                 'Budget: target budget tahunan dipecah per bulan.',
                 'Rofo: cukup diisi untuk bulan yang belum ada di Target Master.',
                 'Bulan yang sudah ada Target Master selalu memakai Target Master.',
                 'Sel kosong tidak menghapus data yang sudah ada.'):
        note.append([line])
    note.column_dimensions['A'].width = 70
    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return send_file(out, as_attachment=True, download_name=f'Template_Budget_{year}.xlsx',
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


# ---------------------------------------------------------------------------
# Analisa Target: target bulanan dari ASH (file Target Breakdown) dibandingkan
# dengan history pembelian dealer. Hanya untuk analisa — TIDAK mengubah Target
# Master, achievement, insentif atau menu lain.
# ---------------------------------------------------------------------------
class TargetAnalysisRow(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    month = db.Column(db.String(7), nullable=False, index=True)
    depo = db.Column(db.String(80), nullable=False)
    bp = db.Column(db.String(80), nullable=False)
    dealer = db.Column(db.String(255), nullable=False)
    salesman = db.Column(db.String(160), nullable=False, default='')
    device_target = db.Column(db.Float, default=0)
    macbook_target = db.Column(db.Float, default=0)
    acc_target = db.Column(db.Float, default=0)
    bo_target = db.Column(db.Integer, default=0)
    qvo_target = db.Column(db.Integer, default=0)
    source_file = db.Column(db.String(255))
    uploaded_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False)
    uploaded_by = db.Column(db.String(160))
    __table_args__ = (db.UniqueConstraint('month', 'bp', name='uq_target_analysis_month_bp'),)


TARGET_ANALYSIS_DEPOS = ('Cempaka', 'Serang', 'Cilegon')
# Label kewajaran: target total dibanding rata-rata 3 bulan terakhir (%).
TARGET_ANALYSIS_LIMITS = (120, 150)
TARGET_ANALYSIS_HISTORY_MONTHS = 12
TARGET_ANALYSIS_CATS = ('Device', 'Macbook', 'ACC')
TARGET_ANALYSIS_COLUMNS = {
    'depo': ['depo', 'depot'],
    'bp': ['bp', 'sold to party code'],
    'dealer': ['dealer name', 'dealer', 'sold to party name'],
    'device': ['device total', 'device target', 'target device'],
    'acc': ['acc total', 'acc target', 'target acc'],
    'mac': ['mac total', 'macbook total', 'mac target', 'target mac'],
}
TARGET_ANALYSIS_OPTIONAL = {
    'salesman': ['sc name', 'salesman name', 'salesman'],
    'bo': ['target bo', 'bo target'],
    'qvo': ['target qvo', 'qvo target'],
    'brand': ['brand'],
}
TARGET_ANALYSIS_CACHE_SECONDS = 6 * 60 * 60
_target_analysis_cache = {}
_target_analysis_cache_lock = Lock()


def _ta_amount(value):
    try:
        n = float(value)
    except (TypeError, ValueError):
        return 0.0
    return 0.0 if math.isnan(n) else n


def parse_target_analysis_upload(stream):
    """Baca sheet Detail file Target Breakdown ASH -> {bp: dict}, info."""
    wb = load_workbook(stream, read_only=True, data_only=True)
    sheets = sorted(wb.worksheets, key=lambda ws: 0 if normalize_col(ws.title) == 'detail' else 1)
    for ws in sheets:
        header_idx, cols, rows = None, None, []
        for idx, row in enumerate(ws.iter_rows(values_only=True)):
            if header_idx is None:
                if idx > 30:
                    break
                names = {normalize_col(v): i for i, v in enumerate(row) if v is not None and str(v).strip()}
                found = {}
                for key, aliases in {**TARGET_ANALYSIS_COLUMNS, **TARGET_ANALYSIS_OPTIONAL}.items():
                    for alias in aliases:
                        if normalize_col(alias) in names:
                            found[key] = names[normalize_col(alias)]
                            break
                if all(k in found for k in TARGET_ANALYSIS_COLUMNS):
                    header_idx, cols = idx, found
                continue
            rows.append(row)
        if header_idx is None:
            continue
        get = lambda row, key: row[cols[key]] if key in cols and cols[key] < len(row) else None
        result, skipped, duplicates = {}, set(), set()
        for row in rows:
            bp = normalize_bp(get(row, 'bp'))
            if not bp or not re.fullmatch(r'\d+', bp):
                continue
            brand = normalize_text(get(row, 'brand')).upper()
            if brand and brand != 'APPLE':
                continue
            depo = canonical_depo(get(row, 'depo'))
            if depo not in TARGET_ANALYSIS_DEPOS:
                skipped.add(depo)
                continue
            # SC NAME ASH disimpan sebagai cadangan & pembanding; nama salesman utama tetap
            # ditentukan saat analisa (Target Master -> Billing -> SC NAME ASH -> perkiraan depo).
            salesman = canonical_salesman(get(row, 'salesman')) if get(row, 'salesman') else ''
            if bp in result:
                duplicates.add(result[bp]['dealer'])
                if salesman and not result[bp]['salesman']:
                    result[bp]['salesman'] = salesman
            item = result.setdefault(bp, dict(
                bp=bp, depo=depo, salesman=salesman, dealer=normalize_text(get(row, 'dealer')) or bp,
                device=0.0, acc=0.0, mac=0.0, bo=0, qvo=0))
            item['device'] += _ta_amount(get(row, 'device'))
            item['acc'] += _ta_amount(get(row, 'acc'))
            item['mac'] += _ta_amount(get(row, 'mac'))
            item['bo'] = max(item['bo'], int(_ta_amount(get(row, 'bo'))))
            item['qvo'] = max(item['qvo'], int(_ta_amount(get(row, 'qvo'))))
        if result:
            return result, dict(sheet=ws.title, skipped=sorted(skipped), duplicates=sorted(duplicates))
    raise ValueError('Format tidak dikenali. Perlu sheet berisi kolom DEPO, BP, Dealer Name, '
                     'DEVICE TOTAL, ACC TOTAL, MAC TOTAL (format Target Breakdown ASH).')


def _ta_label(target, avg3, has_history):
    if target <= 0:
        return 'nol', None
    if avg3 <= 0:
        return ('tidak_aktif' if has_history else 'baru'), None
    ratio = target / avg3 * 100
    low, high = TARGET_ANALYSIS_LIMITS
    if ratio <= low:
        return 'wajar', ratio
    if ratio <= high:
        return 'agak_berat', ratio
    return 'terlalu_berat', ratio


def _ta_cache_key(month):
    billing_upload = db.session.query(db.func.max(UploadLog.id)).filter(
        or_(UploadLog.upload_mode.is_(None), UploadLog.upload_mode != 'cross_brand')).scalar()
    target_upload = db.session.query(db.func.max(TargetUploadLog.id)).scalar()
    stamp = db.session.query(db.func.max(TargetAnalysisRow.uploaded_at), db.func.count(TargetAnalysisRow.id)).filter(
        TargetAnalysisRow.month == month).one()
    return (month, billing_upload, target_upload, tuple(stamp))


def _ta_area_depos(month):
    """Salesman area -> depo yang sedang dipegang.

    Sumber: Target Master bulan terbaru s/d bulan analisa (data penugasan terkini).
    Cadangan bila Target Master belum ada sama sekali: SALESMAN_DEPO_HISTORY.
    """
    area = set(area_salesmen())
    latest_tm = db.session.query(db.func.max(MonthlyTarget.month)).filter(
        MonthlyTarget.month <= month).scalar()
    result = {}
    if latest_tm:
        for salesman, depo in (db.session.query(MonthlyTarget.salesman, MonthlyTarget.depo)
                               .filter(MonthlyTarget.month == latest_tm).distinct()):
            s, d = canonical_salesman(salesman), canonical_depo(depo)
            if s in area and d in TARGET_ANALYSIS_DEPOS:
                result.setdefault(s, set()).add(d)
    if not result:
        ref = month_range(month)[0]
        for name, start, end, depos in SALESMAN_DEPO_HISTORY:
            if name in area and (start is None or ref >= start) and (end is None or ref <= end):
                result.setdefault(name, set()).update(d for d in depos if d in TARGET_ANALYSIS_DEPOS)
    return result


def _ta_resolve_salesmen(month, dealer_depos, ash_salesmen=None):
    """Nama salesman per dealer di Analisa Target. dealer_depos = {bp: depo}.

    1. Target Master bulan analisa (per BP).
    2. Transaksi terakhir di Billing Detail oleh salesman area yang sekarang
       memegang depo dealer itu (salesman non-area / sudah pindah depo dilewati).
    3. SC NAME di file ASH, kalau salesman area yang memegang depo dealer itu.
    4. Sisanya: salesman area aktif di depo itu (transaksi paling baru) -> 'perkiraan'.
    Return {bp: (salesman, sumber)}, sumber = 'target_master' | 'billing' | 'ash' | 'depo'.
    """
    result = {}
    _, lookup = target_lookup_for_month(month)
    for bp in dealer_depos:
        t = lookup.get(bp)
        owner = canonical_salesman(t.salesman) if t is not None else ''
        if owner:
            result[bp] = (owner, 'target_master')

    area = _ta_area_depos(month)
    keys = _budget_salesman_keys()
    salesman_key = db.func.lower(db.func.trim(Billing.salesman))

    pending = [bp for bp in dealer_depos if bp not in result]
    if pending:
        best = {}
        rows = db.session.query(
            Billing.sold_to_code, Billing.salesman, db.func.max(Billing.billing_date),
        ).filter(
            Billing.sold_to_code.in_(pending), salesman_key.in_(keys),
        ).group_by(Billing.sold_to_code, Billing.salesman).all()
        for code, salesman, last in rows:
            bp, owner = normalize_bp(code), canonical_salesman(salesman)
            if not last or dealer_depos.get(bp) not in area.get(owner, ()):
                continue
            if bp not in best or last > best[bp][1]:
                best[bp] = (owner, last)
        for bp, (owner, _) in best.items():
            result[bp] = (owner, 'billing')

    for bp in [bp for bp in dealer_depos if bp not in result]:
        sc = canonical_salesman((ash_salesmen or {}).get(bp) or '')
        if sc and dealer_depos[bp] in area.get(sc, ()):
            result[bp] = (sc, 'ash')

    pending = [bp for bp in dealer_depos if bp not in result]
    if pending:
        last_by_salesman = {}
        for salesman, last in (db.session.query(Billing.salesman, db.func.max(Billing.billing_date))
                               .filter(salesman_key.in_(keys)).group_by(Billing.salesman)):
            owner = canonical_salesman(salesman)
            if last and (owner not in last_by_salesman or last > last_by_salesman[owner]):
                last_by_salesman[owner] = last
        for bp in pending:
            candidates = [s for s, depos in area.items() if dealer_depos[bp] in depos]
            if candidates:
                owner = max(candidates, key=lambda s: last_by_salesman.get(s) or dt.date.min)
                result[bp] = (owner, 'depo')
    return result


_TA_NAME_NOISE = re.compile(r'\b(PT|CV|UD|TB|TK|TOKO|PD|FA)\b')


def _ta_name_key(value):
    text_value = re.sub(r'[^A-Z0-9 ]+', ' ', normalize_text(value).upper())
    return re.sub(r'\s+', ' ', _TA_NAME_NOISE.sub(' ', text_value)).strip()


def _ta_name_match(a, b):
    import difflib
    ka, kb = _ta_name_key(a), _ta_name_key(b)
    if not ka or not kb:
        return True
    if ka == kb or ka in kb or kb in ka:
        return True
    return difflib.SequenceMatcher(None, ka, kb).ratio() >= 0.8


def _ta_bp_checks(targets, area):
    """Cocokkan BP file ASH dengan data dashboard (Billing Detail + Target Master).

    Dashboard tidak punya master customer SAP: BP yang belum pernah order dan belum
    pernah ada di Target Master diberi status 'baru' (belum bisa dicek), bukan 'salah'.
    """
    bps = sorted({normalize_bp(t.bp) for t in targets})
    if not bps:
        return {}
    billing = {}
    rows = db.session.query(
        Billing.sold_to_code, Billing.sold_to_name, Billing.cust_location, Billing.salesman,
        db.func.max(Billing.billing_date),
    ).filter(Billing.sold_to_code.in_(bps)).group_by(
        Billing.sold_to_code, Billing.sold_to_name, Billing.cust_location, Billing.salesman).all()
    for code, name, location, salesman, last in rows:
        b = billing.setdefault(normalize_bp(code), dict(names=set(), loc_depo=None, loc_date=None,
                                                        last=None, last_salesman=''))
        if name:
            b['names'].add(normalize_text(name))
        loc = depo_from_cust_location(location)
        if loc and last and (b['loc_date'] is None or last > b['loc_date']):
            b['loc_depo'], b['loc_date'] = loc, last
        if last and (b['last'] is None or last > b['last']):
            b['last'], b['last_salesman'] = last, canonical_salesman(salesman)
    tm = {}
    for bp, depo, dealer, tm_month in (db.session.query(MonthlyTarget.bp, MonthlyTarget.depo, MonthlyTarget.dealer,
                                                         MonthlyTarget.month)
                                       .filter(MonthlyTarget.bp.in_(bps))
                                       .order_by(MonthlyTarget.month.desc())):
        tm.setdefault(normalize_bp(bp), dict(depo=canonical_depo(depo), dealer=normalize_text(dealer), month=tm_month))
    result = {}
    for t in targets:
        bp, ash_depo = normalize_bp(t.bp), canonical_depo(t.depo)
        b, m = billing.get(bp), tm.get(bp)
        if not b and not m:
            result[bp] = dict(status='baru', issues=['Belum pernah order, tidak ada di Target Master. '
                                                       'Dealer baru atau salah ketik, cek ke ASH.'])
            continue
        issues, known_depo, source = [], None, ''
        if bp in BUDGET_DEALER_DEPO_OVERRIDE:
            known_depo, source = BUDGET_DEALER_DEPO_OVERRIDE[bp], 'pengecualian dashboard'
        elif b and b['loc_depo']:
            known_depo, source = b['loc_depo'], 'billing'
        elif m and m['depo'] not in ('', 'Unmapped'):
            known_depo, source = m['depo'], f'Target Master {m["month"]}'
        if known_depo and known_depo != ash_depo:
            outside = known_depo not in AREA_DEPOS
            issues.append(f'Depo beda. ASH: {ash_depo}. {source[0].upper() + source[1:]}: {known_depo}'
                          + (', di luar area.' if outside else '.'))
        names = set(b['names']) if b else set()
        if m and m['dealer']:
            names.add(m['dealer'])
        if names and not any(_ta_name_match(t.dealer, n) for n in names):
            issues.append(f'Nama beda. ASH: {normalize_text(t.dealer)}. Billing: {sorted(names)[0]}. Cek BP ke ASH.')
        if b and b['last_salesman'] and b['last_salesman'] not in area:
            issues.append(f'Order terakhir {b["last"].strftime("%d/%m/%Y")} lewat {b["last_salesman"]} (luar area).')
        result[bp] = dict(status='masalah' if issues else 'ok', issues=issues)
    return result


def build_target_analysis(month):
    targets = TargetAnalysisRow.query.filter_by(month=month).all()
    earliest = db.session.query(db.func.min(Billing.billing_date)).scalar()
    first_key = earliest.strftime('%Y-%m') if earliest else month
    months = [m for m in previous_month_keys(month, TARGET_ANALYSIS_HISTORY_MONTHS) if m >= first_key]
    recent = months[-3:]
    # Rata-rata 3 bulan dibagi jumlah bulan yang benar-benar ada (history DB < 3 bulan).
    n3 = len(recent) or 1
    start = month_range(months[0])[0] if months else month_range(month)[0]
    end = month_range(month)[1]
    recent_start = month_range(recent[0])[0] if recent else month_range(month)[0]
    target_bps = {normalize_bp(t.bp) for t in targets}
    # Depo yang sudah ada file targetnya; dealer tanpa target hanya dicek di depo ini.
    uploaded_depos = {canonical_depo(t.depo) for t in targets}

    # Ringkas di database per tanggal × salesman × dealer × kategori (transfer kecil).
    amount = db.func.sum(Billing.nett_amount).label('amount')
    rows = db.session.query(
        Billing.billing_date, Billing.salesman, Billing.sold_to_code, Billing.sold_to_name,
        Billing.cust_location, Billing.category, amount,
    ).filter(
        Billing.billing_date >= start, Billing.billing_date <= end,
        Billing.category.in_(TARGET_ANALYSIS_CATS),
        # 12 bulan hanya untuk dealer bertarget; dealer lain cukup 3 bulan terakhir + MTD.
        or_(Billing.sold_to_code.in_(list(target_bps)), Billing.billing_date >= recent_start),
    ).group_by(Billing.billing_date, Billing.salesman, Billing.sold_to_code, Billing.sold_to_name,
               Billing.cust_location, Billing.category).all()

    empty = lambda: {m: {c: 0.0 for c in TARGET_ANALYSIS_CATS} for m in months + [month]}
    hist = {bp: empty() for bp in target_bps}
    others = {}
    area = set(area_salesmen())
    budget_keys = set(_budget_salesman_keys())
    lookups = {}
    latest = None
    for r in rows:
        bp = normalize_bp(r.sold_to_code)
        m = r.billing_date.strftime('%Y-%m')
        value = float(r.amount or 0)
        if m == month and (latest is None or r.billing_date > latest):
            latest = r.billing_date
        if bp in hist:
            # Dealer bertarget: semua pembelian Apple dealer ini (kapasitas dealer).
            hist[bp][m][r.category] += value
            continue
        if m not in recent or normalize_text(r.salesman).lower() not in budget_keys:
            continue
        # Dealer tanpa target ASH: ikut aturan depo menu Budget/dashboard.
        if m not in lookups:
            _, lookups[m] = target_lookup_for_month(m)
        owner, depo, _, target = resolve_billing_owner(r, lookups[m])
        billing_salesman = canonical_salesman(r.salesman)
        if not owner and target is None and billing_salesman not in lookups[m].team:
            owner, depo = billing_salesman, salesman_depo_for(billing_salesman, r, lookups[m])
        if canonical_salesman(owner) not in area:
            continue
        depo = BUDGET_DEALER_DEPO_OVERRIDE.get(bp, depo)
        if depo not in TARGET_ANALYSIS_DEPOS or depo not in uploaded_depos:
            continue
        o = others.setdefault(bp, dict(bp=bp, dealer=normalize_text(r.sold_to_name),
                                       months={k: 0.0 for k in recent}, owners={}))
        o['months'][m] += value
        # Salesman & depo dealer = yang nilai belanjanya paling besar di 3 bulan terakhir.
        okey = (canonical_salesman(owner), depo)
        o['owners'][okey] = o['owners'].get(okey, 0.0) + value

    # Salesman ikut SC NAME file ASH (pembagian target bulan ini). Salesman versi dashboard
    # (Target Master -> billing -> perkiraan) disimpan sebagai pembanding: dealer pindah tangan.
    owners = _ta_resolve_salesmen(month, {normalize_bp(t.bp): canonical_depo(t.depo) for t in targets})
    bp_checks = _ta_bp_checks(targets, area)
    dealers = []
    for t in targets:
        bp = normalize_bp(t.bp)
        prev_owner, prev_source = owners.get(bp, ('', ''))
        ash_owner = canonical_salesman(t.salesman) if t.salesman else ''
        owner, owner_source = (ash_owner, 'ash') if ash_owner else (prev_owner or '—', prev_source)
        h = hist.get(bp) or empty()
        tgt = {'Device': float(t.device_target or 0), 'Macbook': float(t.macbook_target or 0),
               'ACC': float(t.acc_target or 0)}
        tgt_total = sum(tgt.values())
        totals = [sum(h[m].values()) for m in months]
        last = totals[-1] if totals else 0.0
        avg3 = sum(totals[-3:]) / n3 if months else 0.0
        peak_val, peak_month = 0.0, None
        for m, v in zip(months, totals):
            if v > peak_val:
                peak_val, peak_month = v, m
        has_history = any(v > 0 for v in totals)
        label, ratio = _ta_label(tgt_total, avg3, has_history)
        cats = {}
        for c in TARGET_ANALYSIS_CATS:
            series = [h[m][c] for m in months]
            c_avg3 = sum(series[-3:]) / n3 if months else 0.0
            cats[c] = dict(target=tgt[c], last=series[-1] if series else 0.0, avg3=c_avg3,
                           peak=max(series) if series else 0.0,
                           ratio=(tgt[c] / c_avg3 * 100) if c_avg3 > 0 and tgt[c] > 0 else None,
                           history=series, mtd=h[month][c])
        dealers.append(dict(
            bp=bp, dealer=t.dealer, depo=canonical_depo(t.depo), salesman=owner,
            salesman_source=owner_source, salesman_ash=ash_owner,
            salesman_prev=prev_owner, salesman_prev_source=prev_source,
            salesman_known=not ash_owner or ash_owner in area,
            target=tgt_total, bo=int(t.bo_target or 0), qvo=int(t.qvo_target or 0),
            last=last, avg3=avg3, peak=peak_val, peak_month=peak_month,
            ratio=ratio, label=label, above_peak=has_history and tgt_total > peak_val,
            active_months=sum(1 for v in totals if v > 0),
            history=totals, mtd=sum(h[month].values()), cats=cats,
            bp_check=bp_checks.get(bp, dict(status='ok', issues=[])),
        ))
    dealers.sort(key=lambda d: (TARGET_ANALYSIS_DEPOS.index(d['depo']) if d['depo'] in TARGET_ANALYSIS_DEPOS else 9,
                                -d['target']))

    untargeted = []
    for o in others.values():
        vals = [o['months'][k] for k in recent]
        active = sum(1 for v in vals if v > 0)
        if active >= 2:
            (owner, depo), _ = max(o['owners'].items(), key=lambda kv: kv[1])
            untargeted.append(dict(bp=o['bp'], dealer=o['dealer'], depo=depo, salesman=owner,
                                   last=vals[-1], avg3=sum(vals) / n3, active_months=active, history=vals))
    untargeted.sort(key=lambda d: -d['avg3'])

    last_upload = (TargetAnalysisRow.query.filter_by(month=month)
                   .order_by(TargetAnalysisRow.uploaded_at.desc()).first())
    files = sorted({t.source_file for t in targets if t.source_file})
    # Bulan terakhir history belum lengkap kalau billing di database belum sampai akhir bulan itu
    # (toleransi 2 hari untuk tanggal merah/akhir pekan).
    billing_latest = db.session.query(db.func.max(Billing.billing_date)).scalar()
    history_partial = bool(months) and (
        billing_latest is None or billing_latest < month_range(months[-1])[1] - timedelta(days=2))
    return dict(
        month=month, months=months, recent=recent, depos=list(TARGET_ANALYSIS_DEPOS),
        limits=list(TARGET_ANALYSIS_LIMITS), dealers=dealers, untargeted=untargeted,
        mtd_latest=latest.isoformat() if latest else None, files=files,
        uploaded_depos=[d for d in TARGET_ANALYSIS_DEPOS if d in uploaded_depos],
        history_partial=history_partial,
        qvo_threshold=QVO_THRESHOLD,
        billing_latest=billing_latest.isoformat() if billing_latest else None,
        uploaded_at=last_upload.uploaded_at.strftime('%Y-%m-%dT%H:%M:%SZ') if last_upload else None,
        uploaded_by=last_upload.uploaded_by if last_upload else None,
    )


def _ta_month_param(value, default):
    value = str(value or '').strip()
    return value if re.fullmatch(r'20\d{2}-(0[1-9]|1[0-2])', value) else default


@app.route('/target-analysis')
@login_required
def target_analysis():
    current = datetime.now(STOCK_TIMEZONE).strftime('%Y-%m')
    uploaded = [m for (m,) in db.session.query(TargetAnalysisRow.month).distinct()
                .order_by(TargetAnalysisRow.month.desc())]
    month = _ta_month_param(request.args.get('month'), uploaded[0] if uploaded else current)
    data = None
    if month in uploaded:
        key = _ta_cache_key(month)
        clock = time.time()
        with _target_analysis_cache_lock:
            hit = _target_analysis_cache.get(key)
            data = hit['data'] if hit and hit['expires'] > clock else None
        if data is None:
            data = build_target_analysis(month)
            with _target_analysis_cache_lock:
                for stale in [k for k, v in _target_analysis_cache.items()
                              if v['expires'] <= clock or k[0] == month]:
                    _target_analysis_cache.pop(stale, None)
                _target_analysis_cache[key] = {'data': data, 'expires': clock + TARGET_ANALYSIS_CACHE_SECONDS}
    months = sorted(set(uploaded) | {month}, reverse=True)
    return render_template('target_analysis.html', data=data, month=month, months=months,
                           current_month=current, is_admin=session.get('role') == 'admin')


@app.route('/target-analysis/upload', methods=['POST'])
@admin_required
def target_analysis_upload():
    month = _ta_month_param(request.form.get('month'), '')
    files = [f for f in request.files.getlist('target_files') if f and f.filename]
    if not month:
        flash('Pilih bulan target.', 'danger')
        return redirect(url_for('target_analysis'))
    if not files:
        flash('Pilih file target dari ASH.', 'danger')
        return redirect(url_for('target_analysis', month=month))
    stamp = datetime.utcnow()
    actor = session.get('username') or ''
    notes = []
    try:
        # Baca semua file dulu, baru hapus + simpan sekali. Kalau beberapa file berisi depo
        # yang sama (mis. dipecah per salesman), file berikutnya tidak menghapus file sebelumnya.
        combined = {}
        for upload in files:
            if not upload.filename.lower().endswith(('.xlsx', '.xlsm')):
                raise ValueError(f'{upload.filename}: gunakan file Excel (.xlsx).')
            try:
                parsed, info = parse_target_analysis_upload(io.BytesIO(upload.read()))
            except ValueError as exc:
                raise ValueError(f'{upload.filename}: {exc}')
            except Exception:
                raise ValueError(f'{upload.filename}: file tidak bisa dibaca.')
            depos = sorted({d['depo'] for d in parsed.values()})
            overlap = sorted(combined[bp]['dealer'] for bp in parsed if bp in combined)
            for bp, d in parsed.items():
                combined[bp] = dict(d, source_file=upload.filename[:255])
            per_depo = ', '.join(f'{dp} {sum(1 for d in parsed.values() if d["depo"] == dp)} dealer' for dp in depos)
            total = sum(d['device'] + d['acc'] + d['mac'] for d in parsed.values())
            skipped = f' (dilewati: {", ".join(info["skipped"])})' if info['skipped'] else ''
            if info['duplicates']:
                skipped += f'. BP dobel di file, target dijumlah: {", ".join(info["duplicates"])}'
            if overlap:
                skipped += f'. BP juga ada di file sebelumnya, pakai file ini: {", ".join(overlap)}'
            notes.append(f'{upload.filename}: {per_depo}, total {rupiah(total)}{skipped}')
        # BP yang bulan ini sudah tersimpan di depo lain akan pindah depo: tampilkan di pesan upload.
        moved = [f'{r.bp} {r.dealer} ({r.depo} → {combined[r.bp]["depo"]})'
                 for r in TargetAnalysisRow.query.filter(TargetAnalysisRow.month == month,
                                                         TargetAnalysisRow.bp.in_(list(combined))).all()
                 if canonical_depo(r.depo) != combined[r.bp]['depo']]
        if moved:
            notes.append('BP pindah depo: ' + ', '.join(moved))
        # Upload ulang mengganti data depo yang sama di bulan itu (depo lain tetap).
        depos = sorted({d['depo'] for d in combined.values()})
        TargetAnalysisRow.query.filter(TargetAnalysisRow.month == month,
                                       TargetAnalysisRow.depo.in_(depos)).delete(synchronize_session=False)
        TargetAnalysisRow.query.filter(TargetAnalysisRow.month == month,
                                       TargetAnalysisRow.bp.in_(list(combined))).delete(synchronize_session=False)
        for d in combined.values():
            db.session.add(TargetAnalysisRow(
                month=month, depo=d['depo'], bp=d['bp'], dealer=d['dealer'], salesman=d['salesman'],
                device_target=d['device'], macbook_target=d['mac'], acc_target=d['acc'],
                bo_target=d['bo'], qvo_target=d['qvo'], source_file=d['source_file'],
                uploaded_at=stamp, uploaded_by=actor))
        db.session.commit()
        flash('Target ASH tersimpan untuk analisa (Target Master tidak berubah). ' + '; '.join(notes) + '.', 'success')
        try:
            saved = TargetAnalysisRow.query.filter(TargetAnalysisRow.month == month,
                                                   TargetAnalysisRow.bp.in_(list(combined))).all()
            checks = _ta_bp_checks(saved, set(area_salesmen()))
            bad = sum(1 for c in checks.values() if c['status'] == 'masalah')
            new = sum(1 for c in checks.values() if c['status'] == 'baru')
            if bad or new:
                flash(f'Cek BP: {bad} perlu dicek, {new} belum pernah order. Lihat kartu Cek BP.', 'warning')
        except Exception:
            app.logger.exception('Cek BP setelah upload analisa target gagal')
    except ValueError as exc:
        db.session.rollback()
        flash(f'Upload gagal: {exc}', 'danger')
    return redirect(url_for('target_analysis', month=month))


@app.route('/target-analysis/delete', methods=['POST'])
@admin_required
def target_analysis_delete():
    month = _ta_month_param(request.form.get('month'), '')
    if month:
        TargetAnalysisRow.query.filter_by(month=month).delete(synchronize_session=False)
        db.session.commit()
        flash(f'Data analisa target {month} dihapus.', 'success')
    return redirect(url_for('target_analysis'))



# =====================================================================
# ASISTEN — Cari Cepat (gratis, tanpa AI)
# Pencarian Billing Detail dengan kata kunci: dealer, produk, periode,
# kategori, salesman, depo (Cust.Location), dan nomor dokumen.
# Hanya untuk admin. Data diambil saat dicari saja (hemat kuota Neon).
# =====================================================================
import difflib

ASISTEN_MAX_ROWS = 5000
ASISTEN_MAX_GROUPS = 300
ASISTEN_VOCAB_TTL = 600  # detik
_asisten_vocab_cache = {'at': 0, 'data': None}
_asisten_vocab_lock = Lock()

ASISTEN_MONTHS = {
    'jan': 1, 'januari': 1, 'january': 1,
    'feb': 2, 'februari': 2, 'febuari': 2, 'february': 2,
    'mar': 3, 'maret': 3, 'march': 3,
    'apr': 4, 'april': 4,
    'mei': 5, 'may': 5,
    'jun': 6, 'juni': 6, 'june': 6,
    'jul': 7, 'juli': 7, 'july': 7,
    'agu': 8, 'agt': 8, 'ags': 8, 'agus': 8, 'agustus': 8, 'aug': 8, 'august': 8,
    'sep': 9, 'sept': 9, 'september': 9,
    'okt': 10, 'oktober': 10, 'oct': 10, 'october': 10,
    'nov': 11, 'november': 11,
    'des': 12, 'desember': 12, 'dec': 12, 'december': 12,
}
ASISTEN_MONTH_LABEL = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des']
ASISTEN_CATEGORY_WORDS = {
    'device': 'Device', 'devices': 'Device',
    'mac': 'Macbook', 'macbook': 'Macbook', 'macbooks': 'Macbook',
    'acc': 'ACC', 'aksesoris': 'ACC', 'aksesori': 'ACC', 'accessories': 'ACC', 'accessory': 'ACC',
}
ASISTEN_CATEGORY_LABEL = {'Device': 'Device', 'Macbook': 'MacBook', 'ACC': 'ACC', 'Other': 'Lainnya'}
ASISTEN_DEPO_WORDS = {d.lower(): d for d in CUST_LOCATION_DEPOS}
# Singkatan produk -> kata di Article Description.
ASISTEN_PRODUCT_SYNONYMS = {
    'promax': ['pro', 'max'], 'pm': ['pro', 'max'],
    'ip': ['iphone'], 'iph': ['iphone'], 'ipon': ['iphone'],
    'airpod': ['airpods'], 'aw': ['watch'],
}
ASISTEN_STOPWORDS = {
    'dealer', 'toko', 'ambil', 'ngambil', 'beli', 'membeli', 'belanja', 'order', 'pembelian', 'transaksi',
    'tanggal', 'tgl', 'berapa', 'aja', 'saja', 'apa', 'yang', 'di', 'ke', 'dan', 'atau', 'mana', 'sama',
    'warna', 'no', 'nomor', 'nomer', 'so', 'nya', 'dong', 'ya', 'untuk', 'isi', 'detail', 'list', 'daftar',
    'siapa', 'item', 'unit', 'pcs', 'qty', 'cek', 'lihat', 'tampilkan', 'kapan', 'dari', 'oleh', 'dengan',
    'periode', 'bulan', 'minggu', 'hari', 'gb', 'ini', 'lalu', 'kemarin', 'tahun', 'the', 'of',
}
ASISTEN_IPHONE_VARIANTS = ('pro', 'max', 'plus', 'mini')


def _asisten_today():
    return datetime.now(ZoneInfo('Asia/Jakarta')).date()


def _asisten_words(value):
    return re.findall(r'[a-z0-9]+', str(value or '').lower())


def _asisten_vocab():
    """Kosakata dealer/produk/salesman dari tabel billing (cache 10 menit per worker)."""
    with _asisten_vocab_lock:
        cached = _asisten_vocab_cache
        if cached['data'] is not None and time.time() - cached['at'] < ASISTEN_VOCAB_TTL:
            return cached['data']
    dealers = {}
    for code, name in db.session.query(Billing.sold_to_code, Billing.sold_to_name).distinct():
        code = normalize_bp(code)
        if code and code not in dealers:
            dealers[code] = normalize_text(name)
    article_words = set()
    for (article,) in db.session.query(Billing.article).distinct():
        article_words.update(_asisten_words(article))
    salesmen = {}
    for (name,) in db.session.query(Billing.salesman).distinct():
        clean = normalize_text(name)
        if clean:
            salesmen[clean] = [w for w in _asisten_words(clean) if len(w) >= 4]
    dealer_words = set()
    for name in dealers.values():
        dealer_words.update(w for w in _asisten_words(name) if len(w) >= 2)
    data = {
        'dealers': dealers,
        'dealer_words': dealer_words,
        'article_words': article_words,
        'salesmen': salesmen,
    }
    with _asisten_vocab_lock:
        _asisten_vocab_cache.update(at=time.time(), data=data)
    return data


def _asisten_month_bounds(year, month):
    start = dt.date(year, month, 1)
    end = (dt.date(year + (month == 12), month % 12 + 1, 1) - timedelta(days=1))
    return start, end


def _asisten_guess_year(month, today):
    # Bulan yang belum terjadi tahun ini dianggap tahun lalu (mis. "des" saat Nov).
    return today.year if month <= today.month else today.year - 1


def _asisten_date_label(start, end):
    if start is None:
        return 'Semua periode'
    def fmt(d, with_year=True):
        return f'{d.day} {ASISTEN_MONTH_LABEL[d.month - 1]}' + (f' {d.year}' if with_year else '')
    if start == end:
        return fmt(start)
    if start.year == end.year:
        return f'{fmt(start, False)} – {fmt(end)}'
    return f'{fmt(start)} – {fmt(end)}'


def _asisten_parse_period(text_value, today):
    """Ambil periode dari teks. Return (start, end, sisa_teks, ada_periode)."""
    s = f' {text_value} '
    month_alt = '|'.join(sorted(ASISTEN_MONTHS, key=len, reverse=True))

    def year_of(raw, month):
        if raw:
            y = int(raw)
            return y + 2000 if y < 100 else y
        return _asisten_guess_year(month, today)

    # 1-15 nov [2026]
    m = re.search(rf'\s(\d{{1,2}})\s*(?:-|s/d|sd|sampai|hingga)\s*(\d{{1,2}})\s+({month_alt})(?:\s+(\d{{4}}))?(?=\s)', s)
    if m:
        month = ASISTEN_MONTHS[m.group(3)]
        year = year_of(m.group(4), month)
        try:
            start, end = dt.date(year, month, int(m.group(1))), dt.date(year, month, int(m.group(2)))
            return min(start, end), max(start, end), s.replace(m.group(0), ' ', 1), True
        except ValueError:
            pass
    # 20 nov [2026]
    m = re.search(rf'\s(\d{{1,2}})\s+({month_alt})(?:\s+(\d{{4}}))?(?=\s)', s)
    if m:
        month = ASISTEN_MONTHS[m.group(2)]
        year = year_of(m.group(3), month)
        try:
            day = dt.date(year, month, int(m.group(1)))
            return day, day, s.replace(m.group(0), ' ', 1), True
        except ValueError:
            pass
    # 20/11[/2026]
    m = re.search(r'\s(\d{1,2})/(\d{1,2})(?:/(\d{2,4}))?(?=\s)', s)
    if m:
        month = int(m.group(2))
        if 1 <= month <= 12:
            year = year_of(m.group(3), month)
            try:
                day = dt.date(year, month, int(m.group(1)))
                return day, day, s.replace(m.group(0), ' ', 1), True
            except ValueError:
                pass
    phrases = (
        ('hari ini', lambda: (today, today)),
        ('kemarin', lambda: (today - timedelta(days=1), today - timedelta(days=1))),
        ('minggu ini', lambda: (today - timedelta(days=today.weekday()), today)),
        ('minggu lalu', lambda: (today - timedelta(days=today.weekday() + 7), today - timedelta(days=today.weekday() + 1))),
        ('bulan ini', lambda: (today.replace(day=1), today)),
        ('bulan lalu', lambda: _asisten_month_bounds(*((today.year, today.month - 1) if today.month > 1 else (today.year - 1, 12)))),
        ('tahun ini', lambda: (dt.date(today.year, 1, 1), today)),
        ('ytd', lambda: (dt.date(today.year, 1, 1), today)),
    )
    for phrase, build in phrases:
        if f' {phrase} ' in s:
            start, end = build()
            return start, end, s.replace(f' {phrase} ', ' ', 1), True
    # 3 bulan = bulan ini + 2 bulan sebelumnya
    m = re.search(r'\s(\d{1,2})\s*bulan(?:\s+terakhir)?(?=\s)', s)
    if m:
        n = max(1, min(int(m.group(1)), 24))
        y, mo = today.year, today.month - (n - 1)
        while mo < 1:
            mo += 12
            y -= 1
        return dt.date(y, mo, 1), today, s.replace(m.group(0), ' ', 1), True
    # oktober [2026]
    m = re.search(rf'\s({month_alt})(?:\s+(\d{{4}}))?(?=\s)', s)
    if m:
        month = ASISTEN_MONTHS[m.group(1)]
        year = year_of(m.group(2), month)
        start, end = _asisten_month_bounds(year, month)
        return start, min(end, today) if end > today else end, s.replace(m.group(0), ' ', 1), True
    # 2026
    m = re.search(r'\s(20\d{2})(?=\s)', s)
    if m:
        year = int(m.group(1))
        return dt.date(year, 1, 1), min(dt.date(year, 12, 31), today), s.replace(m.group(0), ' ', 1), True
    if ' semua ' in s and ' periode ' in s:
        return None, None, s.replace(' semua ', ' ').replace(' periode ', ' '), True
    return today.replace(day=1), today, s, False


def _asisten_iphone_model(words):
    """('17', 'e', {'pro','max'}) dari kata-kata artikel/pencarian, atau None."""
    for i, w in enumerate(words):
        if w == 'iphone' and i + 1 < len(words):
            m = re.fullmatch(r'(\d{1,2})([a-z]?)', words[i + 1])
            if not m:
                return None
            variants = set()
            for nxt in words[i + 2:]:
                if nxt in ASISTEN_IPHONE_VARIANTS:
                    variants.add(nxt)
                else:
                    break
            return m.group(1), m.group(2), frozenset(variants)
    return None


def _asisten_product_matches(article, product_tokens):
    words = _asisten_words(article)
    word_set = set(words)
    for tok in product_tokens:
        if tok in word_set:
            continue
        if tok.isdigit() and (tok + 'gb' in word_set or tok + 'tb' in word_set):
            continue
        return False
    # Aturan iPhone: "17 pro" tidak ikut menarik "17 Pro Max"; "17" tidak menarik "17 Pro"/"17e".
    model = _asisten_iphone_model(words)
    if model:
        number, suffix, variants = model
        user_numbers = {t for t in product_tokens if re.fullmatch(r'\d{1,2}[a-z]?', t) and int(re.match(r'\d+', t).group()) <= 30}
        if any(re.match(r'\d+', t).group() == number for t in user_numbers):
            user_variants = {t for t in product_tokens if t in ASISTEN_IPHONE_VARIANTS}
            user_suffix = next((re.fullmatch(r'\d+([a-z]?)', t).group(1) for t in user_numbers
                                if re.match(r'\d+', t).group() == number), '')
            if user_variants != set(variants) or user_suffix != suffix:
                return False
    return True


def _asisten_parse(query, vocab, today):
    raw = normalize_text(query).lower()
    parsed = {
        'raw': raw, 'bp': None, 'all_dealers': False, 'docs': [], 'start': None, 'end': None,
        'has_period': False, 'category': None, 'depo': None, 'salesmen': [], 'product': [],
        'dealer_tokens': [], 'unknown': [], 'corrections': [],
    }
    s = f' {raw} '
    m = re.search(r'\sbp:(\S+)(?=\s)', s)
    if m:
        parsed['bp'] = normalize_bp(m.group(1))
        s = s.replace(m.group(0), ' ', 1)
    if ' semua dealer ' in s:
        parsed['all_dealers'] = True
        s = s.replace(' semua dealer ', ' ')
    for m in re.finditer(r'\s(\d{8,}(?:-\d+)?)(?=\s)', s):
        parsed['docs'].append(m.group(1))
    for doc in parsed['docs']:
        s = s.replace(f' {doc} ', ' ', 1)
    start, end, s, has_period = _asisten_parse_period(s, today)
    if parsed['docs'] and not has_period:
        start, end = None, None  # nomor dokumen dicari di semua periode
    parsed.update(start=start, end=end, has_period=has_period)

    tokens = []
    for tok in re.findall(r'[a-z0-9]+', s):
        tokens.extend(ASISTEN_PRODUCT_SYNONYMS.get(tok, [tok]))
    for tok in tokens:
        if tok in ASISTEN_STOPWORDS:
            continue
        if tok in ASISTEN_DEPO_WORDS:
            parsed['depo'] = ASISTEN_DEPO_WORDS[tok]
            continue
        if tok in ASISTEN_CATEGORY_WORDS:
            parsed['category'] = ASISTEN_CATEGORY_WORDS[tok]
            continue
        if len(tok) >= 4 and tok not in vocab['article_words'] and tok not in vocab['dealer_words']:
            hits = [name for name, words in vocab['salesmen'].items() if any(w.startswith(tok) for w in words)]
            if hits:
                parsed['salesmen'].extend(h for h in hits if h not in parsed['salesmen'])
                continue
        if tok in vocab['article_words'] or (tok.isdigit() and (tok + 'gb' in vocab['article_words'] or tok + 'tb' in vocab['article_words'])):
            parsed['product'].append(tok)
            continue
        if len(tok) >= 3 and any(w.startswith(tok) for w in vocab['dealer_words']):
            parsed['dealer_tokens'].append(tok)
            continue
        if len(tok) >= 2 and tok in vocab['dealer_words']:
            parsed['dealer_tokens'].append(tok)
            continue
        # Typo ringan: cocokkan ke kata produk/dealer terdekat.
        if len(tok) >= 4:
            close = difflib.get_close_matches(tok, vocab['article_words'] | vocab['dealer_words'], n=1, cutoff=0.8)
            if close:
                fixed = close[0]
                parsed['corrections'].append(f'{tok} → {fixed}')
                (parsed['product'] if fixed in vocab['article_words'] else parsed['dealer_tokens']).append(fixed)
                continue
        parsed['unknown'].append(tok)
    return parsed


def _asisten_dealer_candidates(parsed, vocab):
    if parsed['bp']:
        name = vocab['dealers'].get(parsed['bp'])
        return {parsed['bp']: name or parsed['bp']}
    if not parsed['dealer_tokens']:
        return None
    result = {}
    for code, name in vocab['dealers'].items():
        words = _asisten_words(name)
        if all(any(w.startswith(tok) for w in words) for tok in parsed['dealer_tokens']):
            result[code] = name
    return result


def _asisten_depo_label(cust_location):
    return depo_from_cust_location(cust_location) or normalize_text(cust_location) or '-'


def _asisten_search(query):
    today = _asisten_today()
    vocab = _asisten_vocab()
    parsed = _asisten_parse(query, vocab, today)
    filters = []

    dealers = _asisten_dealer_candidates(parsed, vocab)
    if dealers is not None:
        if not dealers:
            return {'status': 'empty', 'message': 'Dealer dengan nama "' + ' '.join(parsed['dealer_tokens']) + '" tidak ditemukan.',
                    'filters': filters, 'unknown': parsed['unknown'], 'corrections': parsed['corrections']}
        distinct_names = {normalize_text(n).lower() for n in dealers.values()}
        if len(dealers) > 1 and len(distinct_names) > 1 and not parsed['all_dealers']:
            base = ' '.join(t for t in parsed['raw'].split() if t not in parsed['dealer_tokens'])
            choices = [{'bp': code, 'name': name, 'query': f'bp:{code} {base}'.strip()}
                       for code, name in sorted(dealers.items(), key=lambda x: x[1])[:20]]
            return {'status': 'choose', 'message': f'Ada {len(dealers)} dealer yang cocok. Pilih salah satu:',
                    'choices': choices, 'all_query': f'{parsed["raw"]} semua dealer',
                    'more': max(0, len(dealers) - 20)}
        names = sorted({n for n in dealers.values()})
        filters.append({'label': 'Dealer', 'value': ', '.join(names[:3]) + (f' +{len(names) - 3}' if len(names) > 3 else '')})

    q = Billing.query
    if parsed['start'] is not None:
        q = q.filter(Billing.billing_date >= parsed['start'], Billing.billing_date <= parsed['end'])
    filters.append({'label': 'Periode', 'value': _asisten_date_label(parsed['start'], parsed['end'])
                    + ('' if parsed['has_period'] or parsed['docs'] else ' (default bulan ini)')})
    if dealers:
        q = q.filter(Billing.sold_to_code.in_(list(dealers)))
    if parsed['docs']:
        conds = []
        for doc in parsed['docs']:
            conds += [Billing.so_number == doc, Billing.billing_document == doc,
                      Billing.delivery_no == doc, Billing.po_customer.ilike(f'%{doc}%')]
        q = q.filter(or_(*conds))
        filters.append({'label': 'Nomor', 'value': ', '.join(parsed['docs'])})
    if parsed['category']:
        q = q.filter(Billing.category == parsed['category'])
        filters.append({'label': 'Kategori', 'value': ASISTEN_CATEGORY_LABEL[parsed['category']]})
    if parsed['depo']:
        q = q.filter(Billing.cust_location.ilike(f'%{parsed["depo"]}%'))
        filters.append({'label': 'Depo (Cust.Location)', 'value': parsed['depo']})
    if parsed['salesmen']:
        q = q.filter(Billing.salesman.in_(parsed['salesmen']))
        filters.append({'label': 'Salesman', 'value': ', '.join(parsed['salesmen'])})
    if parsed['product']:
        for tok in set(parsed['product']):
            q = q.filter(Billing.article.ilike(f'%{tok}%'))
        filters.append({'label': 'Produk', 'value': ' '.join(parsed['product'])})

    if len(filters) == 1 and not parsed['has_period']:
        return {'status': 'empty', 'filters': filters, 'unknown': parsed['unknown'], 'corrections': parsed['corrections'],
                'message': 'Belum ada kata kunci yang dikenali. Contoh: "plaza cell", "17 pro 256 silver", "zefanya 20 nov", atau nomor SO.'}

    rows = (q.with_entities(
        Billing.billing_date, Billing.salesman, Billing.sold_to_code, Billing.sold_to_name, Billing.article,
        Billing.category, Billing.quantity, Billing.nett_amount, Billing.nett_amount_with_tax, Billing.cust_location,
        Billing.so_number, Billing.billing_document, Billing.po_customer, Billing.delivery_no, Billing.top_desc,
    ).order_by(Billing.billing_date, Billing.so_number, Billing.sold_to_code).limit(ASISTEN_MAX_ROWS + 1).all())
    truncated = len(rows) > ASISTEN_MAX_ROWS
    rows = rows[:ASISTEN_MAX_ROWS]
    if parsed['product']:
        rows = [r for r in rows if _asisten_product_matches(r.article, parsed['product'])]

    base = {'filters': filters, 'unknown': parsed['unknown'], 'corrections': parsed['corrections'], 'truncated': truncated,
            'query': parsed['raw']}
    if not rows:
        return dict(base, status='empty', message='Tidak ada transaksi untuk kata kunci ini.')

    summary = {'qty': 0.0, 'value': 0.0, 'value_tax': 0.0, 'categories': {}}
    so_groups, dealer_groups, missing_so = {}, {}, 0
    for r in rows:
        bp = normalize_bp(r.sold_to_code)
        qty, value, value_tax = r.quantity or 0, r.nett_amount or 0, r.nett_amount_with_tax or 0
        summary['qty'] += qty
        summary['value'] += value
        summary['value_tax'] += value_tax
        cat = summary['categories'].setdefault(ASISTEN_CATEGORY_LABEL.get(r.category, r.category), {'qty': 0, 'value': 0, 'value_tax': 0})
        cat['qty'] += qty
        cat['value'] += value
        cat['value_tax'] += value_tax
        if not r.so_number:
            missing_so += 1
        so_key = r.so_number or (f'BILL:{r.billing_document}' if r.billing_document else f'TGL:{r.billing_date}:{bp}')
        grp = so_groups.get(so_key)
        if grp is None:
            grp = so_groups[so_key] = {
                'so': r.so_number or '', 'billing': set(), 'po': set(), 'delivery': set(), 'top': r.top_desc or '',
                'dates': set(), 'bp': bp, 'dealer': normalize_text(r.sold_to_name), 'salesman': normalize_text(r.salesman),
                'depo': _asisten_depo_label(r.cust_location), 'items': {}, 'qty': 0, 'value': 0, 'value_tax': 0,
            }
        grp['dates'].add(r.billing_date)
        for field, val in (('billing', r.billing_document), ('po', r.po_customer), ('delivery', r.delivery_no)):
            if val:
                grp[field].add(val)
        item = grp['items'].setdefault(normalize_text(r.article), {'article': normalize_text(r.article), 'qty': 0, 'value': 0, 'value_tax': 0})
        item['qty'] += qty
        item['value'] += value
        item['value_tax'] += value_tax
        grp['qty'] += qty
        grp['value'] += value
        grp['value_tax'] += value_tax

        dg = dealer_groups.setdefault(bp, {'bp': bp, 'dealer': normalize_text(r.sold_to_name), 'depo': _asisten_depo_label(r.cust_location),
                                           'salesmen': set(), 'qty': 0, 'value': 0, 'value_tax': 0, 'orders': {}})
        dg['salesmen'].add(normalize_text(r.salesman))
        dg['qty'] += qty
        dg['value'] += value
        dg['value_tax'] += value_tax
        od = dg['orders'].setdefault(so_key, {'so': r.so_number or '', 'date': r.billing_date, 'qty': 0})
        od['date'] = min(od['date'], r.billing_date)
        od['qty'] += qty

    def iso(d):
        return d.isoformat() if d else ''

    so_list = []
    for grp in so_groups.values():
        dates = sorted(grp['dates'])
        so_list.append({
            'so': grp['so'], 'billing': sorted(grp['billing']), 'po': sorted(grp['po']), 'delivery': sorted(grp['delivery']),
            'top': grp['top'], 'date': iso(dates[0]), 'date_last': iso(dates[-1]), 'bp': grp['bp'], 'dealer': grp['dealer'],
            'salesman': grp['salesman'], 'depo': grp['depo'], 'qty': grp['qty'], 'value': grp['value'], 'value_tax': grp['value_tax'],
            'items': sorted(grp['items'].values(), key=lambda x: (-x['value'], x['article'])),
        })
    so_list.sort(key=lambda x: (x['date'], x['so'], x['dealer']))

    dealer_list = []
    for dg in dealer_groups.values():
        orders = sorted(dg['orders'].values(), key=lambda x: (x['date'], x['so']))
        dealer_list.append({
            'bp': dg['bp'], 'dealer': dg['dealer'], 'depo': dg['depo'], 'salesman': ', '.join(sorted(dg['salesmen'])),
            'qty': dg['qty'], 'value': dg['value'], 'value_tax': dg['value_tax'],
            'orders': [{'so': o['so'], 'date': iso(o['date']), 'qty': o['qty']} for o in orders],
        })
    dealer_list.sort(key=lambda x: (-x['qty'], -x['value'], x['dealer']))

    # Tampilan: per dealer bila mencari produk tanpa dealer/nomor tertentu; selain itu per SO.
    view = 'dealer' if parsed['product'] and not dealers and not parsed['docs'] and len(dealer_list) > 1 else 'so'
    summary.update(so_count=len(so_list), dealer_count=len(dealer_list), row_count=len(rows))
    return dict(
        base, status='ok', view=view, summary=summary,
        so_groups=so_list[:ASISTEN_MAX_GROUPS], dealers=dealer_list[:ASISTEN_MAX_GROUPS],
        groups_truncated=max(len(so_list), len(dealer_list)) > ASISTEN_MAX_GROUPS,
        missing_so=missing_so,
    )


@app.route('/asisten')
@admin_required
def asisten():
    return render_template('asisten.html', initial_query=request.args.get('q', ''))


@app.route('/asisten/cari')
@admin_required
def asisten_cari():
    query = normalize_text(request.args.get('q', ''))[:200]
    if not query:
        return jsonify({'status': 'empty', 'message': 'Ketik kata kunci dulu.', 'filters': []})
    try:
        return jsonify(_asisten_search(query))
    except Exception as exc:  # jangan sampai halaman putih; tampilkan pesan singkat
        db.session.rollback()
        app.logger.exception('asisten gagal')
        return jsonify({'status': 'error', 'message': f'Pencarian gagal: {exc}'}), 500


if __name__ == '__main__':
    with app.app_context():
        db.create_all()
    app.run(host='0.0.0.0', port=int(os.environ.get('PORT', 5000)), debug=os.environ.get('FLASK_DEBUG') == '1')