import io
import os
import json
import base64
import hashlib
import secrets
import time as _time
from datetime import date, datetime, time
from decimal import Decimal
from urllib.parse import quote
from pathlib import Path

import pandas as pd
from PIL import Image
from pywebpush import webpush, WebPushException
from openpyxl import load_workbook
import streamlit as st
import streamlit.components.v1 as components

from auth import hash_password, verify_password, login_user, logout_user, current_user
from config import APP_NAME, CURRENCY
from database import init_db, fetch_all, fetch_one, execute
from services import MONTHS, create_year_obligations, obligation_rows, create_payment, audit
VAPID_PUBLIC_KEY = os.getenv("VAPID_PUBLIC_KEY", "").strip().strip('"').strip("'")
VAPID_PRIVATE_KEY = os.getenv("VAPID_PRIVATE_KEY", "").strip().strip('"').strip("'")
VAPID_SUBJECT = os.getenv("VAPID_SUBJECT", "mailto:hmitsevapps@gmail.com").strip()

st.set_page_config(page_title=APP_NAME, page_icon="🏢", layout="wide", initial_sidebar_state="expanded")

# PERFORMANCE SAFETY:
# - schema initialization is cached per server process
# - only the selected admin section is rendered
# Business rules, payment allocation, historical import and audit logic stay unchanged.
# Enforce the same dark appearance independently of browser/system theme.
st._config.set_option("theme.base", "dark")
st._config.set_option("theme.backgroundColor", "#09111f")
st._config.set_option("theme.secondaryBackgroundColor", "#111b2c")
st._config.set_option("theme.textColor", "#f8fafc")
# Hide the Streamlit settings menu so users cannot switch to Light mode.
st._config.set_option("client.toolbarMode", "minimal")

st.markdown("""
<style>
:root{--line:rgba(148,163,184,.16);--text:#f8fafc}.stApp{color:var(--text);background:radial-gradient(circle at 85% -10%,rgba(37,99,235,.18),transparent 30%),linear-gradient(180deg,#070b14,#09111f)}
.block-container{padding-top:1.3rem;padding-bottom:3rem;max-width:1320px}h1,h2,h3{color:#f8fafc!important;letter-spacing:-.035em;font-weight:800!important}p,label,.stMarkdown{color:#e2e8f0}
section[data-testid="stSidebar"]{background:linear-gradient(180deg,#111827,#0b1220);border-right:1px solid var(--line)}section[data-testid="stSidebar"] div[role="radiogroup"] label{border:1px solid transparent;border-radius:12px;padding:8px 10px;margin:2px 0}section[data-testid="stSidebar"] div[role="radiogroup"] label:has(input:checked){background:linear-gradient(135deg,rgba(37,99,235,.30),rgba(8,145,178,.16));border-color:rgba(96,165,250,.38)}
div[data-testid="stMetric"]{position:relative;overflow:hidden;background:linear-gradient(145deg,rgba(25,38,61,.98),rgba(13,22,38,.98))!important;border:1px solid rgba(96,165,250,.18);border-radius:20px;padding:20px;min-height:120px;box-shadow:0 16px 38px rgba(0,0,0,.23)}div[data-testid="stMetric"]:before{content:"";position:absolute;left:0;top:0;right:0;height:3px;background:linear-gradient(90deg,#2563eb,#22d3ee)}[data-testid="stMetricLabel"] p{color:#9fb0c7!important;font-weight:650!important}[data-testid="stMetricValue"]{color:#f8fafc!important;font-size:1.9rem!important;font-weight:800!important}
.stTabs [data-baseweb="tab-list"]{gap:7px;background:rgba(15,23,38,.75);border:1px solid var(--line);border-radius:15px;padding:6px;overflow-x:auto}.stTabs [data-baseweb="tab"]{height:42px;border-radius:10px;padding:0 14px;color:#aebdd0}.stTabs [aria-selected="true"]{color:white!important;background:linear-gradient(135deg,#2563eb,#0891b2)!important}.stTabs [data-baseweb="tab-highlight"]{display:none}
div.stButton>button,div.stDownloadButton>button,a[data-testid="stLinkButton"]{color:#f8fafc!important;background:linear-gradient(135deg,#2563eb,#0891b2)!important;border:1px solid rgba(125,211,252,.24)!important;border-radius:12px!important;min-height:44px;font-weight:750!important;box-shadow:0 10px 24px rgba(37,99,235,.22)}div.stButton>button:hover{filter:brightness(1.1);transform:translateY(-1px)}section[data-testid="stSidebar"] div.stButton>button{background:rgba(255,255,255,.04)!important;box-shadow:none}
[data-baseweb="input"]>div,[data-baseweb="textarea"]>div,[data-testid="stNumberInput"]>div>div,[data-testid="stDateInput"]>div>div{background:#0e0f13!important;background-color:#0e0f13!important;border:1px solid rgba(148,163,184,.28)!important;border-radius:12px!important;color:#f8fafc!important;color-scheme:dark!important}
[data-baseweb="select"]>div{background:#0e0f13!important;background-color:#0e0f13!important;border-color:rgba(148,163,184,.28)!important;border-radius:12px!important;color:#f8fafc!important;color-scheme:dark!important}
input,textarea,[data-baseweb="input"] input,[data-baseweb="textarea"] textarea{color:#f8fafc!important;-webkit-text-fill-color:#f8fafc!important;caret-color:#ffffff!important;background:#0e0f13!important;background-color:#0e0f13!important;opacity:1!important;color-scheme:dark!important}
input::placeholder,textarea::placeholder{color:#94a3b8!important;-webkit-text-fill-color:#94a3b8!important;opacity:1!important}
input:-webkit-autofill,input:-webkit-autofill:hover,input:-webkit-autofill:focus,input:-webkit-autofill:active{-webkit-text-fill-color:#f8fafc!important;color:#f8fafc!important;caret-color:#ffffff!important;-webkit-box-shadow:0 0 0 1000px #0e0f13 inset!important;box-shadow:0 0 0 1000px #0e0f13 inset!important;transition:background-color 9999s ease-out 0s!important}
  [role="listbox"]{background:#111b2c!important;color:white!important}
/* Light-mode compatibility inside the authenticated application */
[data-testid="stAppViewContainer"],[data-testid="stMain"],.stMain{background-color:#09111f!important;color:#f8fafc!important}
[data-testid="stHeader"]{background:#09111f!important}
[data-testid="stFileUploaderDropzone"]{background:#0e0f13!important;border:1px dashed rgba(148,163,184,.38)!important;color:#f8fafc!important}
[data-testid="stFileUploaderDropzone"] *{color:#e2e8f0!important}
[data-testid="stFileUploaderDropzone"] button{background:#172033!important;color:#f8fafc!important;border-color:rgba(148,163,184,.32)!important}
button:disabled,button[disabled],[data-testid="stFormSubmitButton"] button:disabled{background:#172033!important;color:#94a3b8!important;-webkit-text-fill-color:#94a3b8!important;border-color:rgba(148,163,184,.25)!important;opacity:1!important}
[data-testid="stAlert"]{background:#172033!important;color:#f8fafc!important;border:1px solid rgba(148,163,184,.28)!important}
[data-testid="stAlert"] *{color:#f8fafc!important}
[data-baseweb="popover"],[data-baseweb="menu"]{background:#111b2c!important;color:#f8fafc!important}
[data-baseweb="select"] svg{color:#e2e8f0!important;fill:#e2e8f0!important}
[data-testid="stForm"]{background:linear-gradient(145deg,rgba(18,28,46,.94),rgba(11,18,31,.94));border:1px solid var(--line);border-radius:18px;padding:20px}[data-testid="stDataFrame"],[data-testid="stTable"]{border:1px solid var(--line);border-radius:16px;overflow:hidden}
@media(max-width:768px){.block-container{padding:1rem .8rem 2rem}h1{font-size:2rem!important}[data-testid="stMetricValue"]{font-size:1.45rem!important}div[data-testid="stMetric"]{min-height:100px;padding:15px}}

.status-paid{display:inline-block;padding:4px 10px;border-radius:999px;background:rgba(34,197,94,.16);color:#4ade80;font-weight:800;border:1px solid rgba(74,222,128,.3)}
.status-due{display:inline-block;padding:4px 10px;border-radius:999px;background:rgba(239,68,68,.16);color:#f87171;font-weight:800;border:1px solid rgba(248,113,113,.3)}
.status-partial{display:inline-block;padding:4px 10px;border-radius:999px;background:rgba(249,115,22,.16);color:#fb923c;font-weight:800;border:1px solid rgba(251,146,60,.3)}
/* Централна клиентска навигация - компактни бутони 2 по 2 */

.st-key-neighbor_nav_area div[data-testid="stHorizontalBlock"]{
    display:flex!important;
    flex-direction:row!important;
    justify-content:center!important;
    flex-wrap:nowrap!important;
    gap:12px!important;
    margin-bottom:8px!important;
}

/* Ширина на всяка колона с бутон */
.st-key-neighbor_nav_area div[data-testid="stColumn"]{
    flex:0 0 320px!important;
    width:320px!important;
    max-width:320px!important;
    min-width:0!important;
}

/* Контейнер на бутона */
.st-key-neighbor_nav_area div[data-testid="stButton"]{
    width:100%!important;
    margin:0!important;
}

/* Самият бутон */
.st-key-neighbor_nav_area div[data-testid="stButton"] > button{
    width:100%!important;
    min-height:40px!important;
    height:40px!important;
    padding:4px 10px!important;
    border-radius:10px!important;
    font-size:.78rem!important;
    font-weight:750!important;
    line-height:1!important;
    white-space:normal!important;
}

.st-key-neighbor_nav_area div[data-testid="stButton"] > button[kind="secondary"]{
    background:linear-gradient(135deg,#2563eb,#0891b2)!important;
    border:1px solid rgba(125,211,252,.28)!important;
    color:#f8fafc!important;
    box-shadow:0 6px 14px rgba(37,99,235,.18)!important;
}

.st-key-neighbor_nav_area div[data-testid="stButton"] > button[kind="primary"]{
    background:linear-gradient(135deg,#082653,#083b58)!important;
    border:1px solid rgba(96,165,250,.82)!important;
    color:#fff!important;
    box-shadow:
        inset 0 0 0 1px rgba(255,255,255,.09),
        0 8px 18px rgba(2,132,199,.28)!important;
}

.customer-nav-label{
    margin:.15rem 0 .5rem;
    color:#93c5fd;
    font-size:.78rem;
    font-weight:800;
    letter-spacing:.09em;
    text-transform:uppercase;
}

/* Телефон */
@media(max-width:768px){

    .st-key-neighbor_nav_area div[data-testid="stHorizontalBlock"]{
        display:flex!important;
        flex-direction:row!important;
        justify-content:center!important;
        flex-wrap:nowrap!important;
        gap:6px!important;
        margin-bottom:6px!important;
    }

    .st-key-neighbor_nav_area div[data-testid="stColumn"]{
        flex:0 0 calc(50% - 3px)!important;
        width:calc(50% - 3px)!important;
        max-width:calc(50% - 3px)!important;
        min-width:0!important;
    }

    .st-key-neighbor_nav_area div[data-testid="stButton"] > button{
        min-height:38px!important;
        height:38px!important;
        padding:3px 4px!important;
        border-radius:9px!important;
        font-size:.72rem!important;
    }
}


/* Restore the sidebar navigation toggle on dark backgrounds. */
[data-testid="stSidebarCollapsedControl"],
[data-testid="stSidebarCollapseButton"],
[data-testid="stExpandSidebarButton"]{visibility:visible!important;opacity:1!important;color:#fff!important;z-index:1000!important}
[data-testid="stSidebarCollapsedControl"] button,
[data-testid="stSidebarCollapseButton"] button,
[data-testid="stExpandSidebarButton"] button{visibility:visible!important;opacity:1!important;color:#fff!important;background:rgba(30,41,59,.9)!important}
[data-testid="stSidebarCollapsedControl"] svg,
[data-testid="stSidebarCollapseButton"] svg,
[data-testid="stExpandSidebarButton"] svg{color:#fff!important;stroke:#fff!important}
[data-testid="stSidebarCollapsedControl"] svg path,
[data-testid="stSidebarCollapseButton"] svg path,
[data-testid="stExpandSidebarButton"] svg path{stroke:#fff!important}
/* Hide Streamlit settings/theme controls without affecting application buttons. */
[data-testid="stMainMenu"],#MainMenu,[data-testid="stDecoration"]{display:none!important}
[data-testid="stToolbar"]{display:flex!important;visibility:visible!important}
/* Final forced dark-theme compatibility for OS/browser light mode */
html,body,[data-testid="stAppViewContainer"],[data-testid="stMain"],.stMain,.stApp{background:#09111f!important;color:#f8fafc!important;color-scheme:dark!important}
[data-testid="stHeader"],header[data-testid="stHeader"]{background:#09111f!important;color-scheme:dark!important}
[data-baseweb="popover"]>div,[data-baseweb="menu"],[role="listbox"],[role="option"]{background:#111b2c!important;background-color:#111b2c!important;color:#f8fafc!important;color-scheme:dark!important}
[role="option"] *{color:#f8fafc!important;-webkit-text-fill-color:#f8fafc!important}
[role="option"]:hover,[role="option"][aria-selected="true"]{background:#253247!important;background-color:#253247!important}
[data-baseweb="select"]>div,[data-baseweb="select"] input{background:#0e0f13!important;background-color:#0e0f13!important;color:#f8fafc!important;-webkit-text-fill-color:#f8fafc!important;color-scheme:dark!important}
[data-baseweb="select"] svg,[data-baseweb="select"] div[role="button"]{color:#f8fafc!important;fill:#f8fafc!important;background-color:transparent!important}
[data-testid="stPopover"]>div>button,[data-testid="stPopover"] button{background:#172033!important;background-color:#172033!important;color:#f8fafc!important;border-color:#64748b!important;color-scheme:dark!important}
[data-testid="stPopoverBody"],[data-testid="stPopoverBody"]>div,[data-testid="stPopoverBody"] section{background:#111b2c!important;background-color:#111b2c!important;color:#f8fafc!important;color-scheme:dark!important}
[data-testid="stPopoverBody"] *{color:#f8fafc!important}
[data-testid="stPopoverBody"] a{color:#60a5fa!important}
[data-testid="stFileUploaderDropzone"],button:disabled,button[disabled],[data-testid="stFormSubmitButton"] button:disabled{background:#172033!important;background-color:#172033!important;color:#cbd5e1!important;-webkit-text-fill-color:#cbd5e1!important;color-scheme:dark!important}
</style>
""", unsafe_allow_html=True)

@st.cache_resource(show_spinner=False)
def initialize_database_schema():
    """Prepare database schema once per Streamlit server process."""
    init_db()
    execute("""
        CREATE TABLE IF NOT EXISTS dashboard_baseline (
            id BIGSERIAL PRIMARY KEY,
            expense_amount NUMERIC(14,2) NOT NULL DEFAULT 7000.00,
            applied_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
            applied_by BIGINT REFERENCES users(id),
            note TEXT
        )
    """)

    execute("""
        INSERT INTO dashboard_baseline(expense_amount, applied_at, note)
        SELECT 7000.00, NOW(), 'Начални разходи за текущата година'
        WHERE NOT EXISTS (
            SELECT 1 FROM dashboard_baseline
        )
    """)
    execute("ALTER TABLE payments ADD COLUMN IF NOT EXISTS provider VARCHAR(50)")
    execute("ALTER TABLE payments ADD COLUMN IF NOT EXISTS provider_transaction_id VARCHAR(150)")
    execute("ALTER TABLE payments ADD COLUMN IF NOT EXISTS external_status VARCHAR(40)")
    execute("""CREATE TABLE IF NOT EXISTS balance_baseline (
        id BIGSERIAL PRIMARY KEY, cash_amount NUMERIC(14,2) NOT NULL, bank_amount NUMERIC(14,2) NOT NULL,
        applied_at TIMESTAMPTZ NOT NULL DEFAULT NOW(), applied_by BIGINT REFERENCES users(id), note TEXT)""")
    execute("ALTER TABLE obligations ADD COLUMN IF NOT EXISTS source_currency VARCHAR(3) NOT NULL DEFAULT 'EUR'")
    execute("ALTER TABLE obligations ADD COLUMN IF NOT EXISTS custom_status VARCHAR(30)")
    execute("ALTER TABLE obligations ADD COLUMN IF NOT EXISTS original_amount NUMERIC(12,2)")
    execute("ALTER TABLE obligations ADD COLUMN IF NOT EXISTS adjustment_reason TEXT")
    execute("ALTER TABLE obligations ADD COLUMN IF NOT EXISTS adjusted_by BIGINT REFERENCES users(id)")
    execute("ALTER TABLE obligations ADD COLUMN IF NOT EXISTS adjusted_at TIMESTAMPTZ")
    execute("ALTER TABLE payments ADD COLUMN IF NOT EXISTS source_currency VARCHAR(3) NOT NULL DEFAULT 'EUR'")
    execute("ALTER TABLE apartments ADD COLUMN IF NOT EXISTS monthly_entrance_fee NUMERIC(12,2)")
    execute("ALTER TABLE apartments ADD COLUMN IF NOT EXISTS admin_note TEXT")
    execute("""CREATE TABLE IF NOT EXISTS obligation_adjustments (
        id BIGSERIAL PRIMARY KEY, obligation_id BIGINT NOT NULL REFERENCES obligations(id) ON DELETE CASCADE,
        old_amount NUMERIC(12,2) NOT NULL, new_amount NUMERIC(12,2) NOT NULL, action VARCHAR(30) NOT NULL,
        reason TEXT NOT NULL, changed_by BIGINT REFERENCES users(id), changed_at TIMESTAMPTZ NOT NULL DEFAULT NOW())""")
    execute("""CREATE TABLE IF NOT EXISTS technical_issues (
        id BIGSERIAL PRIMARY KEY, apartment_id BIGINT NOT NULL REFERENCES apartments(id),
        created_by BIGINT REFERENCES users(id), title VARCHAR(200) NOT NULL, description TEXT NOT NULL,
        category VARCHAR(60) NOT NULL, status VARCHAR(30) NOT NULL DEFAULT 'Нова заявка',
        image_name TEXT, image_data BYTEA, image_mime VARCHAR(100),
        created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(), updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW())""")
    execute("""CREATE TABLE IF NOT EXISTS documents (
        id BIGSERIAL PRIMARY KEY, title VARCHAR(220) NOT NULL, category VARCHAR(80) NOT NULL,
        description TEXT, file_name TEXT NOT NULL, file_data BYTEA NOT NULL, file_mime VARCHAR(140),
        archived BOOLEAN NOT NULL DEFAULT FALSE, is_deleted BOOLEAN NOT NULL DEFAULT FALSE,
        created_by BIGINT REFERENCES users(id), created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        archived_at TIMESTAMPTZ, deleted_at TIMESTAMPTZ)""")
    execute("""CREATE TABLE IF NOT EXISTS parking_spaces (
        id BIGSERIAL PRIMARY KEY, space_number VARCHAR(50) UNIQUE,
        apartment_id BIGINT REFERENCES apartments(id), notes TEXT,
        active BOOLEAN NOT NULL DEFAULT TRUE, created_at TIMESTAMPTZ NOT NULL DEFAULT NOW())""")
    execute("""CREATE TABLE IF NOT EXISTS polls (
        id BIGSERIAL PRIMARY KEY, title VARCHAR(220) NOT NULL, question TEXT NOT NULL, description TEXT,
        starts_at TIMESTAMPTZ NOT NULL, ends_at TIMESTAMPTZ NOT NULL,
        active BOOLEAN NOT NULL DEFAULT TRUE, created_by BIGINT REFERENCES users(id),
        created_at TIMESTAMPTZ NOT NULL DEFAULT NOW())""")
    execute("""CREATE TABLE IF NOT EXISTS poll_options (
        id BIGSERIAL PRIMARY KEY, poll_id BIGINT NOT NULL REFERENCES polls(id) ON DELETE CASCADE,
        option_text VARCHAR(300) NOT NULL, sort_order INTEGER NOT NULL DEFAULT 0)""")
    execute("""CREATE TABLE IF NOT EXISTS poll_attachments (
        id BIGSERIAL PRIMARY KEY, poll_id BIGINT NOT NULL REFERENCES polls(id) ON DELETE CASCADE,
        file_name TEXT NOT NULL, file_data BYTEA NOT NULL, file_mime VARCHAR(140),
        is_image BOOLEAN NOT NULL DEFAULT FALSE, created_at TIMESTAMPTZ NOT NULL DEFAULT NOW())""")
    execute("""CREATE TABLE IF NOT EXISTS poll_votes (
        id BIGSERIAL PRIMARY KEY, poll_id BIGINT NOT NULL REFERENCES polls(id) ON DELETE CASCADE,
        option_id BIGINT NOT NULL REFERENCES poll_options(id) ON DELETE CASCADE,
        apartment_id BIGINT NOT NULL REFERENCES apartments(id), user_id BIGINT REFERENCES users(id),
        created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(), UNIQUE(poll_id,apartment_id))""")
    execute("ALTER TABLE announcements ADD COLUMN IF NOT EXISTS file_name TEXT")
    execute("ALTER TABLE announcements ADD COLUMN IF NOT EXISTS file_data BYTEA")
    execute("ALTER TABLE announcements ADD COLUMN IF NOT EXISTS file_mime VARCHAR(140)")
    execute("CREATE INDEX IF NOT EXISTS idx_technical_issues_status ON technical_issues(status,created_at DESC)")
    execute("ALTER TABLE documents ADD COLUMN IF NOT EXISTS archived BOOLEAN NOT NULL DEFAULT FALSE")
    execute("ALTER TABLE documents ADD COLUMN IF NOT EXISTS is_deleted BOOLEAN NOT NULL DEFAULT FALSE")
    execute("ALTER TABLE documents ADD COLUMN IF NOT EXISTS archived_at TIMESTAMPTZ")
    execute("ALTER TABLE documents ADD COLUMN IF NOT EXISTS deleted_at TIMESTAMPTZ")
    execute("CREATE INDEX IF NOT EXISTS idx_documents_archive ON documents(archived,is_deleted,created_at DESC)")
    execute("ALTER TABLE poll_votes ADD COLUMN IF NOT EXISTS proof_type VARCHAR(20) NOT NULL DEFAULT 'none'")
    execute("ALTER TABLE poll_votes ADD COLUMN IF NOT EXISTS video_name TEXT")
    execute("ALTER TABLE poll_votes ADD COLUMN IF NOT EXISTS video_data BYTEA")
    execute("ALTER TABLE poll_votes ADD COLUMN IF NOT EXISTS video_mime VARCHAR(100)")
    execute("ALTER TABLE poll_votes ADD COLUMN IF NOT EXISTS paper_signed BOOLEAN NOT NULL DEFAULT FALSE")
    execute("ALTER TABLE poll_votes ADD COLUMN IF NOT EXISTS paper_signed_at TIMESTAMPTZ")
    execute("ALTER TABLE poll_votes ADD COLUMN IF NOT EXISTS paper_signed_by BIGINT REFERENCES users(id)")
    execute("ALTER TABLE poll_votes ADD COLUMN IF NOT EXISTS signature_data BYTEA")
    execute("ALTER TABLE poll_votes ADD COLUMN IF NOT EXISTS signature_mime VARCHAR(50)")
    execute("ALTER TABLE poll_votes ADD COLUMN IF NOT EXISTS signature_signed_at TIMESTAMPTZ")
    execute("CREATE INDEX IF NOT EXISTS idx_poll_votes_proof ON poll_votes(poll_id,proof_type,paper_signed)")
    execute("CREATE INDEX IF NOT EXISTS idx_polls_period ON polls(starts_at,ends_at)")
    execute("""CREATE TABLE IF NOT EXISTS app_notifications (
        id BIGSERIAL PRIMARY KEY,
        audience VARCHAR(20) NOT NULL,
        notification_type VARCHAR(40) NOT NULL,
        title VARCHAR(220) NOT NULL,
        message TEXT,
        target_page VARCHAR(80),
        source_id BIGINT,
        created_by BIGINT REFERENCES users(id),
        created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    )""")
    execute("""CREATE TABLE IF NOT EXISTS app_notification_reads (
        notification_id BIGINT NOT NULL REFERENCES app_notifications(id) ON DELETE CASCADE,
        user_id BIGINT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
        read_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        PRIMARY KEY(notification_id,user_id)
    )""")
    execute("""CREATE TABLE IF NOT EXISTS bank_payment_notices (
        id BIGSERIAL PRIMARY KEY,
        apartment_id BIGINT NOT NULL REFERENCES apartments(id),
        user_id BIGINT NOT NULL REFERENCES users(id),
        fee_type VARCHAR(30) NOT NULL,
        status VARCHAR(20) NOT NULL DEFAULT 'pending',
        created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        resolved_at TIMESTAMPTZ
    )""")
    execute("ALTER TABLE bank_payment_notices ADD COLUMN IF NOT EXISTS obligation_ids BIGINT[]")
    execute("ALTER TABLE bank_payment_notices ADD COLUMN IF NOT EXISTS proof_name TEXT")
    execute("ALTER TABLE bank_payment_notices ADD COLUMN IF NOT EXISTS proof_data BYTEA")
    execute("ALTER TABLE bank_payment_notices ADD COLUMN IF NOT EXISTS proof_mime VARCHAR(120)")
    execute("""CREATE TABLE IF NOT EXISTS parking_ev_reports (
        id BIGSERIAL PRIMARY KEY,
        apartment_id BIGINT NOT NULL REFERENCES apartments(id),
        user_id BIGINT NOT NULL REFERENCES users(id),
        year INTEGER NOT NULL CHECK(year BETWEEN 2024 AND 2040),
        month INTEGER NOT NULL CHECK(month BETWEEN 1 AND 12),
        kwh NUMERIC(12,3) NOT NULL CHECK(kwh >= 0),
        amount NUMERIC(12,2) NOT NULL CHECK(amount >= 0),
        status VARCHAR(20) NOT NULL DEFAULT 'reported',
        proof_name TEXT, proof_data BYTEA, proof_mime VARCHAR(120),
        submitted_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        bank_declared_at TIMESTAMPTZ,
        confirmed_at TIMESTAMPTZ,
        confirmed_by BIGINT REFERENCES users(id),
        UNIQUE(apartment_id,year,month)
    )""")
    execute("CREATE INDEX IF NOT EXISTS idx_parking_ev_status ON parking_ev_reports(status,submitted_at DESC)")
    execute("ALTER TABLE parking_ev_reports ADD COLUMN IF NOT EXISTS payment_id BIGINT REFERENCES payments(id)")
    execute("ALTER TABLE parking_ev_reports ADD COLUMN IF NOT EXISTS consumption_name TEXT")
    execute("ALTER TABLE parking_ev_reports ADD COLUMN IF NOT EXISTS consumption_data BYTEA")
    execute("ALTER TABLE parking_ev_reports ADD COLUMN IF NOT EXISTS consumption_mime VARCHAR(120)")
    execute("CREATE UNIQUE INDEX IF NOT EXISTS idx_parking_ev_payment ON parking_ev_reports(payment_id) WHERE payment_id IS NOT NULL")
    execute("""CREATE TABLE IF NOT EXISTS parking_ev_access (
        user_id BIGINT PRIMARY KEY REFERENCES users(id) ON DELETE CASCADE,
        active BOOLEAN NOT NULL DEFAULT FALSE,
        updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        updated_by BIGINT REFERENCES users(id)
    )""")
    execute("""INSERT INTO parking_ev_access(user_id,active)
        SELECT u.id,TRUE FROM users u JOIN apartments a ON a.id=u.apartment_id
        WHERE (LOWER(TRIM(u.email))='hristo.mitsev900@gmail.com' AND TRIM(a.apartment_number::text)='8')
           OR (LOWER(TRIM(u.email))='georgipyaramov@gmail.com' AND TRIM(a.apartment_number::text)='38')
        ON CONFLICT(user_id) DO NOTHING""")
    execute("CREATE INDEX IF NOT EXISTS idx_bank_notices_apartment ON bank_payment_notices(apartment_id,fee_type,status)")
    execute("""CREATE TABLE IF NOT EXISTS building_login_sessions (
        id BIGSERIAL PRIMARY KEY,
        user_id BIGINT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
        token_hash TEXT NOT NULL UNIQUE,
        last_seen TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    )""")
    execute("CREATE INDEX IF NOT EXISTS idx_building_sessions_lookup ON building_login_sessions(token_hash,last_seen)")
    execute("CREATE INDEX IF NOT EXISTS idx_app_notifications_audience ON app_notifications(audience,created_at DESC)")
    # 30-day retention: notification/message history and announcements are removed automatically.
    execute("DELETE FROM app_notifications WHERE created_at < NOW() - INTERVAL '30 days'")
    execute("DELETE FROM announcements WHERE created_at < NOW() - INTERVAL '30 days'")
    execute("""CREATE TABLE IF NOT EXISTS push_subscriptions (
        id BIGSERIAL PRIMARY KEY,
        user_id BIGINT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
        endpoint TEXT NOT NULL UNIQUE,
        p256dh TEXT NOT NULL,
        auth TEXT NOT NULL,
        user_agent TEXT,
        active BOOLEAN NOT NULL DEFAULT TRUE,
        created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    )""")
    execute("CREATE INDEX IF NOT EXISTS idx_building_push_user ON push_subscriptions(user_id,active)")
    execute("""CREATE TABLE IF NOT EXISTS push_config_state (
        id SMALLINT PRIMARY KEY DEFAULT 1,
        public_key_fingerprint TEXT NOT NULL,
        updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    )""")
    execute("""CREATE TABLE IF NOT EXISTS building_visual_settings (
        id SMALLINT PRIMARY KEY DEFAULT 1,
        effect VARCHAR(20) NOT NULL DEFAULT 'off',
        updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    )""")
    execute("INSERT INTO building_visual_settings(id,effect) VALUES(1,'off') ON CONFLICT(id) DO NOTHING")
    return True


try:
    initialize_database_schema()
except Exception as exc:
    st.error(str(exc))
    st.stop()


def create_app_notification(audience, notification_type, title, message, target_page, source_id=None, created_by=None):
    notification = execute("""
        INSERT INTO app_notifications(
            audience,notification_type,title,message,target_page,source_id,created_by
        ) VALUES(%s,%s,%s,%s,%s,%s,%s)
        RETURNING id
    """, (audience,notification_type,title,message,target_page,source_id,created_by), True)
    send_audience_push(audience, title, message or "")
    return notification
def browser_push_ready():
    return bool(VAPID_PUBLIC_KEY and VAPID_PRIVATE_KEY and VAPID_SUBJECT)
def vapid_private_key_shape_ok():
    try:
        padding = "=" * ((4 - len(VAPID_PRIVATE_KEY) % 4) % 4)
        return len(base64.urlsafe_b64decode(VAPID_PRIVATE_KEY + padding)) == 32
    except Exception:
        return False
def deactivate_subscriptions_from_old_vapid_key():
    if not browser_push_ready(): return
    fingerprint = hashlib.sha256(VAPID_PUBLIC_KEY.encode("utf-8")).hexdigest()
    old = fetch_one("SELECT public_key_fingerprint FROM push_config_state WHERE id=1")
    if old and old.get("public_key_fingerprint") != fingerprint:
        execute("UPDATE push_subscriptions SET active=FALSE,updated_at=NOW() WHERE active")
    execute("""INSERT INTO push_config_state(id,public_key_fingerprint,updated_at) VALUES(1,%s,NOW())
        ON CONFLICT(id) DO UPDATE SET public_key_fingerprint=EXCLUDED.public_key_fingerprint,updated_at=NOW()""", (fingerprint,))
def save_push_subscription(user_id, subscription, user_agent=None):
    if not isinstance(subscription, dict): return False
    keys = subscription.get("keys") or {}
    if not subscription.get("endpoint") or not keys.get("p256dh") or not keys.get("auth"): return False
    execute("""INSERT INTO push_subscriptions(user_id,endpoint,p256dh,auth,user_agent,active,updated_at)
        VALUES(%s,%s,%s,%s,%s,TRUE,NOW())
        ON CONFLICT(endpoint) DO UPDATE SET user_id=EXCLUDED.user_id,p256dh=EXCLUDED.p256dh,
        auth=EXCLUDED.auth,user_agent=EXCLUDED.user_agent,active=TRUE,updated_at=NOW()""",
        (user_id,subscription["endpoint"],keys["p256dh"],keys["auth"],user_agent))
    return True
def send_browser_push(user_id, title, body=""):
    if not browser_push_ready() or not user_id or not vapid_private_key_shape_ok(): return 0
    rows = fetch_all("SELECT id,endpoint,p256dh,auth FROM push_subscriptions WHERE user_id=%s AND active", (user_id,))
    payload = json.dumps({"title":title,"body":body or "Имате ново известие от Building.Manager.","url":"/"}, ensure_ascii=False)
    sent = 0
    for row in rows:
        try:
            webpush(subscription_info={"endpoint":row["endpoint"],"keys":{"p256dh":row["p256dh"],"auth":row["auth"]}},
                data=payload,vapid_private_key=VAPID_PRIVATE_KEY,vapid_claims={"sub":VAPID_SUBJECT},ttl=300)
            sent += 1
        except WebPushException as exc:
            response = getattr(exc,"response",None)
            if getattr(response,"status_code",None) in (404,410):
                execute("UPDATE push_subscriptions SET active=FALSE,updated_at=NOW() WHERE id=%s", (row["id"],))
        except Exception:
            pass
    return sent
def push_users_for_audience(audience):
    if audience == "admin":
        return fetch_all("SELECT id FROM users WHERE role='manager' AND account_status='approved'")
    return fetch_all("SELECT id FROM users WHERE role='neighbor' AND account_status='approved'")
def send_audience_push(audience, title, message=""):
    total = 0
    for target in push_users_for_audience(audience):
        total += send_browser_push(target["id"], title, message or "Ново известие в Building.Manager.")
    return total


def notification_bell(user, audience):
    # Камбанката показва само непрочетени известия. Прочетените не се пазят като архив в нея.
    notices = fetch_all("""
        SELECT n.*
        FROM app_notifications n
        WHERE n.audience=%s
          AND NOT EXISTS (
              SELECT 1 FROM app_notification_reads r
              WHERE r.notification_id=n.id AND r.user_id=%s
          )
        ORDER BY n.created_at DESC
        LIMIT 40
    """, (audience,user["id"]))
    unread = len(notices)

    label = f"🔔 {unread}" if unread else "🔔"
    with st.popover(label, use_container_width=True):
        heading = "Административни известия" if audience == "admin" else "Известия"
        st.markdown(f"### {heading}")
        if not notices:
            st.caption("Няма нови известия.")
            return

        icons = {
            "registration":"👤", "technical_issue":"🛠️", "vote":"🗳️",
            "announcement":"📢", "poll":"🗳️"
        }
        for notice in notices:
            icon = icons.get(notice["notification_type"], "🔔")
            st.markdown(f"**🆕 {icon} {notice['title']}**")
            if notice.get("message"):
                st.caption(notice["message"])
            st.caption(notice["created_at"].strftime("%d.%m.%Y %H:%M"))

            if st.button(
                "Прочети", key=f"notice_read_{audience}_{notice['id']}", use_container_width=True
            ):
                execute("""
                    INSERT INTO app_notification_reads(notification_id,user_id)
                    VALUES(%s,%s)
                    ON CONFLICT(notification_id,user_id) DO UPDATE SET read_at=NOW()
                """, (notice["id"],user["id"]))
                rerun()
            st.divider()


def fmt(v): return f"{Decimal(v or 0):,.2f} {CURRENCY}".replace(","," ")
def rerun(): st.rerun()
def method_bg(v): return {"cash":"В брой","bank":"По банка","card_softpos":"Карта / SoftPOS"}.get(v,v)
def payment_status_bg(v): return {"confirmed":"🟢 Платено","pending":"🔴 Неплатено / чака потвърждение","cancelled":"🔴 Отказано","failed":"🔴 Неуспешно"}.get(v,v)
def kind_bg(v): return {"entrance":"Такса вход","fro":"ФРО","old_debt":"Старо задължение"}.get(v,v)
YEARS=list(range(2024,2041))

# Persistent browser login. Token stays in browser localStorage, not in URL.
# Server stores only its hash. Expires after 30 days without activity.
def render_building_holiday_effect():
    setting=fetch_one("SELECT effect FROM building_visual_settings WHERE id=1")
    effect=setting["effect"] if setting else "off"
    symbols={"snow":"❄","march":"🔴⚪","liberation":"🇧🇬","easter":"🐰 🌼 🧺 🐥 🥚"}
    if effect not in symbols:
        return
    # CSS-only, pointer-events disabled, automatically disappears after 10s.
    import html
    symbol=symbols[effect]
    flakes=[]
    for i in range(15):
        x=(i*37+13)%97
        delay=(i*7%19)/10
        duration=5+(i*11%24)/10
        size=17+(i*5%13)
        drift=(-1 if i%2 else 1)*(12+(i*9%40))
        flakes.append(f'<span style="--x:{x}%;--delay:{delay}s;--duration:{duration}s;--size:{size}px;--drift:{drift}px">{html.escape(symbol)}</span>')
    st.markdown("""<style>
    .building-holiday{position:fixed;inset:0;z-index:999;pointer-events:none;overflow:hidden;animation:bh-end 0s 20s forwards}
    .building-holiday span{position:absolute;top:-10vh;left:var(--x);font-size:var(--size);white-space:nowrap;opacity:0;animation:bh-fall var(--duration) linear var(--delay) 2 both}
    @keyframes bh-fall{0%{transform:translate(0,-5vh) rotate(0);opacity:0}15%{opacity:.85}80%{opacity:.8}100%{transform:translate(var(--drift),110vh) rotate(190deg);opacity:0}}
    @keyframes bh-end{to{visibility:hidden}}
    @media(prefers-reduced-motion:reduce){.building-holiday{display:none}}
    </style>""",unsafe_allow_html=True)
    st.markdown('<div class="building-holiday" aria-hidden="true">'+''.join(flakes)+'</div>',unsafe_allow_html=True)


def _building_token_hash(token):
    return hashlib.sha256(token.encode("utf-8")).hexdigest()


def _building_start_remembered_login(user_id):
    token=secrets.token_urlsafe(32)
    execute("INSERT INTO building_login_sessions(user_id,token_hash) VALUES(%s,%s)",(user_id,_building_token_hash(token)))
    st.session_state["building_login_token"]=token


def _building_restore_login(token=None):
    token=token or st.session_state.get("building_login_token")
    if not isinstance(token,str) or not 30<=len(token)<=200:
        return None
    row=fetch_one("""SELECT u.* FROM building_login_sessions s
        JOIN users u ON u.id=s.user_id
        WHERE s.token_hash=%s AND s.last_seen>=NOW()-INTERVAL '30 days'
          AND u.account_status='approved'""",(_building_token_hash(token),))
    if not row:
        st.session_state.pop("building_login_token",None)
        return None
    now=_time.time()
    if now-float(st.session_state.get("building_login_touch",0))>300:
        execute("UPDATE building_login_sessions SET last_seen=NOW() WHERE token_hash=%s",(_building_token_hash(token),))
        st.session_state["building_login_touch"]=now
    st.session_state["building_login_token"]=token
    return dict(row)


def _building_logout():
    # Browser storage must be cleared before the server-side token is revoked.
    st.session_state["building_logout_pending"]=True


def _building_finish_logout():
    token=st.session_state.pop("building_login_token",None)
    if token:
        execute("DELETE FROM building_login_sessions WHERE token_hash=%s",(_building_token_hash(token),))
    st.session_state.pop("building_login_touch",None)
    st.session_state.pop("building_logout_pending",None)
    logout_user()


def _building_browser_token_component():
    component_dir=Path("/tmp/building_manager_persistent_auth_v1")
    component_dir.mkdir(parents=True,exist_ok=True)
    (component_dir/"index.html").write_text('''<!doctype html><html><head><meta charset="utf-8"></head><body style="margin:0;background:transparent"><script>
const KEY="building_manager_remembered_login_v1";
function send(value){window.parent.postMessage({isStreamlitMessage:true,type:"streamlit:setComponentValue",value:value},"*");}
window.addEventListener("message",function(e){
 if(!e.data||e.data.type!=="streamlit:render")return;
 const args=e.data.args||{};
 try{
  if(args.action==="clear"){
    localStorage.removeItem(KEY);
    send({status:"cleared"});
  }else{
    if(args.token && typeof args.token==="string")localStorage.setItem(KEY,args.token);
    send({status:"ready",token:localStorage.getItem(KEY)||null});
  }
 }catch(err){send({status:"unavailable"});}
 window.parent.postMessage({isStreamlitMessage:true,type:"streamlit:setFrameHeight",height:0},"*");
});
window.parent.postMessage({isStreamlitMessage:true,type:"streamlit:componentReady",apiVersion:1},"*");
</script></body></html>''',encoding="utf-8")
    return components.declare_component("building_manager_persistent_auth_v1",path=str(component_dir))

_building_browser_auth=_building_browser_token_component()

def login_page():
    banner_candidates = [
        Path("assets/Twilight Luxury Residences with Crescent Moon.jpg"),
        Path("Twilight Luxury Residences with Crescent Moon.jpg"),
    ]
    banner = next((path for path in banner_candidates if path.exists()), None)
    if banner:
        st.image(str(banner), use_container_width=True)
    st.markdown("## Управление на етажна собственост")
    a,b=st.tabs(["Вход","Регистрация за справка"])
    with a:
        with st.form("login"):
            email=st.text_input("Имейл").strip().lower(); pw=st.text_input("Парола",type="password")
            go=st.form_submit_button("Вход",use_container_width=True)
        if go:
            u=fetch_one("SELECT u.*,a.apartment_number FROM users u LEFT JOIN apartments a ON a.id=u.apartment_id WHERE lower(u.email)=lower(%s)",(email,))
            if u and verify_password(pw,u["password_hash"]):
                if u["account_status"]!="approved": st.warning("Профилът очаква одобрение.")
                else: login_user(dict(u)); _building_start_remembered_login(u["id"]); rerun()
            else: st.error("Невалиден имейл или парола.")
    with b:
        apts=fetch_all("SELECT id,apartment_number FROM apartments WHERE active ORDER BY apartment_number")
        amap={str(x["apartment_number"]):x["id"] for x in apts}
        with st.form("register"):
            apt=st.selectbox("Апартамент / обект",list(amap) or ["Няма обекти"])
            c1,c2=st.columns(2); first=c1.text_input("Име"); last=c2.text_input("Фамилия")
            email=st.text_input("Имейл").strip().lower(); phone=st.text_input("Телефон")
            pw=st.text_input("Парола",type="password",placeholder="Минимум 9 символа"); pw2=st.text_input("Повтори паролата",type="password")
            reg=st.form_submit_button("Изпрати регистрация",use_container_width=True)
        if reg:
            if not amap or not all([first,last,email,pw]) or pw!=pw2 or len(pw)<9: st.error("Провери данните и паролата.")
            else:
                try:
                    new_user = execute("INSERT INTO users(email,password_hash,first_name,last_name,phone,role,apartment_id,account_status) VALUES(%s,%s,%s,%s,%s,'neighbor',%s,'pending') RETURNING id",(email,hash_password(pw),first,last,phone,amap[apt]),True)
                    create_app_notification(
                        "admin", "registration", f"Нова регистрация за обект {apt}",
                        f"{first.strip()} {last.strip()} · {email}", "Регистрации",
                        new_user["id"], new_user["id"]
                    )
                    st.success("Регистрацията е изпратена.")
                except Exception: st.error("Имейлът вече е използван.")

def payment_rows(apartment_id, year):
    create_year_obligations(apartment_id, int(year))

    apartment = fetch_one("""
        SELECT adult_residents, monthly_entrance_fee
        FROM apartments
        WHERE id = %s
    """, (apartment_id,))

    if apartment:
        entrance_fee = (
            Decimal(apartment["monthly_entrance_fee"])
            if apartment.get("monthly_entrance_fee") is not None
            else Decimal(apartment["adult_residents"] or 0) * Decimal("6.00")
        )

        execute("""
            UPDATE obligations o
            SET amount = %s
            WHERE o.apartment_id = %s
              AND o.year = %s
              AND o.fee_type = 'entrance'
              AND o.custom_status IS DISTINCT FROM 'force_majeure'
              AND COALESCE(
                    (
                        SELECT SUM(pa.amount)
                        FROM payment_allocations pa
                        JOIN payments p ON p.id = pa.payment_id
                        WHERE pa.obligation_id = o.id
                          AND p.status = 'confirmed'
                    ),
                    0
                  ) = 0
        """, (entrance_fee, apartment_id, int(year)))

    return obligation_rows(apartment_id, int(year))

def bank_notice_statuses(apartment_id):
    notices=fetch_all("""SELECT obligation_ids FROM bank_payment_notices
        WHERE apartment_id=%s AND status='pending'""",(apartment_id,))
    return {int(oid) for r in notices for oid in (r.get("obligation_ids") or [])}

def apartment_ledger(
    apartment_id,
    year,
    editable=False,
    key="ledger",
    rows=None
):
    if rows is None:
        rows = payment_rows(apartment_id, year)

    data = []
    bank_pending = bank_notice_statuses(apartment_id)

    for r in rows:
        paid = Decimal(r["paid"])
        left = max(
            Decimal("0"),
            Decimal(r["amount"]) - paid
        )

        custom_status = str(r.get("custom_status") or "")

        if custom_status == "force_majeure":
            display_status = "🔵 Друг / форсмажор"
        elif left <= 0:
            display_status = "🟢 Платено"
        elif int(r["id"]) in bank_pending:
            display_status = "🟠 В изчакване (по банка)"
        elif paid > 0:
            display_status = "🟠 Частично"
        else:
            display_status = "🔴 Неплатено"

        data.append({
            "Плати": False,
            "Вид": kind_bg(r["fee_type"]),
            "Месец": MONTHS.get(
                r["month"],
                "Еднократно"
            ),
            "Година": r["year"],
            "Валута": (
                r.get("source_currency")
                or (
                    "BGN"
                    if int(r["year"]) < 2026
                    else "EUR"
                )
            ),
            "Начислено": float(r["amount"]),
            "Платено": float(paid),
            "Остатък": float(left),
            "Статус": display_status,
            "_id": r["id"],
            "_fee_type": r["fee_type"],
        })

    df = pd.DataFrame(data)

    if df.empty:
        st.info("Няма задължения.")
        return [], Decimal("0")

    column_config = {
        "Плати": st.column_config.CheckboxColumn(
            "Плати"
        ),
        "Начислено": st.column_config.NumberColumn(
            format="%.2f"
        ),
        "Платено": st.column_config.NumberColumn(
            format="%.2f"
        ),
        "Остатък": st.column_config.NumberColumn(
            format="%.2f"
        ),
    }

    disabled_columns = [
        "Вид",
        "Месец",
        "Година",
        "Валута",
        "Начислено",
        "Платено",
        "Остатък",
        "Статус",
    ]

    selected = []

    def render_ledger_group(
        group_df,
        editor_key,
        group_title=None
    ):
        if group_df.empty:
            return

        if group_title:
            st.markdown(
                f"""
                <div style="
                    margin: 10px 0 6px 0;
                    color: #93c5fd;
                    font-size: 0.80rem;
                    font-weight: 800;
                    letter-spacing: 0.06em;
                    text-transform: uppercase;
                ">
                    {group_title}
                </div>
                """,
                unsafe_allow_html=True
            )

        visible_df = group_df.drop(
            columns=["_id", "_fee_type"]
        ).reset_index(drop=True)

        if editable:
            edited_df = st.data_editor(
                visible_df,
                use_container_width=True,
                hide_index=True,
                disabled=disabled_columns,
                column_config=column_config,
                key=editor_key,
            )

            source_df = group_df.reset_index(drop=True)

            for index, edited_row in edited_df.iterrows():
                if (
                    bool(edited_row["Плати"])
                    and Decimal(
                        str(edited_row["Остатък"])
                    ) > 0
                ):
                    selected.append({
                        "id": int(
                            source_df.iloc[index]["_id"]
                        ),
                        "amount": Decimal(
                            str(edited_row["Остатък"])
                        ),
                        "label": (
                            f"{edited_row['Вид']} "
                            f"{edited_row['Месец']} "
                            f"{edited_row['Година']}"
                        ),
                    })

        else:
            visible_df = visible_df.drop(
                columns=["Плати"]
            )

            st.dataframe(
                visible_df,
                use_container_width=True,
                hide_index=True,
            )

    # Старите задължения, ако има такива
    old_debt_df = df[
        df["_fee_type"] == "old_debt"
    ].copy()

    # Месечна такса вход
    entrance_df = df[
        df["_fee_type"] == "entrance"
    ].copy()

    # Фонд ремонт и обновяване
    fro_df = df[
        df["_fee_type"] == "fro"
    ].copy()

    # Други бъдещи видове задължения
    known_types = [
        "old_debt",
        "entrance",
        "fro",
    ]

    other_df = df[
        ~df["_fee_type"].isin(known_types)
    ].copy()

    if not old_debt_df.empty:
        render_ledger_group(
            old_debt_df,
            f"{key}_old_debt",
            "Стари задължения",
        )

    if not entrance_df.empty:
        render_ledger_group(
            entrance_df,
            f"{key}_entrance",
            "Такса вход",
        )

    # Цветен разделител непосредствено преди ФРО
    if not entrance_df.empty and not fro_df.empty:
        st.markdown(
            """
            <div style="
                width: 100%;
                height: 3px;
                margin: 12px 0 10px 0;
                border-radius: 999px;
                background: linear-gradient(
                    90deg,
                    #dc2626 0%,
                    #ef4444 45%,
                    rgba(239,68,68,0.20) 100%
                );
                box-shadow: 0 0 10px
                    rgba(239,68,68,0.28);
            "></div>
            """,
            unsafe_allow_html=True
        )

    if not fro_df.empty:
        render_ledger_group(
            fro_df,
            f"{key}_fro",
            "ФРО",
        )

    if not other_df.empty:
        st.markdown(
            """
            <div style="
                width: 100%;
                height: 1px;
                margin: 12px 0 10px 0;
                background: rgba(148,163,184,0.30);
            "></div>
            """,
            unsafe_allow_html=True
        )

        render_ledger_group(
            other_df,
            f"{key}_other",
            "Други задължения",
        )

    if editable:
        total_selected = sum(
            (
                item["amount"]
                for item in selected
            ),
            Decimal("0")
        )

        return selected, total_selected

    total_remaining = sum(
        (
            Decimal(str(value))
            for value in df["Остатък"]
        ),
        Decimal("0")
    )

    return [], total_remaining


def selected_currency_for_year(year):
    return "BGN" if int(year) < 2026 else "EUR"


def record_payment_with_currency(apartment_id, selected, method, user_id, note, currency, status="confirmed"):
    number=create_payment(apartment_id,selected,method,user_id,status,note)
    execute("UPDATE payments SET source_currency=%s WHERE payment_number=%s",(currency,number))
    return number


def force_majeure_adjustment(user, apartment_id, year, rows):
    if user.get("role") != "manager": return
    st.divider(); st.subheader("⚙️ Друг статус / форсмажорна корекция")
    st.caption("Променя само избраното задължение. Не създава приход или разход и не променя касовото салдо.")
    row_map={}
    for row in rows:
        paid=Decimal(row["paid"]); amount=Decimal(row["amount"]); remaining=max(Decimal("0"),amount-paid)
        state="ПЛАТЕНО" if remaining==0 else "ЧАСТИЧНО" if paid>0 else "НЕПЛАТЕНО"
        adjusted=" · ДРУГ" if row.get("custom_status")=="force_majeure" else ""
        label=f"{state}{adjusted} · {kind_bg(row['fee_type'])} · {MONTHS.get(row['month'],'Еднократно')} {row['year']} · {amount:.2f} {row.get('source_currency') or 'EUR'}"
        row_map[label]={"row":row,"paid":paid,"amount":amount}
    if not row_map: st.info("Няма задължения за корекция."); return
    selected_label=st.selectbox("Избери задължение",list(row_map),key=f"fm_obligation_{apartment_id}_{year}")
    item=row_map[selected_label]; row=item["row"]; paid=item["paid"]; current=item["amount"]
    is_adjusted=row.get("custom_status")=="force_majeure"
    actions=["Без промяна","Друг / форсмажор"]
    if is_adjusted and row.get("original_amount") is not None: actions.append("Върни първоначалната сума")
    action=st.selectbox("Действие",actions,key=f"fm_action_{row['id']}")
    if action=="Без промяна": return
    if action=="Върни първоначалната сума":
        original=Decimal(row["original_amount"])
        if original < paid:
            st.error(f"Първоначалната сума {original:.2f} е под вече платеното {paid:.2f}. Възстановяването е блокирано."); return
        reason=st.text_input("Причина за възстановяване",key=f"restore_reason_{row['id']}")
        confirm=st.checkbox("Потвърждавам възстановяването",key=f"restore_confirm_{row['id']}")
        if st.button("Върни първоначалната сума",disabled=not(reason.strip() and confirm),key=f"restore_btn_{row['id']}"):
            execute("INSERT INTO obligation_adjustments(obligation_id,old_amount,new_amount,action,reason,changed_by) VALUES(%s,%s,%s,'restore',%s,%s)",(row["id"],current,original,reason.strip(),user["id"]))
            execute("UPDATE obligations SET amount=%s,custom_status=NULL,adjustment_reason=NULL,adjusted_by=%s,adjusted_at=NOW() WHERE id=%s",(original,user["id"],row["id"]))
            audit(user["id"],"restore_obligation_amount","obligation",row["id"],f"{current}->{original}; {reason}"); st.success("Първоначалната сума е възстановена."); rerun()
        return
    st.warning("Използвай само при решение, освобождаване, индивидуална договорка или допълнително начисление.")
    with st.form(f"fm_form_{row['id']}"):
        new_amount=st.number_input("Нова начислена сума",min_value=float(paid),max_value=100000.0,value=float(current),step=0.01,format="%.2f")
        reason=st.text_area("Задължително основание",placeholder="Решение, форсмажор, освобождаване или допълнително начисление")
        confirm=st.checkbox("Потвърждавам корекцията")
        save=st.form_submit_button("Запази корекцията",use_container_width=True)
    if save:
        corrected=Decimal(str(new_amount)).quantize(Decimal("0.01"))
        if not reason.strip(): st.error("Въведи основание."); return
        if not confirm: st.error("Потвърди корекцията."); return
        original=Decimal(row["original_amount"]) if row.get("original_amount") is not None else current
        execute("INSERT INTO obligation_adjustments(obligation_id,old_amount,new_amount,action,reason,changed_by) VALUES(%s,%s,%s,'force_majeure',%s,%s)",(row["id"],current,corrected,reason.strip(),user["id"]))
        execute("""UPDATE obligations SET amount=%s,original_amount=COALESCE(original_amount,%s),custom_status='force_majeure',adjustment_reason=%s,adjusted_by=%s,adjusted_at=NOW() WHERE id=%s""",(corrected,original,reason.strip(),user["id"],row["id"]))
        audit(user["id"],"force_majeure_adjustment","obligation",row["id"],f"{current}->{corrected}; {reason}")
        st.success(f"Корекцията е записана: {current:.2f} → {corrected:.2f}."); rerun()

def cashier_page(user):
    st.title("💳 Каса")
    apts=fetch_all("SELECT id,apartment_number,property_type,adult_residents,annual_fro,monthly_entrance_fee FROM apartments WHERE active ORDER BY apartment_number")
    amap={f"{a['apartment_number']} · {a['property_type']}":a for a in apts}
    if not amap: st.warning("Няма добавени обекти."); return
    selected_name=st.selectbox("Апартамент / обект",list(amap)); apt=amap[selected_name]
    default_year=YEARS.index(date.today().year) if date.today().year in YEARS else 0
    year=st.selectbox("Година",YEARS,index=default_year)
    rows=payment_rows(apt["id"],year); paid=sum(Decimal(x["paid"]) for x in rows); due=sum(max(Decimal("0"),Decimal(x["amount"])-Decimal(x["paid"])) for x in rows)
    c1,c2,c3,c4=st.columns(4); c1.metric("Обект",apt["apartment_number"]); c2.metric("Пълнолетни",apt["adult_residents"]); c3.metric("Платено",fmt(paid)); c4.metric("Остава",fmt(due))
    st.subheader("Финансов картон")
    selected,total=apartment_ledger(apt["id"],year,True,f"ledger_{apt['id']}_{year}",rows=rows)
    force_majeure_adjustment(user,apt["id"],year,rows)
    currency=selected_currency_for_year(year)
    st.divider(); c1,c2=st.columns([2,1]); c1.write(f"**Избрани позиции: {len(selected)}**"); c2.metric("Обща сума",f"{total:,.2f} {currency}".replace(","," "))
    note=st.text_input("Бележка / номер на платежно")
    b1,b2,b3=st.columns(3)
    if b1.button("💵 В брой",use_container_width=True,disabled=not selected): record_payment_with_currency(apt["id"],selected,"cash",user["id"],note,currency); st.success("Плащането е записано."); rerun()
    if b2.button("🏦 По банка",use_container_width=True,disabled=not selected):
        record_payment_with_currency(apt["id"],selected,"bank",user["id"],note,currency)
        selected_ids=[int(r["id"]) for r in selected]
        fee_rows=fetch_all("SELECT DISTINCT fee_type FROM obligations WHERE id=ANY(%s)",(selected_ids,))
        fee_types={r["fee_type"] for r in fee_rows}
        for fee_type in fee_types:
            notices=fetch_all("SELECT id,obligation_ids FROM bank_payment_notices WHERE apartment_id=%s AND fee_type=%s AND status='pending'",(apt["id"],fee_type))
            for notice in notices:
                pending_ids=set(notice.get("obligation_ids") or [])
                if pending_ids and pending_ids.issubset(set(selected_ids)):
                    execute("UPDATE bank_payment_notices SET status='confirmed',resolved_at=NOW() WHERE id=%s",(notice["id"],))
        st.success("Плащането е записано."); rerun()
    if b3.button("💳 Карта / NFC",use_container_width=True,disabled=not selected):
        if currency != "EUR": st.error("Картово плащане е разрешено само за EUR задължения."); return
        num=record_payment_with_currency(apt["id"],selected,"card_softpos",user["id"],note or "SoftPOS",currency,"pending")
        p=fetch_one("SELECT id FROM payments WHERE payment_number=%s",(num,)); execute("UPDATE payments SET provider='mypos_glass',external_status='initiated' WHERE id=%s",(p["id"],))
        st.session_state.softpos={"id":p["id"],"number":num,"amount":str(total)}; rerun()
    pending=st.session_state.get("softpos")
    if pending:
        st.warning(f"SoftPOS операция **{pending['number']}**, сума **{fmt(pending['amount'])}**. Потвърди само след успешно плащане в myPOS Glass.")
        template=os.getenv("MYPOS_GLASS_DEEP_LINK_TEMPLATE","")
        if template:
            url=template.replace("{amount}",quote(pending["amount"])).replace("{reference}",quote(pending["number"])).replace("{currency}","EUR")
            st.link_button("Отвори myPOS Glass",url,use_container_width=True)
        else: st.info("Стартирай сумата ръчно в myPOS Glass. Автоматичният бутон се активира след добавяне на одобрения deep-link шаблон в Render.")
        ref=st.text_input("Референция от успешната картова транзакция")
        x,y=st.columns(2)
        if x.button("✅ Потвърди успешно плащане",disabled=not ref.strip(),use_container_width=True):
            execute("UPDATE payments SET status='confirmed',payment_date=CURRENT_DATE,confirmed_by=%s,confirmed_at=NOW(),provider_transaction_id=%s,external_status='approved' WHERE id=%s AND status='pending'",(user["id"],ref.strip(),pending["id"])); audit(user["id"],"confirm_softpos","payment",pending["id"],ref); st.session_state.pop("softpos",None); rerun()
        if y.button("Откажи операцията",use_container_width=True): execute("UPDATE payments SET status='cancelled',external_status='cancelled' WHERE id=%s",(pending["id"],)); st.session_state.pop("softpos",None); rerun()
    st.subheader("Последни плащания")
    hist=fetch_all("SELECT payment_date AS дата,payment_number AS номер,amount AS сума,payment_method AS метод,status AS статус,note AS бележка FROM payments WHERE apartment_id=%s ORDER BY created_at DESC LIMIT 20",(apt["id"],))
    st.dataframe([{**dict(x),"метод":method_bg(x["метод"]),"статус":payment_status_bg(x["статус"])} for x in hist],use_container_width=True,hide_index=True)

def report_page(user):
    st.title("📊 Отчет")
    base=fetch_one("SELECT * FROM balance_baseline ORDER BY applied_at DESC LIMIT 1")
    if not base:
        st.warning("Началните салда още не са приложени от Админ панел → Исторически статус.")
        base={"cash_amount":Decimal("0"),"bank_amount":Decimal("0"),"applied_at":date.today()}
    cash_in=fetch_one("SELECT COALESCE(SUM(amount),0) total FROM payments WHERE status='confirmed' AND payment_method='cash' AND source_currency='EUR' AND created_at>%s",(base["applied_at"],))["total"]
    bank_in=fetch_one("SELECT COALESCE(SUM(amount),0) total FROM payments WHERE status='confirmed' AND payment_method IN ('bank','card_softpos') AND source_currency='EUR' AND created_at>%s",(base["applied_at"],))["total"]
    cash_out=fetch_one("SELECT COALESCE(SUM(amount),0) total FROM expenses WHERE source='cash' AND created_at>%s",(base["applied_at"],))["total"]
    bank_out=fetch_one("SELECT COALESCE(SUM(amount),0) total FROM expenses WHERE source='bank' AND created_at>%s",(base["applied_at"],))["total"]
    cash_balance = (
        Decimal(base["cash_amount"])
        + Decimal(cash_in)
        - Decimal(cash_out)
        - Decimal("553.00")
    )
    bank_balance=Decimal(base["bank_amount"])+Decimal(bank_in)-Decimal(bank_out)
    c1,c2,c3=st.columns(3); c1.metric("Каса в брой",fmt(cash_balance)); c2.metric("Каса банка",fmt(bank_balance)); c3.metric("Всичко",fmt(cash_balance+bank_balance))
    st.caption(f"Начално салдо: в брой {fmt(base['cash_amount'])}, банка {fmt(base['bank_amount'])}. След него отчетът добавя новите постъпления и изважда новите разходи.")
    st.subheader("Поток на постъпления и разходи")
    payments=fetch_all("""SELECT p.created_at AS дата,'Приход' AS поток,a.apartment_number AS обект,p.payment_number AS документ,
        p.amount AS сума,p.source_currency AS валута,CASE p.payment_method WHEN 'cash' THEN 'В брой' WHEN 'bank' THEN 'По банка' ELSE 'Карта / SoftPOS' END AS начин,
        CASE p.status WHEN 'confirmed' THEN '🟢 Платено' WHEN 'pending' THEN '🔴 Неплатено / чака' ELSE '🔴 Отказано' END AS статус
        FROM payments p JOIN apartments a ON a.id=p.apartment_id WHERE p.created_at>%s""",(base["applied_at"],))
    expenses=fetch_all("""SELECT created_at AS дата,'Разход' AS поток,category AS обект,COALESCE(description,'') AS документ,
        -amount AS сума,'EUR' AS валута,CASE source WHEN 'cash' THEN 'В брой' ELSE 'По банка' END AS начин,'Разход' AS статус
        FROM expenses WHERE created_at>%s""",(base["applied_at"],))
    flow=[dict(x) for x in payments]+[dict(x) for x in expenses]; flow.sort(key=lambda x:x["дата"],reverse=True)
    st.dataframe(
        flow,
        use_container_width=True,
        hide_index=True
    )

    # ==================================================
    # НЕПЛАТЕНИ ЗАДЪЛЖЕНИЯ
    # ==================================================

    unpaid_rows = fetch_all("""
        SELECT
            a.apartment_number AS "Обект",
            o.fee_type AS "_fee_type",
            o.year AS "Година",
            o.month AS "_month",
            o.amount AS "Начислено",
            COALESCE(
                SUM(
                    CASE
                        WHEN p.status = 'confirmed'
                        THEN pa.amount
                        ELSE 0
                    END
                ),
                0
            ) AS "Платено",
            o.source_currency AS "Валута",
            o.custom_status AS "_custom_status"
        FROM obligations o

        JOIN apartments a
            ON a.id = o.apartment_id

        LEFT JOIN payment_allocations pa
            ON pa.obligation_id = o.id

        LEFT JOIN payments p
            ON p.id = pa.payment_id

        WHERE a.active = TRUE

        GROUP BY
            o.id,
            a.apartment_number,
            o.fee_type,
            o.year,
            o.month,
            o.amount,
            o.source_currency,
            o.custom_status

        HAVING
            o.amount -
            COALESCE(
                SUM(
                    CASE
                        WHEN p.status = 'confirmed'
                        THEN pa.amount
                        ELSE 0
                    END
                ),
                0
            ) > 0

        ORDER BY
            CASE
                WHEN a.apartment_number ~ '^[0-9]+$'
                THEN a.apartment_number::INTEGER
                ELSE 999999
            END,
            a.apartment_number,
            o.year,
            o.month,
            o.fee_type
    """)

    unpaid_detail = []

    for row in unpaid_rows:

        fee_type = row["_fee_type"]

        fee_name = {
            "entrance": "Такса вход",
            "fro": "ФРО",
            "old_debt": "Старо задължение",
        }.get(
            fee_type,
            fee_type
        )

        month_number = int(row["_month"] or 0)

        month_name = (
            MONTHS.get(month_number, "Еднократно")
            if month_number
            else "Еднократно"
        )

        charged = Decimal(row["Начислено"] or 0)
        paid = Decimal(row["Платено"] or 0)

        remaining = max(
            Decimal("0"),
            charged - paid
        )

        if paid > 0:
            status = "🟠 Частично"
        else:
            status = "🔴 Неплатено"

        unpaid_detail.append({
            "Обект": row["Обект"],
            "Вид": fee_name,
            "Месец": month_name,
            "Година": row["Година"],
            "Начислено": float(charged),
            "Платено": float(paid),
            "Остатък": float(remaining),
            "Валута": row["Валута"],
            "Статус": status,
        })

    unpaid_df = pd.DataFrame(unpaid_detail)

    # ==================================================
    # ОБОБЩЕНИЕ ПО АПАРТАМЕНТ
    # ==================================================

    st.divider()
    st.subheader("🔴 Неплатени задължения")

    if unpaid_df.empty:

        st.success(
            "В момента няма неплатени задължения."
        )

        unpaid_summary = pd.DataFrame()

    else:

        summary_rows = []

        for (obj, currency), group in unpaid_df.groupby(
            ["Обект", "Валута"],
            dropna=False
        ):

            entrance_due = group.loc[
                group["Вид"] == "Такса вход",
                "Остатък"
            ].sum()

            fro_due = group.loc[
                group["Вид"] == "ФРО",
                "Остатък"
            ].sum()

            old_due = group.loc[
                group["Вид"] == "Старо задължение",
                "Остатък"
            ].sum()

            total_due = group["Остатък"].sum()

            summary_rows.append({
                "Обект": obj,
                "Такса вход": round(
                    float(entrance_due),
                    2
                ),
                "ФРО": round(
                    float(fro_due),
                    2
                ),
                "Стари задължения": round(
                    float(old_due),
                    2
                ),
                "Общо неплатено": round(
                    float(total_due),
                    2
                ),
                "Валута": currency,
            })

        unpaid_summary = pd.DataFrame(
            summary_rows
        )

        # Най-големите задължения най-отгоре
        unpaid_summary = unpaid_summary.sort_values(
            by="Общо неплатено",
            ascending=False
        )

        c1, c2 = st.columns(2)

        c1.metric(
            "Обекти със задължения",
            unpaid_summary["Обект"].nunique()
        )

        c2.metric(
            "Неплатени позиции",
            len(unpaid_df)
        )

        st.dataframe(
            unpaid_summary,
            use_container_width=True,
            hide_index=True,
            column_config={
                "Такса вход":
                    st.column_config.NumberColumn(
                        format="%.2f"
                    ),
                "ФРО":
                    st.column_config.NumberColumn(
                        format="%.2f"
                    ),
                "Стари задължения":
                    st.column_config.NumberColumn(
                        format="%.2f"
                    ),
                "Общо неплатено":
                    st.column_config.NumberColumn(
                        format="%.2f"
                    ),
            }
        )

        with st.expander(
            "Покажи подробно по месеци"
        ):
            st.dataframe(
                unpaid_df,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "Начислено":
                        st.column_config.NumberColumn(
                            format="%.2f"
                        ),
                    "Платено":
                        st.column_config.NumberColumn(
                            format="%.2f"
                        ),
                    "Остатък":
                        st.column_config.NumberColumn(
                            format="%.2f"
                        ),
                }
            )

    # ==================================================
    # EXCEL EXPORT
    # ==================================================

    export_df = pd.DataFrame(flow).copy()

    if "дата" in export_df.columns:
        export_df["дата"] = pd.to_datetime(
            export_df["дата"],
            errors="coerce",
            utc=True
        ).dt.tz_localize(None)

    out = io.BytesIO()

    with pd.ExcelWriter(
        out,
        engine="openpyxl"
    ) as writer:

        # Sheet 1 - движения
        export_df.to_excel(
            writer,
            sheet_name="Движения",
            index=False
        )

        # Sheet 2 - обобщено
        if not unpaid_summary.empty:
            unpaid_summary.to_excel(
                writer,
                sheet_name="Неплатени - Общо",
                index=False
            )

        # Sheet 3 - подробно
        if not unpaid_df.empty:
            unpaid_df.to_excel(
                writer,
                sheet_name="Неплатени - Подробно",
                index=False
            )

        # По-удобен визуален Excel
        for sheet_name, worksheet in writer.sheets.items():

            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = (
                worksheet.dimensions
            )

            for cell in worksheet[1]:
                cell.font = cell.font.copy(
                    bold=True
                )

            for column_cells in worksheet.columns:

                max_length = 0
                column_letter = (
                    column_cells[0].column_letter
                )

                for cell in column_cells:

                    if cell.value is not None:
                        max_length = max(
                            max_length,
                            len(str(cell.value))
                        )

                worksheet.column_dimensions[
                    column_letter
                ].width = min(
                    max_length + 3,
                    35
                )

    st.download_button(
        "📥 Изтегли пълен отчет",
        data=out.getvalue(),
        file_name=(
            f"building_report_"
            f"{date.today()}.xlsx"
        ),
        mime=(
            "application/"
            "vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        ),
        use_container_width=True
    )

def expenses_page(user):
    st.title("Разходи")
    # Наличност каса за съседите

    base = fetch_one("""
        SELECT *
        FROM balance_baseline
        ORDER BY applied_at DESC
        LIMIT 1
    """)

    if base:

        cash_in = fetch_one("""
            SELECT COALESCE(SUM(amount),0) total
            FROM payments
            WHERE status='confirmed'
              AND payment_method='cash'
              AND source_currency='EUR'
              AND created_at > %s
        """,(base["applied_at"],))["total"]

        bank_in = fetch_one("""
            SELECT COALESCE(SUM(amount),0) total
            FROM payments
            WHERE status='confirmed'
              AND payment_method IN ('bank','card_softpos')
              AND source_currency='EUR'
              AND created_at > %s
        """,(base["applied_at"],))["total"]

        cash_out = fetch_one("""
            SELECT COALESCE(SUM(amount),0) total
            FROM expenses
            WHERE source='cash'
              AND created_at > %s
        """,(base["applied_at"],))["total"]

        bank_out = fetch_one("""
            SELECT COALESCE(SUM(amount),0) total
            FROM expenses
            WHERE source='bank'
              AND created_at > %s
        """,(base["applied_at"],))["total"]

        cash_balance = (
            Decimal(base["cash_amount"])
            + Decimal(cash_in)
            - Decimal(cash_out)
        )

        bank_balance = (
            Decimal(base["bank_amount"])
            + Decimal(bank_in)
            - Decimal(bank_out)
        )

        total_balance = cash_balance + bank_balance

        st.metric(
            "💶 Наличност Каса",
            fmt(total_balance)
        )

        st.caption(
            "Актуална наличност на етажната собственост."
        )

    st.divider()    
    if user["role"] in ("manager","cashier"):
        cats=[x["category"] for x in fetch_all("SELECT DISTINCT category FROM expenses ORDER BY category")]
        defaults=["Електроенергия","Асансьор","Почистване","Интернет","Банкови такси","Домоуправител","Касиер","Ремонт","Консумативи","Гараж","Други"]
        with st.form("expense"):
            d=st.date_input("Дата",date.today()); cat=st.selectbox("Категория",list(dict.fromkeys(defaults+cats))); amount=st.number_input("Сума (€)",0.0,100000.0,0.0,.01); source=st.radio("Начин",["В брой","По банка"],horizontal=True); desc=st.text_area("Описание"); save=st.form_submit_button("Добави разход")
        if save and amount>0: execute("INSERT INTO expenses(expense_date,category,amount,source,description,created_by) VALUES(%s,%s,%s,%s,%s,%s)",(d,cat,amount,"cash" if source=="В брой" else "bank",desc,user["id"])); rerun()
    rows=fetch_all("SELECT expense_date AS дата,category AS категория,amount AS сума,CASE source WHEN 'cash' THEN 'В брой' ELSE 'По банка' END AS начин,description AS описание FROM expenses ORDER BY expense_date DESC,id DESC")
    st.dataframe(rows,use_container_width=True,hide_index=True)
def _set_neighbor_page(page_name):
    st.session_state.neighbor_page = page_name


def neighbor_main_navigation(user):
    """Точно два native Streamlit бутона на ред без URL презареждане."""
    if "neighbor_page" not in st.session_state:
        st.session_state.neighbor_page = "Моите задължения"

    apartment_label = ""
    if user.get("apartment_id"):
        apartment = fetch_one("SELECT apartment_number FROM apartments WHERE id=%s", (user["apartment_id"],))
        if apartment and apartment.get("apartment_number") is not None:
            apartment_label = f" · ап. {apartment['apartment_number']}"

    nav_items = [
        ("Моите задължения", f"🏠 Задължения{apartment_label}"),
        ("Архив", "🗂️ Архив"),
        ("Разходи", "💶 Разходи"),
        ("Технически проблем", "🛠️ Проблем"),
        ("Обяви", "📢 Обяви"),
        ("Документи", "📁 Документи"),
        ("Електронно гласуване", "🗳️ Вот"),
        ("Паркоместа", "🅿️ Паркинг"),
    ]

    st.markdown('<div class="customer-nav-label">Бърз достъп</div>', unsafe_allow_html=True)

    with st.container(key="neighbor_nav_area"):
        for row_start in range(0, len(nav_items), 2):
            left, right = st.columns(2, gap="small")
            pair = nav_items[row_start:row_start + 2]
            for column, item in zip((left, right), pair):
                page_name, label = item
                with column:
                    st.button(
                        label,
                        key=f"neighbor_nav_{page_name}",
                        type="primary" if st.session_state.neighbor_page == page_name else "secondary",
                        use_container_width=True,
                        on_click=_set_neighbor_page,
                        args=(page_name,),
                    )

    st.divider()

def payment_proof(upload):
    if upload is None: return None,None,None
    data=upload.getvalue()
    mime={"pdf":"application/pdf","png":"image/png","jpg":"image/jpeg","jpeg":"image/jpeg"}.get(upload.name.rsplit(".",1)[-1].lower())
    if not mime or len(data)>5*1024*1024:
        raise ValueError("Разрешени са PDF/JPG/PNG до 5 MB.")
    if mime=="application/pdf" and not data.startswith(b"%PDF-"):
        raise ValueError("Невалиден PDF файл.")
    if mime=="image/png" and not data.startswith(b"\x89PNG"):
        raise ValueError("Невалиден PNG файл.")
    if mime=="image/jpeg" and not data.startswith(b"\xff\xd8"):
        raise ValueError("Невалиден JPG файл.")
    return upload.name,data,mime
def ev_allowed(user):
    if user.get("role")!="neighbor" or user.get("account_status")!="approved" or not user.get("apartment_id"):
        return False
    access=fetch_one("SELECT active FROM parking_ev_access WHERE user_id=%s",(user["id"],))
    return bool(access and access["active"])
@st.dialog("🏦 Плащане по банка")
def neighbor_bank_payment_info(user):
    selected=st.session_state.get("neighbor_bank_selected",[])
    if not selected:
        st.warning("Първо маркирайте месеците или задълженията, които искате да платите.")
        return
    ids=[int(r["id"]) for r in selected]
    obligation_rows=fetch_all("SELECT id,fee_type FROM obligations WHERE apartment_id=%s AND id=ANY(%s)",(user["apartment_id"],ids))
    valid_ids={int(r["id"]) for r in obligation_rows}
    if len(valid_ids)!=len(set(ids)):
        st.error("Избраните задължения не са валидни за този апартамент.")
        return
    kinds={r["fee_type"] for r in obligation_rows}
    if not kinds.issubset({"entrance","fro"}):
        st.warning("Банковото заявяване е достъпно за такса ВХОД и ФРО.")
        return
    amount=sum((Decimal(str(r["amount"])) for r in selected),Decimal("0"))
    st.write(f"**Избрани позиции:** {len(ids)} · **Общо:** {amount:.2f}")
    st.markdown("**IBAN:** `BG13UBBS80021041494650`")
    st.markdown("**Получател:** ЕТ. СОБ П.ВЛАДИГЕРОВ 74")
    st.warning("**В ПОЯСНЕНИЕ ЗАДЪЛЖИТЕЛНО посочете НОМЕРА НА АПАРТАМЕНТА и дали сумата е за ВХОД или ФРО!**")
    proof=st.file_uploader("Платежно извлечение (незадължително)",type=["pdf","png","jpg","jpeg"],key="neighbor_bank_proof")
    if st.button("✅ Потвърди",type="primary",use_container_width=True,key="neighbor_bank_continue"):
        try:
            proof_name,proof_data,proof_mime=payment_proof(proof)
        except ValueError as exc:
            st.error(str(exc)); return
        apartment=fetch_one("SELECT apartment_number FROM apartments WHERE id=%s",(user["apartment_id"],))
        apt_num=apartment["apartment_number"] if apartment else user["apartment_id"]
        for fee_type in sorted(kinds):
            fee_ids=[int(r["id"]) for r in obligation_rows if r["fee_type"]==fee_type]
            existing=fetch_one("SELECT id,obligation_ids FROM bank_payment_notices WHERE apartment_id=%s AND fee_type=%s AND status='pending' ORDER BY id DESC LIMIT 1",(user["apartment_id"],fee_type))
            if existing:
                combined=sorted(set(existing.get("obligation_ids") or []) | set(fee_ids))
                execute("UPDATE bank_payment_notices SET obligation_ids=%s,proof_name=COALESCE(%s,proof_name),proof_data=COALESCE(%s,proof_data),proof_mime=COALESCE(%s,proof_mime) WHERE id=%s",(combined,proof_name,proof_data,proof_mime,existing["id"]))
            else:
                execute("INSERT INTO bank_payment_notices(apartment_id,user_id,fee_type,obligation_ids,proof_name,proof_data,proof_mime) VALUES(%s,%s,%s,%s,%s,%s,%s)",(user["apartment_id"],user["id"],fee_type,fee_ids,proof_name,proof_data,proof_mime))
            fee_label="ВХОД" if fee_type=="entrance" else "ФРО"
            create_app_notification("admin","bank_payment","Заявено плащане по банка",f"Апартамент {apt_num}: {fee_label}, {len(fee_ids)} позиции. Очаква проверка на превода.","Плащания",user["apartment_id"],user["id"])
        st.session_state["neighbor_bank_info_confirmed"]=True
        st.rerun()

def neighbor_page(user):
    st.title("Моите задължения")
    st.caption("🔄 За по-добра визуализация на таблицата завъртете телефона хоризонтално.")
    if not user.get("apartment_id"): st.info("Профилът не е свързан с обект."); return
    default_year=YEARS.index(date.today().year) if date.today().year in YEARS else 0
    year=st.selectbox("Година",YEARS,index=default_year)
    selected_bank_rows, selected_bank_total=apartment_ledger(user["apartment_id"],year,True,key="neighbor_bank_ledger")
    st.session_state["neighbor_bank_selected"] = selected_bank_rows
    if selected_bank_rows:
        st.info(f"Избрани задължения: {len(selected_bank_rows)} · Общо: {selected_bank_total:.2f}")
    st.divider()
    if st.button("🏦 Плащане по банка", key="neighbor_bank_payment", use_container_width=True,disabled=not selected_bank_rows):
        st.session_state["neighbor_bank_info_confirmed"] = False
        neighbor_bank_payment_info(user)
    if st.session_state.pop("neighbor_bank_info_confirmed", False):
        st.info("Заявката е в изчакване. След потвърждение на банковия превод от администратора плащането ще бъде отразено в системата.")

def neighbor_archive(user):
    st.title("Архив")
    rows=fetch_all("SELECT payment_date AS дата,payment_number AS номер,amount AS сума,payment_method AS метод,status AS статус,note AS бележка FROM payments WHERE apartment_id=%s AND status='confirmed' ORDER BY payment_date DESC",(user["apartment_id"],)) if user.get("apartment_id") else []
    st.dataframe([{**dict(x),"метод":method_bg(x["метод"]),"статус":payment_status_bg(x["статус"])} for x in rows],use_container_width=True,hide_index=True)



MAX_UPLOAD_BYTES = 15 * 1024 * 1024
MAX_VOTE_VIDEO_BYTES = 12 * 1024 * 1024


def safe_vote_video(upload):
    """Validate a short vote-confirmation video without re-encoding it."""
    if not upload:
        return None, None, None
    data = upload.getvalue()
    mime = upload.type or "application/octet-stream"
    allowed = ("video/mp4", "video/webm", "video/quicktime")
    if mime not in allowed:
        raise ValueError("Разрешени са MP4, WEBM и MOV видео файлове.")
    if len(data) > MAX_VOTE_VIDEO_BYTES:
        raise ValueError("Видеото е по-голямо от 12 MB. Запишете кратък клип до 10 секунди.")
    return upload.name, data, mime


def safe_upload(upload, allowed_prefixes=None):
    if not upload: return None, None, None
    data=upload.getvalue()
    if len(data)>MAX_UPLOAD_BYTES: raise ValueError("Файлът е по-голям от 15 MB.")
    mime=upload.type or "application/octet-stream"
    if allowed_prefixes and not any(mime.startswith(prefix) for prefix in allowed_prefixes):
        raise ValueError("Неподдържан тип файл.")
    return upload.name,data,mime


def safe_image(upload):
    if not upload: return None,None,None
    raw=upload.getvalue()
    if len(raw)>MAX_UPLOAD_BYTES: raise ValueError("Снимката е по-голяма от 15 MB.")
    im=Image.open(io.BytesIO(raw)).convert("RGB")
    im.thumbnail((1600,1200))
    out=io.BytesIO(); im.save(out,"WEBP",quality=82,method=6)
    return getattr(upload,"name","camera.webp"),out.getvalue(),"image/webp"


def technical_issues_page(user):
    st.title("🛠️ Технически проблем")
    if not user.get("apartment_id"):
        st.info("Профилът не е свързан с апартамент или обект."); return
    use_camera=st.checkbox("Използвай камера",key="issue_use_camera")
    source=st.camera_input("Направете снимка",key="issue_camera") if use_camera else st.file_uploader("Качване от файл",type=["png","jpg","jpeg","webp"],key="issue_file")
    with st.form("technical_issue_form"):
        title=st.text_input("Заглавие")
        description=st.text_area("Описание")
        category=st.selectbox("Категория",["Осветление","Асансьор","Врата/достъп","ВиК","Електро","Почистване","Друг проблем"])
        submit=st.form_submit_button("Изпрати сигнал",use_container_width=True)
    if submit:
        if not title.strip() or not description.strip(): st.error("Заглавието и описанието са задължителни.")
        else:
            try: name,data,mime=safe_image(source)
            except Exception as exc: st.error(str(exc)); return
            issue = execute("""INSERT INTO technical_issues(apartment_id,created_by,title,description,category,image_name,image_data,image_mime)
                VALUES(%s,%s,%s,%s,%s,%s,%s,%s) RETURNING id""",(user["apartment_id"],user["id"],title.strip(),description.strip(),category,name,data,mime),True)
            apt_info = fetch_one("SELECT apartment_number FROM apartments WHERE id=%s",(user["apartment_id"],))
            create_app_notification(
                "admin", "technical_issue", f"Нов технически сигнал от ап. {apt_info['apartment_number']}",
                f"{category} · {title.strip()}", "Технически проблеми", issue["id"], user["id"]
            )
            audit(user["id"],"create_technical_issue","technical_issue",issue["id"],title.strip())
            st.success("Сигналът е изпратен."); rerun()
    st.subheader("Моите сигнали")
    issues=fetch_all("SELECT * FROM technical_issues WHERE apartment_id=%s ORDER BY created_at DESC",(user["apartment_id"],))
    if not issues: st.info("Все още няма подадени сигнали.")
    for issue in issues:
        icon={"Нова заявка":"🔴","В процес":"🟠","Решена":"🟢"}.get(issue["status"],"🔵")
        with st.expander(f"{icon} {issue['status']} · {issue['title']} · {issue['created_at']:%d.%m.%Y}"):
            st.write(f"**Категория:** {issue['category']}"); st.write(issue["description"])
            if issue["image_data"]: st.image(bytes(issue["image_data"]),width=520)


def announcements_page():
    st.title("📢 Обяви")
    rows=fetch_all("""SELECT * FROM announcements WHERE active
        AND (starts_on IS NULL OR starts_on<=CURRENT_DATE)
        AND (ends_on IS NULL OR ends_on>=CURRENT_DATE) ORDER BY created_at DESC""")
    if not rows: st.info("Няма активни обяви.")
    for row in rows:
        with st.container(border=True):
            if row["image_data"]: st.image(bytes(row["image_data"]),use_container_width=True)
            st.subheader(row["title"]); st.write(row["body"] or "")
            st.caption(f"Публикувано: {(row['starts_on'] or row['created_at'].date()):%d.%m.%Y}")
            if row.get("file_data"):
                st.download_button("Изтегли прикачения файл",bytes(row["file_data"]),row["file_name"] or "attachment",row["file_mime"] or "application/octet-stream",key=f"ann_download_{row['id']}")


def parking_page(user):
    st.title("Паркоместа · електромобили")
    if not ev_allowed(user):
        st.info("Заключено. Администраторът може да активира достъпа ви до отчетите за зарядна енергия.")
        return
    apt=fetch_one("SELECT apartment_number FROM apartments WHERE id=%s",(user["apartment_id"],))
    st.caption(f"Апартамент {apt['apartment_number']} · обща разпределителна мрежа")
    today=date.today(); previous_month=12 if today.month==1 else today.month-1
    previous_year=today.year-1 if today.month==1 else today.year
    with st.form("ev_report_form"):
        c1,c2=st.columns(2)
        year=c1.selectbox("Година",YEARS,index=YEARS.index(previous_year))
        month=c2.selectbox("Месец",list(range(1,13)),index=previous_month-1,format_func=lambda x:MONTHS.get(x,str(x)))
        kwh=st.number_input("Консумирана електроенергия (kWh)",min_value=0.0,max_value=100000.0,step=0.001,format="%.3f")
        amount=st.number_input("Дължима сума (€)",min_value=0.0,max_value=100000.0,step=0.01,format="%.2f")
        consumption_file=st.file_uploader("Снимка или файл от бордовия компютър на автомобила с отчетената консумация (незадължително)",type=["pdf","png","jpg","jpeg"],help="Може да качите снимка на екрана от автомобила или PDF справка за изразходваните kWh. До 5 MB.")
        save=st.form_submit_button("Изпрати отчет към администратора",use_container_width=True)
    if save:
        if (year,month)>(previous_year,previous_month): st.error("Може да се отчита само приключил месец.")
        elif kwh<=0 or amount<=0: st.error("Въведете положителни kWh и сума.")
        else:
            try: consumption_name,consumption_data,consumption_mime=payment_proof(consumption_file)
            except ValueError as exc:
                st.error(str(exc)); return
            existing=fetch_one("SELECT id,status FROM parking_ev_reports WHERE apartment_id=%s AND year=%s AND month=%s",(user["apartment_id"],year,month))
            if existing: st.warning("За този месец вече има отчет. За корекция се обърнете към администратора.")
            else:
                report=execute("""INSERT INTO parking_ev_reports(apartment_id,user_id,year,month,kwh,amount,consumption_name,consumption_data,consumption_mime)
                    VALUES(%s,%s,%s,%s,%s,%s,%s,%s,%s) RETURNING id""",(user["apartment_id"],user["id"],year,month,Decimal(str(kwh)),Decimal(str(amount)),consumption_name,consumption_data,consumption_mime),True)
                create_app_notification("admin","parking_ev","Нов отчет за зарядна енергия",f"Ап. {apt['apartment_number']} · {MONTHS.get(month)} {year} · {kwh:.3f} kWh · {amount:.2f} €","Паркоместа",report["id"],user["id"])
                audit(user["id"],"ev_report","parking_ev_report",report["id"],f"{year}-{month}; {kwh} kWh; {amount} EUR")
                st.success("Отчетът е изпратен."); rerun()
    reports=fetch_all("SELECT id,year,month,kwh,amount,status,proof_name FROM parking_ev_reports WHERE apartment_id=%s ORDER BY year DESC,month DESC",(user["apartment_id"],))
    labels={"reported":"Отчетен · очаква банково плащане","pending":"Плащане заявено · чака администратор","confirmed":"Платено · потвърдено"}
    st.subheader("Моите месечни отчети")
    for row in reports:
        with st.container(border=True):
            st.write(f"**{MONTHS.get(row['month'])} {row['year']}** · {row['kwh']} kWh · {row['amount']:.2f} €")
            st.info(labels.get(row["status"],row["status"]))
            if row["status"]=="reported":
                with st.expander("Заяви плащане по банка"):
                    st.markdown("**IBAN:** `BG13UBBS80021041494650`  \n**Получател:** ЕТ. СОБ П.ВЛАДИГЕРОВ 74")
                    st.warning(f"В основанието посочете апартамент {apt['apartment_number']} и зарядна енергия {MONTHS.get(row['month'])} {row['year']}.")
                    proof=st.file_uploader("Платежно извлечение (незадължително)",type=["pdf","png","jpg","jpeg"],key=f"ev_proof_{row['id']}")
                    if st.button("Потвърждавам, че наредих банковия превод",key=f"ev_bank_{row['id']}"):
                        try: name,data,mime=payment_proof(proof)
                        except ValueError as exc: st.error(str(exc)); continue
                        execute("UPDATE parking_ev_reports SET status='pending',bank_declared_at=NOW(),proof_name=%s,proof_data=%s,proof_mime=%s WHERE id=%s AND apartment_id=%s AND status='reported'",(name,data,mime,row["id"],user["apartment_id"]))
                        create_app_notification("admin","parking_ev","Заявено банково плащане за зарядна енергия",f"Ап. {apt['apartment_number']} · {MONTHS.get(row['month'])} {row['year']} · {row['amount']:.2f} €","Паркоместа",row["id"],user["id"])
                        rerun()
def admin_parking_page(user):
    st.subheader("Зарядна енергия · управление")
    st.caption("Отметките определят кой съсед може да подава отчети. Плащанията се потвърждават след проверка на банковото извлечение.")
    st.markdown("#### Активни участници")
    residents=fetch_all("""SELECT u.id,u.first_name,u.last_name,u.email,a.apartment_number,
        COALESCE(p.active,FALSE) AS active FROM users u
        JOIN apartments a ON a.id=u.apartment_id
        LEFT JOIN parking_ev_access p ON p.user_id=u.id
        WHERE u.role='neighbor' AND u.account_status='approved'
        ORDER BY a.apartment_number,u.last_name,u.first_name""")
    active_count=0
    with st.form("ev_access_form"):
        selections={}
        for resident in residents:
            uid=int(resident["id"])
            enabled=st.checkbox(f"Ап. {resident['apartment_number']} · {resident['first_name']} {resident['last_name']} · {resident['email']}",value=bool(resident['active']),key=f"ev_access_{uid}")
            selections[uid]=enabled
            active_count+=int(enabled)
        if st.form_submit_button("Запази активните съседи",use_container_width=True):
            for uid,enabled in selections.items():
                execute("""INSERT INTO parking_ev_access(user_id,active,updated_by)
                    VALUES(%s,%s,%s) ON CONFLICT(user_id) DO UPDATE
                    SET active=EXCLUDED.active,updated_by=EXCLUDED.updated_by,updated_at=NOW()""",(uid,enabled,user["id"]))
            audit(user["id"],"ev_access_update","parking_ev_access",user["id"],f"active={sum(selections.values())}")
            st.success("Достъпът е обновен."); rerun()
    st.caption(f"Активни участници: {active_count}")
    today=date.today()
    target_year=today.year-1 if today.month==1 else today.year
    target_month=12 if today.month==1 else today.month-1
    st.markdown(f"#### Очаквани отчети · {MONTHS.get(target_month)} {target_year}")
    expected=fetch_all("""SELECT u.first_name,u.last_name,a.apartment_number,r.status,r.kwh,r.amount
        FROM parking_ev_access p JOIN users u ON u.id=p.user_id
        JOIN apartments a ON a.id=u.apartment_id
        LEFT JOIN parking_ev_reports r ON r.user_id=u.id AND r.year=%s AND r.month=%s
        WHERE p.active=TRUE AND u.role='neighbor' AND u.account_status='approved'
        ORDER BY a.apartment_number""",(target_year,target_month))
    if not expected: st.info("Няма активни участници.")
    else:
        for resident in expected:
            status=({"reported":"Отчет подаден · очаква плащане","pending":"Заявено банково плащане","confirmed":"Платено"}.get(resident["status"],"Очаква се отчет"))
            st.write(f"Ап. {resident['apartment_number']} · {resident['first_name']} {resident['last_name']} · **{status}**")
    st.divider()
    rows=fetch_all("""SELECT r.*,a.apartment_number,u.first_name,u.last_name,u.email
        FROM parking_ev_reports r JOIN apartments a ON a.id=r.apartment_id
        JOIN users u ON u.id=r.user_id ORDER BY CASE r.status WHEN 'pending' THEN 0 WHEN 'reported' THEN 1 ELSE 2 END,r.year DESC,r.month DESC""")
    if not rows: st.info("Все още няма подадени отчети.")
    for row in rows:
        with st.expander(f"Ап. {row['apartment_number']} · {row['first_name']} {row['last_name']} · {MONTHS.get(row['month'])} {row['year']} · {row['status']}"):
            st.write(f"**Потребление:** {row['kwh']} kWh · **Сума:** {row['amount']:.2f} €")
            st.write(f"**Имейл:** {row['email']} · **Статус:** {row['status']}")
            if row.get("consumption_data"):
                st.download_button("Изтегли снимката / справката от автомобила",bytes(row["consumption_data"]),row["consumption_name"] or "consumption",row["consumption_mime"] or "application/octet-stream",key=f"ev_consumption_{row['id']}")
            if row.get("proof_data"):
                st.download_button("Изтегли платежното извлечение",bytes(row["proof_data"]),row["proof_name"] or "proof",row["proof_mime"] or "application/octet-stream",key=f"ev_download_{row['id']}")
            if row["status"]=="pending":
                method=st.radio("Къде да постъпи сумата?",["bank","cash"],format_func=lambda x:"Банкова сметка" if x=="bank" else "В брой",horizontal=True,key=f"ev_method_{row['id']}")
                st.caption("Направление: Зарядна енергия / Паркоместа. Сумата ще се включи в Каса само след потвърждение.")
                if st.button("Потвърди и добави прихода",key=f"ev_confirm_{row['id']}",type="primary"):
                    # One database statement makes the ledger entry and status change atomic.
                    # A deterministic payment number prevents duplicate income on retries.
                    result=execute("""WITH source AS (
                        SELECT id,apartment_id,amount,year,month FROM parking_ev_reports
                        WHERE id=%s AND status='pending' AND payment_id IS NULL
                    ), inserted AS (
                        INSERT INTO payments(payment_number,apartment_id,amount,payment_method,status,
                            payment_date,note,created_by,confirmed_by,confirmed_at,source_currency)
                        SELECT 'EV-' || id::text,apartment_id,amount,%s,'confirmed',CURRENT_DATE,
                            'Зарядна енергия / Паркоместа · ' || LPAD(month::text,2,'0') || '/' || year::text,
                            %s,%s,NOW(),'EUR' FROM source
                        ON CONFLICT(payment_number) DO NOTHING RETURNING id,payment_number
                    )
                    UPDATE parking_ev_reports r SET status='confirmed',confirmed_at=NOW(),
                        confirmed_by=%s,payment_id=i.id
                    FROM inserted i WHERE r.id=%s AND i.payment_number='EV-' || r.id::text
                    RETURNING r.id,r.payment_id""",(row["id"],method,user["id"],user["id"],user["id"],row["id"]),True)
                    if result:
                        audit(user["id"],"confirm_ev_income","parking_ev_report",row["id"],f"{row['amount']} EUR; {method}; payment={result['payment_id']}")
                        st.success("Плащането е потвърдено и приходът е добавен в Каса."); rerun()
                    else:
                        st.warning("Не е добавен приход. Проверете дали плащането вече е отчетено.")
            elif row["status"]=="confirmed":
                st.success("Приходът е потвърден и отчетен в Каса.")
    st.divider()
    st.subheader("Месечни такси · подадени банкови известия")
    notices=fetch_all("""SELECT n.id,n.status,n.created_at,n.fee_type,n.proof_name,n.proof_data,n.proof_mime,
        a.apartment_number,u.first_name,u.last_name FROM bank_payment_notices n
        JOIN apartments a ON a.id=n.apartment_id JOIN users u ON u.id=n.user_id
        ORDER BY n.created_at DESC LIMIT 100""")
    for n in notices:
        with st.expander(f"Ап. {n['apartment_number']} · {n['first_name']} {n['last_name']} · {kind_bg(n['fee_type'])} · {n['status']}"):
            if n.get("proof_data"):
                st.download_button("Изтегли платежното извлечение",bytes(n["proof_data"]),n["proof_name"] or "proof",n["proof_mime"] or "application/octet-stream",key=f"monthly_proof_{n['id']}")
            else: st.caption("Няма прикачено извлечение.")
            st.caption("Месечните такси продължават да се потвърждават през Каса → По банка.")
def documents_page():
    st.title("📁 Документи")
    active,archive=st.tabs(["Активни документи","Архив"])
    for tab,archived in ((active,False),(archive,True)):
        with tab:
            rows=fetch_all("SELECT * FROM documents WHERE archived=%s AND is_deleted=FALSE ORDER BY created_at DESC",(archived,))
            if not rows: st.info("Няма документи в тази секция.")
            for row in rows:
                with st.expander(f"{row['category']} · {row['title']}"):
                    st.write(row["description"] or ""); st.caption(f"Качен: {row['created_at']:%d.%m.%Y}")
                    st.download_button("Преглед / Изтегляне",bytes(row["file_data"]),row["file_name"],row["file_mime"] or "application/octet-stream",key=f"doc_download_{row['id']}")


def _signature_component():
    component_dir = Path("/tmp/building_manager_signature_component_v4")
    component_dir.mkdir(parents=True, exist_ok=True)
    index_file = component_dir / "index.html"
    # Always refresh the component source on server start/deploy, avoiding a stale /tmp copy.
    index_file.write_text("""<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1,maximum-scale=1,user-scalable=no"><style>
*{box-sizing:border-box}html,body{margin:0;background:#111b2c;color:#f8fafc;font-family:Arial,sans-serif}.wrap{padding:10px}.hint{font-size:14px;color:#cbd5e1;margin:0 0 8px}.padwrap{background:#fff;border:2px solid #60a5fa;border-radius:12px;overflow:hidden}canvas{display:block;width:100%;height:220px;background:#fff;touch-action:none}.actions{display:flex;gap:8px;margin-top:10px}button{flex:1;min-height:44px;border:0;border-radius:10px;font-weight:700;font-size:15px;touch-action:manipulation}#clear{background:#334155;color:#fff}#save{background:linear-gradient(135deg,#2563eb,#0891b2);color:#fff}.status{height:22px;margin-top:7px;color:#86efac;font-size:13px}</style></head><body><div class="wrap"><p class="hint">Подпишете се с пръст или мишка в бялото поле.</p><div class="padwrap"><canvas id="pad"></canvas></div><div class="actions"><button type="button" id="clear">Изчисти</button><button type="button" id="save">Запази подписа</button></div><div id="status" class="status"></div></div><script>
const canvas=document.getElementById('pad'),ctx=canvas.getContext('2d'),statusEl=document.getElementById('status');let drawing=false,dirty=false,last=null;
function send(type,payload){window.parent.postMessage(Object.assign({isStreamlitMessage:true,type:type},payload||{}),'*')}
function setup(){let rect=canvas.getBoundingClientRect();let ratio=Math.max(window.devicePixelRatio||1,1);canvas.width=Math.max(1,Math.round(rect.width*ratio));canvas.height=Math.round(220*ratio);ctx.setTransform(ratio,0,0,ratio,0,0);ctx.lineWidth=4;ctx.lineCap='round';ctx.lineJoin='round';ctx.strokeStyle='#000000';ctx.fillStyle='#ffffff';ctx.fillRect(0,0,rect.width,220)}
function pos(e){const r=canvas.getBoundingClientRect();return {x:e.clientX-r.left,y:e.clientY-r.top}}
function beginAt(x,y){drawing=true;dirty=true;last={x:x,y:y};ctx.beginPath();ctx.moveTo(x,y);ctx.lineTo(x+.1,y+.1);ctx.stroke();statusEl.textContent=''}
function drawAt(x,y){if(!drawing)return;ctx.lineTo(x,y);ctx.stroke();last={x:x,y:y}}
function stop(){drawing=false;last=null}
// Mouse support for desktop browsers.
canvas.addEventListener('mousedown',e=>{e.preventDefault();const p=pos(e);beginAt(p.x,p.y)});
canvas.addEventListener('mousemove',e=>{if(!drawing)return;e.preventDefault();const p=pos(e);drawAt(p.x,p.y)});
window.addEventListener('mouseup',stop);
// Dedicated touch support for iPhone, Android and older WebView versions.
function touchPos(e){const r=canvas.getBoundingClientRect(),t=e.touches[0]||e.changedTouches[0];return {x:t.clientX-r.left,y:t.clientY-r.top}}
canvas.addEventListener('touchstart',e=>{e.preventDefault();const p=touchPos(e);beginAt(p.x,p.y)},{passive:false});
canvas.addEventListener('touchmove',e=>{e.preventDefault();const p=touchPos(e);drawAt(p.x,p.y)},{passive:false});
canvas.addEventListener('touchend',e=>{e.preventDefault();stop()},{passive:false});
canvas.addEventListener('touchcancel',e=>{e.preventDefault();stop()},{passive:false});
document.getElementById('clear').addEventListener('click',()=>{setup();dirty=false;statusEl.textContent='';send('streamlit:setComponentValue',{value:null})});
document.getElementById('save').addEventListener('click',()=>{if(!dirty){statusEl.style.color='#fca5a5';statusEl.textContent='Първо поставете подпис в полето.';return}statusEl.style.color='#86efac';statusEl.textContent='Подписът е запазен.';send('streamlit:setComponentValue',{value:canvas.toDataURL('image/png')})});
let initialized=false;
function initializePad(){
  const width=canvas.getBoundingClientRect().width;
  if(width<20){requestAnimationFrame(initializePad);return}
  setup();initialized=true;
}
window.addEventListener('message',e=>{
  if(e.data&&e.data.type==='streamlit:render'){
    send('streamlit:setFrameHeight',{height:335});
    if(!initialized)requestAnimationFrame(initializePad);
  }
});
window.addEventListener('load',()=>requestAnimationFrame(initializePad));
if(window.ResizeObserver){new ResizeObserver(()=>{if(!initialized)requestAnimationFrame(initializePad)}).observe(canvas)}
send('streamlit:componentReady',{apiVersion:1});send('streamlit:setFrameHeight',{height:335});requestAnimationFrame(initializePad);
</script></body></html>""", encoding="utf-8")
    return components.declare_component("building_signature_pad_v4", path=str(component_dir))

_signature_pad = _signature_component()

def signature_pad(key):
    return _signature_pad(key=key, default=None)

def voting_page(user):
    st.title("🗳️ Електронно гласуване")
    if not user.get("apartment_id"):
        st.info("Профилът не е свързан с апартамент или обект.")
        return

    polls=fetch_all("SELECT * FROM polls WHERE active AND starts_at<=NOW() AND ends_at>=NOW() ORDER BY ends_at")
    if not polls:
        st.info("Няма активно гласуване.")

    for poll in polls:
        with st.container(border=True):
            st.subheader(poll["title"])
            st.write(f"**{poll['question']}**")
            st.write(poll["description"] or "")
            st.caption(f"Период: {poll['starts_at']:%d.%m.%Y %H:%M} – {poll['ends_at']:%d.%m.%Y %H:%M}")

            for att in fetch_all("SELECT * FROM poll_attachments WHERE poll_id=%s ORDER BY id",(poll["id"],)):
                if att["is_image"]:
                    st.image(bytes(att["file_data"]),width=600)
                st.download_button(
                    f"Изтегли {att['file_name']}",
                    bytes(att["file_data"]),
                    att["file_name"],
                    att["file_mime"] or "application/octet-stream",
                    key=f"poll_attachment_{att['id']}",
                )

            previous=fetch_one("""SELECT pv.option_id,pv.proof_type,pv.paper_signed,
                (pv.video_data IS NOT NULL) AS has_video,
                (pv.signature_data IS NOT NULL) AS has_signature
                FROM poll_votes pv WHERE pv.poll_id=%s AND pv.apartment_id=%s""",
                (poll["id"],user["apartment_id"]))
            options=fetch_all("SELECT * FROM poll_options WHERE poll_id=%s ORDER BY sort_order,id",(poll["id"],))
            option_map={o["option_text"]:o["id"] for o in options}

            if previous:
                chosen=next((o["option_text"] for o in options if o["id"]==previous["option_id"]),"")
                proof = "🎥 Видео" if previous.get("has_video") else "✍️ Електронен подпис" if previous.get("has_signature") else "✍️ Хартиен подпис" if previous.get("paper_signed") else "Очаква доказателство"
                st.success(f"Апартаментът вече е гласувал: {chosen} · {proof}")
            elif options:
                choice=st.radio("Изберете отговор",list(option_map),key=f"poll_choice_{poll['id']}")
                st.markdown("**Потвърждение на гласа**")
                proof_choice=st.radio(
                    "Изберете начин",
                    ["Кратко видео", "Ел. подпис", "Ще подпиша на хартия"],
                    horizontal=True,
                    key=f"poll_proof_{poll['id']}",
                )

                video=None
                if proof_choice == "Кратко видео":
                    st.caption("Запишете клип до 10 секунди, в който казвате номера на апартамента и избрания отговор.")
                    video=st.file_uploader(
                        "Запиши или избери видео",
                        type=["mp4","webm","mov"],
                        key=f"poll_video_{poll['id']}",
                        help="На телефон бутонът позволява избор на заснет видеоклип според браузъра и устройството.",
                    )
                    if video:
                        st.video(video.getvalue())
                elif proof_choice == "Ел. подпис":
                    st.caption("Натиснете бутона, подпишете се с пръст или мишка и запазете подписа.")
                    if st.button("✍️ Отвори поле за електронен подпис",key=f"open_signature_{poll['id']}"):
                        st.session_state[f"show_signature_{poll['id']}"] = True
                    if st.session_state.get(f"show_signature_{poll['id']}"):
                        with st.container(border=True):
                            st.markdown("**Електронен подпис**")
                            signature_value = signature_pad(key=f"signature_pad_{poll['id']}")
                            if signature_value and signature_value.startswith("data:image/png;base64,"):
                                signature_key=f"poll_signature_{poll['id']}"
                                if st.session_state.get(signature_key) != signature_value:
                                    st.session_state[signature_key] = signature_value
                                    st.session_state[f"show_signature_{poll['id']}"] = False
                                    st.toast("Вие потвърдихте електронния подпис.",icon="✅")
                                    rerun()
                            if st.button("Затвори полето",key=f"close_signature_{poll['id']}"):
                                st.session_state[f"show_signature_{poll['id']}"] = False
                                rerun()
                    elif st.session_state.get(f"poll_signature_{poll['id']}"):
                        st.success("✅ Вие потвърдихте електронния подпис.")
                else:
                    st.info("Гласът ще бъде записан, а домоуправителят ще отбележи подписа след подписване на хартиения списък.")

                confirm=st.checkbox(
                    f"Потвърждавам отговора „{choice}“ за този апартамент",
                    key=f"poll_confirm_{poll['id']}",
                )
                disabled = not confirm or (proof_choice == "Кратко видео" and video is None)

                if st.button("Потвърди и подай глас",key=f"poll_vote_{poll['id']}",type="primary",disabled=disabled):
                    try:
                        video_name=video_data=video_mime=None
                        signature_data=signature_mime=None
                        proof_type="paper_pending"
                        if proof_choice == "Кратко видео":
                            video_name,video_data,video_mime=safe_vote_video(video)
                            proof_type="video"
                        elif proof_choice == "Ел. подпис":
                            signature_value=st.session_state.get(f"poll_signature_{poll['id']}","")
                            signature_data=base64.b64decode(signature_value.split(",",1)[1])
                            signature_mime="image/png"
                            proof_type="electronic_signature"
                        vote = execute("""INSERT INTO poll_votes(
                            poll_id,option_id,apartment_id,user_id,proof_type,video_name,video_data,video_mime,signature_data,signature_mime,signature_signed_at
                            ) VALUES(%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,CASE WHEN %s IS NOT NULL THEN NOW() ELSE NULL END) RETURNING id""",
                            (poll["id"],option_map[choice],user["apartment_id"],user["id"],proof_type,video_name,video_data,video_mime,signature_data,signature_mime,signature_data),True)
                        st.session_state.pop(f"poll_signature_{poll['id']}",None)
                        st.session_state.pop(f"show_signature_{poll['id']}",None)
                        apt_info = fetch_one("SELECT apartment_number FROM apartments WHERE id=%s",(user["apartment_id"],))
                        create_app_notification(
                            "admin", "vote", f"Нов глас от ап. {apt_info['apartment_number']}",
                            f"{poll['title']} · Отговор: {choice}", "Гласувания", vote["id"], user["id"]
                        )
                        audit(user["id"],"vote","poll",poll["id"],f"{choice}; proof={proof_type}")
                        st.success("Гласът е записан.")
                        rerun()
                    except ValueError as exc:
                        st.error(str(exc))
                    except Exception:
                        st.warning("Този апартамент вече е гласувал или видеото не можа да бъде записано.")

def admin_technical_tab(user):
    issues=fetch_all("""SELECT ti.*,a.apartment_number FROM technical_issues ti
        JOIN apartments a ON a.id=ti.apartment_id
        ORDER BY CASE ti.status WHEN 'Нова заявка' THEN 1 WHEN 'В процес' THEN 2 ELSE 3 END,ti.created_at DESC""")
    if not issues: st.info("Няма технически сигнали.")
    for issue in issues:
        with st.expander(f"Ап. {issue['apartment_number']} · {issue['status']} · {issue['title']}"):
            st.write(f"**Категория:** {issue['category']}"); st.write(issue["description"])
            if issue["image_data"]: st.image(bytes(issue["image_data"]),width=520)
            statuses=["Нова заявка","В процес","Решена"]
            status=st.selectbox("Статус",statuses,index=statuses.index(issue["status"]) if issue["status"] in statuses else 0,key=f"issue_status_{issue['id']}")
            if st.button("Запази статус",key=f"issue_save_{issue['id']}"):
                execute("UPDATE technical_issues SET status=%s,updated_at=NOW() WHERE id=%s",(status,issue["id"]))
                audit(user["id"],"update_technical_issue","technical_issue",issue["id"],status); rerun()


def admin_announcements_tab(user):
    st.subheader("Нова обява")
    title=st.text_input("Заглавие",key="announcement_title")
    body=st.text_area("Текст",key="announcement_body")
    c1,c2=st.columns(2)
    image=c1.file_uploader("Снимка",type=["png","jpg","jpeg","webp"],key="announcement_image")
    attachment=c2.file_uploader("Файл",key="announcement_file")
    date_col,active_col=st.columns(2)
    published=date_col.date_input("Дата на публикуване",date.today(),key="announcement_date")
    active=active_col.checkbox("Активна",True,key="announcement_active")
    if st.button("Публикувай обявата",type="primary",use_container_width=True):
        if not title.strip(): st.error("Заглавието е задължително.")
        else:
            try:
                _,image_data,image_mime=safe_image(image)
                file_name,file_data,file_mime=safe_upload(attachment)
            except Exception as exc: st.error(str(exc)); return
            announcement = execute("""INSERT INTO announcements(title,body,image_data,image_mime,file_name,file_data,file_mime,active,starts_on,created_by)
                VALUES(%s,%s,%s,%s,%s,%s,%s,%s,%s,%s) RETURNING id""",(title.strip(),body,image_data,image_mime,file_name,file_data,file_mime,active,published,user["id"]),True)
            if active:
                create_app_notification(
                    "neighbor", "announcement", title.strip(), body or "Нова обява",
                    "Обяви", announcement["id"], user["id"]
                )
            audit(user["id"],"create_announcement","announcement",announcement["id"],title.strip()); rerun()
    st.subheader("Всички обяви")
    for row in fetch_all("SELECT id,title,active,starts_on,created_at FROM announcements ORDER BY created_at DESC"):
        c1,c2=st.columns([5,1]); c1.write(f"**{row['title']}** · {'Активна' if row['active'] else 'Неактивна'} · {(row['starts_on'] or row['created_at'].date()):%d.%m.%Y}")
        if c2.button("Вкл./Изкл.",key=f"announcement_toggle_{row['id']}"):
            execute("UPDATE announcements SET active=NOT active WHERE id=%s",(row["id"],)); rerun()


def admin_documents_tab(user):
    st.subheader("Качване на документ")
    with st.form("admin_document_form"):
        title=st.text_input("Заглавие")
        category=st.selectbox("Категория",["Протоколи","Бюджети","Договори","Решения на общото събрание","Други документи"])
        description=st.text_area("Описание")
        upload=st.file_uploader("Документ")
        save=st.form_submit_button("Запази документ",use_container_width=True)
    if save:
        if not title.strip() or not upload: st.error("Заглавието и документът са задължителни.")
        else:
            try: name,data,mime=safe_upload(upload)
            except Exception as exc: st.error(str(exc)); return
            execute("INSERT INTO documents(title,category,description,file_name,file_data,file_mime,created_by) VALUES(%s,%s,%s,%s,%s,%s,%s)",(title.strip(),category,description,name,data,mime,user["id"]))
            audit(user["id"],"upload_document","document",None,title.strip()); rerun()
    active,archive,deleted=st.tabs(["Активни","Архив","Изтрити"])
    for tab,where in ((active,"archived=FALSE AND is_deleted=FALSE"),(archive,"archived=TRUE AND is_deleted=FALSE"),(deleted,"is_deleted=TRUE")):
        with tab:
            for row in fetch_all(f"SELECT * FROM documents WHERE {where} ORDER BY created_at DESC"):
                c1,c2,c3=st.columns([5,1,1]); c1.write(f"**{row['title']}** · {row['category']}")
                if not row["is_deleted"]:
                    if c2.button("Архив/Върни",key=f"document_archive_{row['id']}"):
                        execute("UPDATE documents SET archived=NOT archived,archived_at=CASE WHEN archived THEN NULL ELSE NOW() END WHERE id=%s",(row["id"],)); rerun()
                    if c3.button("Изтрий",key=f"document_delete_{row['id']}"):
                        execute("UPDATE documents SET is_deleted=TRUE,archived=TRUE,deleted_at=NOW() WHERE id=%s",(row["id"],)); audit(user["id"],"soft_delete_document","document",row["id"]); rerun()
                elif c2.button("Възстанови",key=f"document_restore_{row['id']}"):
                    execute("UPDATE documents SET is_deleted=FALSE,deleted_at=NULL WHERE id=%s",(row["id"],)); rerun()


def admin_polls_tab(user):
    st.subheader("Ново гласуване")
    title=st.text_input("Заглавие",key="poll_title")
    question=st.text_input("Въпрос",key="poll_question")
    description=st.text_area("Описание",key="poll_description")
    mode=st.radio("Варианти",["Да / Не","Персонализирани опции"],horizontal=True)
    custom=st.text_area("Персонализирани опции, по една на ред",disabled=mode=="Да / Не",key="poll_custom_options")
    c1,c2=st.columns(2)
    start_date=c1.date_input("Начална дата",date.today(),key="poll_start_date")
    start_time=c1.time_input("Начален час",time(0,0),key="poll_start_time")
    end_date=c2.date_input("Крайна дата",date.today(),key="poll_end_date")
    end_time=c2.time_input("Краен час",time(23,59),key="poll_end_time")
    files=st.file_uploader("Файлове и изображения",accept_multiple_files=True,key="poll_files")
    if st.button("Създай гласуване",type="primary",use_container_width=True):
        options=["Да","Не"] if mode=="Да / Не" else [x.strip() for x in custom.splitlines() if x.strip()]
        starts=datetime.combine(start_date,start_time); ends=datetime.combine(end_date,end_time)
        if not title.strip() or not question.strip() or len(options)<2 or ends<=starts:
            st.error("Попълнете заглавие, въпрос, поне две опции и валиден период.")
        else:
            try:
                attachments=[safe_upload(f) for f in files]
            except Exception as exc: st.error(str(exc)); return
            poll=execute("INSERT INTO polls(title,question,description,starts_at,ends_at,created_by) VALUES(%s,%s,%s,%s,%s,%s) RETURNING id",(title.strip(),question.strip(),description,starts,ends,user["id"]),True)
            for order,option in enumerate(options): execute("INSERT INTO poll_options(poll_id,option_text,sort_order) VALUES(%s,%s,%s)",(poll["id"],option,order))
            for name,data,mime in attachments:
                execute("INSERT INTO poll_attachments(poll_id,file_name,file_data,file_mime,is_image) VALUES(%s,%s,%s,%s,%s)",(poll["id"],name,data,mime,bool(mime and mime.startswith("image/"))))
            create_app_notification(
                "neighbor", "poll", title.strip(), question.strip(),
                "Електронно гласуване", poll["id"], user["id"]
            )
            audit(user["id"],"create_poll","poll",poll["id"],title.strip()); rerun()
    st.subheader("Гласувания и резултати")
    polls=fetch_all("SELECT * FROM polls ORDER BY created_at DESC")
    if not polls: st.info("Няма създадени гласувания.")
    for poll in polls:
        now=datetime.now(poll["ends_at"].tzinfo) if poll["ends_at"].tzinfo else datetime.now()
        state="Активно" if poll["active"] and poll["starts_at"]<=now<=poll["ends_at"] else "Приключило / архив"
        with st.expander(f"{state} · {poll['title']}"):
            total=fetch_one("SELECT COUNT(*) AS count FROM poll_votes WHERE poll_id=%s",(poll["id"],))["count"]
            st.write(f"**{poll['question']}**"); st.caption(f"Гласували апартаменти: {total}")
            results=fetch_all("""SELECT po.option_text,COUNT(pv.id) AS votes FROM poll_options po
                LEFT JOIN poll_votes pv ON pv.option_id=po.id WHERE po.poll_id=%s
                GROUP BY po.id ORDER BY po.sort_order,po.id""",(poll["id"],))
            for result in results:
                percent=(result["votes"]/total*100) if total else 0
                st.write(f"**{result['option_text']}**: {result['votes']} гласа · {percent:.1f}%")
                st.progress(percent/100 if percent else 0)
            vote_details = fetch_all("""
                SELECT
                    a.apartment_number AS "Апартамент",
                    a.property_type AS "Тип обект",
                    CASE
                        WHEN pv.id IS NULL THEN 'Не е гласувал'
                        ELSE 'Гласувал'
                    END AS "Статус",
                    COALESCE(po.option_text, '') AS "Избран отговор",
                    pv.created_at AS "Дата и час",
                    CASE
                        WHEN pv.video_data IS NOT NULL THEN 'Видео'
                        WHEN pv.signature_data IS NOT NULL THEN 'Електронен подпис'
                        WHEN pv.paper_signed = TRUE THEN 'Хартиен подпис'
                        WHEN pv.id IS NOT NULL THEN 'Очаква подпис'
                        ELSE ''
                    END AS "Подпис",
                    pv.id AS "_vote_id",
                    (pv.video_data IS NOT NULL) AS "_has_video",
                    pv.paper_signed AS "_paper_signed",
                    (pv.signature_data IS NOT NULL) AS "_has_signature"
                FROM apartments a
                LEFT JOIN poll_votes pv
                    ON pv.apartment_id = a.id
                   AND pv.poll_id = %s
                LEFT JOIN poll_options po
                    ON po.id = pv.option_id
                WHERE a.active = TRUE
                ORDER BY
                    CASE
                        WHEN a.apartment_number ~ '^[0-9]+$'
                        THEN a.apartment_number::INTEGER
                        ELSE 999999
                    END,
                    a.apartment_number
            """, (poll["id"],))

            st.markdown("#### Доказателства за гласуване")
            voted_rows = [dict(row) for row in vote_details if row.get("_vote_id")]
            if not voted_rows:
                st.info("Все още няма подадени гласове.")
            for vote_row in voted_rows:
                with st.expander(
                    f"Ап. {vote_row['Апартамент']} · {vote_row['Избран отговор']} · {vote_row['Подпис']}"
                ):
                    if vote_row.get("_has_video"):
                        video_row=fetch_one("SELECT video_data,video_mime,video_name FROM poll_votes WHERE id=%s",(vote_row["_vote_id"],))
                        if video_row and video_row.get("video_data"):
                            st.video(bytes(video_row["video_data"]),format=video_row.get("video_mime") or "video/mp4")
                    elif vote_row.get("_has_signature"):
                        signature_row=fetch_one("SELECT signature_data,signature_mime,signature_signed_at FROM poll_votes WHERE id=%s",(vote_row["_vote_id"],))
                        if signature_row and signature_row.get("signature_data"):
                            st.success("Електронният подпис е приложен към гласа.")
                            st.image(bytes(signature_row["signature_data"]),caption="Електронен подпис",width=360)
                            if signature_row.get("signature_signed_at"):
                                st.caption(f"Подписан на: {signature_row['signature_signed_at']:%d.%m.%Y %H:%M}")
                            st.download_button("Изтегли подписа",bytes(signature_row["signature_data"]),f"signature_vote_{vote_row['_vote_id']}.png",signature_row.get("signature_mime") or "image/png",key=f"download_signature_{vote_row['_vote_id']}")
                    elif vote_row.get("_paper_signed"):
                        st.success("Хартиеният подпис е отбелязан като получен.")
                    else:
                        st.warning("Очаква се хартиен подпис.")
                        if st.button("✍️ Отбележи получен подпис",key=f"paper_sign_{poll['id']}_{vote_row['_vote_id']}"):
                            execute("""UPDATE poll_votes SET proof_type='paper',paper_signed=TRUE,
                                paper_signed_at=NOW(),paper_signed_by=%s WHERE id=%s""",(user["id"],vote_row["_vote_id"]))
                            audit(user["id"],"confirm_paper_vote_signature","poll_vote",vote_row["_vote_id"],str(poll["id"]))
                            rerun()

            vote_df = pd.DataFrame(
                [dict(row) for row in vote_details]
            )

            if not vote_df.empty:
                vote_df = vote_df.drop(
                    columns=["_vote_id", "_has_video", "_paper_signed", "_has_signature"],
                    errors="ignore",
                )
            if not vote_df.empty and "Дата и час" in vote_df.columns:
                vote_df["Дата и час"] = pd.to_datetime(
                    vote_df["Дата и час"],
                    errors="coerce",
                    utc=True
                ).dt.tz_localize(None)

            summary_df = pd.DataFrame([
                {
                    "Заглавие": poll["title"],
                    "Въпрос": poll["question"],
                    "Начало": poll["starts_at"],
                    "Край": poll["ends_at"],
                    "Общо гласували": int(total),
                    "Статус на анкетата": state,
                }
            ])

            for column in ["Начало", "Край"]:
                summary_df[column] = pd.to_datetime(
                    summary_df[column],
                    errors="coerce",
                    utc=True
                ).dt.tz_localize(None)

            results_df = pd.DataFrame([
                {
                    "Отговор": result["option_text"],
                    "Брой гласове": int(result["votes"]),
                    "Процент": round(
                        (result["votes"] / total * 100)
                        if total else 0,
                        2
                    ),
                }
                for result in results
            ])

            poll_export = io.BytesIO()

            with pd.ExcelWriter(
                poll_export,
                engine="openpyxl"
            ) as writer:

                summary_df.to_excel(
                    writer,
                    sheet_name="Информация",
                    index=False
                )

                results_df.to_excel(
                    writer,
                    sheet_name="Резултати",
                    index=False
                )

                vote_df.to_excel(
                    writer,
                    sheet_name="Апартаменти",
                    index=False
                )

                for sheet_name in writer.sheets:
                    worksheet = writer.sheets[sheet_name]
                    worksheet.freeze_panes = "A2"

                    for column_cells in worksheet.columns:
                        max_length = 0
                        column_letter = column_cells[0].column_letter

                        for cell in column_cells:
                            if cell.value is not None:
                                max_length = max(
                                    max_length,
                                    len(str(cell.value))
                                )

                        worksheet.column_dimensions[
                            column_letter
                        ].width = min(max_length + 3, 45)

            safe_poll_title = "".join(
                char if char.isalnum() or char in ("-", "_")
                else "_"
                for char in poll["title"]
            )

            st.download_button(
                "📥 Изтегли резултатите от анкетата",
                data=poll_export.getvalue(),
                file_name=f"poll_{poll['id']}_{safe_poll_title}.xlsx",
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                ),
                key=f"poll_export_{poll['id']}",
                use_container_width=True,
            )
            if st.button("Активирай/Деактивирай",key=f"poll_toggle_{poll['id']}"):
                execute("UPDATE polls SET active=NOT active WHERE id=%s",(poll["id"],)); rerun()

def _object_name(value):
    if isinstance(value,float) and value.is_integer(): return str(int(value))
    return str(value).strip()


def _is_object_name(name):
    low=name.lower(); return name.isdigit() and 1<=int(name)<=59 or "офис" in low or low.startswith("пм")


def _number(value):
    if value is None or str(value).strip()=="": return None
    if isinstance(value,(int,float,Decimal)): return Decimal(str(value))
    import re
    m=re.search(r"-?\d+(?:[.,]\d+)?",str(value).replace(" ",""))
    return Decimal(m.group(0).replace(",",".")) if m else None


def apply_historical_snapshot(data,user_id):
    wb=load_workbook(io.BytesIO(data),data_only=True); ws=wb.worksheets[0]
    marker=next((r for r in range(1,ws.max_row+1) if str(ws.cell(r,3).value).strip()=="2026"),None)
    if not marker: raise ValueError("Не е намерен блокът 2026 в първия лист.")
    # The Excel snapshot is authoritative for 2024-2026. Clear old allocations for these years,
    # including test entries, then rebuild statuses exactly from the source.
    adjusted=fetch_one("SELECT COUNT(*) count FROM obligations WHERE year BETWEEN 2024 AND 2026 AND custom_status='force_majeure'")
    if adjusted and adjusted["count"]>0:
        raise ValueError("Има ръчни форсмажорни корекции за 2024–2026. Импортът е блокиран, за да не бъдат изтрити.")
    linked=fetch_all("""SELECT DISTINCT pa.payment_id FROM payment_allocations pa
        JOIN obligations o ON o.id=pa.obligation_id WHERE o.year BETWEEN 2024 AND 2026""")
    execute("DELETE FROM payment_allocations WHERE obligation_id IN (SELECT id FROM obligations WHERE year BETWEEN 2024 AND 2026)")
    for x in linked:
        execute("DELETE FROM payments WHERE id=%s AND NOT EXISTS (SELECT 1 FROM payment_allocations WHERE payment_id=%s)",(x["payment_id"],x["payment_id"]))
    execute("DELETE FROM obligations WHERE year BETWEEN 2024 AND 2026")
    stats={"objects":0,"paid_months":0,"fro_payments":0}
    for year,start_row,end_row in ((2025,2,marker-1),(2026,marker+1,ws.max_row)):
        currency="BGN" if year<2026 else "EUR"
        for row in range(start_row,end_row+1):
            raw=ws.cell(row,3).value
            if raw is None: continue
            name=_object_name(raw)
            if not _is_object_name(name): continue
            apt=fetch_one("SELECT id FROM apartments WHERE lower(apartment_number)=lower(%s)",(name,))
            if not apt:
                typ="Офис" if "офис" in name.lower() else "Паркомясто" if name.lower().startswith("пм") else "Апартамент"
                apt=execute("INSERT INTO apartments(apartment_number,property_type,adult_residents,annual_fro) VALUES(%s,%s,1,0) RETURNING id",(name,typ),True)
            apt_id=apt["id"]; stats["objects"]+=1
            vals=[ws.cell(row,c).value for c in range(4,16)]
            numeric=[_number(v) for v in vals if _number(v) is not None and _number(v)>0]
            default_fee=max(set(numeric),key=numeric.count) if numeric else Decimal("12" if year==2026 else "20")
            for month,cell in enumerate(vals,1):
                n=_number(cell); amount=n if n is not None and n>0 else default_fee
                ob=execute("""INSERT INTO obligations(apartment_id,fee_type,year,month,amount,note,source_currency)
                    VALUES(%s,'entrance',%s,%s,%s,'Исторически статус от Excel',%s)
                    ON CONFLICT(apartment_id,fee_type,year,month) DO UPDATE SET amount=EXCLUDED.amount,note=EXCLUDED.note,source_currency=EXCLUDED.source_currency RETURNING id""",(apt_id,year,month,amount,currency),True)
                filled=cell is not None and str(cell).strip()!=""
                if filled:
                    num=f"HIST-ENT-{year}-{apt_id}-{month}"
                    pay=execute("""INSERT INTO payments(payment_number,apartment_id,amount,payment_method,status,payment_date,note,created_by,confirmed_by,confirmed_at)
                        VALUES(%s,%s,%s,'cash','confirmed',%s,'Исторически платено по Excel',%s,%s,NOW()) RETURNING id""",(num,apt_id,amount,date(year,month,1),user_id,user_id),True)
                    execute("UPDATE payments SET source_currency=%s WHERE id=%s",(currency,pay["id"]))
                    if amount>0: execute("INSERT INTO payment_allocations(payment_id,obligation_id,amount) VALUES(%s,%s,%s)",(pay["id"],ob["id"],amount))
                    stats["paid_months"]+=1
            annual=_number(ws.cell(row,18).value) or Decimal("0"); fro_paid=_number(ws.cell(row,16).value) or Decimal("0")
            if annual>0:
                monthly=(annual/Decimal("12")).quantize(Decimal("0.01")); obs=[]
                for month in range(1,13):
                    amount=annual-monthly*11 if month==12 else monthly
                    ob=execute("""INSERT INTO obligations(apartment_id,fee_type,year,month,amount,note,source_currency)
                        VALUES(%s,'fro',%s,%s,%s,'Исторически ФРО от Excel',%s)
                        ON CONFLICT(apartment_id,fee_type,year,month) DO UPDATE SET amount=EXCLUDED.amount,note=EXCLUDED.note,source_currency=EXCLUDED.source_currency RETURNING id""",(apt_id,year,month,amount,currency),True); obs.append((ob["id"],amount))
                remaining=min(fro_paid,annual)
                if remaining>0:
                    pay=execute("""INSERT INTO payments(payment_number,apartment_id,amount,payment_method,status,payment_date,note,created_by,confirmed_by,confirmed_at)
                        VALUES(%s,%s,%s,'cash','confirmed',%s,'Исторически ФРО по Excel',%s,%s,NOW()) RETURNING id""",(f"HIST-FRO-{year}-{apt_id}",apt_id,remaining,date(year,1,1),user_id,user_id),True)
                    execute("UPDATE payments SET source_currency=%s WHERE id=%s",(currency,pay["id"]))
                    for oid,amount in obs:
                        part=min(amount,remaining)
                        if part>0: execute("INSERT INTO payment_allocations(payment_id,obligation_id,amount) VALUES(%s,%s,%s)",(pay["id"],oid,part)); remaining-=part
                    stats["fro_payments"]+=1
    # 2024: only these remain unpaid; all other 2024 legacy balances are treated as settled.
    entrance={"36":120,"42":240,"45":240,"46":1,"47":1,"48":240,"19":240,"52":120,"29":240,"58":240,"59":240}
    fro={"15":121.80,"20":129.18,"29":127.95,"30":115.65,"35":136.57,"36":125.49,"42":134.00,"49":134.00,"52":170.00,"53":130.00,"58":193.00,"59":215.00}
    execute("DELETE FROM obligations WHERE year=2024 AND note IN ('Старо задължение от Excel','Остатък ФРО 2024')")
    for name,amount in entrance.items():
        apt=fetch_one("SELECT id FROM apartments WHERE lower(apartment_number)=lower(%s)",(name,))
        if apt: execute("INSERT INTO obligations(apartment_id,fee_type,year,month,amount,note,source_currency) VALUES(%s,'old_debt',2024,0,%s,'Старо задължение от Excel','BGN') ON CONFLICT(apartment_id,fee_type,year,month) DO UPDATE SET amount=EXCLUDED.amount,note=EXCLUDED.note,source_currency='BGN'",(apt["id"],amount))
    for name,amount in fro.items():
        apt=fetch_one("SELECT id FROM apartments WHERE lower(apartment_number)=lower(%s)",(name,))
        if apt:
            execute("DELETE FROM obligations WHERE apartment_id=%s AND fee_type='fro' AND year=2024",(apt["id"],))
            execute("INSERT INTO obligations(apartment_id,fee_type,year,month,amount,note,source_currency) VALUES(%s,'fro',2024,0,%s,'Остатък ФРО 2024','BGN')",(apt["id"],amount))
    # Baseline is written after history, so historical rows do not change current cash balances.
    execute("DELETE FROM balance_baseline")
    execute("INSERT INTO balance_baseline(cash_amount,bank_amount,applied_at,applied_by,note) VALUES(2398.13,2096.53,NOW(),%s,'Начални наличности от Excel')",(user_id,))
    audit(user_id,"apply_historical_snapshot","system",None,str(stats)); return stats

def admin_panel(user):
    st.title("Административен панел")
    admin_sections = [
        "Табло", "Апартаменти", "Регистрации", "Роли",
        "Плащания", "Исторически статус", "Експорт",
        "Технически проблеми", "Обяви", "Документи",
        "Гласувания", "Паркоместа", "Празнични ефекти",
    ]
    admin_section = st.selectbox(
        "Административен модул",
        admin_sections,
        key="admin_active_section",
    )
    st.divider()
    if admin_section == "Празнични ефекти":
        st.subheader("🎉 Празнични ефекти")
        choices={"off":"Изключени","snow":"❄️ Коледа: снежинки","march":"🔴⚪ Март: мартеници","liberation":"🇧🇬 3 март: трибагреник","easter":"🐣 Великден: яйца и цветя"}
        saved=fetch_one("SELECT effect FROM building_visual_settings WHERE id=1")
        active=saved["effect"] if saved and saved["effect"] in choices else "off"
        selected=st.selectbox("Избери ефект",list(choices),index=list(choices).index(active),format_func=lambda k:choices[k],key="holiday_effect_select")
        if st.button("💾 Запази ефекта",type="primary"):
            execute("UPDATE building_visual_settings SET effect=%s,updated_at=NOW() WHERE id=1",(selected,))
            st.success("Празничният ефект е запазен за всички профили.")
            rerun()
        st.caption("Ефектът се управлява ръчно, не се включва автоматично по дата.")
    if admin_section == "Табло":
        dashboard_base = fetch_one("""
            SELECT *
            FROM dashboard_baseline
            ORDER BY applied_at DESC
            LIMIT 1
        """)

        if not dashboard_base:
            dashboard_base = {
                "expense_amount": Decimal("7000.00"),
                "applied_at": datetime.now(),
            }

        s = fetch_one("""
            SELECT
                (SELECT COUNT(*)
                 FROM apartments
                 WHERE active) AS a,

                (SELECT COUNT(*)
                 FROM users
                 WHERE account_status = 'pending') AS p,

                (SELECT COALESCE(SUM(amount), 0)
                 FROM payments
                 WHERE status = 'confirmed'
                   AND source_currency = 'EUR') AS income,

                (SELECT COALESCE(SUM(amount), 0)
                 FROM expenses
                 WHERE created_at > %s) AS new_expenses
        """, (dashboard_base["applied_at"],))

        total_income = Decimal(s["income"] or 0)

        total_expenses = (
            Decimal(dashboard_base["expense_amount"] or 0)
            + Decimal(s["new_expenses"] or 0)
        )

        c1, c2, c3, c4 = st.columns(4)

        c1.metric(
            "Обекти",
            s["a"]
        )

        c2.metric(
            "Чакащи",
            s["p"]
        )

        c3.metric(
            "Постъпления",
            fmt(total_income)
        )

        c4.metric(
            "Разходи",
            fmt(total_expenses)
        )

        st.caption(
            "Разходите започват от начална стойност "
            f"{fmt(dashboard_base['expense_amount'])} и към нея "
            "се добавят новите разходи след зануляването."
        )
    if admin_section == "Апартаменти":
        st.subheader("Добавяне на нов обект")
        with st.form("apt"):
            c1,c2,c3=st.columns(3); num=c1.text_input("Номер/обект"); typ=c2.selectbox("Тип",["Апартамент","Офис","Магазин","Гараж","Паркомясто"]); floor=c3.text_input("Етаж")
            adults=st.number_input("Лица над 18 г.",0,20,1); fro=st.number_input("Годишен ФРО",0.0,10000.0,0.0,.01); add=st.form_submit_button("Добави")
        if add and num:
            try: execute("INSERT INTO apartments(apartment_number,property_type,floor,adult_residents,annual_fro) VALUES(%s,%s,%s,%s,%s)",(num,typ,floor,adults,fro)); rerun()
            except Exception: st.error("Обектът вече съществува.")
        st.divider()
        st.subheader("Корекция на хора, такса вход и годишен ФРО")

        all_apts = fetch_all("""
            SELECT
                id,
                apartment_number,
                property_type,
                adult_residents,
                monthly_entrance_fee,
                annual_fro,
                admin_note
            FROM apartments
            WHERE active
            ORDER BY apartment_number
        """)

        edit_map = {
            f"{x['apartment_number']} · {x['property_type']}": x
            for x in all_apts
        }

        if edit_map:
            selected_key = st.selectbox(
                "Избери обект за корекция",
                list(edit_map),
                key="edit_apartment"
            )
            current = edit_map[selected_key]
            current_adults = int(current["adult_residents"] or 0)
            current_entrance_fee = (
                Decimal(current["monthly_entrance_fee"])
                if current.get("monthly_entrance_fee") is not None
                else Decimal(current_adults) * Decimal("6.00")
            )
            current_fro = Decimal(current["annual_fro"] or 0)

            st.caption(
                f"Текущо: {current_adults} лица · "
                f"Такса вход {current_entrance_fee:.2f} € / месец · "
                f"ФРО {current_fro:.2f} € / година"
            )

            with st.form(f"edit_apartment_form_{current['id']}"):
                ec1, ec2, ec3 = st.columns(3)
                new_adults = ec1.number_input(
                    "Лица над 18 г.",
                    min_value=0,
                    max_value=20,
                    value=current_adults,
                    step=1,
                    key=f"edit_adults_{current['id']}"
                )
                new_entrance_fee = ec2.number_input(
                    "Месечна такса вход (€)",
                    min_value=0.0,
                    max_value=10000.0,
                    value=float(current_entrance_fee),
                    step=0.01,
                    format="%.2f",
                    key=f"edit_entrance_fee_{current['id']}"
                )
                new_fro = ec3.number_input(
                    "Годишен ФРО (€)",
                    min_value=0.0,
                    max_value=10000.0,
                    value=float(current_fro),
                    step=0.01,
                    format="%.2f",
                    key=f"edit_fro_{current['id']}"
                )
                admin_note = st.text_input(
                    "Коментар / бележка",
                    value=str(current.get("admin_note") or ""),
                    placeholder="Напр. Под наем / Собственик на ап. 2 и 3 / Необитаем",
                    key=f"edit_admin_note_{current['id']}"
                )
                effective_year = st.selectbox(
                    "Преизчисли неплатените задължения за година",
                    YEARS,
                    index=YEARS.index(date.today().year) if date.today().year in YEARS else 0,
                    key=f"edit_year_{current['id']}"
                )
                st.info(
                    "Ще бъдат променени само напълно неплатените такси вход и ФРО "
                    "за избраната година. Платените и частично платените позиции се запазват."
                )
                save_edit = st.form_submit_button(
                    "Запази корекцията",
                    use_container_width=True
                )

            if save_edit:
                entrance_fee = Decimal(str(new_entrance_fee)).quantize(Decimal("0.01"))
                annual_fro = Decimal(str(new_fro)).quantize(Decimal("0.01"))

                execute("""
                    UPDATE apartments
                    SET adult_residents = %s,
                        monthly_entrance_fee = %s,
                        annual_fro = %s,
                        admin_note = %s
                    WHERE id = %s
                """, (
                    new_adults,
                    entrance_fee,
                    annual_fro,
                    admin_note.strip(),
                    current["id"]
                ))

                execute("""
                    INSERT INTO resident_history(
                        apartment_id, adults, effective_from, reason, created_by
                    )
                    VALUES(%s, %s, %s, 'Административна корекция', %s)
                    ON CONFLICT(apartment_id, effective_from)
                    DO UPDATE SET
                        adults = EXCLUDED.adults,
                        reason = EXCLUDED.reason,
                        created_by = EXCLUDED.created_by
                """, (
                    current["id"],
                    new_adults,
                    date(int(effective_year), 1, 1),
                    user["id"]
                ))

                execute("""
                    UPDATE obligations o
                    SET amount = %s
                    WHERE o.apartment_id = %s
                      AND o.year = %s
                      AND o.fee_type = 'entrance'
                      AND o.custom_status IS DISTINCT FROM 'force_majeure'
                      AND COALESCE(
                            (
                                SELECT SUM(pa.amount)
                                FROM payment_allocations pa
                                JOIN payments p ON p.id = pa.payment_id
                                WHERE pa.obligation_id = o.id
                                  AND p.status = 'confirmed'
                            ),
                            0
                          ) = 0
                """, (entrance_fee, current["id"], effective_year))

                monthly_fro = (annual_fro / Decimal("12")).quantize(Decimal("0.01"))
                for month in range(1, 13):
                    fro_amount = annual_fro - monthly_fro * 11 if month == 12 else monthly_fro
                    execute("""
                        UPDATE obligations o
                        SET amount = %s
                        WHERE o.apartment_id = %s
                          AND o.year = %s
                          AND o.month = %s
                          AND o.fee_type = 'fro'
                          AND COALESCE(
                                (
                                    SELECT SUM(pa.amount)
                                    FROM payment_allocations pa
                                    JOIN payments p ON p.id = pa.payment_id
                                    WHERE pa.obligation_id = o.id
                                      AND p.status = 'confirmed'
                                ),
                                0
                              ) = 0
                    """, (fro_amount, current["id"], effective_year, month))

                audit(
                    user["id"],
                    "update_apartment_financial_settings",
                    "apartment",
                    current["id"],
                    f"adults={new_adults};entrance_fee={entrance_fee};fro={annual_fro};year={effective_year}"
                )
                st.success(
                    "Корекцията е записана. Обновени са хората, месечната такса вход "
                    "и годишният ФРО. Платените позиции са запазени."
                )
                rerun()

        st.dataframe(
            fetch_all("""
                SELECT
                    apartment_number AS обект,
                    property_type AS тип,
                    adult_residents AS лица,
                    COALESCE(
                        monthly_entrance_fee,
                        adult_residents * 6
                    ) AS "Месечна такса",
                    annual_fro AS "Годишен ФРО",
                    status AS статус,
                    COALESCE(admin_note, '') AS коментар
                FROM apartments
                ORDER BY apartment_number
            """),
            use_container_width=True,
            hide_index=True
        )
    if admin_section == "Регистрации":
        regs=fetch_all("SELECT u.id,u.first_name,u.last_name,u.email,a.apartment_number FROM users u LEFT JOIN apartments a ON a.id=u.apartment_id WHERE u.account_status='pending'")
        for x in regs:
            c1,c2,c3,c4=st.columns([4,1,1,1])
            c1.write(f"**{x['first_name']} {x['last_name']}** · ап. {x['apartment_number']} · {x['email']}")
            if c2.button("Одобри",key=f"ok{x['id']}"):
                execute("UPDATE users SET account_status='approved' WHERE id=%s",(x["id"],)); rerun()
            if c3.button("Откажи",key=f"no{x['id']}"):
                execute("UPDATE users SET account_status='rejected' WHERE id=%s",(x["id"],)); rerun()
            if c4.button("Изтрий",key=f"del{x['id']}",type="secondary"):
                st.session_state[f"confirm_delete_registration_{x['id']}"] = True
            if st.session_state.get(f"confirm_delete_registration_{x['id']}"):
                st.warning(f"Потвърди изтриването на регистрацията на {x['first_name']} {x['last_name']}.")
                d1,d2=st.columns(2)
                if d1.button("Да, изтрий",key=f"confirmdel{x['id']}",type="primary"):
                    # Запазваме известията, но премахваме връзката към изтриваната чакаща регистрация.
                    execute("UPDATE app_notifications SET created_by=NULL WHERE created_by=%s",(x["id"],))
                    execute("DELETE FROM users WHERE id=%s AND account_status='pending'",(x["id"],))
                    st.session_state.pop(f"confirm_delete_registration_{x['id']}",None)
                    rerun()
                if d2.button("Отказ",key=f"canceldel{x['id']}"):
                    st.session_state.pop(f"confirm_delete_registration_{x['id']}",None)
                    rerun()
    if admin_section == "Роли":
        users=fetch_all("""SELECT u.id,u.first_name,u.last_name,u.email,u.phone,u.role,u.account_status,a.apartment_number
                         FROM users u LEFT JOIN apartments a ON a.id=u.apartment_id
                         WHERE u.account_status='approved'
                         ORDER BY a.apartment_number NULLS LAST,u.first_name,u.last_name""")

        export_rows=[]
        for x in users:
            export_rows.append({
                "Апартамент": x.get("apartment_number") or "",
                "Име": x.get("first_name") or "",
                "Фамилия": x.get("last_name") or "",
                "Телефон": x.get("phone") or "",
                "Имейл": x.get("email") or "",
                "Роля": x.get("role") or "",
                "Статус": x.get("account_status") or "",
            })
        export_buffer=io.BytesIO()
        export_df=pd.DataFrame(export_rows,columns=["Апартамент","Име","Фамилия","Телефон","Имейл","Роля","Статус"])
        with pd.ExcelWriter(export_buffer,engine="openpyxl") as writer:
            export_df.to_excel(writer,index=False,sheet_name="Регистрации")
            ws=writer.book["Регистрации"]
            ws.freeze_panes="A2"
            ws.auto_filter.ref=ws.dimensions
            widths={"A":14,"B":20,"C":20,"D":18,"E":32,"F":16,"G":16}
            for col,width in widths.items(): ws.column_dimensions[col].width=width
        st.download_button(
            "Изтегли регистрациите в Excel",
            data=export_buffer.getvalue(),
            file_name="Building_Manager_Registrations.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="download_roles_excel",
        )

        for x in users:
            c1,c2,c3=st.columns([4,2,1])
            apartment_label = x.get("apartment_number") if x.get("apartment_number") is not None else "без апартамент"
            phone_label = x.get("phone") or "без телефон"
            c1.write(f"**{x['first_name']} {x['last_name']}** · ап. {apartment_label} · тел. {phone_label} · {x['email']}")
            roles=["neighbor","cashier","manager"]
            role=c2.selectbox("Роля",roles,index=roles.index(x["role"]) if x["role"] in roles else 0,key=f"role{x['id']}",label_visibility="collapsed")
            if c3.button("Запази",key=f"rs{x['id']}"):
                execute("UPDATE users SET role=%s,account_status='approved' WHERE id=%s",(role,x["id"])); audit(user["id"],"change_role","user",x["id"],role); rerun()
            # Approved users may have votes, payment and audit references.
            # Revoke access instead of physically deleting financial/history records.
            if x["id"] != user["id"] and x["role"] == "neighbor":
                with st.expander(f"🗑️ Премахни достъпа: {x['first_name']} {x['last_name']}",expanded=False):
                    st.warning("Това деактивира профила и Push известията му. Финансовите записи и историята на апартамента се запазват.")
                    confirmation=st.checkbox("Потвърждавам премахването на достъпа",key=f"revoke_confirm_{x['id']}")
                    if st.button("Премахни достъпа",key=f"revoke_user_{x['id']}",disabled=not confirmation):
                        execute("UPDATE users SET account_status='rejected' WHERE id=%s AND role='neighbor'",(x["id"],))
                        execute("DELETE FROM building_login_sessions WHERE user_id=%s",(x["id"],))
                        execute("UPDATE push_subscriptions SET active=FALSE,updated_at=NOW() WHERE user_id=%s",(x["id"],))
                        audit(user["id"],"revoke_neighbor_access","user",x["id"],"Access revoked; history retained")
                        st.success("Достъпът е премахнат. Данните на апартамента са запазени.")
                        rerun()
            elif x["id"] == user["id"]:
                st.caption("Не можете да премахнете собствения си администраторски профил.")
        st.divider()
        with st.expander("🗂️ Деактивирани профили (архив)",expanded=False):
            inactive=fetch_all("""SELECT u.id,u.first_name,u.last_name,u.email,u.account_status,a.apartment_number
                FROM users u LEFT JOIN apartments a ON a.id=u.apartment_id
                WHERE u.account_status='rejected' AND u.role='neighbor'
                ORDER BY a.apartment_number NULLS LAST,u.first_name,u.last_name""")
            if not inactive:
                st.caption("Няма деактивирани съседски профили.")
            for removed in inactive:
                st.write(f"**{removed['first_name']} {removed['last_name']}** · ап. {removed.get('apartment_number') or 'без апартамент'} · {removed['email']}")
                if st.button("Възстанови достъпа",key=f"restore_user_{removed['id']}"):
                    execute("UPDATE users SET account_status='approved' WHERE id=%s AND role='neighbor' AND account_status='rejected'",(removed['id'],))
                    audit(user['id'],"restore_neighbor_access","user",removed['id'],"Access restored")
                    st.success("Достъпът е възстановен. Потребителят може да влезе отново.")
                    rerun()
    if admin_section == "Плащания":

        st.subheader("Плащания")
  
        rows = fetch_all("""
            SELECT
                p.id,
                p.created_at AS дата,
                a.apartment_number AS обект,
                p.payment_number AS номер,
                p.amount AS сума,
                p.payment_method AS метод,
                p.status AS статус,
                p.provider_transaction_id AS референция
            FROM payments p
            JOIN apartments a ON a.id = p.apartment_id
            ORDER BY p.created_at DESC
            LIMIT 150
        """)
  
        if not rows:
            st.info("Няма плащания.")
        else:
  
            for row in rows:
  
                c1, c2 = st.columns([10, 1])
  
                with c1:
  
                    st.markdown(
                        f"""
    **Обект:** {row['обект']} |
    **Номер:** {row['номер']} |
    **Сума:** {row['сума']} |
    **Метод:** {method_bg(row['метод'])} |
    **Статус:** {payment_status_bg(row['статус'])}
    """
                    )
  
                with c2:
  
                    if row["статус"] == "confirmed":
  
                        if st.button(
                            "↩️ Отмени",
                            key=f"undo_payment_{row['id']}"
                        ):
  
                            execute(
                                """
                                DELETE FROM payment_allocations
                                WHERE payment_id=%s
                                """,
                                (row["id"],)
                            )
  
                            execute(
                                """
                                UPDATE payments
                                SET status='cancelled'
                                WHERE id=%s
                                """,
                                (row["id"],)
                            )
  
                            audit(
                                user["id"],
                                "cancel_payment",
                                "payment",
                                row["id"],
                                row["номер"]
                            )
  
                            st.success(
                                f"Плащането {row['номер']} е отменено."
                            )
                            st.warning(
                                "Задължението е върнато автоматично към длъжника."
                            )
  
                            rerun()
  
                st.divider()
  
        st.subheader("История на форсмажорни корекции")
  
        adjustments = fetch_all("""
            SELECT
                oa.changed_at AS дата,
                a.apartment_number AS обект,
                o.year AS година,
                o.month AS месец,
                o.fee_type AS вид,
                oa.old_amount AS стара_сума,
                oa.new_amount AS нова_сума,
                oa.action AS действие,
                oa.reason AS основание
            FROM obligation_adjustments oa
            JOIN obligations o ON o.id = oa.obligation_id
            JOIN apartments a ON a.id = o.apartment_id
            ORDER BY oa.changed_at DESC
            LIMIT 200
        """)
  
        st.dataframe(
            adjustments,
            use_container_width=True,
            hide_index=True
        )
  
    if admin_section == "Исторически статус":
        st.subheader("Исторически статус 2024–2026")
        st.info("Качи оригиналния Excel. Първият лист задава платените месеци и ФРО за 2025 и 2026. Задълженията за 2024 и началните каси са зададени по предоставения списък.")
        file=st.file_uploader("Excel файл",type=["xlsx"],key="history_excel")
        confirm=st.checkbox("Потвърждавам: начална каса 2 398,13 €, банка 2 096,53 €")
        if st.button("Приложи реалния исторически статус",type="primary",disabled=not(file and confirm)):
            try:
                stats=apply_historical_snapshot(file.getvalue(),user["id"]); st.success(f"Готово: {stats['paid_months']} платени месеца и {stats['fro_payments']} ФРО плащания."); rerun()
            except Exception as exc: st.error(f"Миграцията не беше приложена: {exc}")
        base=fetch_one("SELECT * FROM balance_baseline ORDER BY applied_at DESC LIMIT 1")
        if base: st.success(f"Активно начално салдо: в брой {fmt(base['cash_amount'])}, банка {fmt(base['bank_amount'])}")
    if admin_section == "Експорт":
        rows=fetch_all("SELECT a.apartment_number,o.fee_type,o.year,o.month,o.amount,COALESCE(SUM(CASE WHEN p.status='confirmed' THEN pa.amount ELSE 0 END),0) paid FROM obligations o JOIN apartments a ON a.id=o.apartment_id LEFT JOIN payment_allocations pa ON pa.obligation_id=o.id LEFT JOIN payments p ON p.id=pa.payment_id GROUP BY a.apartment_number,o.id ORDER BY a.apartment_number,o.year,o.month")
        out=io.BytesIO(); pd.DataFrame(rows).to_excel(out,index=False,engine="openpyxl"); st.download_button("Изтегли общ отчет",out.getvalue(),"Building_Manager_Report.xlsx")
    if admin_section == "Технически проблеми": admin_technical_tab(user)
    if admin_section == "Обяви": admin_announcements_tab(user)
    if admin_section == "Документи": admin_documents_tab(user)
    if admin_section == "Гласувания": admin_polls_tab(user)
    if admin_section == "Паркоместа": admin_parking_page(user)

PUSH_COMPONENT = st.components.v2.component(
    "building_manager_push_auto_v1",
    html="""
    <div id="push-overlay" class="push-overlay" hidden><div class="push-dialog">
      <div class="push-icon">🏢</div><h3>Известия от Building.Manager</h3>
      <p>Разрешете известията, за да получавате веднага нови обяви, гласувания, технически сигнали и регистрации.</p>
      <button type="button" id="push-allow">🔔 Разреши известията</button>
      <button type="button" id="push-later" class="secondary">По-късно</button>
      <div id="push-status" aria-live="polite"></div>
    </div></div>
    """,
    css="""
    .push-overlay{position:fixed;inset:0;z-index:999999;background:rgba(0,0,0,.76);display:flex;align-items:center;justify-content:center;padding:18px}
    .push-overlay[hidden]{display:none!important}.push-dialog{width:min(430px,94vw);background:linear-gradient(145deg,#07101f,#10243c);border:1px solid #38bdf8;border-radius:22px;padding:24px;text-align:center;box-shadow:0 24px 70px rgba(0,0,0,.65)}
    .push-dialog h3{color:#fff;margin:8px 0 12px}.push-dialog p{color:#dbeafe;line-height:1.5}.push-icon{font-size:52px}
    .push-dialog button{width:100%;min-height:46px;margin-top:10px;border-radius:12px;border:1px solid #7dd3fc;font-weight:800;cursor:pointer;background:linear-gradient(135deg,#2563eb,#0891b2);color:#fff}
    .push-dialog button.secondary{background:transparent;border-color:#475569;color:#cbd5e1}.push-dialog button:disabled{opacity:.55;cursor:wait}#push-status{margin-top:12px;color:#fff;font-size:.88rem}
    """,
    js="""
    export default function(component){
      const {parentElement,data,setStateValue,setTriggerValue}=component;
      const overlay=parentElement.querySelector('#push-overlay'),allow=parentElement.querySelector('#push-allow'),later=parentElement.querySelector('#push-later'),status=parentElement.querySelector('#push-status');
      const standalone=window.matchMedia('(display-mode: standalone)').matches || window.navigator.standalone===true;
      const timeout=(promise,ms,label)=>Promise.race([promise,new Promise((_,reject)=>setTimeout(()=>reject(new Error(label+' не отговори.')),ms))]);
      const decodeKey=(value)=>{const padding='='.repeat((4-value.length%4)%4);const raw=atob((value+padding).replace(/-/g,'+').replace(/_/g,'/'));return Uint8Array.from([...raw].map(c=>c.charCodeAt(0)));};
      const save=(sub)=>{setStateValue('subscription',JSON.stringify(sub.toJSON()));setStateValue('userAgent',navigator.userAgent);setTriggerValue('saveRequest',Date.now());};
      const register=async()=>{const reg=await timeout(navigator.serviceWorker.register('/app/static/service-worker.js',{scope:'/app/static/',updateViaCache:'none'}),10000,'Service Worker');let sub=await timeout(reg.pushManager.getSubscription(),5000,'Push абонаментът');if(!sub)sub=await timeout(reg.pushManager.subscribe({userVisibleOnly:true,applicationServerKey:decodeKey(data.publicKey)}),15000,'Новият Push абонамент');save(sub);};
      const boot=async()=>{if(!('serviceWorker' in navigator)||!('PushManager' in window))return;const reg=await navigator.serviceWorker.getRegistration('/app/static/');const sub=reg?await reg.pushManager.getSubscription():null;if(sub){save(sub);return;}if(standalone&&Notification.permission!=='denied')overlay.hidden=false;};
      allow.onclick=async()=>{allow.disabled=true;later.disabled=true;try{status.textContent='Активиране...';const permission=await Notification.requestPermission();if(permission!=='granted')throw new Error('Разрешението не е дадено.');await register();status.textContent='✅ Известията са активирани.';setTimeout(()=>overlay.hidden=true,900);}catch(err){status.textContent='Грешка: '+(err?.message||String(err));allow.disabled=false;later.disabled=false;}};
      later.onclick=()=>overlay.hidden=true;boot().catch(()=>{});
    }
    """,
)
def render_push_opt_in(user):
    if not browser_push_ready(): return
    key=f"building_push_auto_{user['id']}"
    result=PUSH_COMPONENT(data={"publicKey":VAPID_PUBLIC_KEY},default={"subscription":"","userAgent":"","saveRequest":None},key=key,
        on_subscription_change=lambda:None,on_userAgent_change=lambda:None,on_saveRequest_change=lambda:None,height=0)
    state=st.session_state.get(key,{}) or {}
    raw=getattr(result,"subscription","") or state.get("subscription") or ""
    user_agent=getattr(result,"userAgent","") or state.get("userAgent") or None
    if not raw: return
    try:
        subscription=json.loads(raw); endpoint=subscription.get("endpoint","")
        if not endpoint: return
        fingerprint=hashlib.sha256(endpoint.encode()).hexdigest(); state_key=f"saved_building_push_{user['id']}"
        existing=fetch_one("SELECT id FROM push_subscriptions WHERE user_id=%s AND endpoint=%s AND active",(user["id"],endpoint))
        if not existing or st.session_state.get(state_key)!=fingerprint:
            if save_push_subscription(user["id"],subscription,user_agent): st.session_state[state_key]=fingerprint
    except Exception:
        pass
try:
    deactivate_subscriptions_from_old_vapid_key()
except Exception:
    pass
# Remove legacy URL token from earlier releases; it is never used for authentication.
if "session" in st.query_params:
    st.query_params.pop("session",None)
# The component restores the token even after the browser/PWA is fully closed.
# A loading state prevents showing the login form before browser storage responds.
_browser_action="clear" if st.session_state.get("building_logout_pending") else "read"
_browser_auth=_building_browser_auth(action=_browser_action,
    token=st.session_state.get("building_login_token") if _browser_action=="read" else None,
    key="building_persistent_auth",default={"status":"loading"})
if _browser_action=="clear":
    if isinstance(_browser_auth,dict) and _browser_auth.get("status") in ("cleared","unavailable"):
        _building_finish_logout()
        rerun()
    st.info("Излизане от профила...")
    st.stop()
if not isinstance(_browser_auth,dict) or _browser_auth.get("status")=="loading":
    st.info("Възстановяване на входа...")
    st.stop()
_browser_token=_browser_auth.get("token") if _browser_auth.get("status")=="ready" else None
render_building_holiday_effect()
user=_building_restore_login(_browser_token)
if not user:
    login_page()
    st.stop()
render_push_opt_in(user)

if user["role"] == "neighbor":
    if "neighbor_page" not in st.session_state:
        st.session_state.neighbor_page = "Моите задължения"
    with st.sidebar:
        if st.button("Изход", use_container_width=True, key="neighbor_logout"):
            _building_logout()
            st.session_state.pop("neighbor_page", None)
            rerun()
    st.markdown(
        """
        <div style="
            height: 24px;
        "></div>
        """,
        unsafe_allow_html=True
    )
  
    _, bell_col = st.columns([11, 1])
  
    with bell_col:
        notification_bell(user, "neighbor")
  
    neighbor_main_navigation(user)
  
    page = st.session_state.neighbor_page
else:
    with st.sidebar:
        st.title("🏢 Building.Manager")
        st.caption(f"{user['first_name']} {user['last_name']} | {user['role']}")
        pages = ["Каса", "Отчет", "Разходи", "Админ панел"] if user["role"] == "manager" else ["Каса", "Отчет", "Разходи"]
        pending_page = st.session_state.pop("pending_staff_page", None)
        if pending_page in pages:
            st.session_state.staff_page = pending_page
        pending_section = st.session_state.pop("pending_admin_section", None)
        if pending_section:
            st.session_state.admin_active_section = pending_section
        if "staff_page" not in st.session_state or st.session_state.staff_page not in pages:
            st.session_state.staff_page = pages[0]
        page = st.radio("Навигация", pages, key="staff_page")
        if st.button("Изход", use_container_width=True, key="staff_logout"):
            _building_logout()
            rerun()

if user["role"] == "manager":
    st.markdown(
        """
        <div style="height: 8px;"></div>
        """,
        unsafe_allow_html=True
    )
    _, admin_bell_col = st.columns([11, 1])
    with admin_bell_col:
        notification_bell(user, "admin")

if page=="Каса": cashier_page(user)
elif page=="Отчет": report_page(user)
elif page=="Разходи": expenses_page(user)
elif page=="Моите задължения": neighbor_page(user)
elif page=="Архив": neighbor_archive(user)
elif page=="Технически проблем": technical_issues_page(user)
elif page=="Обяви": announcements_page()
elif page=="Документи": documents_page()
elif page=="Електронно гласуване": voting_page(user)
elif page=="Паркоместа": parking_page(user)
elif page=="Админ панел": admin_panel(user)
