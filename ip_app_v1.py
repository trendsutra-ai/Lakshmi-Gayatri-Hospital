import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime, date, timedelta
import io
import json
import base64
import time
import gspread
from google.oauth2.service_account import Credentials
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

# ==============================================================================
# PAGE CONFIG & PERFORMANCE OPTIMIZATION
# ==============================================================================
st.set_page_config(
    page_title="Lakshmi Gayatri Hospital — IP & OT Billing System",
    page_icon="🏥",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# Custom Professional CSS
st.markdown("""
<style>
    .block-container { padding-top: 1.2rem; padding-bottom: 2rem; max-width: 1380px; }
    div[data-testid="stMetricValue"] { font-size: 1.65rem !important; font-weight: 700 !important; }
    .stTabs [data-baseweb="tab-list"] { gap: 8px; }
    .stTabs [data-baseweb="tab"] {
        padding: 8px 18px;
        border-radius: 6px;
        font-weight: 600;
    }
    .hosp-banner {
        background: linear-gradient(135deg, #0f172a 0%, #1e293b 100%);
        border: 1px solid #334155;
        border-radius: 10px;
        padding: 14px 20px;
        margin-bottom: 14px;
        display: flex;
        justify-content: space-between;
        align-items: center;
    }
    .hosp-title { color: #f8fafc; font-size: 1.35rem; font-weight: 800; margin: 0; letter-spacing: 0.4px; }
    .hosp-sub { color: #94a3b8; font-size: 0.85rem; margin: 2px 0 0 0; }
    .section-card {
        background-color: #111827;
        border: 1px solid #1f2937;
        border-radius: 10px;
        padding: 16px;
        margin-bottom: 14px;
    }
</style>
""", unsafe_allow_html=True)

# ==============================================================================
# HOSPITAL CONSTANTS & DEFAULT TARIFF MATRIX (FROM HOSPITAL ROOM TARIFF CHART)
# ==============================================================================
HOSPITAL_NAME = "LAKSHMI GAYATRI HOSPITAL"
HOSPITAL_ADDR = "D. NO. 45-47-36/2/2, Madeti Gardens, Akkayyapalem, Visakhapatnam-530016, Andhra Pradesh"
HOSPITAL_PHONE = "9090324252"
DOCTOR_HEADER = "DR K V RAM KUMAR MD"

# Room Tariff Breakdown (Common automatic charges per room category)
TARIFF_MATRIX = {
    "General Ward": {
        "room_charge": 1500.0,
        "dr_consultation": 800.0,
        "duty_dr": 400.0,
        "nursing": 300.0,
        "total": 3000.0,
        "ac_addon": 0.0
    },
    "Single (A/C +₹500 on req)": {
        "room_charge": 3000.0,
        "dr_consultation": 1000.0,
        "duty_dr": 600.0,
        "nursing": 400.0,
        "total": 5000.0,
        "ac_addon": 500.0  # Total becomes 5500 if A/C requested (3500 + 1000 + 600 + 400)
    },
    "Deluxe Room (A/C)": {
        "room_charge": 4500.0,
        "dr_consultation": 1000.0,
        "duty_dr": 600.0,
        "nursing": 400.0,
        "total": 6500.0,
        "ac_addon": 0.0
    },
    "Operation Theatre": {
        "room_charge": 5000.0,
        "dr_consultation": 0.0,
        "duty_dr": 0.0,
        "nursing": 0.0,
        "total": 5000.0,
        "ac_addon": 0.0
    }
}

DEFAULT_ROOMS = [
    {"room_no": "101", "floor": "1st Floor", "category": "Single (A/C +₹500 on req)", "room_charge": 3000, "dr_consultation": 1000, "duty_dr": 600, "nursing": 400, "daily_rate": 5000, "status": "Vacant", "current_ip_no": ""},
    {"room_no": "102", "floor": "1st Floor", "category": "Single (A/C +₹500 on req)", "room_charge": 3000, "dr_consultation": 1000, "duty_dr": 600, "nursing": 400, "daily_rate": 5000, "status": "Vacant", "current_ip_no": ""},
    {"room_no": "103", "floor": "1st Floor", "category": "Single (A/C +₹500 on req)", "room_charge": 3000, "dr_consultation": 1000, "duty_dr": 600, "nursing": 400, "daily_rate": 5000, "status": "Vacant", "current_ip_no": ""},
    {"room_no": "104", "floor": "1st Floor", "category": "Single (A/C +₹500 on req)", "room_charge": 3000, "dr_consultation": 1000, "duty_dr": 600, "nursing": 400, "daily_rate": 5000, "status": "Vacant", "current_ip_no": ""},
    {"room_no": "105 A", "floor": "1st Floor", "category": "General Ward", "room_charge": 1500, "dr_consultation": 800, "duty_dr": 400, "nursing": 300, "daily_rate": 3000, "status": "Vacant", "current_ip_no": ""},
    {"room_no": "105 B", "floor": "1st Floor", "category": "General Ward", "room_charge": 1500, "dr_consultation": 800, "duty_dr": 400, "nursing": 300, "daily_rate": 3000, "status": "Vacant", "current_ip_no": ""},
    {"room_no": "105 C", "floor": "1st Floor", "category": "General Ward", "room_charge": 1500, "dr_consultation": 800, "duty_dr": 400, "nursing": 300, "daily_rate": 3000, "status": "Vacant", "current_ip_no": ""},
    {"room_no": "106", "floor": "1st Floor", "category": "Deluxe Room (A/C)", "room_charge": 4500, "dr_consultation": 1000, "duty_dr": 600, "nursing": 400, "daily_rate": 6500, "status": "Vacant", "current_ip_no": ""},
    {"room_no": "201", "floor": "2nd Floor", "category": "Single (A/C +₹500 on req)", "room_charge": 3000, "dr_consultation": 1000, "duty_dr": 600, "nursing": 400, "daily_rate": 5000, "status": "Vacant", "current_ip_no": ""},
    {"room_no": "202", "floor": "2nd Floor", "category": "Single (A/C +₹500 on req)", "room_charge": 3000, "dr_consultation": 1000, "duty_dr": 600, "nursing": 400, "daily_rate": 5000, "status": "Vacant", "current_ip_no": ""},
    {"room_no": "203", "floor": "2nd Floor", "category": "Single (A/C +₹500 on req)", "room_charge": 3000, "dr_consultation": 1000, "duty_dr": 600, "nursing": 400, "daily_rate": 5000, "status": "Vacant", "current_ip_no": ""},
    {"room_no": "204", "floor": "2nd Floor", "category": "Single (A/C +₹500 on req)", "room_charge": 3000, "dr_consultation": 1000, "duty_dr": 600, "nursing": 400, "daily_rate": 5000, "status": "Vacant", "current_ip_no": ""},
    {"room_no": "205 A", "floor": "2nd Floor", "category": "General Ward", "room_charge": 1500, "dr_consultation": 800, "duty_dr": 400, "nursing": 300, "daily_rate": 3000, "status": "Vacant", "current_ip_no": ""},
    {"room_no": "205 B", "floor": "2nd Floor", "category": "General Ward", "room_charge": 1500, "dr_consultation": 800, "duty_dr": 400, "nursing": 300, "daily_rate": 3000, "status": "Vacant", "current_ip_no": ""},
    {"room_no": "205 C", "floor": "2nd Floor", "category": "General Ward", "room_charge": 1500, "dr_consultation": 800, "duty_dr": 400, "nursing": 300, "daily_rate": 3000, "status": "Vacant", "current_ip_no": ""},
    {"room_no": "206", "floor": "2nd Floor", "category": "Deluxe Room (A/C)", "room_charge": 4500, "dr_consultation": 1000, "duty_dr": 600, "nursing": 400, "daily_rate": 6500, "status": "Vacant", "current_ip_no": ""},
    {"room_no": "OT", "floor": "1st Floor", "category": "Operation Theatre", "room_charge": 5000, "dr_consultation": 0, "duty_dr": 0, "nursing": 0, "daily_rate": 5000, "status": "Vacant", "current_ip_no": ""},
]

DEFAULT_TARIFFS = [
    {"rate_key": "REG_FEE", "label": "Registration Fee", "amount": 0, "unit": "Fixed", "notes": "Default 0; editable if collected"},
    {"rate_key": "OXYGEN", "label": "Oxygen Charge", "amount": 150, "unit": "Hour", "notes": "Hourly / Daily Oxygen rate"},
    {"rate_key": "RBS", "label": "RBS Check", "amount": 100, "unit": "Test", "notes": "Per RBS check"},
    {"rate_key": "REFERRAL_DR", "label": "Referral Doctor", "amount": 1000, "unit": "Visit", "notes": "Specialist consultation"},
    {"rate_key": "OT_CHARGE", "label": "OT Charge", "amount": 5000, "unit": "Procedure", "notes": "OT Hourly / Package charge"},
    {"rate_key": "NEBULIZATION", "label": "Nebulization", "amount": 100, "unit": "Session", "notes": "Per nebulization"},
    {"rate_key": "ECG", "label": "ECG", "amount": 250, "unit": "Test", "notes": "Per ECG"},
]

# ==============================================================================
# GOOGLE SHEETS CONNECTION & FAST CACHED DATA LAYER
# ==============================================================================
@st.cache_resource
def get_gsheet_client():
    try:
        if "gcp_service_account" in st.secrets:
            scopes = [
                "https://www.googleapis.com/auth/spreadsheets",
                "https://www.googleapis.com/auth/drive"
            ]
            creds = Credentials.from_service_account_info(
                st.secrets["gcp_service_account"], scopes=scopes
            )
            client = gspread.authorize(creds)
            sheet_url = st.secrets.get("sheet_url") or st.secrets.get("gsheet_url")
            if sheet_url:
                return client.open_by_url(sheet_url)
            sheet_id = st.secrets.get("sheet_id")
            if sheet_id:
                return client.open_by_key(sheet_id)
            return client.open("LG Hospital (IP & OT)")
    except Exception:
        return None
    return None

def ensure_worksheet(sh, title, headers, default_rows=None):
    try:
        ws = sh.worksheet(title)
    except Exception:
        ws = sh.add_worksheet(title=title, rows=1000, cols=max(15, len(headers)))
        ws.append_row(headers)
        if default_rows:
            rows_to_add = [[r.get(h, "") for h in headers] for r in default_rows]
            ws.append_rows(rows_to_add)
    return ws

@st.cache_data(ttl=120, show_spinner=False)
def load_all_sheets_cached():
    sh = get_gsheet_client()
    p_cols = [
        "ip_no", "admit_date", "patient_name", "age_sex", "phone", "address",
        "aadhar", "doctor_name", "unit_id", "room_category", "is_ac",
        "room_charge_rate", "dr_consult_rate", "duty_dr_rate", "nursing_rate",
        "daily_rate_snapshot", "reg_fee", "reg_mode", "advance_cash",
        "advance_phonepe", "advance_paid", "status", "discharge_date", "custom_days"
    ]
    e_cols = ["entry_id", "ip_no", "entry_date", "category", "description", "qty_days", "rate", "amount", "pay_mode", "notes"]
    x_cols = ["exp_id", "exp_date", "exp_type", "category", "details", "cash_amount", "phonepe_amount", "notes"]
    r_cols = ["room_no", "floor", "category", "room_charge", "dr_consultation", "duty_dr", "nursing", "daily_rate", "status", "current_ip_no"]
    t_cols = ["rate_key", "label", "amount", "unit", "notes"]

    if sh is None:
        return {
            "patients": pd.DataFrame(columns=p_cols),
            "entries": pd.DataFrame(columns=e_cols),
            "expenditures": pd.DataFrame(columns=x_cols),
            "rooms": pd.DataFrame(DEFAULT_ROOMS),
            "tariffs": pd.DataFrame(DEFAULT_TARIFFS),
            "connected": False
        }

    ws_p = ensure_worksheet(sh, "Patients", p_cols)
    ws_e = ensure_worksheet(sh, "Entries", e_cols)
    ws_x = ensure_worksheet(sh, "Expenditures", x_cols)
    ws_r = ensure_worksheet(sh, "Rooms_Master", r_cols, DEFAULT_ROOMS)
    ws_t = ensure_worksheet(sh, "Service_Tariffs", t_cols, DEFAULT_TARIFFS)

    def to_df(ws, cols):
        vals = ws.get_all_values()
        if not vals or len(vals) <= 1:
            return pd.DataFrame(columns=cols)
        header = vals[0]
        rows = vals[1:]
        df = pd.DataFrame(rows, columns=header)
        for c in cols:
            if c not in df.columns:
                df[c] = ""
        return df[cols]

    df_p = to_df(ws_p, p_cols)
    df_e = to_df(ws_e, e_cols)
    df_x = to_df(ws_x, x_cols)
    df_r = to_df(ws_r, r_cols)
    df_t = to_df(ws_t, t_cols)

    # Auto-sync Rooms Master with new Hospital Room Tariff breakdown if missing columns or old rates
    if df_r.empty:
        df_r = pd.DataFrame(DEFAULT_ROOMS)
    else:
        for idx, row in df_r.iterrows():
            cat = str(row.get("category", ""))
            if "Deluxe" in cat:
                df_r.at[idx, "category"] = "Deluxe Room (A/C)"
                df_r.at[idx, "room_charge"] = 4500
                df_r.at[idx, "dr_consultation"] = 1000
                df_r.at[idx, "duty_dr"] = 600
                df_r.at[idx, "nursing"] = 400
                df_r.at[idx, "daily_rate"] = 6500
            elif "General" in cat:
                df_r.at[idx, "category"] = "General Ward"
                df_r.at[idx, "room_charge"] = 1500
                df_r.at[idx, "dr_consultation"] = 800
                df_r.at[idx, "duty_dr"] = 400
                df_r.at[idx, "nursing"] = 300
                df_r.at[idx, "daily_rate"] = 3000
            elif "Single" in cat:
                df_r.at[idx, "category"] = "Single (A/C +₹500 on req)"
                df_r.at[idx, "room_charge"] = 3000
                df_r.at[idx, "dr_consultation"] = 1000
                df_r.at[idx, "duty_dr"] = 600
                df_r.at[idx, "nursing"] = 400
                df_r.at[idx, "daily_rate"] = 5000

    return {
        "patients": df_p,
        "entries": df_e,
        "expenditures": df_x,
        "rooms": df_r,
        "tariffs": df_t if not df_t.empty else pd.DataFrame(DEFAULT_TARIFFS),
        "connected": True
    }

def sync_sheet_df(sheet_name, df):
    sh = get_gsheet_client()
    if sh is not None:
        ws = ensure_worksheet(sh, sheet_name, list(df.columns))
        ws.clear()
        clean_df = df.fillna("").astype(str)
        ws.update([list(clean_df.columns)] + clean_df.values.tolist())
    st.cache_data.clear()

def init_state():
    if "db" not in st.session_state:
        st.session_state.db = load_all_sheets_cached()
    if "active_nav" not in st.session_state:
        st.session_state.active_nav = "Home"
    if "breakup_extra_rows" not in st.session_state:
        st.session_state.breakup_extra_rows = 3  # Starts with Particulars 4, 5, 6; + button adds more

def reload_db():
    st.cache_data.clear()
    st.session_state.db = load_all_sheets_cached()

# ==============================================================================
# HELPER FUNCTIONS (DATES, NUMBERS TO WORDS, TARIFF & BILL CALCULATIONS)
# ==============================================================================
def safe_float(val, default=0.0):
    try:
        if val is None or str(val).strip() == "":
            return default
        return float(str(val).replace(",", "").strip())
    except Exception:
        return default

def parse_date_str(d_str):
    if not d_str or str(d_str).strip() == "":
        return date.today()
    for fmt in ("%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y", "%d.%m.%y", "%d.%m.%Y"):
        try:
            return datetime.strptime(str(d_str).strip(), fmt).date()
        except Exception:
            continue
    return date.today()

def fmt_date_ddmmyyyy(d_obj):
    if isinstance(d_obj, str):
        d_obj = parse_date_str(d_obj)
    return d_obj.strftime("%d-%m-%Y")

def fmt_date_dot(d_obj):
    if isinstance(d_obj, str):
        d_obj = parse_date_str(d_obj)
    return d_obj.strftime("%d.%m.%y")

def fmt_ordinal_date(d_obj):
    if isinstance(d_obj, str):
        d_obj = parse_date_str(d_obj)
    day = d_obj.day
    suffix = "TH" if 11 <= day <= 13 else {1: "ST", 2: "ND", 3: "RD"}.get(day % 10, "TH")
    return f"{day}{suffix} {d_obj.strftime('%b %y').upper()}"

def num_to_words_indian(num):
    num = int(round(safe_float(num, 0)))
    if num == 0:
        return "ZERO RUPEES ONLY."
    ones = ["", "ONE", "TWO", "THREE", "FOUR", "FIVE", "SIX", "SEVEN", "EIGHT", "NINE",
            "TEN", "ELEVEN", "TWELVE", "THIRTEEN", "FOURTEEN", "FIFTEEN", "SIXTEEN",
            "SEVENTEEN", "EIGHTEEN", "NINETEEN"]
    tens = ["", "", "TWENTY", "THIRTY", "FORTY", "FIFTY", "SIXTY", "SEVENTY", "EIGHTY", "NINETY"]

    def two_digits(n):
        if n < 20:
            return ones[n]
        return tens[n // 10] + (" " + ones[n % 10] if n % 10 != 0 else "")

    def three_digits(n):
        if n < 100:
            return two_digits(n)
        return ones[n // 100] + " HUNDRED" + (" " + two_digits(n % 100) if n % 100 != 0 else "")

    parts = []
    crore = num // 10000000
    num %= 10000000
    lakh = num // 100000
    num %= 100000
    thousand = num // 1000
    rest = num % 1000

    if crore:
        parts.append(two_digits(crore) + " CRORE")
    if lakh:
        parts.append(two_digits(lakh) + " LAKH")
    if thousand:
        parts.append(two_digits(thousand) + " THOUSAND")
    if rest:
        parts.append(three_digits(rest))
    return " ".join(parts) + " RUPEES ONLY."

def get_room_tariff_breakdown(room_row, is_ac=False, custom_total=0.0):
    cat = str(room_row.get("category", "Single (A/C +₹500 on req)"))
    base_room = safe_float(room_row.get("room_charge"), 0)
    dr_cons = safe_float(room_row.get("dr_consultation"), 0)
    duty_dr = safe_float(room_row.get("duty_dr"), 0)
    nursing = safe_float(room_row.get("nursing"), 0)

    if base_room == 0 and dr_cons == 0:
        if "General" in cat:
            t = TARIFF_MATRIX["General Ward"]
        elif "Deluxe" in cat:
            t = TARIFF_MATRIX["Deluxe Room (A/C)"]
        elif "Operation" in cat or "OT" in cat:
            t = TARIFF_MATRIX["Operation Theatre"]
        else:
            t = TARIFF_MATRIX["Single (A/C +₹500 on req)"]
        base_room, dr_cons, duty_dr, nursing = t["room_charge"], t["dr_consultation"], t["duty_dr"], t["nursing"]

    if "Single" in cat and is_ac:
        base_room += 500.0

    total = base_room + dr_cons + duty_dr + nursing
    if custom_total > 0:
        # Preserve standard doctor/nursing if custom total exceeds them, else scale room charge
        fixed_staff = dr_cons + duty_dr + nursing
        if custom_total >= fixed_staff:
            base_room = custom_total - fixed_staff
            total = custom_total
        else:
            base_room = custom_total
            dr_cons, duty_dr, nursing = 0.0, 0.0, 0.0
            total = custom_total

    return {
        "room_charge": base_room,
        "dr_consultation": dr_cons,
        "duty_dr": duty_dr,
        "nursing": nursing,
        "daily_total": total
    }

def build_patient_bill_matrix(patient_row, entries_df, target_end_date=None, override_days=None, discount=0.0):
    """
    Computes date-wise matrix & totals for:
    - Estimate Bill (All charges: Hospital + Medicine + Lab)
    - Final Bill 1 (Hospital Charges ONLY: excludes Medicine & Lab)
    - Final Bill 2 (Complete Final Bill: includes Estimate + all items)
    Automatically removes any row with 0 total value!
    """
    ip_no = str(patient_row.get("ip_no", ""))
    admit_d = parse_date_str(patient_row.get("admit_date", ""))
    if target_end_date is not None:
        end_d = target_end_date if isinstance(target_end_date, date) else parse_date_str(target_end_date)
    elif str(patient_row.get("discharge_date", "")).strip() != "":
        end_d = parse_date_str(patient_row.get("discharge_date", ""))
    else:
        end_d = date.today()

    if end_d < admit_d:
        end_d = admit_d

    # Build date columns from admit_date to end_date (supports selecting previous dates like 18, 19, 20!)
    num_calendar_days = (end_d - admit_d).days + 1
    date_list = [admit_d + timedelta(days=i) for i in range(num_calendar_days)]
    date_cols = [fmt_date_dot(d) for d in date_list]

    # Patient specific entries filtered <= end_d
    p_entries = entries_df[entries_df["ip_no"].astype(str) == ip_no].copy() if not entries_df.empty else pd.DataFrame()
    valid_entries = []
    if not p_entries.empty:
        for _, r in p_entries.iterrows():
            ed = parse_date_str(r.get("entry_date", ""))
            if ed <= end_d:
                valid_entries.append((ed, r))

    # Daily room & common clinical charges (Room, Dr Consultation, Duty Dr, Nursing)
    room_rate = safe_float(patient_row.get("room_charge_rate"), 0)
    dr_cons_rate = safe_float(patient_row.get("dr_consult_rate"), 0)
    duty_dr_rate = safe_float(patient_row.get("duty_dr_rate"), 0)
    nursing_rate = safe_float(patient_row.get("nursing_rate"), 0)

    # Fallback if older patient record only had daily_rate_snapshot
    if room_rate == 0 and dr_cons_rate == 0 and safe_float(patient_row.get("daily_rate_snapshot"), 0) > 0:
        cat = str(patient_row.get("room_category", ""))
        is_ac = str(patient_row.get("is_ac", "")).lower() in ("true", "yes", "1")
        bk = get_room_tariff_breakdown({"category": cat}, is_ac=is_ac, custom_total=safe_float(patient_row.get("daily_rate_snapshot"), 0))
        room_rate, dr_cons_rate, duty_dr_rate, nursing_rate = bk["room_charge"], bk["dr_consultation"], bk["duty_dr"], bk["nursing"]

    # Determine day weights per date
    # Default: each day = 1.0 (or if override_days is provided, distribute across dates cleanly)
    day_weights = {fmt_date_dot(d): 1.0 for d in date_list}
    if override_days is not None and override_days > 0:
        rem = float(override_days)
        for d in date_list:
            dc = fmt_date_dot(d)
            if rem >= 1.0:
                day_weights[dc] = 1.0
                rem -= 1.0
            elif rem > 0:
                day_weights[dc] = rem
                rem = 0.0
            else:
                day_weights[dc] = 0.0

    # Check if any Half Day Room entry exists in entries
    for ed, r in valid_entries:
        if str(r.get("category", "")).strip() == "Half Day Room":
            dc = fmt_date_dot(ed)
            if dc in day_weights:
                day_weights[dc] = 0.5

    # Matrix dictionary: row_label -> {date_col: amount}
    matrix = {}
    def add_val(label, d_col, amt):
        if amt == 0:
            return
        if label not in matrix:
            matrix[label] = {c: 0.0 for c in date_cols}
        if d_col in matrix[label]:
            matrix[label][d_col] += amt

    # 1. Registration Charges (ONLY if > 0; fixes 200 auto-adding when 0!)
    reg_fee = safe_float(patient_row.get("reg_fee"), 0.0)
    if reg_fee > 0:
        add_val("REGISTRATION CHARGES", date_cols[0], reg_fee)

    # 2. Daily Room, Dr Consultation, Duty Dr, Nursing (Common auto-applied per room tariff)
    for dc, w in day_weights.items():
        if w > 0:
            add_val("ROOM CHARGES", dc, round(room_rate * w, 2))
            add_val("DR. CONSULTATION CHARGES", dc, round(dr_cons_rate * w, 2))
            add_val("DUTY DOCTOR CHARGES", dc, round(duty_dr_rate * w, 2))
            add_val("NURSING CHARGES", dc, round(nursing_rate * w, 2))

    # 3. Daily Entries (Medicine, Lab, Oxygen, Nebulization, Blood Transfusion, ECG, OT, RBS, Referral Dr, Extra, Others, Advances)
    advances_list = []
    init_adv = safe_float(patient_row.get("advance_paid"), 0.0)
    if init_adv > 0:
        advances_list.append({"date": fmt_date_ddmmyyyy(admit_d), "amount": init_adv, "mode": patient_row.get("reg_mode", "Admission")})

    for ed, r in valid_entries:
        cat = str(r.get("category", "")).strip()
        desc = str(r.get("description", "")).strip()
        amt = safe_float(r.get("amount"), 0.0)
        dc = fmt_date_dot(ed)

        if cat == "Advance":
            if amt > 0:
                advances_list.append({"date": fmt_date_ddmmyyyy(ed), "amount": amt, "mode": r.get("pay_mode", "Cash")})
            continue
        if cat == "Half Day Room":
            continue

        # Map category to clean uppercase bill particulars
        if cat in ("Extra", "Others") and desc:
            row_label = f"{cat.upper()} ({desc.upper()})"
        elif cat == "Medicine":
            row_label = "MEDICINES BILL"
        elif cat == "Lab / Scan":
            row_label = "LAB INVESTIGATIONS"
        elif cat == "OT Charge":
            row_label = "OPERATION THEATRE CHARGES"
        elif cat == "Referral Dr":
            row_label = "REFERRAL DOCTOR CHARGES"
        else:
            row_label = cat.upper()

        add_val(row_label, dc, amt)

    # Convert matrix into DataFrame and DROP ALL ZERO-VALUE ROWS
    rows_out = []
    for label, d_map in matrix.items():
        row_total = sum(d_map.values())
        if round(row_total, 2) > 0:  # Strictly remove zero-value rows!
            item = {"PARTICULARS": label}
            for dc in date_cols:
                item[dc] = d_map[dc]
            item["TOTAL"] = row_total
            rows_out.append(item)

    df_all = pd.DataFrame(rows_out) if rows_out else pd.DataFrame(columns=["PARTICULARS"] + date_cols + ["TOTAL"])

    # Split Hospital-only (Final Bill 1) vs Complete Bill (Final Bill 2 / Estimate)
    med_lab_labels = {"MEDICINES BILL", "LAB INVESTIGATIONS"}
    if not df_all.empty:
        df_hosp_only = df_all[~df_all["PARTICULARS"].isin(med_lab_labels)].copy()
        hosp_total = df_hosp_only["TOTAL"].sum()
        med_total = df_all[df_all["PARTICULARS"] == "MEDICINES BILL"]["TOTAL"].sum()
        lab_total = df_all[df_all["PARTICULARS"] == "LAB INVESTIGATIONS"]["TOTAL"].sum()
        grand_total = df_all["TOTAL"].sum()
    else:
        df_hosp_only = df_all.copy()
        hosp_total = med_total = lab_total = grand_total = 0.0

    total_advance = sum(a["amount"] for a in advances_list)
    net_hosp_payable = max(0.0, hosp_total - discount - total_advance)
    net_grand_payable = max(0.0, grand_total - discount - total_advance)

    return {
        "date_cols": date_cols,
        "end_date": end_d,
        "df_all": df_all,
        "df_hosp_only": df_hosp_only,
        "hosp_total": hosp_total,
        "med_total": med_total,
        "lab_total": lab_total,
        "grand_total": grand_total,
        "total_advance": total_advance,
        "advances_list": advances_list,
        "discount": discount,
        "net_hosp_payable": net_hosp_payable,
        "net_grand_payable": net_grand_payable,
    }

# ==============================================================================
# HTML BILL RENDERERS (ESTIMATE, FINAL BILL 1, FINAL BILL 2, BREAK-UP BILL)
# ==============================================================================
def render_printable_bill_html(patient_row, bill_data, bill_title="ESTIMATE BILL", hospital_only=False, bill_id="print_area"):
    df_use = bill_data["df_hosp_only"] if hospital_only else bill_data["df_all"]
    date_cols = bill_data["date_cols"]
    subtotal = bill_data["hosp_total"] if hospital_only else bill_data["grand_total"]
    discount = safe_float(bill_data.get("discount", 0))
    advance = bill_data["total_advance"]
    net_due = bill_data["net_hosp_payable"] if hospital_only else bill_data["net_grand_payable"]

    admit_str = fmt_ordinal_date(patient_row.get("admit_date", ""))
    disch_str = fmt_ordinal_date(bill_data["end_date"])

    th_dates = "".join([f"<th style='border:1px solid #000; padding:5px; text-align:center;'>{dc}</th>" for dc in date_cols])
    body_rows = ""
    for _, r in df_use.iterrows():
        if safe_float(r["TOTAL"]) <= 0:
            continue
        tds = ""
        for dc in date_cols:
            v = safe_float(r.get(dc, 0))
            tds += f"<td style='border:1px solid #000; padding:5px; text-align:right;'>{int(v):,}" if v > 0 else "<td style='border:1px solid #000; padding:5px; text-align:center;'>-"
            tds += "</td>"
        body_rows += f"""
        <tr>
            <td style='border:1px solid #000; padding:5px; font-weight:600;'>{r['PARTICULARS']}</td>
            {tds}
            <td style='border:1px solid #000; padding:5px; text-align:right; font-weight:700;'>{int(round(r['TOTAL'])):,}</td>
        </tr>
        """

    colspan_total = len(date_cols) + 1
    summary_rows = f"""
    <tr style='background:#f1f5f9;'>
        <td colspan='{colspan_total}' style='border:1px solid #000; padding:6px; text-align:right; font-weight:700;'>GROSS BILL TOTAL (₹)</td>
        <td style='border:1px solid #000; padding:6px; text-align:right; font-weight:800;'>{int(round(subtotal)):,}</td>
    </tr>
    """
    if discount > 0:
        summary_rows += f"""
        <tr>
            <td colspan='{colspan_total}' style='border:1px solid #000; padding:5px; text-align:right; font-weight:600;'>DOCTOR DISCOUNT (₹)</td>
            <td style='border:1px solid #000; padding:5px; text-align:right; font-weight:700;'>- {int(round(discount)):,}</td>
        </tr>
        """
    if advance > 0:
        summary_rows += f"""
        <tr>
            <td colspan='{colspan_total}' style='border:1px solid #000; padding:5px; text-align:right; font-weight:600;'>LESS: ADVANCE PAID (₹)</td>
            <td style='border:1px solid #000; padding:5px; text-align:right; font-weight:700;'>- {int(round(advance)):,}</td>
        </tr>
        """
    summary_rows += f"""
    <tr style='background:#e2e8f0;'>
        <td colspan='{colspan_total}' style='border:1px solid #000; padding:7px; text-align:right; font-weight:800; font-size:14px;'>NET BALANCE PAYABLE (₹)</td>
        <td style='border:1px solid #000; padding:7px; text-align:right; font-weight:800; font-size:14px;'>{int(round(net_due)):,}</td>
    </tr>
    <tr>
        <td colspan='{colspan_total + 1}' style='border:1px solid #000; padding:7px; text-align:center; font-weight:700;'>
            IN WORDS: {num_to_words_indian(net_due)}
        </td>
    </tr>
    """

    html = f"""
    <div id="{bill_id}" style="background:#ffffff; color:#000000; padding:22px; border:1px solid #cbd5e1; font-family: Arial, sans-serif;">
        <div style="text-align:center; border-bottom:2px solid #000; padding-bottom:10px; margin-bottom:12px;">
            <div style="font-size:22px; font-weight:900; letter-spacing:0.5px;">{HOSPITAL_NAME}</div>
            <div style="font-size:12px; margin-top:2px;">{HOSPITAL_ADDR}</div>
            <div style="font-size:12px; font-weight:700;">Contact : {HOSPITAL_PHONE}</div>
        </div>
        <div style="border:1.5px solid #000; text-align:center; font-weight:800; font-size:15px; padding:5px; margin-bottom:10px; letter-spacing:0.6px;">
            {bill_title}
        </div>
        <table style="width:100%; border-collapse:collapse; font-size:12px; margin-bottom:10px;">
            <tr>
                <td style="padding:3px;"><strong>NAME:</strong> {str(patient_row.get('patient_name','')).upper()}</td>
                <td style="padding:3px;"><strong>AGE/SEX:</strong> {str(patient_row.get('age_sex','')).upper()}</td>
                <td style="padding:3px; text-align:right;"><strong>IP NO:</strong> {patient_row.get('ip_no','')}</td>
            </tr>
            <tr>
                <td style="padding:3px;"><strong>DATE OF ADMISSION:</strong> {admit_str}</td>
                <td style="padding:3px;"><strong>ROOM NO:</strong> {patient_row.get('unit_id','')} ({patient_row.get('room_category','')})</td>
                <td style="padding:3px; text-align:right;"><strong>DATE OF DISCHARGE:</strong> {disch_str}</td>
            </tr>
        </table>
        <table style="width:100%; border-collapse:collapse; font-size:12px;">
            <thead>
                <tr style="background:#f8fafc;">
                    <th style="border:1px solid #000; padding:6px; text-align:left;">PARTICULARS</th>
                    {th_dates}
                    <th style="border:1px solid #000; padding:6px; text-align:right;">TOTAL (₹)</th>
                </tr>
            </thead>
            <tbody>
                {body_rows}
                {summary_rows}
            </tbody>
        </table>
        <div style="margin-top:28px; display:flex; justify-content:space-between; font-size:12px; font-weight:700;">
            <div>Patient / Attendant Signature</div>
            <div style="text-align:right;">{DOCTOR_HEADER}<br>{HOSPITAL_NAME}</div>
        </div>
    </div>
    """
    return html

def render_breakup_bill_html(patient_row, items_list, bill_date_str, disch_date_str):
    # Strictly skip zero-amount rows
    non_zero_items = [(p, safe_float(a)) for p, a in items_list if p.strip() != "" and safe_float(a) > 0]
    total_amt = sum(a for _, a in non_zero_items)

    rows_html = ""
    for p, a in non_zero_items:
        rows_html += f"""
        <tr>
            <td style="border:1px solid #000; padding:7px; font-weight:600;">{p.upper()}</td>
            <td style="border:1px solid #000; padding:7px; text-align:right; font-weight:700;">{a:,.2f}</td>
        </tr>
        """

    admit_str = fmt_ordinal_date(patient_row.get("admit_date", ""))
    disch_str = fmt_ordinal_date(disch_date_str)

    html = f"""
    <div style="background:#ffffff; color:#000000; padding:24px; border:1px solid #cbd5e1; font-family: Arial, sans-serif;">
        <div style="text-align:center; border-bottom:2px solid #000; padding-bottom:10px; margin-bottom:12px;">
            <div style="font-size:22px; font-weight:900;">{HOSPITAL_NAME}</div>
            <div style="font-size:12px;">{HOSPITAL_ADDR}</div>
            <div style="font-size:12px; font-weight:700;">Contact : {HOSPITAL_PHONE}</div>
        </div>
        <div style="border:1.5px solid #000; text-align:center; font-weight:800; font-size:15px; padding:5px; margin-bottom:12px;">
            HOSPITAL BREAK-UP BILL / CONSOLIDATED STATEMENT
        </div>
        <table style="width:100%; border-collapse:collapse; font-size:12px; margin-bottom:12px;">
            <tr>
                <td style="padding:3px;"><strong>PATIENT NAME:</strong> {str(patient_row.get('patient_name','')).upper()}</td>
                <td style="padding:3px;"><strong>AGE/SEX:</strong> {str(patient_row.get('age_sex','')).upper()}</td>
                <td style="padding:3px; text-align:right;"><strong>IP NO:</strong> {patient_row.get('ip_no','')}</td>
            </tr>
            <tr>
                <td style="padding:3px;"><strong>DATE OF ADMISSION:</strong> {admit_str}</td>
                <td style="padding:3px;"><strong>ROOM NO:</strong> {patient_row.get('unit_id','')}</td>
                <td style="padding:3px; text-align:right;"><strong>DATE OF DISCHARGE:</strong> {disch_str}</td>
            </tr>
            <tr>
                <td colspan="3" style="padding:3px;"><strong>BILL DATE:</strong> {bill_date_str}</td>
            </tr>
        </table>
        <div style="text-align:center; font-weight:800; text-decoration:underline; margin-bottom:8px; font-size:14px;">
            DETAILS OF HOSPITAL BILLS
        </div>
        <table style="width:100%; border-collapse:collapse; font-size:13px;">
            <thead>
                <tr style="background:#f1f5f9;">
                    <th style="border:1px solid #000; padding:7px; text-align:left;">PARTICULARS</th>
                    <th style="border:1px solid #000; padding:7px; text-align:right; width:180px;">AMOUNT (₹)</th>
                </tr>
            </thead>
            <tbody>
                {rows_html}
                <tr style="background:#e2e8f0;">
                    <td style="border:1px solid #000; padding:8px; font-weight:800;">TOTAL AMOUNT</td>
                    <td style="border:1px solid #000; padding:8px; text-align:right; font-weight:800;">{total_amt:,.2f}</td>
                </tr>
                <tr>
                    <td colspan="2" style="border:1px solid #000; padding:8px; text-align:center; font-weight:700;">
                        {num_to_words_indian(total_amt)}
                    </td>
                </tr>
            </tbody>
        </table>
        <div style="margin-top:34px; text-align:right; font-size:13px; font-weight:800;">
            {DOCTOR_HEADER}<br>{HOSPITAL_NAME}
        </div>
    </div>
    """
    return html

def export_bill_to_excel(patient_row, bill_data, bill_title="FINAL BILL", hospital_only=False):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Hospital Bill"
    df_use = bill_data["df_hosp_only"] if hospital_only else bill_data["df_all"]
    date_cols = bill_data["date_cols"]
    subtotal = bill_data["hosp_total"] if hospital_only else bill_data["grand_total"]
    discount = safe_float(bill_data.get("discount", 0))
    advance = bill_data["total_advance"]
    net_due = bill_data["net_hosp_payable"] if hospital_only else bill_data["net_grand_payable"]

    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    bold_font = Font(bold=True, size=11)
    title_font = Font(bold=True, size=14)

    total_cols = len(date_cols) + 2
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
    ws.cell(1, 1, HOSPITAL_NAME).font = title_font
    ws.cell(1, 1).alignment = Alignment(horizontal="center")

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=total_cols)
    ws.cell(2, 1, f"{HOSPITAL_ADDR} | Contact: {HOSPITAL_PHONE}").alignment = Alignment(horizontal="center")

    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=total_cols)
    ws.cell(3, 1, bill_title).font = bold_font
    ws.cell(3, 1).alignment = Alignment(horizontal="center")

    ws.cell(5, 1, f"NAME: {patient_row.get('patient_name','')}").font = bold_font
    ws.cell(5, total_cols, f"IP NO: {patient_row.get('ip_no','')}").font = bold_font
    ws.cell(6, 1, f"ADMIT DATE: {patient_row.get('admit_date','')}")
    ws.cell(6, total_cols, f"DISCHARGE DATE: {fmt_date_ddmmyyyy(bill_data['end_date'])}")

    headers = ["PARTICULARS"] + date_cols + ["TOTAL"]
    for c_idx, h in enumerate(headers, 1):
        cell = ws.cell(8, c_idx, h)
        cell.font = bold_font
        cell.border = border
        cell.fill = PatternFill("solid", fgColor="E2E8F0")

    r_idx = 9
    for _, r in df_use.iterrows():
        if safe_float(r["TOTAL"]) <= 0:
            continue
        ws.cell(r_idx, 1, r["PARTICULARS"]).border = border
        for c_i, dc in enumerate(date_cols, 2):
            c = ws.cell(r_idx, c_i, safe_float(r.get(dc, 0)))
            c.border = border
        t_cell = ws.cell(r_idx, total_cols, safe_float(r["TOTAL"]))
        t_cell.font = bold_font
        t_cell.border = border
        r_idx += 1

    ws.cell(r_idx, 1, "GROSS TOTAL").font = bold_font
    ws.cell(r_idx, total_cols, subtotal).font = bold_font
    r_idx += 1
    if discount > 0:
        ws.cell(r_idx, 1, "DISCOUNT").font = bold_font
        ws.cell(r_idx, total_cols, -discount).font = bold_font
        r_idx += 1
    if advance > 0:
        ws.cell(r_idx, 1, "ADVANCE PAID").font = bold_font
        ws.cell(r_idx, total_cols, -advance).font = bold_font
        r_idx += 1
    ws.cell(r_idx, 1, "NET BALANCE DUE").font = bold_font
    ws.cell(r_idx, total_cols, net_due).font = bold_font

    ws.column_dimensions["A"].width = 34
    for col_i in range(2, total_cols + 1):
        col_letter = openpyxl.utils.get_column_letter(col_i)
        ws.column_dimensions[col_letter].width = 14

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()

def export_breakup_to_docx(patient_row, items_list, bill_date_str, disch_date_str):
    doc = Document()
    p1 = doc.add_paragraph()
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = p1.add_run(HOSPITAL_NAME + "\n")
    r1.bold = True
    r1.font.size = Pt(16)
    r2 = p1.add_run(f"{HOSPITAL_ADDR}\nContact: {HOSPITAL_PHONE}")
    r2.font.size = Pt(10)

    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_sub = p2.add_run("DETAILS OF HOSPITAL BILLS")
    r_sub.bold = True
    r_sub.underline = True
    r_sub.font.size = Pt(13)

    info = doc.add_paragraph()
    info.add_run(f"Patient Name: {patient_row.get('patient_name','')}   |   Age/Sex: {patient_row.get('age_sex','')}   |   IP No: {patient_row.get('ip_no','')}\n").bold = True
    info.add_run(f"Admission Date: {patient_row.get('admit_date','')}   |   Discharge Date: {disch_date_str}   |   Bill Date: {bill_date_str}")

    non_zero = [(p, safe_float(a)) for p, a in items_list if p.strip() != "" and safe_float(a) > 0]
    total_amt = sum(a for _, a in non_zero)

    table = doc.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    hdr = table.rows[0].cells
    hdr[0].text = "PARTICULARS"
    hdr[1].text = "AMOUNT (₹)"

    for p, a in non_zero:
        row_cells = table.add_row().cells
        row_cells[0].text = p.upper()
        row_cells[1].text = f"{a:,.2f}"

    tot_cells = table.add_row().cells
    tot_cells[0].text = "TOTAL AMOUNT"
    tot_cells[1].text = f"{total_amt:,.2f}"

    w_cells = table.add_row().cells
    w_cells[0].merge(w_cells[1])
    w_cells[0].text = num_to_words_indian(total_amt)

    sig = doc.add_paragraph()
    sig.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    sig.add_run(f"\n\n{DOCTOR_HEADER}\n{HOSPITAL_NAME}").bold = True

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()

# ==============================================================================
# INITIALIZE APP STATE & HEADER
# ==============================================================================
init_state()
db = st.session_state.db
patients_df = db["patients"]
entries_df = db["entries"]
exp_df = db["expenditures"]
rooms_df = db["rooms"]
tariffs_df = db["tariffs"]

st.markdown(f"""
<div class="hosp-banner">
    <div>
        <div class="hosp-title">🏥 {HOSPITAL_NAME} — IP & OT Management</div>
        <div class="hosp-sub">{HOSPITAL_ADDR} • Contact: {HOSPITAL_PHONE}</div>
    </div>
    <div style="text-align:right;">
        <span style="background:{'#065f46' if db['connected'] else '#7c2d12'}; color:#fff; padding:5px 12px; border-radius:20px; font-size:12px; font-weight:700;">
            {'🟢 Google Sheets Connected' if db['connected'] else '🟠 Local Session Mode (Add secrets for Google Sheets)'}
        </span>
    </div>
</div>
""", unsafe_allow_html=True)

# Top Navigation Bar
nav_cols = st.columns([1.1, 1.4, 1.4, 1.4, 1.4, 0.7])
nav_items = [
    ("Home", "🏠 Home"),
    ("Daily", "💉 Daily Charges & Shift"),
    ("FinalBill", "🧾 Final & Break-Up Bill"),
    ("Expenditure", "💸 Expenditure & Handover"),
    ("History", "📂 1-Month History & Tariffs")
]
for idx, (key, label) in enumerate(nav_items):
    btn_type = "primary" if st.session_state.active_nav == key else "secondary"
    if nav_cols[idx].button(label, key=f"nav_{key}", use_container_width=True, type=btn_type):
        st.session_state.active_nav = key
        st.rerun()
if nav_cols[5].button("🔄 Sync", use_container_width=True, help="Reload from Google Sheets"):
    reload_db()
    st.rerun()

st.divider()

# ==============================================================================
# VIEW 1: HOME (SEARCH + INLINE EDIT + QUICK ADVANCE + ESTIMATE BILL + ADMISSION)
# ==============================================================================
if st.session_state.active_nav == "Home":
    st.subheader("🔍 Search Patient by IP Number / Name (Live Status, Quick Edit & Estimate)")

    s_col1, s_col2 = st.columns([1.2, 2.3])
    search_q = s_col1.text_input("Enter IP Number or Patient Name", placeholder="e.g. 100 or Daya", key="home_search_q")

    filtered_p = patients_df.copy()
    if search_q.strip() != "" and not filtered_p.empty:
        q_low = search_q.strip().lower()
        filtered_p = filtered_p[
            filtered_p["ip_no"].astype(str).str.lower().str.contains(q_low) |
            filtered_p["patient_name"].astype(str).str.lower().str.contains(q_low)
        ]

    if not filtered_p.empty:
        options_map = {
            f"{r['ip_no']} — {r['patient_name']} ({r['status']} | Room {r['unit_id']})": idx
            for idx, r in filtered_p.iterrows()
        }
        selected_label = s_col2.selectbox("Matching Patient Records", list(options_map.keys()), key="home_sel_pat")
        sel_idx = options_map[selected_label]
        pat = patients_df.loc[sel_idx]

        bill_est = build_patient_bill_matrix(pat, entries_df)

        # Summary Metrics
        m1, m2, m3, m4, m5 = st.columns(5)
        m1.metric("Hospital Total", f"₹{int(round(bill_est['hosp_total'])):,}")
        m2.metric("Medicine Total", f"₹{int(round(bill_est['med_total'])):,}")
        m3.metric("Lab Total", f"₹{int(round(bill_est['lab_total'])):,}")
        m4.metric("Total Paid / Advance", f"₹{int(round(bill_est['total_advance'])):,}")
        m5.metric("Net Estimate Due", f"₹{int(round(bill_est['net_grand_payable'])):,}")

        # Quick Action Row: Quick Advance Payment + Edit Patient Details right on Home Screen
        qa1, qa2 = st.columns([1.2, 1.8])
        with qa1:
            with st.expander("💳 Quick Advance Payment (Home)", expanded=False):
                with st.form(f"quick_adv_form_{pat['ip_no']}", clear_on_submit=True):
                    qc1, qc2, qc3 = st.columns(3)
                    adv_amt = qc1.number_input("Advance Amount (₹)", min_value=0.0, step=500.0, value=0.0)
                    adv_mode = qc2.selectbox("Mode", ["Cash", "PhonePe", "UPI / Card"])
                    adv_date = qc3.date_input("Date", value=date.today())
                    if st.form_submit_button("✅ Record Quick Advance", use_container_width=True, type="primary"):
                        if adv_amt > 0:
                            new_e = pd.DataFrame([{
                                "entry_id": f"E-{int(time.time()*1000)}",
                                "ip_no": str(pat["ip_no"]),
                                "entry_date": fmt_date_ddmmyyyy(adv_date),
                                "category": "Advance",
                                "description": f"Quick Advance ({adv_mode})",
                                "qty_days": "1",
                                "rate": str(adv_amt),
                                "amount": str(adv_amt),
                                "pay_mode": adv_mode,
                                "notes": "Quick payment from Home"
                            }])
                            st.session_state.db["entries"] = pd.concat([entries_df, new_e], ignore_index=True)
                            sync_sheet_df("Entries", st.session_state.db["entries"])
                            st.success(f"₹{int(adv_amt):,} advance saved for {pat['patient_name']}!")
                            st.rerun()

        with qa2:
            with st.expander("✏️ Edit Patient / Admission / Bill Details & Print Immediately", expanded=False):
                with st.form(f"home_edit_pat_{pat['ip_no']}"):
                    ec1, ec2, ec3, ec4 = st.columns(4)
                    ed_name = ec1.text_input("Patient Name", value=str(pat["patient_name"]))
                    ed_age = ec2.text_input("Age / Sex", value=str(pat["age_sex"]))
                    ed_phone = ec3.text_input("Mobile", value=str(pat["phone"]))
                    ed_admit = ec4.date_input("Admit Date", value=parse_date_str(pat["admit_date"]))

                    ec5, ec6, ec7, ec8 = st.columns(4)
                    ed_room = ec5.text_input("Room No", value=str(pat["unit_id"]))
                    ed_reg = ec6.number_input("Reg Fee (₹)", min_value=0.0, value=safe_float(pat["reg_fee"], 0.0), step=50.0)
                    ed_is_ac = ec7.checkbox("A/C Room (+₹500)", value=str(pat["is_ac"]).lower() in ("true", "yes", "1"))
                    ed_daily = ec8.number_input("Total Daily Tariff (₹)", min_value=0.0, value=safe_float(pat["daily_rate_snapshot"], 5000.0), step=100.0)

                    if st.form_submit_button("💾 Save Changes & Update Estimate Bill", use_container_width=True, type="primary"):
                        bk = get_room_tariff_breakdown({"category": pat["room_category"]}, is_ac=ed_is_ac, custom_total=ed_daily)
                        patients_df.at[sel_idx, "patient_name"] = ed_name
                        patients_df.at[sel_idx, "age_sex"] = ed_age
                        patients_df.at[sel_idx, "phone"] = ed_phone
                        patients_df.at[sel_idx, "admit_date"] = fmt_date_ddmmyyyy(ed_admit)
                        patients_df.at[sel_idx, "unit_id"] = ed_room
                        patients_df.at[sel_idx, "reg_fee"] = str(ed_reg)
                        patients_df.at[sel_idx, "is_ac"] = str(ed_is_ac)
                        patients_df.at[sel_idx, "room_charge_rate"] = str(bk["room_charge"])
                        patients_df.at[sel_idx, "dr_consult_rate"] = str(bk["dr_consultation"])
                        patients_df.at[sel_idx, "duty_dr_rate"] = str(bk["duty_dr"])
                        patients_df.at[sel_idx, "nursing_rate"] = str(bk["nursing"])
                        patients_df.at[sel_idx, "daily_rate_snapshot"] = str(bk["daily_total"])
                        st.session_state.db["patients"] = patients_df
                        sync_sheet_df("Patients", patients_df)
                        st.success("Patient details updated! Ready to print below.")
                        st.rerun()

        # Home Screen shows ONLY ESTIMATE BILL
        with st.expander(f"📄 Live Estimate Bill Preview — {pat['ip_no']} ({pat['patient_name']})", expanded=True):
            est_html = render_printable_bill_html(pat, bill_est, bill_title="ESTIMATE BILL", hospital_only=False, bill_id="home_est_bill")
            st.components.v1.html(f"""
                <div style="text-align:right; margin-bottom:8px;">
                    <button onclick="window.print()" style="background:#2563eb; color:#fff; border:none; padding:8px 18px; border-radius:6px; font-weight:700; cursor:pointer;">🖨️ Print Estimate Bill</button>
                </div>
                {est_html}
            """, height=560, scrolling=True)
    else:
        st.info("No matching patients found. Admit a new IP patient below.")

    st.divider()

    # NEW IP ADMISSION FORM (Reg Fee default = 0; fixes automatic 200 bug)
    st.subheader("➕ New IP Admission")
    with st.form("new_ip_admission_form", clear_on_submit=True):
        c1, c2, c3, c4 = st.columns(4)
        ip_no = c1.text_input("IP Number *", placeholder="e.g., 581/26")
        p_name = c2.text_input("Patient Name *", placeholder="Enter patient full name")
        age_sex = c3.text_input("Age / Sex *", placeholder="45 / M")
        mobile = c4.text_input("Mobile Number", placeholder="9876543210")

        c5, c6 = st.columns([2, 1])
        address = c5.text_input("Patient Address", placeholder="Door No, Street, Village / City")
        aadhar = c6.text_input("Aadhar Number", placeholder="12-digit Aadhar Number")

        c7, c8, c9, c10 = st.columns(4)
        doc_name = c7.selectbox("Consulting Doctor", ["Dr K.V.Ram Kumar MD", "Duty Doctor", "Referral Specialist"])

        vacant_rooms = rooms_df[rooms_df["status"].astype(str).str.lower() != "occupied"]
        room_choices = [
            f"{r['room_no']} — {r['category']} (₹{int(safe_float(r['daily_rate']))}/day)"
            for _, r in vacant_rooms.iterrows()
        ]
        sel_room_str = c8.selectbox("Select Vacant Room / Bed *", room_choices if room_choices else ["No Vacant Rooms"])
        admit_dt = c9.date_input("Admit Date", value=date.today())
        reg_mode = c10.selectbox("Reg Fee Mode", ["None / Not Collected", "Cash", "PhonePe", "UPI / Card"])

        c11, c12, c13, c14, c15 = st.columns([1.1, 1, 1, 1, 1.1])
        is_ac_req = c11.checkbox("AC Room (+₹500/day for Single)", value=False)
        # Default Reg Fee = 0.0 (Fixes 200 appearing even when not entered!)
        reg_fee_val = c12.number_input("Reg Fee (₹)", min_value=0.0, value=0.0, step=50.0)
        adv_cash = c13.number_input("Advance Cash (₹)", min_value=0.0, value=0.0, step=500.0)
        adv_phonepe = c14.number_input("Advance PhonePe (₹)", min_value=0.0, value=0.0, step=500.0)
        custom_rate = c15.number_input("Custom Room Rate/Day (₹)", min_value=0.0, value=0.0, step=100.0)

        submitted = st.form_submit_button("✅ Save Admission", use_container_width=True, type="primary")
        if submitted:
            if not ip_no.strip() or not p_name.strip() or sel_room_str == "No Vacant Rooms":
                st.error("Please fill IP Number, Patient Name, and select a Vacant Room.")
            else:
                chosen_room_no = sel_room_str.split(" — ")[0].strip()
                r_match = rooms_df[rooms_df["room_no"].astype(str) == chosen_room_no].iloc[0]
                cat = str(r_match["category"])
                bk = get_room_tariff_breakdown(r_match, is_ac=is_ac_req, custom_total=custom_rate)

                actual_reg = reg_fee_val if reg_fee_val > 0 else 0.0
                total_adv = adv_cash + adv_phonepe

                new_pat = pd.DataFrame([{
                    "ip_no": ip_no.strip(),
                    "admit_date": fmt_date_ddmmyyyy(admit_dt),
                    "patient_name": p_name.strip(),
                    "age_sex": age_sex.strip(),
                    "phone": mobile.strip(),
                    "address": address.strip(),
                    "aadhar": aadhar.strip(),
                    "doctor_name": doc_name,
                    "unit_id": chosen_room_no,
                    "room_category": cat,
                    "is_ac": str(is_ac_req),
                    "room_charge_rate": str(bk["room_charge"]),
                    "dr_consult_rate": str(bk["dr_consultation"]),
                    "duty_dr_rate": str(bk["duty_dr"]),
                    "nursing_rate": str(bk["nursing"]),
                    "daily_rate_snapshot": str(bk["daily_total"]),
                    "reg_fee": str(actual_reg),
                    "reg_mode": reg_mode if actual_reg > 0 else "None",
                    "advance_cash": str(adv_cash),
                    "advance_phonepe": str(adv_phonepe),
                    "advance_paid": str(total_adv),
                    "status": "Admitted",
                    "discharge_date": "",
                    "custom_days": ""
                }])

                st.session_state.db["patients"] = pd.concat([patients_df, new_pat], ignore_index=True)
                rooms_df.loc[rooms_df["room_no"].astype(str) == chosen_room_no, "status"] = "Occupied"
                rooms_df.loc[rooms_df["room_no"].astype(str) == chosen_room_no, "current_ip_no"] = ip_no.strip()
                st.session_state.db["rooms"] = rooms_df

                sync_sheet_df("Patients", st.session_state.db["patients"])
                sync_sheet_df("Rooms_Master", rooms_df)
                st.success(f"Patient {p_name} ({ip_no}) admitted to Room {chosen_room_no}!")
                st.rerun()

# ==============================================================================
# VIEW 2: DAILY CHARGES, ADVANCE, ROOM SHIFT + INLINE CHECKBOX EDIT/DELETE
# ==============================================================================
elif st.session_state.active_nav == "Daily":
    st.subheader("💉 Daily Charges, Advance & Room / AC Shift")

    if patients_df.empty:
        st.warning("No patients available. Admit a patient from Home first.")
    else:
        pat_opts = {
            f"{r['ip_no']} — {r['patient_name']} (Room {r['unit_id']} | {r['status']})": idx
            for idx, r in patients_df.iterrows()
        }
        sel_p_lbl = st.selectbox("Select Patient", list(pat_opts.keys()), key="daily_pat_sel")
        p_idx = pat_opts[sel_p_lbl]
        pat = patients_df.loc[p_idx]
        cur_ip = str(pat["ip_no"])

        # Room / AC Shift Expander
        with st.expander("🔄 Room / AC Shift (Change Room or AC / Non-AC Mid-Stay)", expanded=False):
            sc1, sc2, sc3 = st.columns([2, 1, 1])
            avail_r = rooms_df[rooms_df["status"].astype(str).str.lower() != "occupied"]
            r_list = [f"{r['room_no']} — {r['category']}" for _, r in avail_r.iterrows()]
            new_r_sel = sc1.selectbox("Shift to Vacant Room", r_list if r_list else ["Keep Current Room"])
            new_ac = sc2.checkbox("Enable AC (+₹500 for Single)", value=str(pat["is_ac"]).lower() in ("true", "yes", "1"))
            if sc3.button("Apply Room Shift", use_container_width=True):
                old_room = str(pat["unit_id"])
                target_room = old_room if new_r_sel == "Keep Current Room" else new_r_sel.split(" — ")[0].strip()
                r_row = rooms_df[rooms_df["room_no"].astype(str) == target_room].iloc[0]
                bk = get_room_tariff_breakdown(r_row, is_ac=new_ac)

                if target_room != old_room:
                    rooms_df.loc[rooms_df["room_no"].astype(str) == old_room, ["status", "current_ip_no"]] = ["Vacant", ""]
                    rooms_df.loc[rooms_df["room_no"].astype(str) == target_room, ["status", "current_ip_no"]] = ["Occupied", cur_ip]
                    st.session_state.db["rooms"] = rooms_df
                    sync_sheet_df("Rooms_Master", rooms_df)

                patients_df.at[p_idx, "unit_id"] = target_room
                patients_df.at[p_idx, "room_category"] = r_row["category"]
                patients_df.at[p_idx, "is_ac"] = str(new_ac)
                patients_df.at[p_idx, "room_charge_rate"] = str(bk["room_charge"])
                patients_df.at[p_idx, "dr_consult_rate"] = str(bk["dr_consultation"])
                patients_df.at[p_idx, "duty_dr_rate"] = str(bk["duty_dr"])
                patients_df.at[p_idx, "nursing_rate"] = str(bk["nursing"])
                patients_df.at[p_idx, "daily_rate_snapshot"] = str(bk["daily_total"])
                st.session_state.db["patients"] = patients_df
                sync_sheet_df("Patients", patients_df)
                st.success(f"Shifted to Room {target_room} (₹{int(bk['daily_total'])}/day)!")
                st.rerun()

        # Updated Charge Checkboxes:
        # Removed: Duty Doctor, Dr. Ram Kumar MD, Nursing / Extra
        # Added: Extra, Others
        st.markdown("#### Select Charges / Tests")
        charge_items = [
            "Medicine", "Oxygen", "Nebulization", "Blood Transfusion",
            "ECG", "OT Charge", "RBS", "Lab / Scan",
            "Referral Dr", "Half Day Room", "Advance", "Extra", "Others"
        ]
        selected_cats = []
        grid_cols = st.columns(4)
        for i, cname in enumerate(charge_items):
            if grid_cols[i % 4].checkbox(cname, key=f"chk_charge_{cname}"):
                selected_cats.append(cname)

        # Entry Date allows selecting ANY past/previous date (e.g., 18th, 19th, 20th, 21st)
        entry_dt = st.date_input("Entry Date (Select any previous or current date)", value=date.today(), key="daily_entry_date")

        if selected_cats:
            with st.form("save_daily_entries_form", clear_on_submit=True):
                new_rows = []
                for cat in selected_cats:
                    st.markdown(f"**{cat}**")
                    fc1, fc2, fc3, fc4 = st.columns([2, 1, 1, 1])
                    desc_placeholder = "Enter item / procedure details" if cat in ("Extra", "Others") else f"{cat} details (optional)"
                    desc_val = fc1.text_input(f"Description ({cat})", placeholder=desc_placeholder, key=f"desc_{cat}")
                    qty_val = fc2.number_input(f"Qty / Hrs ({cat})", min_value=0.5, value=1.0, step=0.5, key=f"qty_{cat}")
                    # Pre-fill standard rate if available
                    std_rate = 0.0
                    t_match = tariffs_df[tariffs_df["label"].str.lower().str.contains(cat.split()[0].lower(), na=False)]
                    if not t_match.empty and cat not in ("Medicine", "Lab / Scan", "Advance", "Extra", "Others", "Half Day Room"):
                        std_rate = safe_float(t_match.iloc[0]["amount"], 0.0)
                    rate_val = fc3.number_input(f"Amount / Rate ₹ ({cat})", min_value=0.0, value=std_rate, step=50.0, key=f"rate_{cat}")
                    pmode = fc4.selectbox(f"Mode ({cat})", ["Billed", "Cash", "PhonePe"], key=f"mode_{cat}")

                    total_line = 0.0 if cat == "Half Day Room" else round(qty_val * rate_val, 2)
                    new_rows.append({
                        "entry_id": f"E-{int(time.time()*1000)}-{cat[:3]}",
                        "ip_no": cur_ip,
                        "entry_date": fmt_date_ddmmyyyy(entry_dt),
                        "category": cat,
                        "description": desc_val.strip(),
                        "qty_days": str(qty_val),
                        "rate": str(rate_val),
                        "amount": str(total_line),
                        "pay_mode": pmode,
                        "notes": ""
                    })

                if st.form_submit_button("💾 Save Selected Entries", use_container_width=True, type="primary"):
                    add_df = pd.DataFrame(new_rows)
                    st.session_state.db["entries"] = pd.concat([entries_df, add_df], ignore_index=True)
                    sync_sheet_df("Entries", st.session_state.db["entries"])
                    st.success(f"Saved {len(new_rows)} entries on {fmt_date_ddmmyyyy(entry_dt)}!")
                    st.rerun()

        st.divider()
        # INLINE EDIT, SAVE & CHECKBOX DELETE RIGHT HERE ON DAILY CHARGES PAGE
        st.markdown(f"#### 📋 Logged Entries for {pat['patient_name']} ({cur_ip}) — Edit, Save & Checkbox Delete")
        pat_entries = entries_df[entries_df["ip_no"].astype(str) == cur_ip].copy()

        if pat_entries.empty:
            st.info("No daily entries recorded yet for this patient.")
        else:
            sel_all_daily = st.checkbox("Select All Entries for Delete", key="daily_select_all_chk")
            edit_df = pat_entries[["entry_id", "entry_date", "category", "description", "qty_days", "rate", "amount", "pay_mode"]].copy()
            edit_df.insert(0, "Select", sel_all_daily)

            edited_daily = st.data_editor(
                edit_df,
                hide_index=True,
                use_container_width=True,
                disabled=["entry_id"],
                column_config={
                    "Select": st.column_config.CheckboxColumn("Select", default=False),
                    "entry_id": st.column_config.TextColumn("ID", width="small"),
                    "entry_date": st.column_config.TextColumn("Date (DD-MM-YYYY)"),
                    "category": st.column_config.TextColumn("Category"),
                    "description": st.column_config.TextColumn("Description"),
                    "qty_days": st.column_config.TextColumn("Qty"),
                    "rate": st.column_config.TextColumn("Rate"),
                    "amount": st.column_config.TextColumn("Amount (₹)"),
                    "pay_mode": st.column_config.TextColumn("Mode"),
                },
                key=f"daily_inline_editor_{cur_ip}"
            )

            b1, b2, b3 = st.columns(3)
            if b1.button("💾 Save Edited Entries", use_container_width=True, type="primary"):
                for _, row in edited_daily.iterrows():
                    eid = row["entry_id"]
                    mask = entries_df["entry_id"] == eid
                    for col in ["entry_date", "category", "description", "qty_days", "rate", "amount", "pay_mode"]:
                        entries_df.loc[mask, col] = str(row[col])
                st.session_state.db["entries"] = entries_df
                sync_sheet_df("Entries", entries_df)
                st.success("All inline edits saved!")
                st.rerun()

            if b2.button("🗑️ Delete Checked Entries", use_container_width=True):
                ids_to_del = edited_daily[edited_daily["Select"] == True]["entry_id"].tolist()
                if ids_to_del:
                    entries_df = entries_df[~entries_df["entry_id"].isin(ids_to_del)].reset_index(drop=True)
                    st.session_state.db["entries"] = entries_df
                    sync_sheet_df("Entries", entries_df)
                    st.success(f"Deleted {len(ids_to_del)} selected entry(s)!")
                    st.rerun()
                else:
                    st.warning("Tick at least one checkbox to delete.")

            if b3.button("⚠️ Delete ALL Patient Entries", use_container_width=True):
                entries_df = entries_df[entries_df["ip_no"].astype(str) != cur_ip].reset_index(drop=True)
                st.session_state.db["entries"] = entries_df
                sync_sheet_df("Entries", entries_df)
                st.success("All entries for this patient deleted!")
                st.rerun()

# ==============================================================================
# VIEW 3: FINAL BILL (2 TYPES) & BREAK-UP BILL (WITH + ADD ROW & TOP CONTROLS)
# ==============================================================================
elif st.session_state.active_nav == "FinalBill":
    st.subheader("🧾 Final Bill (2 Types) & Hospital Break-Up Bill")

    if patients_df.empty:
        st.warning("No patients available.")
    else:
        pat_opts = {
            f"{r['ip_no']} — {r['patient_name']} ({r['status']} | Room {r['unit_id']})": idx
            for idx, r in patients_df.iterrows()
        }
        sel_p_lbl = st.selectbox("Select Patient (Admitted or Discharged)", list(pat_opts.keys()), key="fb_pat_sel")
        p_idx = pat_opts[sel_p_lbl]
        pat = patients_df.loc[p_idx]

        # TOP CONTROLS: Discharge Date & Room Days (use 0.5 for half day) placed ABOVE the bill!
        tc1, tc2, tc3 = st.columns([1.2, 1.2, 1.2])
        default_disch = parse_date_str(pat["discharge_date"]) if str(pat.get("discharge_date", "")).strip() else date.today()
        disch_dt_top = tc1.date_input("Bill / Discharge Date (Select past or current date)", value=default_disch, key="fb_disch_top")
        admit_d_obj = parse_date_str(pat["admit_date"])
        calc_days_default = max(0.5, float((disch_dt_top - admit_d_obj).days + 1)) if disch_dt_top >= admit_d_obj else 1.0
        room_days_top = tc2.number_input("Room Days (use 0.5 for half day)", min_value=0.5, value=calc_days_default, step=0.5, key="fb_days_top")
        discount_top = tc3.number_input("Doctor Discount on Hospital Bill (₹)", min_value=0.0, value=0.0, step=100.0, key="fb_disc_top")

        bill_calc = build_patient_bill_matrix(
            pat, entries_df,
            target_end_date=disch_dt_top,
            override_days=room_days_top,
            discount=discount_top
        )

        sub_t1, sub_t2, sub_t3, sub_t4 = st.tabs([
            "🏥 1. Final Bill — Hospital Charges Only",
            "📑 2. Final Bill — Complete (All Estimate Items)",
            "📋 3. Hospital Break-Up Bill (Auto-Linked & + Add Row)",
            "🏁 4. Discharge & Release Bed"
        ])

        # TAB 1: FINAL BILL 1 — HOSPITAL CHARGES ONLY (Excludes Medicine & Lab)
        with sub_t1:
            st.caption("Includes Room, Dr. Consultation, Duty Doctor, Nursing, Procedures & Extra charges (Excludes Medicines & Lab).")
            xl_hosp = export_bill_to_excel(pat, bill_calc, bill_title="FINAL BILL (HOSPITAL CHARGES)", hospital_only=True)
            st.download_button(
                f"📥 Save Hospital Final Bill as Excel (.xlsx) → {str(pat['ip_no']).replace('/','_')}_{pat['patient_name']}",
                data=xl_hosp,
                file_name=f"Final_Hospital_Bill_{str(pat['ip_no']).replace('/','_')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
            html_fb1 = render_printable_bill_html(pat, bill_calc, bill_title="FINAL BILL (HOSPITAL CHARGES)", hospital_only=True, bill_id="fb1_print")
            st.components.v1.html(f"""
                <div style="text-align:right; margin-bottom:8px;">
                    <button onclick="window.print()" style="background:#2563eb; color:#fff; border:none; padding:8px 18px; border-radius:6px; font-weight:700; cursor:pointer;">🖨️ Print Final Bill (Hospital Only)</button>
                </div>
                {html_fb1}
            """, height=580, scrolling=True)

        # TAB 2: FINAL BILL 2 — COMPLETE FINAL BILL (All Estimate Bill items)
        with sub_t2:
            st.caption("Complete Final Bill containing all Hospital Charges, Medicines, Lab & Procedures (Zero-value rows automatically hidden).")
            xl_full = export_bill_to_excel(pat, bill_calc, bill_title="FINAL BILL", hospital_only=False)
            st.download_button(
                f"📥 Save Complete Final Bill as Excel (.xlsx) → {str(pat['ip_no']).replace('/','_')}_{pat['patient_name']}",
                data=xl_full,
                file_name=f"Final_Complete_Bill_{str(pat['ip_no']).replace('/','_')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
            html_fb2 = render_printable_bill_html(pat, bill_calc, bill_title="FINAL BILL", hospital_only=False, bill_id="fb2_print")
            st.components.v1.html(f"""
                <div style="text-align:right; margin-bottom:8px;">
                    <button onclick="window.print()" style="background:#2563eb; color:#fff; border:none; padding:8px 18px; border-radius:6px; font-weight:700; cursor:pointer;">🖨️ Print Complete Final Bill</button>
                </div>
                {html_fb2}
            """, height=580, scrolling=True)

        # TAB 3: HOSPITAL BREAK-UP BILL (Auto-fetches Final Bill 1 into Particulars 1 + '+' button to add rows)
        with sub_t3:
            b_dt = st.date_input("Break-Up Bill Date", value=disch_dt_top, key="bu_date")

            # Auto-fetched values from Final Bill 1 (Hospital Charges), Medicines, and Lab
            hosp_auto_amt = float(round(bill_calc["hosp_total"], 2))
            med_auto_amt = float(round(bill_calc["med_total"], 2))
            lab_auto_amt = float(round(bill_calc["lab_total"], 2))

            p1_col, a1_col = st.columns([2.5, 1])
            p1_txt = p1_col.text_input("Particulars 1", value="HOSPITAL BILL AND CONSULTATION CHARGES", key="bu_p1")
            a1_val = a1_col.number_input("Amount (₹) 1", min_value=0.0, value=hosp_auto_amt, step=100.0, key=f"bu_a1_{pat['ip_no']}_{hosp_auto_amt}")

            p2_col, a2_col = st.columns([2.5, 1])
            p2_txt = p2_col.text_input("Particulars 2", value="MEDICINES BILL", key="bu_p2")
            a2_val = a2_col.number_input("Amount (₹) 2", min_value=0.0, value=med_auto_amt, step=100.0, key=f"bu_a2_{pat['ip_no']}_{med_auto_amt}")

            p3_col, a3_col = st.columns([2.5, 1])
            p3_txt = p3_col.text_input("Particulars 3", value="LAB INVESTIGATIONS", key="bu_p3")
            a3_val = a3_col.number_input("Amount (₹) 3", min_value=0.0, value=lab_auto_amt, step=100.0, key=f"bu_a3_{pat['ip_no']}_{lab_auto_amt}")

            breakup_items = [(p1_txt, a1_val), (p2_txt, a2_val), (p3_txt, a3_val)]

            for extra_i in range(st.session_state.breakup_extra_rows):
                row_num = 4 + extra_i
                ec_p, ec_a = st.columns([2.5, 1])
                ep_val = ec_p.text_input(f"Particulars {row_num}", placeholder="e.g., U/S ABDOMEN & X-RAY CHEST PA VIEW", key=f"bu_p_{row_num}")
                ea_val = ec_a.number_input(f"Amount (₹) {row_num}", min_value=0.0, value=0.0, step=100.0, key=f"bu_a_{row_num}")
                breakup_items.append((ep_val, ea_val))

            plus_c1, plus_c2 = st.columns([1, 3])
            if plus_c1.button("➕ Add Particulars Row", use_container_width=True):
                st.session_state.breakup_extra_rows += 1
                st.rerun()

            docx_bytes = export_breakup_to_docx(pat, breakup_items, fmt_date_ddmmyyyy(b_dt), fmt_date_ddmmyyyy(disch_dt_top))
            st.download_button(
                f"📥 Save Break-Up Bill as MS Word (.docx) → {str(pat['ip_no']).replace('/','_')}_{pat['patient_name']}",
                data=docx_bytes,
                file_name=f"BreakUp_Bill_{str(pat['ip_no']).replace('/','_')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )

            bu_html = render_breakup_bill_html(pat, breakup_items, fmt_date_ddmmyyyy(b_dt), fmt_date_ddmmyyyy(disch_dt_top))
            st.components.v1.html(f"""
                <div style="text-align:right; margin-bottom:8px;">
                    <button onclick="window.print()" style="background:#2563eb; color:#fff; border:none; padding:8px 18px; border-radius:6px; font-weight:700; cursor:pointer;">🖨️ Print Break-Up Bill</button>
                </div>
                {bu_html}
            """, height=560, scrolling=True)

        # TAB 4: DISCHARGE & BED RELEASE
        with sub_t4:
            st.info(f"Current Status: **{pat['status']}** | Room: **{pat['unit_id']}** | Discharge Date Selected Above: **{fmt_date_ddmmyyyy(disch_dt_top)}**")
            if st.button("✅ Confirm Discharge & Release Room Bed", type="primary"):
                patients_df.at[p_idx, "status"] = "Discharged"
                patients_df.at[p_idx, "discharge_date"] = fmt_date_ddmmyyyy(disch_dt_top)
                patients_df.at[p_idx, "custom_days"] = str(room_days_top)
                st.session_state.db["patients"] = patients_df

                rooms_df.loc[rooms_df["room_no"].astype(str) == str(pat["unit_id"]), ["status", "current_ip_no"]] = ["Vacant", ""]
                st.session_state.db["rooms"] = rooms_df

                sync_sheet_df("Patients", patients_df)
                sync_sheet_df("Rooms_Master", rooms_df)
                st.success(f"Patient {pat['patient_name']} discharged and Room {pat['unit_id']} is now Vacant!")
                st.rerun()

# ==============================================================================
# VIEW 4: EXPENDITURE & HANDOVER (WITH INLINE EDIT / SAVE / DELETE TABLE BELOW)
# ==============================================================================
elif st.session_state.active_nav == "Expenditure":
    st.subheader("💸 Daily IP / Ward Expenditure & Owner Handover")

    today_str = fmt_date_ddmmyyyy(date.today())
    today_exp = exp_df[exp_df["exp_date"].astype(str) == today_str] if not exp_df.empty else pd.DataFrame()
    cash_exp_sum = sum(safe_float(x) for x in today_exp["cash_amount"]) if not today_exp.empty else 0.0
    phonepe_exp_sum = sum(safe_float(x) for x in today_exp["phonepe_amount"]) if not today_exp.empty else 0.0

    # Today's cash collected from admissions + daily entries
    today_adm_cash = sum(safe_float(r["advance_cash"]) for _, r in patients_df.iterrows() if str(r["admit_date"]) == today_str) if not patients_df.empty else 0.0
    today_ent_cash = sum(safe_float(r["amount"]) for _, r in entries_df.iterrows() if str(r["entry_date"]) == today_str and str(r["pay_mode"]) == "Cash") if not entries_df.empty else 0.0
    today_ent_pp = sum(safe_float(r["amount"]) for _, r in entries_df.iterrows() if str(r["entry_date"]) == today_str and str(r["pay_mode"]) == "PhonePe") if not entries_df.empty else 0.0
    today_adm_pp = sum(safe_float(r["advance_phonepe"]) for _, r in patients_df.iterrows() if str(r["admit_date"]) == today_str) if not patients_df.empty else 0.0

    total_cash_col = today_adm_cash + today_ent_cash
    total_pp_col = today_adm_pp + today_ent_pp
    net_cash_handover = total_cash_col - cash_exp_sum

    em1, em2, em3, em4 = st.columns(4)
    em1.metric("Cash Collected (Today)", f"₹{int(total_cash_col):,}")
    em2.metric("PhonePe Collected (Today)", f"₹{int(total_pp_col):,}")
    em3.metric("Cash Expenditure (Today)", f"₹{int(cash_exp_sum):,}", delta=f"PhonePe Exp: ₹{int(phonepe_exp_sum):,}", delta_color="off")
    em4.metric("Net Cash to Handover", f"₹{int(net_cash_handover):,}")

    col_left, col_right = st.columns(2)
    with col_left:
        st.markdown("#### ➕ Add IP / Ward Expenditure")
        with st.form("add_exp_form", clear_on_submit=True):
            exp_cat = st.selectbox("Expense Category", ["Ward Supplies", "Housekeeping / Cleaning", "Lab / Outsource", "Staff Tea / Food", "Maintenance / Electrical", "Medicine Purchase", "Other"])
            exp_det = st.text_input("Details", placeholder="Enter expense details")
            ec1, ec2, ec3 = st.columns(3)
            exp_cash = ec1.number_input("Cash Paid (₹)", min_value=0.0, value=0.0, step=50.0)
            exp_pp = ec2.number_input("PhonePe Paid (₹)", min_value=0.0, value=0.0, step=50.0)
            exp_dt = ec3.date_input("Date", value=date.today())

            if st.form_submit_button("💾 Save Expenditure", use_container_width=True, type="primary"):
                if exp_cash > 0 or exp_pp > 0:
                    new_x = pd.DataFrame([{
                        "exp_id": f"X-{int(time.time()*1000)}",
                        "exp_date": fmt_date_ddmmyyyy(exp_dt),
                        "exp_type": "Expenditure",
                        "category": exp_cat,
                        "details": exp_det.strip(),
                        "cash_amount": str(exp_cash),
                        "phonepe_amount": str(exp_pp),
                        "notes": ""
                    }])
                    st.session_state.db["expenditures"] = pd.concat([exp_df, new_x], ignore_index=True)
                    sync_sheet_df("Expenditures", st.session_state.db["expenditures"])
                    st.success("Expenditure saved!")
                    st.rerun()

    with col_right:
        st.markdown(f"#### 🤝 Handover Cash to Owner ({DOCTOR_HEADER})")
        with st.form("add_handover_form", clear_on_submit=True):
            ho_amt = st.number_input("Cash Handed Over to Owner (₹)", min_value=0.0, value=0.0, step=500.0)
            ho_notes = st.text_input("Handover Notes", placeholder="e.g., Evening shift closing")
            ho_dt = st.date_input("Handover Date", value=date.today())
            if st.form_submit_button("✅ Save Owner Handover", use_container_width=True):
                if ho_amt > 0:
                    new_h = pd.DataFrame([{
                        "exp_id": f"H-{int(time.time()*1000)}",
                        "exp_date": fmt_date_ddmmyyyy(ho_dt),
                        "exp_type": "Owner Handover",
                        "category": "Cash Handover",
                        "details": ho_notes.strip() or "Owner Handover",
                        "cash_amount": str(ho_amt),
                        "phonepe_amount": "0",
                        "notes": ho_notes.strip()
                    }])
                    st.session_state.db["expenditures"] = pd.concat([exp_df, new_h], ignore_index=True)
                    sync_sheet_df("Expenditures", st.session_state.db["expenditures"])
                    st.success("Owner handover recorded!")
                    st.rerun()

    st.divider()
    # INLINE TABLE DIRECTLY BELOW EXPENDITURE TO EDIT, SAVE, AND DELETE
    st.markdown("#### 📋 Expenditure & Handover Entries — Edit, Save & Delete Directly")
    if exp_df.empty:
        st.info("No expenditure or handover entries yet.")
    else:
        sel_all_exp = st.checkbox("Select All Expenditure Entries", key="exp_sel_all")
        exp_edit_view = exp_df[["exp_id", "exp_date", "exp_type", "category", "details", "cash_amount", "phonepe_amount"]].copy()
        exp_edit_view.insert(0, "Select", sel_all_exp)

        edited_exp = st.data_editor(
            exp_edit_view,
            hide_index=True,
            use_container_width=True,
            disabled=["exp_id"],
            column_config={
                "Select": st.column_config.CheckboxColumn("Select", default=False),
                "exp_id": st.column_config.TextColumn("ID", width="small"),
                "exp_date": st.column_config.TextColumn("Date"),
                "exp_type": st.column_config.TextColumn("Type"),
                "category": st.column_config.TextColumn("Category"),
                "details": st.column_config.TextColumn("Details"),
                "cash_amount": st.column_config.TextColumn("Cash (₹)"),
                "phonepe_amount": st.column_config.TextColumn("PhonePe (₹)"),
            },
            key="exp_inline_editor"
        )

        xb1, xb2, xb3 = st.columns(3)
        if xb1.button("💾 Save Edited Expenditures", use_container_width=True, type="primary"):
            for _, row in edited_exp.iterrows():
                xid = row["exp_id"]
                mask = exp_df["exp_id"] == xid
                for col in ["exp_date", "exp_type", "category", "details", "cash_amount", "phonepe_amount"]:
                    exp_df.loc[mask, col] = str(row[col])
            st.session_state.db["expenditures"] = exp_df
            sync_sheet_df("Expenditures", exp_df)
            st.success("Expenditure edits saved!")
            st.rerun()

        if xb2.button("🗑️ Delete Selected Expenditures", use_container_width=True):
            del_ids = edited_exp[edited_exp["Select"] == True]["exp_id"].tolist()
            if del_ids:
                exp_df = exp_df[~exp_df["exp_id"].isin(del_ids)].reset_index(drop=True)
                st.session_state.db["expenditures"] = exp_df
                sync_sheet_df("Expenditures", exp_df)
                st.success(f"Deleted {len(del_ids)} record(s)!")
                st.rerun()
            else:
                st.warning("Tick at least one checkbox to delete.")

        if xb3.button("⚠️ Delete All Checked / Bulk Clean", use_container_width=True):
            del_ids = edited_exp[edited_exp["Select"] == True]["exp_id"].tolist()
            if del_ids:
                exp_df = exp_df[~exp_df["exp_id"].isin(del_ids)].reset_index(drop=True)
                st.session_state.db["expenditures"] = exp_df
                sync_sheet_df("Expenditures", exp_df)
                st.success("Bulk delete completed!")
                st.rerun()

# ==============================================================================
# VIEW 5: 1-MONTH HISTORY & EDIT / CLEAN DELETE + TARIFFS & ROOMS MASTER
# ==============================================================================
elif st.session_state.active_nav == "History":
    st.subheader("📂 1-Month History & Edit / Clean Delete")

    ht1, ht2, ht3, ht4 = st.tabs([
        "🏥 Patients & Admission Slip",
        "💳 Entries / Charges",
        "💸 Expenses & Handovers",
        "⚙️ Tariffs & Rooms"
    ])

    # TAB 1: PATIENTS & ADMISSION SLIP WITH CHECKBOXES + SELECT ALL + EDIT/SAVE/DELETE
    with ht1:
        if patients_df.empty:
            st.info("No patient records found.")
        else:
            sel_all_p = st.checkbox("Select All Patients", key="hist_p_sel_all")
            p_view = patients_df[[
                "ip_no", "admit_date", "patient_name", "age_sex", "phone",
                "doctor_name", "unit_id", "room_category", "daily_rate_snapshot",
                "reg_fee", "advance_paid", "status", "discharge_date"
            ]].copy()
            p_view.insert(0, "Select", sel_all_p)

            edited_p = st.data_editor(
                p_view,
                hide_index=True,
                use_container_width=True,
                disabled=["ip_no"],
                column_config={"Select": st.column_config.CheckboxColumn("Select", default=False)},
                key="hist_p_editor"
            )

            pb1, pb2 = st.columns(2)
            if pb1.button("💾 Save Patient Changes", use_container_width=True, type="primary"):
                for _, row in edited_p.iterrows():
                    mask = patients_df["ip_no"].astype(str) == str(row["ip_no"])
                    for col in ["admit_date", "patient_name", "age_sex", "phone", "doctor_name", "unit_id", "room_category", "daily_rate_snapshot", "reg_fee", "advance_paid", "status", "discharge_date"]:
                        patients_df.loc[mask, col] = str(row[col])
                st.session_state.db["patients"] = patients_df
                sync_sheet_df("Patients", patients_df)
                st.success("Patient records updated!")
                st.rerun()

            if pb2.button("🗑️ Delete Selected Patients", use_container_width=True):
                ips_del = edited_p[edited_p["Select"] == True]["ip_no"].astype(str).tolist()
                if ips_del:
                    # Free rooms occupied by deleted patients
                    rooms_df.loc[rooms_df["current_ip_no"].astype(str).isin(ips_del), ["status", "current_ip_no"]] = ["Vacant", ""]
                    patients_df = patients_df[~patients_df["ip_no"].astype(str).isin(ips_del)].reset_index(drop=True)
                    st.session_state.db["patients"] = patients_df
                    st.session_state.db["rooms"] = rooms_df
                    sync_sheet_df("Patients", patients_df)
                    sync_sheet_df("Rooms_Master", rooms_df)
                    st.success(f"Deleted {len(ips_del)} patient record(s)!")
                    st.rerun()
                else:
                    st.warning("Select at least one checkbox to delete.")

    # TAB 2: ENTRIES / CHARGES WITH CHECKBOXES + SELECT ALL + EDIT/SAVE/DELETE
    with ht2:
        if entries_df.empty:
            st.info("No entries found.")
        else:
            sel_all_he = st.checkbox("Select All Entries", key="hist_e_sel_all")
            he_view = entries_df[["entry_id", "ip_no", "entry_date", "category", "description", "qty_days", "rate", "amount", "pay_mode"]].copy()
            he_view.insert(0, "Select", sel_all_he)

            edited_he = st.data_editor(
                he_view,
                hide_index=True,
                use_container_width=True,
                disabled=["entry_id"],
                column_config={"Select": st.column_config.CheckboxColumn("Select", default=False)},
                key="hist_e_editor"
            )

            eb1, eb2 = st.columns(2)
            if eb1.button("💾 Save Entry Changes", use_container_width=True, type="primary"):
                for _, row in edited_he.iterrows():
                    mask = entries_df["entry_id"] == row["entry_id"]
                    for col in ["ip_no", "entry_date", "category", "description", "qty_days", "rate", "amount", "pay_mode"]:
                        entries_df.loc[mask, col] = str(row[col])
                st.session_state.db["entries"] = entries_df
                sync_sheet_df("Entries", entries_df)
                st.success("Entries updated!")
                st.rerun()

            if eb2.button("🗑️ Delete Selected Entries", use_container_width=True):
                e_del = edited_he[edited_he["Select"] == True]["entry_id"].tolist()
                if e_del:
                    entries_df = entries_df[~entries_df["entry_id"].isin(e_del)].reset_index(drop=True)
                    st.session_state.db["entries"] = entries_df
                    sync_sheet_df("Entries", entries_df)
                    st.success(f"Deleted {len(e_del)} entry(s)!")
                    st.rerun()
                else:
                    st.warning("Select at least one checkbox to delete.")

    # TAB 3: EXPENSES & HANDOVERS WITH CHECKBOXES + SELECT ALL + EDIT/SAVE/DELETE
    with ht3:
        if exp_df.empty:
            st.info("No expenses found.")
        else:
            sel_all_hx = st.checkbox("Select All Expenses", key="hist_x_sel_all")
            hx_view = exp_df[["exp_id", "exp_date", "exp_type", "category", "details", "cash_amount", "phonepe_amount"]].copy()
            hx_view.insert(0, "Select", sel_all_hx)

            edited_hx = st.data_editor(
                hx_view,
                hide_index=True,
                use_container_width=True,
                disabled=["exp_id"],
                column_config={"Select": st.column_config.CheckboxColumn("Select", default=False)},
                key="hist_x_editor"
            )

            hb1, hb2 = st.columns(2)
            if hb1.button("💾 Save Expense Changes", use_container_width=True, type="primary"):
                for _, row in edited_hx.iterrows():
                    mask = exp_df["exp_id"] == row["exp_id"]
                    for col in ["exp_date", "exp_type", "category", "details", "cash_amount", "phonepe_amount"]:
                        exp_df.loc[mask, col] = str(row[col])
                st.session_state.db["expenditures"] = exp_df
                sync_sheet_df("Expenditures", exp_df)
                st.success("Expenses updated!")
                st.rerun()

            if hb2.button("🗑️ Delete Selected Expenses", use_container_width=True):
                x_del = edited_hx[edited_hx["Select"] == True]["exp_id"].tolist()
                if x_del:
                    exp_df = exp_df[~exp_df["exp_id"].isin(x_del)].reset_index(drop=True)
                    st.session_state.db["expenditures"] = exp_df
                    sync_sheet_df("Expenditures", exp_df)
                    st.success(f"Deleted {len(x_del)} expense(s)!")
                    st.rerun()
                else:
                    st.warning("Select at least one checkbox to delete.")

    # TAB 4: TARIFFS & ROOMS MASTER (HOSPITAL ROOM TARIFF CHART + GOOGLE SHEETS SYNC)
    with ht4:
        st.markdown("### 🏥 Hospital Room Tariff Master (Auto-Applied to All Patients & Editable Anytime)")
        st.info(
            "**Standard Tariff Rules:** General Ward = ₹1,500 + ₹800 Dr + ₹400 Duty Dr + ₹300 Nursing (**₹3,000/day**) | "
            "Single Non-A/C = ₹3,000 + ₹1,000 Dr + ₹600 Duty Dr + ₹400 Nursing (**₹5,000/day**, +₹500 if A/C requested = **₹5,500**) | "
            "Deluxe Room (A/C) = ₹4,500 + ₹1,000 Dr + ₹600 Duty Dr + ₹400 Nursing (**₹6,500/day**)."
        )

        rc1, rc2 = st.columns([1.6, 1.1])
        with rc1:
            st.markdown("#### Rooms Master (Edit Room Rates / Breakdown / Status)")
            edited_rooms = st.data_editor(
                rooms_df,
                hide_index=True,
                use_container_width=True,
                key="rooms_master_editor"
            )
            rb1, rb2 = st.columns(2)
            if rb1.button("💾 Save & Upload Rooms Master to Google Sheets", use_container_width=True, type="primary"):
                for idx, r in edited_rooms.iterrows():
                    tot = safe_float(r["room_charge"]) + safe_float(r["dr_consultation"]) + safe_float(r["duty_dr"]) + safe_float(r["nursing"])
                    edited_rooms.at[idx, "daily_rate"] = int(tot)
                st.session_state.db["rooms"] = edited_rooms
                sync_sheet_df("Rooms_Master", edited_rooms)
                st.success("Rooms Master updated and synced to Google Sheets!")
                st.rerun()

            if rb2.button("🔄 Reset to Official Hospital Room Tariff Chart", use_container_width=True):
                reset_df = pd.DataFrame(DEFAULT_ROOMS)
                # Preserve current occupancy
                for idx, r in reset_df.iterrows():
                    old_m = rooms_df[rooms_df["room_no"].astype(str) == str(r["room_no"])]
                    if not old_m.empty:
                        reset_df.at[idx, "status"] = old_m.iloc[0]["status"]
                        reset_df.at[idx, "current_ip_no"] = old_m.iloc[0]["current_ip_no"]
                st.session_state.db["rooms"] = reset_df
                sync_sheet_df("Rooms_Master", reset_df)
                st.success("Official Hospital Room Tariff Chart applied & synced to Google Sheets!")
                st.rerun()

        with rc2:
            st.markdown("#### Service Tariffs (Edit Standard Rates)")
            edited_tariffs = st.data_editor(
                tariffs_df,
                hide_index=True,
                use_container_width=True,
                key="service_tariffs_editor"
            )
            if st.button("💾 Save Service Tariffs to Google Sheets", use_container_width=True, type="primary"):
                st.session_state.db["tariffs"] = edited_tariffs
                sync_sheet_df("Service_Tariffs", edited_tariffs)
                st.success("Service Tariffs updated in Google Sheets!")
                st.rerun()
