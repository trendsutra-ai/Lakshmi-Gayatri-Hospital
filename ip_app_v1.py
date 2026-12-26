import base64
import io
import os
import re
from datetime import datetime, timedelta, timezone
from urllib.parse import quote
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
import requests
import streamlit as st
import streamlit.components.v1 as components
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor


def _get_favicon():
    for fn in ["lg_logo.png", "lg_logo.png.png", "transparent.png", "logo.png"]:
        if os.path.exists(fn):
            return fn
    return "🏥"


st.set_page_config(
    page_title="Lakshmi Gayatri Hospital — IP & OT",
    page_icon=_get_favicon(),
    layout="wide",
    initial_sidebar_state="collapsed",
)

IST = timezone(timedelta(hours=5, minutes=30))

HOSPITAL_NAME = "LAKSHMI GAYATRI HOSPITAL"
HOSPITAL_ADDRESS = "D. NO. 45-47-36/2/2, Madeti Gardens, Akkayyapalem, Visakhapatnam-530016, Andhra Pradesh"
HOSPITAL_CONTACT = "Contact : 9090324252"
OWNER_WHATSAPP = "919090324252"

DEFAULT_STAFF_PINS = {
    "Sharon": "5555",
    "Venkatalakshmi": "6666",
    "Eswara Rao": "2222",
    "Dr K.V.Ram Kumar": "1111",
}
DOCTOR_LIST = ["Dr K.V.Ram Kumar", "Duty Doctor", "Referral Doctor"]

# Pen-ticked active running Referral Doctors from hospital sheet (Names only, no phone/amount)
DEFAULT_REFERRAL_DOCTORS = [
    "DR RAJ SEKHAR KENNEDY (NEU.PHY)",
    "DR DEMUDU BABU (NEU.SUR)",
    "DR PHANI KUMAR (NEPHROLOGIST)",
    "DR VIKRAM (GASTRO)",
    "DR RAMANUJAN (GEN.SUR)",
    "DR KIRAN KUMAR (GEN.SUR)",
    "DR NAGESWARA (CARDIO)",
    "DR PRAVEEN (CHEST.PHY)",
    "DR SATEESH CHANDRA (CHEST.PHY)",
    "DR NAGA RAJU (PSYC)",
    "DR PRASANNA KUMAR (PSYC)",
    "DR RAMAKRISHNA (ENT)",
    "DR RAJ SEKHAR (URO)",
    "DR SUNIL ORTHO",
    "DR VENKATESH (PHY)",
]

# Standard date-wise matrix rows matching hospital printed Final Bill (Single-line clean labels)
MATRIX_ROWS = [
    ("REG_FEE", "REGISTRATION CHARGES"),
    ("ROOM", "ROOM CHARGES"),
    ("DR_RAM", "DR. RAM KUMAR MD"),
    ("DUTY_DR", "DUTY DOCTOR CHARGES"),
    ("NURSING", "NURSING CHARGES"),
    ("BLOOD", "BLOOD TRANSFUSION CHARGES"),
    ("NEB", "NEBULIZATION CHARGES"),
    ("OXYGEN", "OXYGEN CHARGES"),
    ("RBS", "RBS CHARGES"),
    ("ECG", "ECG CHARGES"),
    ("OT", "OT / PROCEDURE CHARGES"),
    ("REFERRAL", "REFERRAL DOCTOR CHARGES"),
    ("EXTRA", "EXTRA CHARGES"),
    ("OTHERS", "OTHER CHARGES"),
]

DEFAULT_ROOM_TARIFFS = [
    {"room_no": "101", "floor": "1st Floor", "category": "Single Room (A/C +₹500 on req)", "daily_rate": 3000, "dr_rate": 1000, "duty_rate": 600, "nursing_rate": 400, "status": "Vacant", "current_ip_no": "", "notes": "Single Room A/C (Total 5000)"},
    {"room_no": "102", "floor": "1st Floor", "category": "Single Room (A/C +₹500 on req)", "daily_rate": 3000, "dr_rate": 1000, "duty_rate": 600, "nursing_rate": 400, "status": "Vacant", "current_ip_no": "", "notes": "Single Room A/C (Total 5000)"},
    {"room_no": "103", "floor": "1st Floor", "category": "Single Room (A/C +₹500 on req)", "daily_rate": 3000, "dr_rate": 1000, "duty_rate": 600, "nursing_rate": 400, "status": "Vacant", "current_ip_no": "", "notes": "Single Room A/C (Total 5000)"},
    {"room_no": "104", "floor": "1st Floor", "category": "Single Room (A/C +₹500 on req)", "daily_rate": 3000, "dr_rate": 1000, "duty_rate": 600, "nursing_rate": 400, "status": "Vacant", "current_ip_no": "", "notes": "Single Room A/C (Total 5000)"},
    {"room_no": "105 A", "floor": "1st Floor", "category": "General Ward (3-Sharing)", "daily_rate": 1500, "dr_rate": 800, "duty_rate": 400, "nursing_rate": 300, "status": "Vacant", "current_ip_no": "", "notes": "General Ward (Total 3000)"},
    {"room_no": "105 B", "floor": "1st Floor", "category": "General Ward (3-Sharing)", "daily_rate": 1500, "dr_rate": 800, "duty_rate": 400, "nursing_rate": 300, "status": "Vacant", "current_ip_no": "", "notes": "General Ward (Total 3000)"},
    {"room_no": "105 C", "floor": "1st Floor", "category": "General Ward (3-Sharing)", "daily_rate": 1500, "dr_rate": 800, "duty_rate": 400, "nursing_rate": 300, "status": "Vacant", "current_ip_no": "", "notes": "General Ward (Total 3000)"},
    {"room_no": "106", "floor": "1st Floor", "category": "Deluxe Room", "daily_rate": 4500, "dr_rate": 1000, "duty_rate": 600, "nursing_rate": 400, "status": "Vacant", "current_ip_no": "", "notes": "Deluxe Room A/C (Total 6500)"},
    {"room_no": "201", "floor": "2nd Floor", "category": "Single Room (A/C +₹500 on req)", "daily_rate": 3000, "dr_rate": 1000, "duty_rate": 600, "nursing_rate": 400, "status": "Vacant", "current_ip_no": "", "notes": "Single Room A/C (Total 5000)"},
    {"room_no": "202", "floor": "2nd Floor", "category": "Single Room (A/C +₹500 on req)", "daily_rate": 3000, "dr_rate": 1000, "duty_rate": 600, "nursing_rate": 400, "status": "Vacant", "current_ip_no": "", "notes": "Single Room A/C (Total 5000)"},
    {"room_no": "203", "floor": "2nd Floor", "category": "Single Room (A/C +₹500 on req)", "daily_rate": 3000, "dr_rate": 1000, "duty_rate": 600, "nursing_rate": 400, "status": "Vacant", "current_ip_no": "", "notes": "Single Room A/C (Total 5000)"},
    {"room_no": "204", "floor": "2nd Floor", "category": "Single Room (A/C +₹500 on req)", "daily_rate": 3000, "dr_rate": 1000, "duty_rate": 600, "nursing_rate": 400, "status": "Vacant", "current_ip_no": "", "notes": "Single Room A/C (Total 5000)"},
    {"room_no": "205 A", "floor": "2nd Floor", "category": "General Ward (3-Sharing)", "daily_rate": 1500, "dr_rate": 800, "duty_rate": 400, "nursing_rate": 300, "status": "Vacant", "current_ip_no": "", "notes": "General Ward (Total 3000)"},
    {"room_no": "205 B", "floor": "2nd Floor", "category": "General Ward (3-Sharing)", "daily_rate": 1500, "dr_rate": 800, "duty_rate": 400, "nursing_rate": 300, "status": "Vacant", "current_ip_no": "", "notes": "General Ward (Total 3000)"},
    {"room_no": "205 C", "floor": "2nd Floor", "category": "General Ward (3-Sharing)", "daily_rate": 1500, "dr_rate": 800, "duty_rate": 400, "nursing_rate": 300, "status": "Vacant", "current_ip_no": "", "notes": "General Ward (Total 3000)"},
    {"room_no": "206", "floor": "2nd Floor", "category": "Deluxe Room", "daily_rate": 4500, "dr_rate": 1000, "duty_rate": 600, "nursing_rate": 400, "status": "Vacant", "current_ip_no": "", "notes": "Deluxe Room A/C (Total 6500)"},
    {"room_no": "301", "floor": "3rd Floor", "category": "Single Room (A/C +₹500 on req)", "daily_rate": 3000, "dr_rate": 1000, "duty_rate": 600, "nursing_rate": 400, "status": "Vacant", "current_ip_no": "", "notes": "Single Room A/C (Total 5000)"},
    {"room_no": "302", "floor": "3rd Floor", "category": "Single Room (A/C +₹500 on req)", "daily_rate": 3000, "dr_rate": 1000, "duty_rate": 600, "nursing_rate": 400, "status": "Vacant", "current_ip_no": "", "notes": "Single Room A/C (Total 5000)"},
    {"room_no": "303", "floor": "3rd Floor", "category": "Single Room (A/C +₹500 on req)", "daily_rate": 3000, "dr_rate": 1000, "duty_rate": 600, "nursing_rate": 400, "status": "Vacant", "current_ip_no": "", "notes": "Single Room A/C (Total 5000)"},
    {"room_no": "OT", "floor": "OT Block", "category": "Operation Theatre", "daily_rate": 0, "dr_rate": 0, "duty_rate": 0, "nursing_rate": 0, "status": "Vacant", "current_ip_no": "", "notes": "OT / Procedure Block"},
]

DEFAULT_COMMON_RATES = [
    {"rate_key": "REG_FEE", "label": "Registration Charges", "amount": 0},
    {"rate_key": "DR_RAM_DAILY", "label": "Dr. Ram Kumar MD (Daily Consultation)", "amount": 800},
    {"rate_key": "DUTY_DR_DAILY", "label": "Duty Doctor Charges (Daily)", "amount": 400},
    {"rate_key": "NURSING_DAILY", "label": "Nursing Charges (Daily)", "amount": 300},
    {"rate_key": "AC_ADDON", "label": "Single Room A/C Add-on (Per Day)", "amount": 500},
]


def now_ist() -> datetime:
    return datetime.now(IST)


def today_ddmmyyyy() -> str:
    return now_ist().strftime("%d-%m-%Y")


def fmt_ddmmyyyy(d_val) -> str:
    if hasattr(d_val, "strftime"):
        return d_val.strftime("%d-%m-%Y")
    s = str(d_val or "").strip()
    if len(s) == 10 and s[4] == "-" and s[7] == "-":
        y, m, d = s.split("-")
        return f"{d}-{m}-{y}"
    return s


def parse_ddmmyyyy(s: str):
    try:
        return datetime.strptime(str(s or "").strip()[:10], "%d-%m-%Y").date()
    except Exception:
        return None


def fmt_short_dot(d_str: str) -> str:
    d = parse_ddmmyyyy(d_str)
    if d:
        return d.strftime("%d.%m.%y")
    return str(d_str or "")


def fmt_ordinal_date(d_str: str) -> str:
    d = parse_ddmmyyyy(d_str)
    if not d:
        return str(d_str or "").upper()
    day = d.day
    suf = "TH" if 11 <= day <= 13 else {1: "ST", 2: "ND", 3: "RD"}.get(day % 10, "TH")
    return f"{day:02d}{suf} {d.strftime('%b %y').upper()}"


def is_within_1_month(date_str: str) -> bool:
    d = parse_ddmmyyyy(date_str)
    if not d:
        return True
    return d >= (now_ist().date() - timedelta(days=31))


def amount_to_words_inr(amount: float) -> str:
    n = int(round(max(0.0, float(amount or 0))))
    if n == 0:
        return "ZERO RUPEES ONLY."
    ones = [
        "", "ONE", "TWO", "THREE", "FOUR", "FIVE", "SIX", "SEVEN", "EIGHT", "NINE",
        "TEN", "ELEVEN", "TWELVE", "THIRTEEN", "FOURTEEN", "FIFTEEN", "SIXTEEN",
        "SEVENTEEN", "EIGHTEEN", "NINETEEN",
    ]
    tens = ["", "", "TWENTY", "THIRTY", "FORTY", "FIFTY", "SIXTY", "SEVENTY", "EIGHTY", "NINETY"]

    def _two(num_v):
        if num_v < 20:
            return ones[num_v]
        return (tens[num_v // 10] + (" " + ones[num_v % 10] if num_v % 10 else "")).strip()

    def _three(num_v):
        h = num_v // 100
        rem = num_v % 100
        parts = []
        if h:
            parts.append(f"{ones[h]} HUNDRED")
        if rem:
            parts.append(_two(rem))
        return " ".join(parts).strip()

    parts = []
    crore = n // 10000000
    n %= 10000000
    lakh = n // 100000
    n %= 100000
    thousand = n // 1000
    n %= 1000
    if crore:
        parts.append(f"{_three(crore)} CRORE")
    if lakh:
        parts.append(f"{_two(lakh)} LAKH")
    if thousand:
        parts.append(f"{_two(thousand)} THOUSAND")
    if n:
        parts.append(_three(n))
    return (" ".join(parts).strip() + " RUPEES ONLY.").strip()


@st.cache_data(show_spinner=False)
def get_logo_b64() -> str:
    for fname in ["lg_logo.png", "lg_logo.png.png", "transparent.png", "logo.png"]:
        if os.path.exists(fname):
            with open(fname, "rb") as f:
                return base64.b64encode(f.read()).decode("utf-8")
    return ""


@st.cache_resource
def get_http_session() -> requests.Session:
    s = requests.Session()
    adapter = requests.adapters.HTTPAdapter(pool_connections=10, pool_maxsize=10, max_retries=1)
    s.mount("https://", adapter)
    return s


def get_script_url() -> str:
    try:
        if "IP_APPS_SCRIPT_URL" in st.secrets:
            return str(st.secrets["IP_APPS_SCRIPT_URL"]).strip()
        if "APPS_SCRIPT_URL" in st.secrets:
            return str(st.secrets["APPS_SCRIPT_URL"]).strip()
    except Exception:
        pass
    return st.session_state.get("ip_script_url", "").strip()


def get_staff_pins() -> dict:
    pins = dict(DEFAULT_STAFF_PINS)
    try:
        if "staff_pins" in st.secrets:
            for k, v in st.secrets["staff_pins"].items():
                pins[str(k)] = str(v)
    except Exception:
        pass
    return pins


def api_call(payload: dict, refresh_cache: bool = False):
    url = get_script_url()
    if not url:
        return {"ok": False, "error": "Apps Script Web App URL not configured."}
    if refresh_cache:
        payload = dict(payload)
        payload["return_all"] = True
    try:
        r = get_http_session().post(url, json=payload, timeout=(6, 15))
        r.raise_for_status()
        res = r.json()
        if res.get("ok") and "data" in res:
            st.session_state["ip_data"] = res["data"]
            st.session_state["ip_last_sync"] = now_ist()
        return res
    except requests.exceptions.Timeout:
        return {"ok": False, "error": "Server timeout (Apps Script slow). Click Sync to retry."}
    except Exception as e:
        return {"ok": False, "error": str(e)}


def load_data(force: bool = False):
    last = st.session_state.get("ip_last_sync")
    stale = last is None or (now_ist() - last).total_seconds() > 300
    if force or "ip_data" not in st.session_state or stale:
        res = api_call({"action": "get_all"})
        if res.get("ok"):
            st.session_state["ip_data"] = res
            st.session_state["ip_last_sync"] = now_ist()
        else:
            st.session_state.setdefault(
                "ip_data",
                {"ok": False, "rooms": [], "rates": [], "patients": [], "entries": [], "expenses": [], "handovers": []},
            )
            if get_script_url():
                st.warning(f"⚠️ Connection notice: {res.get('error')} — Click 'Sync' if data looks empty.")
    return st.session_state["ip_data"]


def get_referral_doctors_list(rates_list: list) -> list:
    """Combines DEFAULT_REFERRAL_DOCTORS + any custom REF_DR_* saved in Google Sheets + session state."""
    docs = list(DEFAULT_REFERRAL_DOCTORS)
    seen = {d.upper() for d in docs}
    for r in rates_list:
        rk = str(r.get("rate_key", "")).strip().upper()
        lbl = str(r.get("label", "")).strip().upper()
        if rk.startswith("REF_DR_") and lbl and lbl not in seen:
            seen.add(lbl)
            docs.append(lbl)
    for d in st.session_state.get("custom_ref_doctors", []):
        du = str(d).strip().upper()
        if du and du not in seen:
            seen.add(du)
            docs.append(du)
    return docs


def get_room_no(r: dict) -> str:
    for k in ("room_no", "unit_id", "Room No", "Room_No", ""):
        v = str(r.get(k, "")).strip()
        if v and v.lower() != "none":
            return v
    for k, v in r.items():
        if k not in ("floor", "category", "daily_rate", "status", "current_ip_no", "notes"):
            vs = str(v or "").strip()
            if vs and vs.lower() != "none":
                return vs
    return ""


def clean_category(cat: str) -> str:
    s = str(cat or "").strip()
    s = s.replace("(A/C +₹500 on req)", "").replace("(3-Sharing)", "").strip()
    return s


def num(v) -> float:
    try:
        return float(str(v).replace(",", "").strip() or 0)
    except Exception:
        return 0.0


def zint(val) -> int:
    try:
        s = str(val or "").replace(",", "").strip()
        return int(float(s)) if s else 0
    except Exception:
        return 0


def zfloat(val, default: float = 0.0) -> float:
    try:
        s = str(val or "").replace(",", "").strip()
        return float(s) if s else default
    except Exception:
        return default


def is_patient_ac(pt_obj: dict, base_room_rate: float = 0.0) -> bool:
    val_ac = pt_obj.get("is_ac")
    if isinstance(val_ac, bool):
        return val_ac
    if str(val_ac or "").strip().lower() in ("true", "1", "yes"):
        return True
    if str(val_ac or "").strip().lower() in ("false", "0", "no"):
        return False
    raw_cat = clean_category(pt_obj.get("room_category", "")).lower()
    if "non-ac" in raw_cat or "non ac" in raw_cat or "nonac" in raw_cat:
        return False
    if "deluxe" in raw_cat or "(a/c)" in raw_cat or "(ac)" in raw_cat:
        return True
    snap_rt = num(pt_obj.get("daily_rate_snapshot", 0))
    if base_room_rate > 0 and snap_rt > base_room_rate:
        return True
    return False


def format_room_display(pt_obj: dict, base_room_rate: float = 0.0) -> str:
    unit_id = str(pt_obj.get("unit_id", "")).strip()
    return f"{unit_id} (A/C)" if is_patient_ac(pt_obj, base_room_rate) else unit_id


def make_ip_entry_id(ip_no: str, all_entries: list, offset: int = 0) -> str:
    clean_ip = str(ip_no or "").strip()
    max_seq = 0
    for x in all_entries:
        eid = str(x.get("entry_id", "")).strip()
        if eid.startswith(f"{clean_ip}-"):
            tail = eid[len(clean_ip) + 1 :].split("-")[0]
            if tail.isdigit():
                max_seq = max(max_seq, int(tail))
        elif str(x.get("ip_no", "")).strip() == clean_ip:
            max_seq += 1
    return f"{clean_ip}-{max_seq + 1 + offset:02d}"


def is_date_locked(dt_str: str, staff: str, handovers_list: list) -> bool:
    if staff == "Dr K.V.Ram Kumar":
        return False
    d_clean = str(dt_str or "").strip()
    return any(str(h.get("date", "")).strip() == d_clean for h in handovers_list)


def calc_stay_days(admit_ddmmyyyy: str, dis_ddmmyyyy: str) -> float:
    d1 = parse_ddmmyyyy(admit_ddmmyyyy)
    d2 = parse_ddmmyyyy(dis_ddmmyyyy)
    if d1 and d2:
        diff = (d2 - d1).days
        return float(max(1, diff))
    return 1.0


def clear_transient_slips():
    for k in [
        "home_adv_slip",
        "print_slip_data",
        "p2_adv_slip",
        "show_quick_adv",
        "led_edit_ids",
        "hist_p_edit_ids",
        "hist_e_edit_ids",
        "hist_ex_edit_ids",
        "day_ex_edit_ids",
    ]:
        st.session_state.pop(k, None)


def go_to_page(page_name: str):
    clear_transient_slips()
    st.session_state["nav_page"] = page_name
    st.rerun()


def render_back_bar(current_title: str):
    b1, b2 = st.columns([1.4, 6.6])
    with b1:
        if st.button("⬅️ Back to Home", key=f"back_{current_title}", use_container_width=True):
            go_to_page("🏠 Home")
    with b2:
        st.markdown(f"### {current_title}")


def parse_adv_bal(desc: str, total_amt: float) -> tuple[float, float]:
    s = str(desc or "")
    m_adv = re.search(r"Adv:\s*₹?([\d,]+(?:\.\d+)?)", s, re.IGNORECASE)
    m_bal = re.search(r"Bal:\s*₹?([\d,]+(?:\.\d+)?)", s, re.IGNORECASE)
    adv = num(m_adv.group(1)) if m_adv else 0.0
    if m_bal:
        bal = num(m_bal.group(1))
    else:
        bal = max(0.0, total_amt - adv)
    return adv, bal


def sanitize_folder_name(ip_no: str, pt_name: str) -> str:
    safe_ip = re.sub(r"[^A-Za-z0-9_-]+", "_", str(ip_no or "").strip()).strip("_")
    safe_nm = re.sub(r"[^A-Za-z0-9_-]+", "_", str(pt_name or "").strip()).strip("_")
    return f"{safe_ip}_{safe_nm}" if safe_nm else safe_ip


def get_patient_entries(ip_no: str, pt_obj: dict, all_entries: list) -> list:
    admit_d_obj = parse_ddmmyyyy(pt_obj.get("admit_date", ""))
    pt_nm_low = str(pt_obj.get("patient_name", "")).strip().lower()
    out = []
    for x in all_entries:
        if str(x.get("ip_no", "")).strip() != str(ip_no).strip():
            continue
        if str(x.get("entry_type", "")).strip().upper() == "DELETED":
            continue
        if pt_nm_low and str(x.get("patient_name", "")).strip() and str(x.get("patient_name", "")).strip().lower() != pt_nm_low:
            continue
        ed = parse_ddmmyyyy(x.get("date", ""))
        if admit_d_obj and ed and ed < admit_d_obj:
            continue
        out.append(x)
    return out


def get_room_daily_breakdown(pt_obj: dict, room_map: dict, rate_map: dict) -> tuple[float, float, float, float]:
    """Returns (room_rate, dr_ram_daily, duty_dr_daily, nursing_daily) tailored to room category."""
    unit_id = str(pt_obj.get("unit_id", "")).strip()
    rm = room_map.get(unit_id, {})
    cat_low = str(rm.get("category") or pt_obj.get("room_category") or "").lower()
    snap_rt = num(pt_obj.get("daily_rate_snapshot", 0))
    rm_rt = snap_rt if snap_rt > 0 else num(rm.get("daily_rate", 1500))

    if "deluxe" in cat_low or "single" in cat_low:
        dr_d = 1000.0
        duty_d = 600.0
        nurs_d = 400.0
    else:
        dr_d = num(rate_map.get("DR_RAM_DAILY", 800)) or 800.0
        duty_d = num(rate_map.get("DUTY_DR_DAILY", 400)) or 400.0
        nurs_d = num(rate_map.get("NURSING_DAILY", 300)) or 300.0

    return rm_rt, dr_d, duty_d, nurs_d


# ==============================================================================
# DATE-WISE MATRIX & FLEXIBLE DAY/CHARGE ENGINE
# ==============================================================================
def build_datewise_matrix(
    pt_obj: dict,
    tx_list: list,
    dis_d: str,
    s_days: float,
    d_rate: float,
    rate_map: dict,
    room_map: dict | None = None,
    extra_paid_now: float = 0.0,
    custom_daily_rates: tuple[float, float, float, float] | None = None,
    skip_default_days: set[str] | None = None,
) -> dict:
    """
    - Generates ONLY exact billable dates (never extra empty zero-total date columns!).
    - Supports custom daily rates (Room, Dr. Ram Kumar, Duty Doctor, Nursing) & skipping default fees on specific dates (e.g. Admission Day Room-Only).
    - Tracks selected Referral Doctor name(s) cleanly so the bill displays the Referral Doctor's exact name.
    """
    admit_s = str(pt_obj.get("admit_date", "")).strip()
    d1 = parse_ddmmyyyy(admit_s)
    d2 = parse_ddmmyyyy(dis_d) or d1

    billable_count = max(1, int(round(s_days))) if s_days >= 1 else 1
    date_cols = []
    if d1:
        for i in range(billable_count):
            date_cols.append((d1 + timedelta(days=i)).strftime("%d-%m-%Y"))
    if not date_cols:
        date_cols = [admit_s or today_ddmmyyyy()]

    skip_set = skip_default_days or set()
    shift_entries = [x for x in tx_list if str(x.get("entry_type", "")).strip() == "Room Shift"]

    if custom_daily_rates is not None:
        eff_room_rt, dr_ram_daily, duty_dr_daily, nursing_daily = custom_daily_rates
    else:
        eff_room_rt, dr_ram_daily, duty_dr_daily, nursing_daily = get_room_daily_breakdown(pt_obj, room_map or {}, rate_map)
        if d_rate > 0:
            eff_room_rt = d_rate

    room_by_date = {dt: 0.0 for dt in date_cols}
    if shift_entries:
        sorted_shifts = sorted(shift_entries, key=lambda x: parse_ddmmyyyy(x.get("date", "")) or datetime.min.date())
        cur_rt = eff_room_rt
        shift_map = {}
        for sh in sorted_shifts:
            sdt = str(sh.get("date", "")).strip()
            srt = num(sh.get("rate", 0)) or num(sh.get("amount", 0))
            if sdt and srt > 0:
                shift_map[sdt] = srt
        for dt in date_cols:
            if dt in shift_map:
                cur_rt = shift_map[dt]
            room_by_date[dt] = cur_rt if s_days >= 1 else round(cur_rt * s_days)
    else:
        for dt in date_cols:
            room_by_date[dt] = eff_room_rt if s_days >= 1 else round(eff_room_rt * s_days)

    for x in tx_list:
        if str(x.get("entry_type", "")).strip() == "Half Day Room":
            dt = str(x.get("date", "")).strip()
            if dt not in room_by_date:
                date_cols.append(dt)
                room_by_date[dt] = 0.0
            room_by_date[dt] += num(x.get("amount", 0))

    matrix = {rk: {dt: 0.0 for dt in date_cols} for rk, _ in MATRIX_ROWS}

    # Registration Charges on Day 1
    reg_entries = [x for x in tx_list if str(x.get("entry_type", "")).strip() in ("Reg Fee", "Registration Charges")]
    reg_from_tx = sum(num(x.get("amount", 0)) or (num(x.get("cash", 0)) + num(x.get("phonepe", 0))) for x in reg_entries)
    reg_v = max(num(pt_obj.get("reg_fee", 0)), reg_from_tx)
    if reg_v > 0:
        matrix["REG_FEE"][date_cols[0]] = reg_v

    for dt, val in room_by_date.items():
        matrix["ROOM"][dt] = val

    for dt in date_cols:
        if dt in skip_set:
            continue
        if dr_ram_daily > 0:
            matrix["DR_RAM"][dt] += dr_ram_daily if s_days >= 1 else round(dr_ram_daily * s_days)
        if duty_dr_daily > 0:
            matrix["DUTY_DR"][dt] += duty_dr_daily if s_days >= 1 else round(duty_dr_daily * s_days)
        if nursing_daily > 0:
            matrix["NURSING"][dt] += nursing_daily if s_days >= 1 else round(nursing_daily * s_days)

    med_total = 0.0
    med_adv = 0.0
    lab_total = 0.0
    lab_adv = 0.0
    lab_items_detail = []
    referral_doc_names = []

    non_charge_types = ("Reg Fee", "Registration Charges", "Advance", "Part Payment", "Final Settlement", "Room Shift", "Half Day Room")

    for x in tx_list:
        et = str(x.get("entry_type", "")).strip()
        if et in non_charge_types:
            continue
        dt = str(x.get("date", "")).strip()
        if dt not in date_cols:
            date_cols.append(dt)
            for rk in matrix:
                matrix[rk][dt] = 0.0

        amt = num(x.get("amount", 0))
        direct_paid = num(x.get("cash", 0)) + num(x.get("phonepe", 0))
        parsed_adv, _ = parse_adv_bal(x.get("description", ""), amt)
        item_adv = direct_paid if direct_paid > 0 else parsed_adv
        clean_desc = re.sub(r"\s*\[Adv:[^\]]*\]", "", str(x.get("description", "")).strip()).strip()
        et_low = et.lower()

        if et_low == "medicine":
            med_total += amt
            med_adv += item_adv
        elif et_low in ("lab / scan", "lab", "scan"):
            lab_total += amt
            lab_adv += item_adv
            if amt > 0:
                lab_items_detail.append((clean_desc or "LAB INVESTIGATIONS", amt))
        elif "blood" in et_low:
            matrix["BLOOD"][dt] += amt
        elif "nebul" in et_low:
            matrix["NEB"][dt] += amt
        elif "oxygen" in et_low:
            matrix["OXYGEN"][dt] += amt
        elif "rbs" in et_low:
            matrix["RBS"][dt] += amt
        elif "ecg" in et_low:
            matrix["ECG"][dt] += amt
        elif "ot" in et_low:
            matrix["OT"][dt] += amt
        elif "referral" in et_low:
            matrix["REFERRAL"][dt] += amt
            if clean_desc and clean_desc.upper() not in ("REFERRAL DR", "REFERRAL DOCTOR", "REFERRAL DOCTOR CHARGES"):
                dr_clean = clean_desc.split("|")[0].strip().upper()
                if dr_clean and dr_clean not in referral_doc_names:
                    referral_doc_names.append(dr_clean)
        elif "duty" in et_low:
            matrix["DUTY_DR"][dt] += amt
        elif "ram" in et_low or "doctor" in et_low:
            matrix["DR_RAM"][dt] += amt
        elif "nursing" in et_low:
            matrix["NURSING"][dt] += amt
        elif "extra" in et_low:
            matrix["EXTRA"][dt] += amt
        else:
            matrix["OTHERS"][dt] += amt

    # Sort date columns chronologically & prune trailing empty zero-total date columns
    date_cols = sorted(date_cols, key=lambda s: parse_ddmmyyyy(s) or datetime.max.date())
    while len(date_cols) > 1 and sum(matrix[rk][date_cols[-1]] for rk, _ in MATRIX_ROWS) == 0:
        last_dt = date_cols.pop()
        for rk in matrix:
            matrix[rk].pop(last_dt, None)

    active_rows = []
    for rk, rlabel in MATRIX_ROWS:
        row_sum = sum(matrix[rk].values())
        if row_sum > 0:
            disp_lbl = rlabel
            if rk == "REFERRAL" and referral_doc_names:
                disp_lbl = f"REFERRAL DR ({', '.join(referral_doc_names)})"
            active_rows.append((rk, disp_lbl, matrix[rk], row_sum))

    col_totals = {dt: sum(r[2][dt] for r in active_rows) for dt in date_cols}
    hosp_total = sum(r[3] for r in active_rows)

    reg_paid = sum(num(x.get("cash")) + num(x.get("phonepe")) for x in reg_entries) if reg_entries else reg_v

    adv_entries = [x for x in tx_list if str(x.get("entry_type", "")).strip() == "Advance"]
    gen_adv = 0.0
    if adv_entries:
        for ae in adv_entries:
            ae_paid = (num(ae.get("cash")) + num(ae.get("phonepe"))) or num(ae.get("amount"))
            ae_desc = str(ae.get("description", "")).lower()
            if "medicine" in ae_desc or "med " in ae_desc:
                med_adv += ae_paid
            elif "lab" in ae_desc or "scan" in ae_desc:
                lab_adv += ae_paid
            else:
                gen_adv += ae_paid
    else:
        gen_adv = num(pt_obj.get("advance_paid", 0))

    hosp_item_paid = 0.0
    for x in tx_list:
        et_low = str(x.get("entry_type", "")).strip().lower()
        if et_low in ("reg fee", "registration charges", "advance", "medicine", "lab / scan", "lab", "scan"):
            continue
        hosp_item_paid += num(x.get("cash")) + num(x.get("phonepe"))

    hosp_advance = reg_paid + gen_adv + hosp_item_paid + extra_paid_now
    hosp_balance = hosp_total - hosp_advance

    med_balance = med_total - med_adv
    lab_balance = lab_total - lab_adv

    grand_total = hosp_total + med_total + lab_total
    grand_advance = hosp_advance + med_adv + lab_adv
    grand_balance = hosp_balance + med_balance + lab_balance

    return {
        "date_cols": date_cols,
        "active_rows": active_rows,
        "col_totals": col_totals,
        "hosp_total": hosp_total,
        "hosp_advance": hosp_advance,
        "hosp_balance": hosp_balance,
        "med_total": med_total,
        "med_adv": med_adv,
        "med_balance": med_balance,
        "lab_total": lab_total,
        "lab_adv": lab_adv,
        "lab_balance": lab_balance,
        "lab_items_detail": lab_items_detail,
        "referral_doc_names": referral_doc_names,
        "grand_total": grand_total,
        "grand_advance": grand_advance,
        "grand_balance": grand_balance,
        "shift_entries": shift_entries,
    }


# ==============================================================================
# PRINTABLE HTML TEMPLATES (SINGLE-LINE LABELS, NO EMPTY COLUMNS, CLEAN CLOSE)
# ==============================================================================
def build_advance_receipt_html(adv_data: dict) -> str:
    tot_v = int(round(num(adv_data.get("total", 0))))
    return f"""
    <div class="doc-badge" style="background:#dcfce7;color:#166534;">HOSPITAL ADVANCE RECEIPT</div>
    <table>
      <tr><th>Receipt / Entry ID</th><td><strong>{adv_data.get('entry_id', '-')}</strong></td><th>Date</th><td><strong>{adv_data.get('date', '-')}</strong></td></tr>
      <tr><th>IP Number</th><td><strong>{adv_data.get('ip_no', '-')}</strong></td><th>Room / Bed</th><td><strong>{adv_data.get('unit_id', '-')}</strong></td></tr>
      <tr><th>Patient Name</th><td colspan="3"><strong>{adv_data.get('patient_name', '-')}</strong></td></tr>
      <tr><th>Cash Paid</th><td>₹{int(round(num(adv_data.get('cash', 0)))):,}</td><th>PhonePe Paid</th><td>₹{int(round(num(adv_data.get('phonepe', 0)))):,}</td></tr>
      <tr><th>Total Advance Received</th><td colspan="3"><strong style="font-size:15px;">₹{tot_v:,}</strong><br/><span style="font-size:11px;">({amount_to_words_inr(tot_v)})</span></td></tr>
      <tr><th>Notes / Remarks</th><td colspan="3">{adv_data.get('notes') or 'Hospital Advance'}</td></tr>
    </table>
    """


def build_final_bill_html(
    pt_obj: dict,
    mx: dict,
    dis_d: str,
    disc_a: float = 0.0,
    bill_mode: str = "FULL",
    base_room_rate: float = 0.0,
    auth_staff: str = "",
) -> str:
    room_disp = format_room_display(pt_obj, base_room_rate)
    # Use ONLY the actual active date columns — NO blank padded columns!
    display_cols = list(mx["date_cols"])

    th_dates = "".join(f"<th class='c'>{fmt_short_dot(dt)}</th>" for dt in display_cols)

    non_zero_rows = [r for r in mx["active_rows"] if r[3] > 0]
    body_rows = ""
    for _, rlabel, dmap, rsum in non_zero_rows:
        tds = ""
        for dt in display_cols:
            if dt and dmap.get(dt, 0) > 0:
                tds += f"<td class='c'>{int(round(dmap[dt])):,}</td>"
            else:
                tds += "<td class='c'>&nbsp;</td>"
        body_rows += f"<tr><td class='lbl-col'><strong>{rlabel}</strong></td>{tds}<td class='r'><strong>{int(round(rsum)):,}</strong></td></tr>"

    col_tot_tds = "".join(
        f"<th class='c'>{int(round(mx['col_totals'][dt])):,}</th>"
        for dt in display_cols
    )
    hosp_tot_v = int(round(mx["hosp_total"]))
    hosp_adv_v = int(round(mx["hosp_advance"]))
    disc_v = int(round(max(0.0, disc_a)))
    hosp_net_v = max(0, hosp_tot_v - disc_v)
    hosp_bal_v = max(0, hosp_net_v - hosp_adv_v)

    med_tot_v = int(round(mx["med_total"]))
    med_adv_v = int(round(mx["med_adv"]))
    med_bal_v = max(0, med_tot_v - med_adv_v)

    lab_tot_v = int(round(mx["lab_total"]))
    lab_adv_v = int(round(mx["lab_adv"]))
    lab_bal_v = max(0, lab_tot_v - lab_adv_v)

    col_span_mid = len(display_cols)

    disc_tr = ""
    if disc_v > 0:
        disc_tr = f"<tr><td class='lbl-col'><strong>DOCTOR DISCOUNT</strong></td><td colspan='{col_span_mid}'></td><td class='r'><strong>- {disc_v:,}</strong></td></tr>"

    title_badge = "ESTIMATE BILL" if bill_mode == "ESTIMATE" else "FINAL BILL"
    now_str = now_ist()

    if bill_mode == "HOSPITAL_ONLY":
        if hosp_bal_v == 0:
            # Clean closed bill: Total Hospital Charges + Total Amount Paid only (no zero due rows!)
            summary_html = f"""
              <tr>
                <td class="lbl-col"><strong>HOSPITAL TOTAL AMOUNT</strong></td>
                <td colspan="{col_span_mid}" rowspan="2" style="vertical-align:middle;text-align:center;font-size:11.5px;color:#111827;font-weight:700;">
                  {amount_to_words_inr(hosp_net_v)}
                </td>
                <td class="r"><strong>{hosp_net_v:,}</strong></td>
              </tr>
              <tr>
                <td class="lbl-col"><strong>TOTAL PAID AMOUNT</strong></td>
                <td class="r"><strong>{hosp_adv_v:,}</strong></td>
              </tr>
              <tr>
                <td colspan="{col_span_mid + 2}" style="text-align:right;padding:12px 10px;">
                  <strong>AUTHORIZED:</strong> {str(auth_staff or 'K.SHARON').upper()}
                </td>
              </tr>
            """
        else:
            summary_html = f"""
              <tr>
                <td class="lbl-col"><strong>HOSPITAL TOTAL AMOUNT</strong></td>
                <td colspan="{col_span_mid}" rowspan="3" style="vertical-align:middle;text-align:center;font-size:11.5px;color:#111827;font-weight:700;">
                  {amount_to_words_inr(hosp_net_v)}
                </td>
                <td class="r"><strong>{hosp_net_v:,}</strong></td>
              </tr>
              <tr>
                <td class="lbl-col"><strong>TOTAL PAID AMOUNT</strong></td>
                <td class="r"><strong>{hosp_adv_v:,}</strong></td>
              </tr>
              <tr>
                <td class="lbl-col"><strong>BALANCE DUE</strong></td>
                <td class="r"><strong>{hosp_bal_v:,}</strong></td>
              </tr>
              <tr>
                <td colspan="{col_span_mid + 2}" style="text-align:right;padding:12px 10px;">
                  <strong>AUTHORIZED:</strong> {str(auth_staff or 'K.SHARON').upper()}
                </td>
              </tr>
            """
    else:
        grand_tot_v = hosp_net_v + med_tot_v + lab_tot_v
        grand_paid_v = hosp_adv_v + med_adv_v + lab_adv_v
        grand_bal_v = hosp_bal_v + med_bal_v + lab_bal_v

        hosp_paid_lbl = "HOSPITAL ADVANCE AMOUNT" if bill_mode == "ESTIMATE" else "HOSPITAL PAID AMOUNT"
        hosp_bal_lbl = "HOSPITAL BALANCE AMOUNT" if bill_mode == "ESTIMATE" else "HOSPITAL DUE"

        med_paid_lbl = "MEDICINE ADVANCE AMOUNT" if bill_mode == "ESTIMATE" else "MEDICINE PAID AMOUNT"
        med_bal_lbl = "MEDICINE BALANCE AMOUNT" if bill_mode == "ESTIMATE" else "MEDICINE DUE"

        lab_paid_lbl = "LAB ADVANCE AMOUNT" if bill_mode == "ESTIMATE" else "LAB PAID AMOUNT"
        lab_bal_lbl = "LAB BALANCE AMOUNT" if bill_mode == "ESTIMATE" else "LAB DUE"

        # Hospital section
        if hosp_bal_v == 0 and bill_mode != "ESTIMATE":
            hosp_block = f"""
              <tr>
                <td class="lbl-col"><strong>HOSPITAL TOTAL AMOUNT</strong></td>
                <td colspan="{col_span_mid}" rowspan="2" style="vertical-align:middle;text-align:center;font-size:11.5px;color:#111827;font-weight:700;">
                  {amount_to_words_inr(grand_tot_v)}
                </td>
                <td class="r"><strong>{hosp_net_v:,}</strong></td>
              </tr>
              <tr>
                <td class="lbl-col"><strong>{hosp_paid_lbl}</strong></td>
                <td class="r"><strong>{hosp_adv_v:,}</strong></td>
              </tr>
            """
        else:
            hosp_block = f"""
              <tr>
                <td class="lbl-col"><strong>HOSPITAL TOTAL AMOUNT</strong></td>
                <td colspan="{col_span_mid}" rowspan="3" style="vertical-align:middle;text-align:center;font-size:11.5px;color:#111827;font-weight:700;">
                  {amount_to_words_inr(grand_tot_v)}
                </td>
                <td class="r"><strong>{hosp_net_v:,}</strong></td>
              </tr>
              <tr>
                <td class="lbl-col"><strong>{hosp_paid_lbl}</strong></td>
                <td class="r"><strong>{hosp_adv_v:,}</strong></td>
              </tr>
              <tr>
                <td class="lbl-col"><strong>{hosp_bal_lbl}</strong></td>
                <td class="r"><strong>{hosp_bal_v:,}</strong></td>
              </tr>
            """

        med_block = ""
        if med_tot_v > 0 or med_adv_v > 0:
            if med_bal_v == 0 and bill_mode != "ESTIMATE":
                med_block = f"""
                  <tr><td class="lbl-col"><strong>MEDICINE TOTAL AMOUNT</strong></td><td colspan="{col_span_mid}" rowspan="2"></td><td class="r"><strong>{med_tot_v:,}</strong></td></tr>
                  <tr><td class="lbl-col"><strong>{med_paid_lbl}</strong></td><td class="r"><strong>{med_adv_v:,}</strong></td></tr>
                """
            else:
                med_block = f"""
                  <tr><td class="lbl-col"><strong>MEDICINE TOTAL AMOUNT</strong></td><td colspan="{col_span_mid}" rowspan="3"></td><td class="r"><strong>{med_tot_v:,}</strong></td></tr>
                  <tr><td class="lbl-col"><strong>{med_paid_lbl}</strong></td><td class="r"><strong>{med_adv_v:,}</strong></td></tr>
                  <tr><td class="lbl-col"><strong>{med_bal_lbl}</strong></td><td class="r"><strong>{med_bal_v:,}</strong></td></tr>
                """

        lab_block = ""
        if lab_tot_v > 0 or lab_adv_v > 0:
            if lab_bal_v == 0 and bill_mode != "ESTIMATE":
                lab_block = f"""
                  <tr><td class="lbl-col"><strong>LAB TOTAL AMOUNT</strong></td><td colspan="{col_span_mid}" rowspan="2"></td><td class="r"><strong>{lab_tot_v:,}</strong></td></tr>
                  <tr><td class="lbl-col"><strong>{lab_paid_lbl}</strong></td><td class="r"><strong>{lab_adv_v:,}</strong></td></tr>
                """
            else:
                lab_block = f"""
                  <tr><td class="lbl-col"><strong>LAB TOTAL AMOUNT</strong></td><td colspan="{col_span_mid}" rowspan="3"></td><td class="r"><strong>{lab_tot_v:,}</strong></td></tr>
                  <tr><td class="lbl-col"><strong>{lab_paid_lbl}</strong></td><td class="r"><strong>{lab_adv_v:,}</strong></td></tr>
                  <tr><td class="lbl-col"><strong>{lab_bal_lbl}</strong></td><td class="r"><strong>{lab_bal_v:,}</strong></td></tr>
                """

        grand_bal_row = ""
        if grand_bal_v > 0 or bill_mode == "ESTIMATE":
            grand_bal_row = f"""
              <tr>
                <th colspan="{col_span_mid + 1}">TOTAL BALANCE AMOUNT : (HOSPITAL, MEDICINE, LAB)</th>
                <th class="r">{grand_bal_v:,}</th>
              </tr>
            """

        bot_rows = [f"<td class='lbl-col'><strong>HOSPITAL AMOUNT</strong></td><td colspan='{col_span_mid}' rowspan='4' style='vertical-align:bottom;text-align:center;padding-bottom:8px;'><strong>AUTHORIZED</strong><br/>{str(auth_staff or 'K.SHARON').upper()}</td><td class='r'>{hosp_net_v:,}</td>"]
        if med_tot_v > 0:
            bot_rows.append(f"<td class='lbl-col'><strong>MEDICINE AMOUNT</strong></td><td class='r'>{med_tot_v:,}</td>")
        if lab_tot_v > 0:
            bot_rows.append(f"<td class='lbl-col'><strong>LAB AMOUNT</strong></td><td class='r'>{lab_tot_v:,}</td>")
        if grand_bal_v > 0 or bill_mode == "ESTIMATE":
            bot_rows.append(f"<th>TOTAL BALANCE DUE</th><th class='r'>{grand_bal_v:,}</th>")
        bot_rows[0] = bot_rows[0].replace("rowspan='4'", f"rowspan='{len(bot_rows)}'")
        bot_html = "".join(f"<tr>{r}</tr>" for r in bot_rows)

        summary_html = f"""
          {hosp_block}
          {med_block}
          {lab_block}
          <tr>
            <th colspan="{col_span_mid + 1}">TOTAL AMOUNT : (HOSPITAL, MEDICINE, LAB)</th>
            <th class="r">{grand_tot_v:,}</th>
          </tr>
          <tr>
            <th colspan="{col_span_mid + 1}">TOTAL PAID AMOUNT : (HOSPITAL, MEDICINE, LAB)</th>
            <th class="r">{grand_paid_v:,}</th>
          </tr>
          {grand_bal_row}
          {bot_html}
        """

    return f"""
    <div class="doc-badge">{title_badge}</div>
    <table class="meta-tbl">
      <tr>
        <td><strong>NAME:</strong> {str(pt_obj.get('patient_name', '')).upper()}</td>
        <td><strong>AGE/SEX:</strong> {str(pt_obj.get('age_sex', '')).upper()}</td>
        <td class="r"><strong>IPNO:</strong> {pt_obj.get('ip_no', '')}</td>
      </tr>
      <tr>
        <td><strong>DATE OF ADMISSION:</strong> {fmt_ordinal_date(pt_obj.get('admit_date', ''))}</td>
        <td><strong>ROOM NO:</strong> {room_disp}</td>
        <td class="r"><strong>DATE OF DISCHARGE:</strong> {fmt_ordinal_date(dis_d)}</td>
      </tr>
    </table>

    <table class="matrix-tbl">
      <tr>
        <th class="lbl-col">DATE</th>
        {th_dates}
        <th class="r" style="width:11%;">TOTAL</th>
      </tr>
      {body_rows}
      <tr>
        <th class="lbl-col">TOTAL</th>
        {col_tot_tds}
        <th class="r">{hosp_tot_v:,}</th>
      </tr>
      {disc_tr}
      {summary_html}
      <tr>
        <td colspan="{col_span_mid + 2}" style="font-size:11px;">
          <strong>PRINTED DATE:</strong> {now_str.strftime('%d.%m.%Y')} &nbsp;&nbsp;|&nbsp;&nbsp;
          <strong>PRINTED TIME:</strong> {now_str.strftime('%I:%M %p')}
        </td>
      </tr>
    </table>
    """


def build_breakup_bill_html(pt_obj: dict, bill_date: str, breakup_items: list) -> str:
    rows_html = ""
    grand_tot = 0.0
    for label, amt in breakup_items:
        v = num(amt)
        if v <= 0:
            continue
        lbl_clean = str(label or "CHARGES").strip().upper()
        grand_tot += v
        rows_html += (
            f"<tr>"
            f"<td style='padding:8px 10px;'><strong>{lbl_clean}</strong></td>"
            f"<td class='r' style='padding:8px 10px;width:24%;'><strong>{v:,.2f}</strong></td>"
            f"</tr>"
        )
    words = amount_to_words_inr(grand_tot)
    return f"""
    <table class="meta-tbl" style="margin-bottom:14px;">
      <tr>
        <td><strong>NAME:</strong> {str(pt_obj.get('patient_name', '')).upper()}</td>
        <td><strong>AGE:</strong> {str(pt_obj.get('age_sex', '')).upper()}</td>
        <td class="r"><strong>IP NO:</strong> {pt_obj.get('ip_no', '')}</td>
      </tr>
      <tr>
        <td colspan="3" class="r"><strong>DATE:</strong> {fmt_ordinal_date(bill_date)}</td>
      </tr>
    </table>

    <div style="text-align:center;font-weight:800;font-size:16px;text-decoration:underline;margin:10px 0 6px 0;">
      HOSPITAL BREAK UP BILL
    </div>
    <div style="text-align:center;font-weight:700;font-size:13px;text-decoration:underline;margin-bottom:14px;">
      DETAILS OF HOSPITAL BILLS
    </div>

    <table class="matrix-tbl">
      {rows_html}
      <tr>
        <th style="padding:8px 10px;">TOTAL AMOUNT</th>
        <th class="r" style="padding:8px 10px;">{grand_tot:,.2f}</th>
      </tr>
      <tr>
        <td colspan="2" style="text-align:center;font-weight:700;padding:8px;">{words}</td>
      </tr>
    </table>

    <div style="margin-top:55px;text-align:right;font-weight:800;font-size:13px;line-height:1.5;">
      DR K V RAM KUMAR MD<br/>
      LAKSHMI GAYATRI HOSPITAL
    </div>
    """


def render_print_html(title: str, body_html: str, logo_b64: str, show_footer_sig: bool = False, letterhead_mode: bool = False):
    logo_tag = (
        f'<img src="data:image/png;base64,{logo_b64}" style="width:70px;height:70px;object-fit:contain;" />'
        if logo_b64
        else '<div style="width:64px;height:64px;border:2px solid #0b3d91;border-radius:50%;display:flex;align-items:center;justify-content:center;font-weight:800;color:#d32f2f;font-size:20px;">LG</div>'
    )
    if letterhead_mode:
        header_block = '<div class="lh-spacer"></div>'
    else:
        header_block = f"""
        <div class="hdr">
          {logo_tag}
          <div>
            <div class="hdr-title">{HOSPITAL_NAME}</div>
            <div class="hdr-sub">{HOSPITAL_ADDRESS}<br/><strong>{HOSPITAL_CONTACT}</strong></div>
          </div>
        </div>
        """
    sig_html = (
        '<div class="sig"><span>Doctor / Authorized Sign</span><span>Reception / Cashier Sign</span></div>'
        if show_footer_sig
        else ""
    )
    html = f"""
    <!DOCTYPE html>
    <html>
    <head>
    <meta charset="utf-8" />
    <style>
      body {{ font-family: Arial, sans-serif; color: #111827; background: #ffffff; margin: 0; padding: 10px; }}
      .no-print {{ display: flex; justify-content: space-between; align-items: center; margin-bottom: 10px; background: #dbeafe; padding: 8px 12px; border-radius: 6px; border: 1px solid #93c5fd; }}
      .print-btn {{ background: #1d4ed8; color: #fff; border: none; padding: 7px 14px; border-radius: 5px; font-weight: 700; cursor: pointer; }}
      .sheet {{ border: 1.5px solid #111827; padding: 14px 16px; max-width: 860px; margin: auto; background: #fff; }}
      .lh-spacer {{ height: 60mm; width: 100%; border-bottom: 1px dashed #cbd5e1; margin-bottom: 8px; box-sizing: border-box; }}
      .hdr {{ display: flex; align-items: center; justify-content: center; text-align: center; gap: 14px; border-bottom: 1.5px solid #111827; padding-bottom: 8px; margin-bottom: 8px; }}
      .hdr-title {{ font-size: 22px; font-weight: 800; color: #111827; letter-spacing: 0.4px; }}
      .hdr-sub {{ font-size: 11.5px; color: #1f2937; margin-top: 2px; line-height: 1.35; }}
      .doc-badge {{ text-align: center; font-weight: 800; font-size: 15px; border: 1px solid #111827; padding: 5px; margin-bottom: 8px; letter-spacing: 0.5px; }}
      table {{ width: 100%; border-collapse: collapse; font-size: 11.5px; margin-top: 6px; }}
      th, td {{ border: 1px solid #111827; padding: 4px 6px; text-align: left; color: #111827; }}
      th {{ background: #f1f5f9; font-weight: 700; }}
      .lbl-col {{ white-space: nowrap; width: 28%; font-size: 11px; }}
      .meta-tbl td {{ border: none; padding: 3px 4px; font-size: 12px; }}
      .meta-tbl {{ border: 1px solid #111827; margin-bottom: 8px; }}
      .r {{ text-align: right; white-space: nowrap; }}
      .c {{ text-align: center; white-space: nowrap; }}
      .sig {{ display: flex; justify-content: space-between; margin-top: 32px; font-size: 12.5px; font-weight: 700; }}
      @page {{
        size: auto;
        margin: 0mm;
      }}
      @media print {{
        .no-print {{ display: none !important; }}
        html, body {{ padding: 0 !important; margin: 0 !important; }}
        .sheet {{ border: none !important; padding: 10mm 12mm 8mm 12mm !important; max-width: 100% !important; }}
        .lh-spacer {{ height: 50mm !important; border-bottom: none !important; }}
      }}
    </style>
    </head>
    <body>
      <div class="no-print">
        <span style="font-size:12.5px;font-weight:700;color:#1e3a8a;">🖨️ {title}</span>
        <button class="print-btn" onclick="window.print()">Print Now</button>
      </div>
      <div class="sheet">
        {header_block}
        {body_html}
        {sig_html}
      </div>
    </body>
    </html>
    """
    components.html(html, height=760 if letterhead_mode else 660, scrolling=True)


# ==============================================================================
# EXCEL (.XLSX) & MS WORD (.DOCX) GENERATORS
# ==============================================================================
def generate_final_bill_excel(
    pt_obj: dict,
    mx: dict,
    dis_d: str,
    disc_a: float = 0.0,
    hospital_only: bool = False,
    auth_staff: str = "K.SHARON",
    bill_title: str = "FINAL BILL",
) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Final_Bill_Hosp" if hospital_only else "Final_Bill_Full"

    thin = Side(border_style="thin", color="000000")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill("solid", fgColor="D9E1F2")
    tot_fill = PatternFill("solid", fgColor="F2F2F2")
    f_title = Font(name="Calibri", size=14, bold=True)
    f_sub = Font(name="Calibri", size=11, bold=True)
    f_bold = Font(name="Calibri", size=10, bold=True)
    f_reg = Font(name="Calibri", size=10, bold=False)

    date_cols = list(mx["date_cols"])
    last_col_idx = len(date_cols) + 2

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col_idx)
    ws.cell(1, 1, HOSPITAL_NAME).font = f_title
    ws.cell(1, 1).alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col_idx)
    ws.cell(2, 1, bill_title).font = f_sub
    ws.cell(2, 1).alignment = Alignment(horizontal="center", vertical="center")

    ws.cell(3, 1, f"NAME: {str(pt_obj.get('patient_name', '')).upper()}").font = f_bold
    ws.cell(3, 2, f"AGE/SEX: {str(pt_obj.get('age_sex', '')).upper()}").font = f_bold
    ws.cell(3, last_col_idx, f"IPNO: {pt_obj.get('ip_no', '')}").font = f_bold

    ws.cell(4, 1, f"DATE OF ADMISSION: {fmt_ordinal_date(pt_obj.get('admit_date', ''))}").font = f_bold
    ws.cell(4, 2, f"ROOM NO: {pt_obj.get('unit_id', '')}").font = f_bold
    ws.cell(4, last_col_idx, f"DATE OF DISCHARGE: {fmt_ordinal_date(dis_d)}").font = f_bold

    r_idx = 6
    ws.cell(r_idx, 1, "DATE").font = f_bold
    ws.cell(r_idx, 1).fill = hdr_fill
    for i, dt in enumerate(date_cols):
        c = ws.cell(r_idx, i + 2, fmt_short_dot(dt))
        c.font = f_bold
        c.fill = hdr_fill
        c.alignment = Alignment(horizontal="center")
    c_tot = ws.cell(r_idx, last_col_idx, "TOTAL")
    c_tot.font = f_bold
    c_tot.fill = hdr_fill
    c_tot.alignment = Alignment(horizontal="right")
    for col_i in range(1, last_col_idx + 1):
        ws.cell(r_idx, col_i).border = border_all

    for _, rlabel, dmap, rsum in mx["active_rows"]:
        if rsum <= 0:
            continue
        r_idx += 1
        ws.cell(r_idx, 1, rlabel).font = f_bold
        for i, dt in enumerate(date_cols):
            val = round(dmap.get(dt, 0))
            cell = ws.cell(r_idx, i + 2, val if val > 0 else None)
            cell.font = f_reg
            cell.alignment = Alignment(horizontal="center")
            if val > 0:
                cell.number_format = "#,##0"
        c_end = ws.cell(r_idx, last_col_idx, round(rsum))
        c_end.font = f_bold
        c_end.number_format = "#,##0"
        for col_i in range(1, last_col_idx + 1):
            ws.cell(r_idx, col_i).border = border_all

    r_idx += 1
    ws.cell(r_idx, 1, "TOTAL").font = f_bold
    ws.cell(r_idx, 1).fill = tot_fill
    for i, dt in enumerate(date_cols):
        c = ws.cell(r_idx, i + 2, round(mx["col_totals"][dt]))
        c.font = f_bold
        c.fill = tot_fill
        c.alignment = Alignment(horizontal="center")
        c.number_format = "#,##0"
    c_htot = ws.cell(r_idx, last_col_idx, round(mx["hosp_total"]))
    c_htot.font = f_bold
    c_htot.fill = tot_fill
    c_htot.number_format = "#,##0"
    for col_i in range(1, last_col_idx + 1):
        ws.cell(r_idx, col_i).border = border_all

    hosp_tot_v = round(mx["hosp_total"])
    hosp_adv_v = round(mx["hosp_advance"])
    disc_v = round(max(0.0, disc_a))
    hosp_net_v = max(0, hosp_tot_v - disc_v)
    hosp_bal_v = max(0, hosp_net_v - hosp_adv_v)

    med_tot_v = round(mx["med_total"])
    med_adv_v = round(mx["med_adv"])
    med_bal_v = max(0, med_tot_v - med_adv_v)

    lab_tot_v = round(mx["lab_total"])
    lab_adv_v = round(mx["lab_adv"])
    lab_bal_v = max(0, lab_tot_v - lab_adv_v)

    if hospital_only:
        summary_blocks = [
            ("HOSPITAL TOTAL AMOUNT", hosp_net_v),
            ("TOTAL PAID AMOUNT", hosp_adv_v),
        ]
        if hosp_bal_v > 0:
            summary_blocks.append(("BALANCE DUE", hosp_bal_v))
    else:
        grand_tot_v = hosp_net_v + med_tot_v + lab_tot_v
        grand_paid_v = hosp_adv_v + med_adv_v + lab_adv_v
        grand_bal_v = hosp_bal_v + med_bal_v + lab_bal_v
        summary_blocks = [
            ("HOSPITAL TOTAL AMOUNT", hosp_net_v),
            ("HOSPITAL PAID AMOUNT", hosp_adv_v),
        ]
        if hosp_bal_v > 0:
            summary_blocks.append(("HOSPITAL DUE", hosp_bal_v))
        if med_tot_v > 0 or med_adv_v > 0:
            summary_blocks.extend([
                ("MEDICINE TOTAL AMOUNT", med_tot_v),
                ("MEDICINE PAID AMOUNT", med_adv_v),
            ])
            if med_bal_v > 0:
                summary_blocks.append(("MEDICINE DUE", med_bal_v))
        if lab_tot_v > 0 or lab_adv_v > 0:
            summary_blocks.extend([
                ("LAB TOTAL AMOUNT", lab_tot_v),
                ("LAB PAID AMOUNT", lab_adv_v),
            ])
            if lab_bal_v > 0:
                summary_blocks.append(("LAB DUE", lab_bal_v))
        summary_blocks.extend([
            ("TOTAL AMOUNT : (HOSPITAL, MEDICINE, LAB)", grand_tot_v),
            ("TOTAL PAID AMOUNT : (HOSPITAL, MEDICINE, LAB)", grand_paid_v),
        ])
        if grand_bal_v > 0:
            summary_blocks.append(("TOTAL BALANCE AMOUNT : (HOSPITAL, MEDICINE, LAB)", grand_bal_v))

    if disc_v > 0:
        summary_blocks.insert(0, ("DOCTOR DISCOUNT", -disc_v))

    for lbl, val in summary_blocks:
        r_idx += 1
        ws.merge_cells(start_row=r_idx, start_column=1, end_row=r_idx, end_column=last_col_idx - 1)
        ws.cell(r_idx, 1, lbl).font = f_bold
        c_v = ws.cell(r_idx, last_col_idx, val)
        c_v.font = f_bold
        c_v.number_format = "#,##0"
        if "TOTAL" in lbl:
            ws.cell(r_idx, 1).fill = tot_fill
            c_v.fill = tot_fill
        for col_i in range(1, last_col_idx + 1):
            ws.cell(r_idx, col_i).border = border_all

    r_idx += 1
    now_str = now_ist()
    ws.cell(r_idx, 1, f"PRINTED DATE: {now_str.strftime('%d.%m.%Y')} | TIME: {now_str.strftime('%I:%M %p')}").font = f_reg
    ws.cell(r_idx, last_col_idx, f"AUTHORIZED: {str(auth_staff).upper()}").font = f_bold

    ws.column_dimensions["A"].width = 38
    for col_i in range(2, last_col_idx):
        col_letter = openpyxl.utils.get_column_letter(col_i)
        ws.column_dimensions[col_letter].width = 13
    ws.column_dimensions[openpyxl.utils.get_column_letter(last_col_idx)].width = 15

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def generate_breakup_bill_docx(pt_obj: dict, bill_date: str, breakup_items: list) -> bytes:
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.65)
    section.bottom_margin = Inches(0.65)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)

    p_hdr = doc.add_paragraph()
    p_hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_h = p_hdr.add_run(HOSPITAL_NAME + "\n")
    r_h.bold = True
    r_h.font.size = Pt(18)
    r_h.font.color.rgb = RGBColor(11, 61, 145)
    r_sub = p_hdr.add_run(f"{HOSPITAL_ADDRESS}\n{HOSPITAL_CONTACT}")
    r_sub.font.size = Pt(10)

    p_meta = doc.add_paragraph()
    p_meta.paragraph_format.space_before = Pt(8)
    p_meta.add_run(
        f"NAME: {str(pt_obj.get('patient_name', '')).upper()}   "
        f"AGE/SEX: {str(pt_obj.get('age_sex', '')).upper()}   "
        f"IP NO: {pt_obj.get('ip_no', '')}   "
        f"DATE: {fmt_ordinal_date(bill_date)}"
    ).bold = True

    p_t1 = doc.add_paragraph()
    p_t1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_t1 = p_t1.add_run("HOSPITAL BREAK UP BILL")
    r_t1.bold = True
    r_t1.underline = True
    r_t1.font.size = Pt(14)

    p_t2 = doc.add_paragraph()
    p_t2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_t2 = p_t2.add_run("DETAILS OF HOSPITAL BILLS")
    r_t2.bold = True
    r_t2.underline = True
    r_t2.font.size = Pt(11)

    valid_rows = [(str(lbl or "CHARGES").strip().upper(), num(amt)) for lbl, amt in breakup_items if num(amt) > 0]
    if not valid_rows:
        valid_rows = [("HOSPITAL BILL AND CONSULTATION CHARGES", 0.0)]

    tbl = doc.add_table(rows=len(valid_rows) + 2, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = "Table Grid"

    grand_tot = 0.0
    for idx, (lbl, v) in enumerate(valid_rows):
        grand_tot += v
        row = tbl.rows[idx]
        row.cells[0].width = Inches(5.0)
        row.cells[1].width = Inches(1.8)
        row.cells[0].paragraphs[0].add_run(lbl).bold = True
        p1 = row.cells[1].paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p1.add_run(f"{v:,.2f}").bold = True

    r_tot = tbl.rows[len(valid_rows)]
    r_tot.cells[0].paragraphs[0].add_run("TOTAL AMOUNT").bold = True
    pt_r = r_tot.cells[1].paragraphs[0]
    pt_r.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pt_r.add_run(f"{grand_tot:,.2f}").bold = True

    r_w = tbl.rows[len(valid_rows) + 1]
    merged = r_w.cells[0].merge(r_w.cells[1])
    pw = merged.paragraphs[0]
    pw.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pw.add_run(amount_to_words_inr(grand_tot)).bold = True

    p_sig = doc.add_paragraph()
    p_sig.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sig.paragraph_format.space_before = Pt(40)
    rs = p_sig.add_run("DR K V RAM KUMAR MD\nLAKSHMI GAYATRI HOSPITAL")
    rs.bold = True
    rs.font.size = Pt(11)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


# ---------------- ADAPTIVE DARK / LIGHT CSS ----------------
st.markdown(
    """
    <style>
      header[data-testid="stHeader"] { background: transparent !important; }
      [data-testid="stToolbarActions"],
      button[data-testid="stBaseButton-header"],
      .stAppDeployButton,
      [data-testid="stDecoration"],
      footer,
      #MainMenu { display: none !important; visibility: hidden !important; }
      .block-container {
        padding-top: 1.4rem !important;
        padding-bottom: 1.5rem !important;
        max-width: 1320px;
      }
      .hosp-banner {
        display: flex; align-items: center; justify-content: center; text-align: center; gap: 20px;
        background: linear-gradient(90deg, #0f172a 0%, #1e3a8a 50%, #0f172a 100%);
        border: 2px solid #3b82f6; border-radius: 12px;
        padding: 13px 22px; margin: 2px auto 12px auto; box-shadow: 0 4px 14px rgba(15,23,42,0.35);
      }
      .hosp-name { font-size: 29px; font-weight: 900; color: #ffffff !important; margin: 0; line-height: 1.2; }
      .hosp-addr { font-size: 13px; color: #e2e8f0 !important; margin: 4px 0 0 0; line-height: 1.35; }
      input::placeholder, textarea::placeholder {
        color: #64748b !important;
        -webkit-text-fill-color: #64748b !important;
        opacity: 0.72 !important;
        font-weight: 400 !important;
      }
      input:disabled, textarea:disabled { opacity: 1 !important; font-weight: 700 !important; }
      .bed-card {
        border-radius: 8px; padding: 9px 11px; margin-bottom: 8px;
        border: 1.5px solid #334155; font-size: 12.5px; line-height: 1.45;
      }
      .bed-vacant { background: #052e16; border-color: #22c55e; color: #f8fafc !important; }
      .bed-occ    { background: #450a0a; border-color: #ef4444; color: #f8fafc !important; }
      .bed-ot     { background: #172554; border-color: #3b82f6; color: #f8fafc !important; }
      .wa-btn {
        display: inline-block; background: #16a34a; color: #ffffff !important;
        font-weight: 700; padding: 9px 16px; border-radius: 8px; text-decoration: none;
        font-size: 14px; border: 1px solid #22c55e;
      }
      .wa-btn:hover { background: #15803d; }
    </style>
    """,
    unsafe_allow_html=True,
)

logo_b64 = get_logo_b64()
logo_html = (
    f'<img src="data:image/png;base64,{logo_b64}" style="width:74px;height:74px;object-fit:contain;background:#fff;border-radius:50%;padding:3px;flex-shrink:0;" />'
    if logo_b64
    else '<div style="width:68px;height:68px;border:2.5px solid #60a5fa;border-radius:50%;background:#fff;display:flex;align-items:center;justify-content:center;font-weight:900;color:#dc2626;font-size:22px;flex-shrink:0;">LG</div>'
)

st.markdown(
    f"""
    <div class="hosp-banner">
      {logo_html}
      <div>
        <div class="hosp-name">{HOSPITAL_NAME}</div>
        <div class="hosp-addr">{HOSPITAL_ADDRESS}<br/><strong>{HOSPITAL_CONTACT}</strong></div>
      </div>
    </div>
    """,
    unsafe_allow_html=True,
)

# ---------------- RECEPTION LOGIN GATE ----------------
staff_pins = get_staff_pins()
if "locked_staff" not in st.session_state:
    st.markdown("### 🔐 Reception Login")
    l1, l2, l3 = st.columns([1.2, 2, 1.2])
    with l2:
        with st.form("staff_login_form"):
            sel_user = st.selectbox("Select Name", ["Select"] + list(staff_pins.keys()), index=0)
            pin_in = st.text_input("Enter 4-Digit PIN", type="password", placeholder="****")
            if not get_script_url():
                url_in = st.text_input("Apps Script Web App URL", placeholder="https://script.google.com/macros/s/.../exec")
            else:
                url_in = ""
            if st.form_submit_button("🔓 Login", use_container_width=True):
                if sel_user == "Select":
                    st.warning("Please select your name first.")
                elif pin_in.strip() == str(staff_pins[sel_user]):
                    if url_in.strip():
                        st.session_state["ip_script_url"] = url_in.strip()
                    st.session_state["locked_staff"] = sel_user
                    st.session_state["nav_page"] = "🏠 Home"
                    st.rerun()
                else:
                    st.error("Invalid PIN. Please enter the correct PIN.")
    st.stop()

active_staff = st.session_state["locked_staff"]

if not get_script_url():
    u_in = st.text_input("Paste IP Apps Script Web App URL", placeholder="https://script.google.com/macros/s/.../exec")
    if u_in:
        st.session_state["ip_script_url"] = u_in.strip()
        st.rerun()
    st.stop()

# ---------------- LOCKED HEADER BAR + NAVIGATION ----------------
top1, top2, top3, top4 = st.columns([2.2, 1.8, 1, 1])
with top1:
    st.text_input("🔒 Logged-in Reception", value=active_staff, disabled=True)
with top2:
    st.text_input("📅 Date", value=today_ddmmyyyy(), disabled=True)
with top3:
    st.markdown("<div style='height:27px'></div>", unsafe_allow_html=True)
    if st.button("🔄 Sync", use_container_width=True):
        clear_transient_slips()
        load_data(force=True)
        st.rerun()
with top4:
    st.markdown("<div style='height:27px'></div>", unsafe_allow_html=True)
    if st.button("🚪 Logout", use_container_width=True):
        clear_transient_slips()
        del st.session_state["locked_staff"]
        st.rerun()

PAGES = [
    "🏠 Home",
    "💉 Daily Charges & Room Shift",
    "🧾 Final Bill & Break-Up Bill",
    "💸 Expenditure & Handover",
    "📂 1-Month History & Edit",
]
if "nav_page" not in st.session_state or st.session_state["nav_page"] not in PAGES:
    st.session_state["nav_page"] = PAGES[0]

nav_cols = st.columns(len(PAGES))
for i, pg in enumerate(PAGES):
    btn_type = "primary" if st.session_state["nav_page"] == pg else "secondary"
    if nav_cols[i].button(pg, key=f"nav_{i}", type=btn_type, use_container_width=True):
        go_to_page(pg)

st.divider()

data = load_data()
rooms = data.get("rooms", []) or DEFAULT_ROOM_TARIFFS
rates = data.get("rates", [])
patients = data.get("patients", [])
entries = data.get("entries", [])
expenses = data.get("expenses", [])
handovers = data.get("handovers", [])

rate_map = {r.get("rate_key"): num(r.get("amount")) for r in rates}
for def_r in DEFAULT_COMMON_RATES:
    if def_r["rate_key"] not in rate_map:
        rate_map[def_r["rate_key"]] = float(def_r["amount"])

referral_doctors = get_referral_doctors_list(rates)
room_map = {get_room_no(r): r for r in rooms}
room_rate_map = {get_room_no(r): num(r.get("daily_rate", 0)) for r in rooms}
admitted_pts = [p for p in patients if str(p.get("status", "")).strip() == "Admitted"]
cur_page = st.session_state["nav_page"]

# ==============================================================================
# PAGE 1: HOME — QUICK ADMISSION / SEARCH / QUICK ADVANCE / BED BOARD
# ==============================================================================
if cur_page == "🏠 Home":
    sr_c1, sr_c2, sr_c3 = st.columns([2.2, 2.6, 1.4])
    ip_search_q = sr_c1.text_input(
        "🔍 Search Patient by IP Number / Name",
        value="",
        placeholder="e.g., 587/26 or Jagannadha",
        key="home_ip_search",
    ).strip()

    with sr_c3:
        st.markdown("<div style='height:27px'></div>", unsafe_allow_html=True)
        if st.button("💳 Quick Advance Payment", type="primary", use_container_width=True, key="btn_toggle_quick_adv"):
            st.session_state.pop("home_adv_slip", None)
            st.session_state["show_quick_adv"] = not st.session_state.get("show_quick_adv", False)

    if st.session_state.get("show_quick_adv", False):
        with st.container(border=True):
            st.markdown("#### 💳 Quick Advance Payment (Admitted Patients)")
            if not admitted_pts:
                st.info("No admitted patients available.")
            else:
                qa_opts = ["Select"] + [f"{p['ip_no']} — {p['patient_name']} (Room {p['unit_id']})" for p in admitted_pts]
                q1, q2, q3, q4, q5 = st.columns([2.2, 1.1, 1.0, 1.0, 1.5])
                qa_sel = q1.selectbox("Select Patient *", qa_opts, index=0, key="qa_pt_sel")
                qa_dt = q2.date_input("Date", value=now_ist().date(), format="DD-MM-YYYY", key="qa_dt")
                qa_cash = q3.text_input("Cash (₹)", value="", placeholder="0", key="qa_cash")
                qa_pp = q4.text_input("PhonePe (₹)", value="", placeholder="0", key="qa_pp")
                qa_note = q5.text_input("Notes", value="", placeholder="Hospital Advance", key="qa_note")

                qb1, qb2 = st.columns([3, 1])
                with qb1:
                    if st.button("✅ Save & Print Advance Receipt", type="primary", use_container_width=True, key="btn_save_qa"):
                        tot_qa = zint(qa_cash) + zint(qa_pp)
                        if qa_sel == "Select":
                            st.warning("Please select a patient.")
                        elif tot_qa <= 0:
                            st.warning("Enter Cash or PhonePe advance amount greater than 0.")
                        else:
                            q_ip = qa_sel.split("—")[0].strip()
                            q_pt = next(p for p in admitted_pts if p["ip_no"] == q_ip)
                            q_eid = make_ip_entry_id(q_ip, entries, 0)
                            res = api_call({
                                "action": "add_entry",
                                "entry_id": q_eid,
                                "custom_entry_id": q_eid,
                                "date": fmt_ddmmyyyy(qa_dt),
                                "ip_no": q_ip,
                                "patient_name": q_pt["patient_name"],
                                "unit_id": q_pt["unit_id"],
                                "entry_type": "Advance",
                                "description": qa_note.strip() or "Hospital Advance",
                                "unit_basis": "Fixed",
                                "qty_val": 1,
                                "rate": 0,
                                "amount": 0,
                                "cash": zint(qa_cash),
                                "phonepe": zint(qa_pp),
                                "staff_name": active_staff,
                            }, refresh_cache=True)
                            if res.get("ok"):
                                st.session_state["home_adv_slip"] = {
                                    "entry_id": q_eid,
                                    "date": fmt_ddmmyyyy(qa_dt),
                                    "ip_no": q_ip,
                                    "unit_id": q_pt["unit_id"],
                                    "patient_name": q_pt["patient_name"],
                                    "cash": zint(qa_cash),
                                    "phonepe": zint(qa_pp),
                                    "total": tot_qa,
                                    "notes": qa_note.strip() or "Hospital Advance",
                                }
                                st.session_state["show_quick_adv"] = False
                                st.success(f"Advance ₹{tot_qa:,} saved for {q_ip}!")
                                st.rerun()
                            else:
                                st.error(res.get("error"))
                with qb2:
                    if st.button("✖️ Close", use_container_width=True, key="btn_close_qa"):
                        st.session_state["show_quick_adv"] = False
                        st.rerun()

    if "home_adv_slip" in st.session_state:
        hs = st.session_state["home_adv_slip"]
        rc_top1, rc_top2 = st.columns([4, 1])
        rc_top1.success(f"Advance Receipt Ready for **{hs['ip_no']} — {hs['patient_name']}**")
        if rc_top2.button("⬅️ Back / Close Receipt", type="primary", use_container_width=True, key="btn_close_home_adv_slip"):
            del st.session_state["home_adv_slip"]
            st.rerun()
        render_print_html(f"Advance Receipt — {hs['ip_no']}", build_advance_receipt_html(hs), logo_b64)

    if ip_search_q:
        matched_pts = [
            p for p in reversed(patients)
            if ip_search_q.lower() in str(p.get("ip_no", "")).lower()
            or ip_search_q.lower() in str(p.get("patient_name", "")).lower()
        ]
        if not matched_pts:
            st.warning(f"No patient found matching '{ip_search_q}'.")
        else:
            sel_s_lbl = sr_c2.selectbox(
                "Matching Patient Records",
                [f"{p['ip_no']} — {p['patient_name']} ({p['status']} | Room {p['unit_id']})" for p in matched_pts],
                key="home_search_pick",
            )
            picked_ip = sel_s_lbl.split("—")[0].strip()
            picked_pt = next(p for p in matched_pts if str(p.get("ip_no", "")).strip() == picked_ip)
            p_tx = get_patient_entries(picked_ip, picked_pt, entries)

            sd1, sd2, sd3 = st.columns([1.4, 1.3, 1.3])
            default_ref_d = parse_ddmmyyyy(picked_pt.get("discharge_date", "")) or now_ist().date()
            ref_dt_in = sd1.date_input("Bill Date (Past / Current)", value=default_ref_d, format="DD-MM-YYYY", key=f"home_bill_dt_{picked_ip}")
            ref_dt_str = fmt_ddmmyyyy(ref_dt_in)
            auto_s_days = calc_stay_days(picked_pt.get("admit_date", ""), ref_dt_str)
            s_days_in = sd2.text_input("Room Days (0.5 half day)", value=str(int(auto_s_days) if auto_s_days.is_integer() else auto_s_days), key=f"home_days_{picked_ip}")
            est_disc_in = sd3.text_input("Discount (₹)", value=str(int(num(picked_pt.get("discount", 0)))), key=f"home_disc_{picked_ip}")

            s_days = max(0.5, zfloat(s_days_in, 1.0))
            d_rt = num(picked_pt.get("daily_rate_snapshot", 0))
            mx_live = build_datewise_matrix(picked_pt, p_tx, ref_dt_str, s_days, d_rt, rate_map, room_map)

            m1, m2, m3, m4, m5 = st.columns(5)
            m1.metric("Hospital Total", f"₹{int(round(mx_live['hosp_total'])):,}", f"Bal: ₹{int(round(mx_live['hosp_balance'])):,}")
            m2.metric("Medicine Total", f"₹{int(round(mx_live['med_total'])):,}", f"Bal: ₹{int(round(mx_live['med_balance'])):,}")
            m3.metric("Lab Total", f"₹{int(round(mx_live['lab_total'])):,}", f"Bal: ₹{int(round(mx_live['lab_balance'])):,}")
            m4.metric("Total Paid / Advance", f"₹{int(round(mx_live['grand_advance'])):,}")
            m5.metric("Net Balance Due", f"₹{int(round(mx_live['grand_balance'])):,}")

            with st.expander(f"📝 Patient Summary, Transactions & Estimate Bill — {picked_ip} ({picked_pt['patient_name']})", expanded=True):
                with st.form(f"home_summary_edit_{picked_ip}"):
                    qe1, qe2, qe3, qe4 = st.columns([1.8, 1.0, 1.2, 1.1])
                    qe_name = qe1.text_input("Patient Name", value=picked_pt.get("patient_name", ""))
                    qe_age = qe2.text_input("Age / Sex", value=picked_pt.get("age_sex", ""))
                    qe_ph = qe3.text_input("Mobile", value=picked_pt.get("phone", ""))
                    qe_rt = qe4.text_input("Room Rate/Day (₹)", value=str(int(num(picked_pt.get("daily_rate_snapshot", 0)))))

                    qe5, qe6, qe7 = st.columns([2.2, 1.2, 1.2])
                    qe_addr = qe5.text_input("Address", value=picked_pt.get("address", ""))
                    qe_reg = qe6.text_input("Reg Fee (₹)", value=str(int(num(picked_pt.get("reg_fee", 0)))))
                    qe_disc = qe7.text_input("Discount (₹)", value=str(zint(est_disc_in)))

                    if st.form_submit_button("💾 Save Changes & Refresh Estimate Bill", use_container_width=True):
                        res = api_call({
                            "action": "update_patient",
                            "ip_no": picked_ip,
                            "new_ip_no": picked_ip,
                            "patient_name": qe_name.strip(),
                            "age_sex": qe_age.strip(),
                            "phone": qe_ph.strip(),
                            "address": qe_addr.strip(),
                            "aadhar_no": picked_pt.get("aadhar_no", ""),
                            "unit_id": picked_pt.get("unit_id", ""),
                            "doctor_name": picked_pt.get("doctor_name", ""),
                            "daily_rate_snapshot": zint(qe_rt),
                            "reg_fee": zint(qe_reg),
                            "advance_paid": zint(picked_pt.get("advance_paid", 0)),
                            "discount": zint(qe_disc),
                            "staff_name": active_staff,
                        }, refresh_cache=True)
                        if res.get("ok"):
                            st.success("Patient summary updated! Estimate bill refreshed below.")
                            st.rerun()
                        else:
                            st.error(res.get("error"))

                if p_tx:
                    st.markdown("**📋 Patient Activities / Transactions Ledger**")
                    act_rows = []
                    for tx in p_tx:
                        act_rows.append({
                            "Entry ID": tx.get("entry_id", ""),
                            "Date": tx.get("date", ""),
                            "Activity / Type": tx.get("entry_type", ""),
                            "Details": re.sub(r"\s*\[Adv:[^\]]*\]", "", str(tx.get("description", "")).strip()),
                            "Amount (₹)": int(round(num(tx.get("amount", 0)))),
                            "Cash (₹)": int(round(num(tx.get("cash", 0)))),
                            "PhonePe (₹)": int(round(num(tx.get("phonepe", 0)))),
                        })
                    st.dataframe(pd.DataFrame(act_rows), use_container_width=True, hide_index=True)

                home_folder_hint = sanitize_folder_name(picked_ip, picked_pt.get("patient_name", ""))
                home_est_xlsx = generate_final_bill_excel(
                    pt_obj=picked_pt,
                    mx=mx_live,
                    dis_d=ref_dt_str,
                    disc_a=zint(est_disc_in),
                    hospital_only=False,
                    auth_staff=active_staff,
                    bill_title="ESTIMATE BILL",
                )
                he1, he2 = st.columns([2, 3])
                he1.download_button(
                    label=f"📥 Save Estimate Bill as Excel (.xlsx) → {home_folder_hint}",
                    data=home_est_xlsx,
                    file_name=f"{home_folder_hint}_Estimate_Bill.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key=f"dl_home_est_xlsx_{picked_ip}",
                )
                he2.info(f"Save inside patient folder **`{home_folder_hint}`** (Zero-value rows & empty dates excluded).")

                est_html = build_final_bill_html(
                    pt_obj=picked_pt,
                    mx=mx_live,
                    dis_d=ref_dt_str,
                    disc_a=zint(est_disc_in),
                    bill_mode="ESTIMATE",
                    base_room_rate=room_rate_map.get(str(picked_pt.get("unit_id", "")).strip(), 0.0),
                    auth_staff=active_staff,
                )
                render_print_html(f"Estimate Bill — {picked_ip}", est_html, logo_b64, letterhead_mode=True)

    # New IP Admission placed right above Floor-Wise Rooms so reception staff don't have to scroll down every time
    with st.expander("➕ New IP Admission (Click to Admit Patient)", expanded=True):
        vacant_rooms = [
            r for r in rooms
            if str(r.get("status", "")).strip() != "Occupied" or get_room_no(r) == "OT"
        ]
        room_options = ["Select"] + [
            f"{get_room_no(r)} | {r.get('floor')} | {clean_category(r.get('category'))} (₹{int(num(r.get('daily_rate')))}/day)"
            for r in vacant_rooms
        ]

        admit_fk = st.session_state.get("admit_form_seq", 0)
        with st.form(f"admit_form_{admit_fk}"):
            a0, a1, a2, a3 = st.columns([1.3, 2, 1, 1.5])
            custom_ip_no = a0.text_input("IP Number *", value="", placeholder="e.g., 588/26")
            pt_name = a1.text_input("Patient Name *", value="", placeholder="Enter patient full name")
            age_sex = a2.text_input("Age / Sex *", value="", placeholder="45 / M")
            phone = a3.text_input("Mobile Number", value="", placeholder="9876543210")

            ad1, ad2 = st.columns([2.5, 1.5])
            pt_address = ad1.text_input("Patient Address", value="", placeholder="Door No, Street, Village / City")
            pt_aadhar = ad2.text_input("Aadhar Number", value="", placeholder="12-digit Aadhar Number")

            b0, b1, b2, b3 = st.columns([1.5, 2.3, 1.2, 1.1])
            doc_name = b0.selectbox("Consulting Doctor", ["Select"] + DOCTOR_LIST, index=0)
            sel_room_lbl = b1.selectbox("Select Vacant Room / Bed *", room_options, index=0)
            admit_dt = b2.date_input("Admit Date", value=now_ist().date(), format="DD-MM-YYYY")
            reg_mode = b3.selectbox("Reg Fee Mode", ["Select", "Cash", "PhonePe"], index=0)

            ac_col, c1, c2, c3, c4 = st.columns([1.35, 1.0, 1.2, 1.2, 1.25])
            single_ac_req = ac_col.checkbox("Single Room AC (+₹500)", value=False)
            reg_amt = c1.text_input("Reg Fee (₹)", value="", placeholder="0")
            adv_cash = c2.text_input("Advance Cash (₹)", value="", placeholder="0")
            adv_phonepe = c3.text_input("Advance PhonePe (₹)", value="", placeholder="0")
            override_rate = c4.text_input("Custom Room Rate/Day (₹)", value="", placeholder="0")

            if st.form_submit_button("✅ Save Admission", type="primary", use_container_width=True):
                clean_ip = custom_ip_no.strip()
                clean_ph = phone.strip()
                clean_aa = pt_aadhar.strip().replace(" ", "")
                dup_ip = any(str(p.get("ip_no", "")).strip().lower() == clean_ip.lower() for p in patients)
                if not pt_name.strip() or not clean_ip or sel_room_lbl == "Select" or doc_name == "Select":
                    st.warning("IP Number, Patient Name, Doctor, and Room / Bed are required.")
                elif dup_ip:
                    st.error(f"IP Number '{clean_ip}' already exists. Please enter a unique IP Number.")
                elif clean_ph and (not clean_ph.isdigit() or len(clean_ph) != 10):
                    st.warning("Mobile Number must be 10 digits.")
                elif clean_aa and (not clean_aa.isdigit() or len(clean_aa) != 12):
                    st.warning("Aadhar Number must be 12 digits.")
                else:
                    unit_id = sel_room_lbl.split("|")[0].strip()
                    rm_obj = next((r for r in rooms if get_room_no(r) == unit_id), {})
                    base_rt = int(num(rm_obj.get("daily_rate", 0)))
                    cat_low = str(rm_obj.get("category", "")).lower()
                    is_single = "single" in cat_low
                    is_deluxe = "deluxe" in cat_low
                    c_rt = zint(override_rate)
                    ac_selected = bool(is_deluxe or (single_ac_req and is_single))
                    if c_rt == 0 and base_rt > 0:
                        c_rt = base_rt + (500 if (single_ac_req and is_single) else 0)
                    r_fee = zint(reg_amt) if str(reg_amt).strip() else 0
                    a_cash = zint(adv_cash)
                    a_pp = zint(adv_phonepe)
                    chosen_reg_mode = "PhonePe" if reg_mode == "PhonePe" else "Cash"
                    if is_deluxe:
                        room_cat_tag = "Deluxe Room (A/C)"
                    elif ac_selected and is_single:
                        room_cat_tag = "Single Room (A/C)"
                    else:
                        room_cat_tag = clean_category(rm_obj.get("category", ""))

                    res = api_call({
                        "action": "admit_patient",
                        "ip_no": clean_ip,
                        "reg_entry_id": f"{clean_ip}-01",
                        "adv_entry_id": f"{clean_ip}-02",
                        "admit_date": fmt_ddmmyyyy(admit_dt),
                        "patient_name": pt_name.strip(),
                        "age_sex": age_sex.strip(),
                        "phone": clean_ph,
                        "address": pt_address.strip(),
                        "aadhar_no": clean_aa,
                        "doctor_name": doc_name,
                        "unit_id": unit_id,
                        "room_category": room_cat_tag,
                        "is_ac": ac_selected,
                        "daily_rate": c_rt,
                        "reg_fee": r_fee,
                        "reg_cash": r_fee if (r_fee > 0 and chosen_reg_mode == "Cash") else 0,
                        "reg_phonepe": r_fee if (r_fee > 0 and chosen_reg_mode == "PhonePe") else 0,
                        "adv_cash": a_cash,
                        "adv_phonepe": a_pp,
                        "staff_name": active_staff,
                    }, refresh_cache=True)
                    if res.get("ok"):
                        st.session_state["admit_form_seq"] = admit_fk + 1
                        st.session_state["print_slip_data"] = {
                            "ip_no": res["ip_no"],
                            "admit_date": fmt_ddmmyyyy(admit_dt),
                            "patient_name": pt_name.strip(),
                            "age_sex": age_sex.strip(),
                            "phone": clean_ph,
                            "address": pt_address.strip(),
                            "aadhar_no": clean_aa,
                            "doctor_name": doc_name,
                            "unit_id": unit_id,
                            "room_category": room_cat_tag,
                            "is_ac": ac_selected,
                            "reg_fee": r_fee,
                            "advance": a_cash + a_pp,
                        }
                        st.success(f"Admitted! IP Number: **{res['ip_no']}** (Room {unit_id})")
                        st.rerun()
                    else:
                        st.error(res.get("error"))

    if "print_slip_data" in st.session_state:
        s = st.session_state["print_slip_data"]
        sl1, sl2 = st.columns([4, 1])
        sl1.success(f"Admission Slip Ready for **{s['ip_no']} — {s['patient_name']}**")
        if sl2.button("⬅️ Back / Close Slip", type="primary", use_container_width=True, key="btn_close_admit_slip"):
            del st.session_state["print_slip_data"]
            st.rerun()
        room_lbl = format_room_display(s, room_rate_map.get(str(s.get("unit_id", "")).strip(), 0.0))
        body = f"""
        <div class="doc-badge">IN-PATIENT ADMISSION SLIP</div>
        <table>
          <tr><th>IP Number</th><td><strong>{s['ip_no']}</strong></td><th>Admit Date</th><td><strong>{s['admit_date']}</strong></td></tr>
          <tr><th>Patient Name</th><td>{s['patient_name']}</td><th>Age / Sex</th><td>{s['age_sex']}</td></tr>
          <tr><th>Room / Bed</th><td><strong>{room_lbl}</strong></td><th>Phone</th><td>{s['phone']}</td></tr>
          <tr><th>Aadhar Number</th><td>{s.get('aadhar_no') or '-'}</td><th>Doctor</th><td>{s['doctor_name']}</td></tr>
          <tr><th>Address</th><td colspan="3">{s.get('address') or '-'}</td></tr>
          <tr><th>Reg Fee Paid</th><td>₹{int(s['reg_fee']):,}</td><th>Advance Paid</th><td><strong>₹{int(s['advance']):,}</strong></td></tr>
        </table>
        """
        render_print_html(f"Admission Slip — {s['ip_no']}", body, logo_b64)

    st.divider()
    st.subheader("Floor-Wise Rooms & Beds")
    for flr in ["1st Floor", "2nd Floor", "3rd Floor", "OT Block"]:
        flr_rooms = [r for r in rooms if str(r.get("floor", "")).strip() == flr]
        if not flr_rooms:
            continue
        st.markdown(f"**{flr}**")
        cols = st.columns(4)
        for idx, rm in enumerate(flr_rooms):
            uid = get_room_no(rm)
            raw_cat = rm.get("category", "")
            cat = clean_category(raw_cat)
            rt = int(num(rm.get("daily_rate", 0)))
            stt = str(rm.get("status", "Vacant")).strip()
            cip = str(rm.get("current_ip_no", "")).strip()
            pt_match = next((p for p in admitted_pts if str(p.get("ip_no", "")).strip() == cip), None)
            if pt_match:
                room_cat_val = str(pt_match.get("room_category") or cat or "")
                has_ac = ("(A/C)" in room_cat_val.upper()) or (room_cat_val.strip().upper().endswith("A/C"))
                ac_tag = " | A/C" if has_ac else ""
                pt_label = f"<br/><b>{cip}</b> — {pt_match.get('patient_name')}<br/><span style='font-size:11.5px;opacity:0.9;'>Admit: {pt_match.get('admit_date', '')}{ac_tag}</span>"
            else:
                pt_label = ""
            css_cls = "bed-ot" if uid == "OT" else ("bed-occ" if stt == "Occupied" else "bed-vacant")
            badge = "🔵 OT" if uid == "OT" else ("🔴 Occupied" if stt == "Occupied" else "🟢 Vacant")
            title_lbl = "OT Block" if uid == "OT" else f"Room {uid}"
            with cols[idx % 4]:
                st.markdown(
                    f"""
                    <div class="bed-card {css_cls}">
                      <div style="display:flex;justify-content:space-between;">
                        <strong>{title_lbl}</strong><span>{badge}</span>
                      </div>
                      <div>{cat} • <b>₹{rt:,}/day</b>{pt_label}</div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

# ==============================================================================
# PAGE 2: DAILY CHARGES (WITH REFERRAL DOCTOR DROPDOWN + ADD DOCTOR) & ROOM SHIFT
# ==============================================================================
elif cur_page == "💉 Daily Charges & Room Shift":
    render_back_bar("💉 Daily Charges, Referral Doctors & Room / AC Shift")
    if not admitted_pts:
        st.info("No admitted patients found.")
    else:
        pt_opts = ["Select"] + [f"{p['ip_no']} — {p['patient_name']} (Room {p['unit_id']})" for p in admitted_pts]
        sel_pt_lbl = st.selectbox("Select Patient", pt_opts, index=0, key="chg_pt")
        if sel_pt_lbl == "Select":
            st.info("Please select a patient from the dropdown above.")
        else:
            sel_ip = sel_pt_lbl.split("—")[0].strip()
            cur_pt = next(p for p in admitted_pts if p["ip_no"] == sel_ip)

            with st.expander("🔄 Room / AC Shift (Change Room or AC / Non-AC Mid-Stay)", expanded=False):
                st.caption(
                    f"Current Room: **{cur_pt.get('unit_id')}** ({cur_pt.get('room_category')}) | "
                    f"Current Daily Tariff: **₹{int(num(cur_pt.get('daily_rate_snapshot', 0))):,}/day**"
                )
                vacant_for_shift = [
                    r for r in rooms
                    if str(r.get("status", "")).strip() != "Occupied" or get_room_no(r) == str(cur_pt.get("unit_id", "")).strip()
                ]
                sh_opts = [
                    f"{get_room_no(r)} | {clean_category(r.get('category'))} (₹{int(num(r.get('daily_rate')))}/day)"
                    for r in vacant_for_shift
                ]
                sh1, sh2, sh3, sh4 = st.columns([1.2, 2.0, 1.1, 1.1])
                sh_dt = sh1.date_input("Shift Effective Date", value=now_ist().date(), format="DD-MM-YYYY", key="sh_dt")
                sh_rm_lbl = sh2.selectbox("New Room / Ward", sh_opts, index=0, key="sh_rm")
                sh_ac = sh3.checkbox("Single Room A/C (+₹500)", value=False, key="sh_ac")
                new_rm_no = sh_rm_lbl.split("|")[0].strip()
                new_rm_obj = next((r for r in rooms if get_room_no(r) == new_rm_no), {})
                is_sh_deluxe = "deluxe" in str(new_rm_obj.get("category", "")).lower()
                is_sh_single = "single" in str(new_rm_obj.get("category", "")).lower()
                calc_sh_rate = int(num(new_rm_obj.get("daily_rate", 0))) + (500 if (sh_ac and is_sh_single) else 0)
                sh_rate_in = sh4.text_input("New Daily Rate (₹)", value=str(calc_sh_rate), key=f"sh_rt_{new_rm_no}_{sh_ac}")

                if st.button("✅ Confirm Room / Tariff Shift", use_container_width=True, key="btn_room_shift"):
                    final_sh_rate = zint(sh_rate_in) or calc_sh_rate
                    ac_flag = bool(is_sh_deluxe or (sh_ac and is_sh_single))
                    sh_cat = f"{clean_category(new_rm_obj.get('category'))}{' (A/C)' if ac_flag else ''}"
                    sh_eid = make_ip_entry_id(cur_pt["ip_no"], entries, 0)
                    res_e = api_call({
                        "action": "add_entry",
                        "entry_id": sh_eid,
                        "custom_entry_id": sh_eid,
                        "date": fmt_ddmmyyyy(sh_dt),
                        "ip_no": cur_pt["ip_no"],
                        "patient_name": cur_pt["patient_name"],
                        "unit_id": new_rm_no,
                        "entry_type": "Room Shift",
                        "description": f"Shifted to Room {new_rm_no} ({sh_cat}) @ ₹{final_sh_rate}/day",
                        "unit_basis": "Per Day",
                        "qty_val": 1,
                        "rate": final_sh_rate,
                        "amount": final_sh_rate,
                        "cash": 0,
                        "phonepe": 0,
                        "staff_name": active_staff,
                    })
                    res_p = api_call({
                        "action": "update_patient",
                        "ip_no": cur_pt["ip_no"],
                        "new_ip_no": cur_pt["ip_no"],
                        "patient_name": cur_pt["patient_name"],
                        "age_sex": cur_pt.get("age_sex", ""),
                        "phone": cur_pt.get("phone", ""),
                        "address": cur_pt.get("address", ""),
                        "aadhar_no": cur_pt.get("aadhar_no", ""),
                        "unit_id": new_rm_no,
                        "room_category": sh_cat,
                        "is_ac": ac_flag,
                        "doctor_name": cur_pt.get("doctor_name", ""),
                        "daily_rate_snapshot": final_sh_rate,
                        "reg_fee": zint(cur_pt.get("reg_fee", 0)),
                        "advance_paid": zint(cur_pt.get("advance_paid", 0)),
                        "staff_name": active_staff,
                    }, refresh_cache=True)
                    if res_e.get("ok") and res_p.get("ok"):
                        st.success(f"Room shifted to **{new_rm_no} ({sh_cat})** @ **₹{final_sh_rate:,}/day** from {fmt_ddmmyyyy(sh_dt)}.")
                        st.rerun()
                    else:
                        st.error(res_p.get("error") or res_e.get("error"))

            charge_options = [
                "Registration Fee",
                "Medicine",
                "Oxygen",
                "Nebulization",
                "Blood Transfusion",
                "ECG",
                "OT Charge",
                "RBS",
                "Lab / Scan",
                "Referral Dr",
                "Half Day Room",
                "Extra",
                "Others",
                "Advance",
            ]

            st.markdown("#### Select Charges / Tests")
            chk_cols = st.columns(4)
            selected_types = []
            for i, chg in enumerate(charge_options):
                if chk_cols[i % 4].checkbox(chg, key=f"chk_chg_{chg}"):
                    selected_types.append(chg)

            entry_fk = st.session_state.get("entry_form_seq", 0)
            e_dt = st.date_input("Entry Date (Past or Current Date Supported)", value=now_ist().date(), format="DD-MM-YYYY", key=f"edt_{entry_fk}")

            per_charge_rows = []
            total_cash_auto = 0
            total_pp_auto = 0

            if not selected_types:
                st.caption("Tick one or more charges/tests above to enter details.")
            else:
                for chg in selected_types:
                    st.markdown(f"**{chg}**")
                    if chg == "Referral Dr":
                        # Referral Doctor dropdown + Quick Add New Referral Doctor right here!
                        ref_opts = ["Select Referral Doctor"] + referral_doctors + ["➕ Add New Referral Doctor..."]
                        rd1, rd2, rd3, rd4, rd5 = st.columns([2.2, 1.0, 1.0, 1.0, 1.2])
                        sel_ref_dr = rd1.selectbox("Select Referral Doctor Name *", ref_opts, index=0, key=f"ref_dr_sel_{entry_fk}")
                        custom_new_dr_name = ""
                        if sel_ref_dr == "➕ Add New Referral Doctor...":
                            custom_new_dr_name = rd1.text_input(
                                "New Doctor Name (e.g., DR ANIL (PHY))",
                                value="",
                                placeholder="Type new doctor name & specialty",
                                key=f"new_ref_dr_in_{entry_fk}",
                            ).strip().upper()
                        rf_tot_s = rd2.text_input("Fee Amount (₹)", value="", placeholder="800", key=f"tot_{entry_fk}_{chg}")
                        rf_cash_s = rd3.text_input("Cash Paid (₹)", value="", placeholder="0", key=f"cash_{entry_fk}_{chg}")
                        rf_pp_s = rd4.text_input("PhonePe Paid (₹)", value="", placeholder="0", key=f"pp_{entry_fk}_{chg}")
                        rf_note = rd5.text_input("Visit Note", value="", placeholder="Visit / Consult", key=f"n_{entry_fk}_{chg}")

                        chosen_dr_final = custom_new_dr_name if sel_ref_dr == "➕ Add New Referral Doctor..." else (
                            "" if sel_ref_dr == "Select Referral Doctor" else sel_ref_dr
                        )
                        rf_tot_v = zint(rf_tot_s)
                        rf_adv_v = zint(rf_cash_s) + zint(rf_pp_s)
                        rf_bal_v = max(0, rf_tot_v - rf_adv_v)
                        total_cash_auto += zint(rf_cash_s)
                        total_pp_auto += zint(rf_pp_s)
                        desc_str = chosen_dr_final
                        if rf_note.strip():
                            desc_str = f"{chosen_dr_final} | {rf_note.strip()}" if chosen_dr_final else rf_note.strip()
                        per_charge_rows.append((chg, rf_tot_v, zint(rf_cash_s), zint(rf_pp_s), rf_bal_v, desc_str, custom_new_dr_name))
                    elif chg == "Advance":
                        a1, a2, a3, a4, a5 = st.columns([1.0, 1.0, 1.0, 1.2, 1.8])
                        adv_c_s = a1.text_input("Cash Advance (₹)", value="", placeholder="0", key=f"advc_{entry_fk}_{chg}")
                        adv_p_s = a2.text_input("PhonePe Advance (₹)", value="", placeholder="0", key=f"advp_{entry_fk}_{chg}")
                        adv_tot_v = zint(adv_c_s) + zint(adv_p_s)
                        a3.text_input("Total Advance (Auto)", value=str(adv_tot_v), disabled=True, key=f"advt_{entry_fk}_{chg}")
                        adv_for = a4.selectbox("Advance For", ["Hospital", "Medicine", "Lab / Scan"], index=0, key=f"advfor_{entry_fk}_{chg}")
                        c_note = a5.text_input("Advance Notes", value="", placeholder=f"{adv_for} Advance", key=f"n_{entry_fk}_{chg}")
                        total_cash_auto += zint(adv_c_s)
                        total_pp_auto += zint(adv_p_s)
                        full_adv_note = c_note.strip() or f"{adv_for} Advance"
                        if adv_for != "Hospital" and adv_for.lower() not in full_adv_note.lower():
                            full_adv_note = f"{adv_for} Advance - {full_adv_note}"
                        per_charge_rows.append((chg, adv_tot_v, zint(adv_c_s), zint(adv_p_s), 0, full_adv_note, ""))
                    elif chg == "Registration Fee":
                        rg1, rg2, rg3, rg4 = st.columns([1.1, 1.1, 1.1, 2.2])
                        rg_tot_s = rg1.text_input("Registration Charges (₹)", value="", placeholder="0", key=f"tot_{entry_fk}_{chg}")
                        rg_cash_s = rg2.text_input("Cash Paid (₹)", value="", placeholder="0", key=f"cash_{entry_fk}_{chg}")
                        rg_pp_s = rg3.text_input("PhonePe Paid (₹)", value="", placeholder="0", key=f"pp_{entry_fk}_{chg}")
                        rg_note = rg4.text_input("Notes", value="", placeholder="Registration Charges (Top Row Day 1)", key=f"n_{entry_fk}_{chg}")
                        rg_tot_v = zint(rg_tot_s) or (zint(rg_cash_s) + zint(rg_pp_s))
                        total_cash_auto += zint(rg_cash_s)
                        total_pp_auto += zint(rg_pp_s)
                        per_charge_rows.append((chg, rg_tot_v, zint(rg_cash_s), zint(rg_pp_s), max(0, rg_tot_v - zint(rg_cash_s) - zint(rg_pp_s)), rg_note.strip() or "Registration Charges", ""))
                    else:
                        r1, r2, r3, r4, r5 = st.columns([1.0, 1.0, 1.0, 1.0, 1.8])
                        c_tot_s = r1.text_input("Total Amount (₹)", value="", placeholder="0", key=f"tot_{entry_fk}_{chg}")
                        c_cash_s = r2.text_input("Cash Paid (₹)", value="", placeholder="0", key=f"cash_{entry_fk}_{chg}")
                        c_pp_s = r3.text_input("PhonePe Paid (₹)", value="", placeholder="0", key=f"pp_{entry_fk}_{chg}")
                        tot_v = zint(c_tot_s)
                        adv_v = zint(c_cash_s) + zint(c_pp_s)
                        bal_v = max(0, tot_v - adv_v)
                        r4.text_input("Balance (Auto ₹)", value=str(bal_v), disabled=True, key=f"bal_{entry_fk}_{chg}")
                        c_note = r5.text_input("Details / Notes", value="", placeholder=f"Enter {chg} details", key=f"n_{entry_fk}_{chg}")
                        total_cash_auto += zint(c_cash_s)
                        total_pp_auto += zint(c_pp_s)
                        per_charge_rows.append((chg, tot_v, zint(c_cash_s), zint(c_pp_s), bal_v, c_note.strip(), ""))

                st.info(
                    f"**Auto Payment Summary:** Total Cash = **₹{total_cash_auto:,}** | "
                    f"Total PhonePe = **₹{total_pp_auto:,}** | Total Collected Now = **₹{total_cash_auto + total_pp_auto:,}**"
                )

                if st.button("💾 Save Charges", type="primary", use_container_width=True, key=f"save_chg_btn_{entry_fk}"):
                    missing_ref = any(chg == "Referral Dr" and not str(c_note).strip() for chg, _, _, _, _, c_note, _ in per_charge_rows)
                    if missing_ref:
                        st.warning("Please select or enter the Referral Doctor Name before saving.")
                    else:
                        saved_count = 0
                        total_bill_saved = 0
                        last_err = ""

                        for idx, (chg, tot_v, cash_v, pp_v, bal_v, c_note, new_dr_to_save) in enumerate(per_charge_rows):
                            if new_dr_to_save:
                                custom_list = list(st.session_state.get("custom_ref_doctors", []))
                                if new_dr_to_save not in custom_list:
                                    custom_list.append(new_dr_to_save)
                                    st.session_state["custom_ref_doctors"] = custom_list
                                safe_rk = "REF_DR_" + re.sub(r"[^A-Z0-9]+", "_", new_dr_to_save).strip("_")[:28]
                                api_call({
                                    "action": "update_rate",
                                    "rate_key": safe_rk,
                                    "label": new_dr_to_save,
                                    "amount": tot_v,
                                })

                            adv_v = cash_v + pp_v
                            is_adv = chg == "Advance"
                            is_reg = chg == "Registration Fee"
                            bill_amt = 0 if is_adv else tot_v
                            custom_eid = make_ip_entry_id(cur_pt["ip_no"], entries, idx)
                            note_full = c_note or chg
                            if not is_adv and not is_reg and (adv_v > 0 or bal_v > 0):
                                note_full = f"{note_full} [Adv: ₹{adv_v:,}, Bal: ₹{bal_v:,}]"

                            res = api_call(
                                {
                                    "action": "add_entry",
                                    "entry_id": custom_eid,
                                    "custom_entry_id": custom_eid,
                                    "date": fmt_ddmmyyyy(e_dt),
                                    "ip_no": cur_pt["ip_no"],
                                    "patient_name": cur_pt["patient_name"],
                                    "unit_id": cur_pt["unit_id"],
                                    "entry_type": "Reg Fee" if is_reg else chg,
                                    "description": note_full,
                                    "unit_basis": "Fixed",
                                    "qty_val": 1,
                                    "rate": bill_amt,
                                    "amount": bill_amt,
                                    "cash": cash_v,
                                    "phonepe": pp_v,
                                    "staff_name": active_staff,
                                },
                                refresh_cache=(idx == len(per_charge_rows) - 1 and not is_reg),
                            )
                            if res.get("ok"):
                                saved_count += 1
                                total_bill_saved += bill_amt
                                if is_reg and tot_v > 0:
                                    new_reg_total = int(round(num(cur_pt.get("reg_fee", 0)))) + tot_v
                                    api_call({
                                        "action": "update_patient",
                                        "ip_no": cur_pt["ip_no"],
                                        "new_ip_no": cur_pt["ip_no"],
                                        "patient_name": cur_pt["patient_name"],
                                        "age_sex": cur_pt.get("age_sex", ""),
                                        "phone": cur_pt.get("phone", ""),
                                        "address": cur_pt.get("address", ""),
                                        "aadhar_no": cur_pt.get("aadhar_no", ""),
                                        "unit_id": cur_pt.get("unit_id", ""),
                                        "room_category": cur_pt.get("room_category", ""),
                                        "doctor_name": cur_pt.get("doctor_name", ""),
                                        "daily_rate_snapshot": zint(cur_pt.get("daily_rate_snapshot", 0)),
                                        "reg_fee": new_reg_total,
                                        "advance_paid": zint(cur_pt.get("advance_paid", 0)),
                                        "staff_name": active_staff,
                                    }, refresh_cache=True)
                                if is_adv and adv_v > 0:
                                    st.session_state["p2_adv_slip"] = {
                                        "entry_id": custom_eid,
                                        "date": fmt_ddmmyyyy(e_dt),
                                        "ip_no": cur_pt["ip_no"],
                                        "unit_id": cur_pt["unit_id"],
                                        "patient_name": cur_pt["patient_name"],
                                        "cash": cash_v,
                                        "phonepe": pp_v,
                                        "total": adv_v,
                                        "notes": c_note or "Hospital Advance",
                                    }
                            else:
                                last_err = res.get("error", "Save failed")

                        if saved_count == len(per_charge_rows):
                            st.session_state["entry_form_seq"] = entry_fk + 1
                            st.success(f"Saved {saved_count} entry(s) for {cur_pt['ip_no']} — Total Billed: ₹{total_bill_saved:,}")
                            st.rerun()
                        else:
                            st.error(f"Saved {saved_count}/{len(per_charge_rows)}. Error: {last_err}")

            if st.session_state.get("p2_adv_slip", {}).get("ip_no") == sel_ip:
                p2_s = st.session_state["p2_adv_slip"]
                p2c1, p2c2 = st.columns([4, 1])
                p2c1.success(f"Advance Receipt Ready for **{p2_s['ip_no']}**")
                if p2c2.button("⬅️ Back / Close Receipt", type="primary", use_container_width=True, key="btn_close_p2_slip"):
                    del st.session_state["p2_adv_slip"]
                    st.rerun()
                render_print_html(f"Advance Receipt — {p2_s['ip_no']}", build_advance_receipt_html(p2_s), logo_b64)

            with st.expander(f"📋 Current Ledger (Tick Checkboxes → Edit / Save / Delete) — {cur_pt['ip_no']} ({cur_pt['patient_name']})", expanded=True):
                pt_entries = get_patient_entries(sel_ip, cur_pt, entries)
                if pt_entries:
                    led_rows = []
                    for x in pt_entries:
                        tot_v = int(round(num(x.get("amount", 0))))
                        et = str(x.get("entry_type", "")).strip()
                        if et in ("Reg Fee", "Registration Charges", "Advance", "Part Payment", "Final Settlement"):
                            paid_v = int(round(num(x.get("cash", 0)) + num(x.get("phonepe", 0)))) or tot_v
                            adv_v = paid_v
                            bal_v = 0
                        else:
                            a_parsed, _ = parse_adv_bal(x.get("description", ""), float(tot_v))
                            direct_p = int(round(num(x.get("cash", 0)) + num(x.get("phonepe", 0))))
                            adv_v = direct_p if direct_p > 0 else int(round(a_parsed))
                            bal_v = max(0, tot_v - adv_v)
                        clean_d = re.sub(r"\s*\[Adv:[^\]]*\]", "", str(x.get("description", "")).strip()).strip()
                        led_rows.append({
                            "Select": False,
                            "Entry ID": x.get("entry_id", ""),
                            "Date": x.get("date", ""),
                            "Type": et,
                            "Details": clean_d,
                            "Total (₹)": tot_v,
                            "Cash (₹)": int(round(num(x.get("cash", 0)))),
                            "PhonePe (₹)": int(round(num(x.get("phonepe", 0)))),
                            "Advance (₹)": adv_v,
                            "Balance (₹)": bal_v,
                        })

                    sel_all_led = st.checkbox("☑️ Select All Entries", value=False, key=f"led_sel_all_{sel_ip}")
                    df_led = pd.DataFrame(led_rows)
                    if sel_all_led:
                        df_led["Select"] = True

                    edited_led = st.data_editor(
                        df_led,
                        use_container_width=True,
                        hide_index=True,
                        disabled=["Entry ID", "Date", "Type", "Details", "Total (₹)", "Cash (₹)", "PhonePe (₹)", "Advance (₹)", "Balance (₹)"],
                        column_config={
                            "Select": st.column_config.CheckboxColumn("Select", default=False),
                        },
                        key=f"led_editor_{sel_ip}_{sel_all_led}",
                    )

                    checked_led = edited_led[edited_led["Select"] == True]
                    ac1, ac2, _ = st.columns([1.2, 1.2, 3.6])
                    with ac1:
                        if st.button("✏️ Edit Selected", type="primary", disabled=checked_led.empty, use_container_width=True, key=f"btn_led_open_edit_{sel_ip}"):
                            st.session_state["led_edit_ids"] = list(checked_led["Entry ID"].astype(str))
                            st.rerun()

                    with ac2:
                        if st.button("🗑️ Delete Selected", disabled=checked_led.empty, use_container_width=True, key=f"btn_led_del_{sel_ip}"):
                            del_ok = 0
                            for idx_r, row_r in checked_led.iterrows():
                                eid_r = str(row_r["Entry ID"])
                                res_d = api_call({
                                    "action": "delete_row",
                                    "sheet_name": "IP_Entries",
                                    "ref_id": eid_r,
                                    "hard_delete": True,
                                }, refresh_cache=(idx_r == checked_led.index[-1]))
                                if res_d.get("ok"):
                                    del_ok += 1
                            if del_ok:
                                st.session_state.pop("led_edit_ids", None)
                                st.success(f"Deleted {del_ok} selected row(s)!")
                                st.rerun()

                    edit_ids_active = [eid for eid in st.session_state.get("led_edit_ids", []) if any(str(x.get("entry_id")) == eid for x in pt_entries)]
                    if edit_ids_active:
                        with st.container(border=True):
                            st.markdown("#### ✏️ Edit Selected Activities (Modify values below & click Save)")
                            with st.form(f"form_led_edit_panel_{sel_ip}"):
                                updated_payloads = []
                                for eid_ed in edit_ids_active:
                                    orig_e = next(x for x in pt_entries if str(x.get("entry_id")) == eid_ed)
                                    clean_d_ed = re.sub(r"\s*\[Adv:[^\]]*\]", "", str(orig_e.get("description", "")).strip()).strip()
                                    st.markdown(f"**Entry ID: `{eid_ed}`** ({orig_e.get('entry_type', '')})")
                                    ec_1, ec_2, ec_3, ec_4, ec_5, ec_6 = st.columns([1.1, 1.2, 1.8, 1.0, 1.0, 1.0])
                                    ed_dt = ec_1.text_input("Date (DD-MM-YYYY)", value=str(orig_e.get("date", "")), key=f"ed_dt_{eid_ed}")
                                    ed_type = ec_2.text_input("Type", value=str(orig_e.get("entry_type", "")), key=f"ed_tp_{eid_ed}")
                                    ed_desc = ec_3.text_input("Details", value=clean_d_ed, key=f"ed_ds_{eid_ed}")
                                    ed_tot = ec_4.text_input("Total (₹)", value=str(int(round(num(orig_e.get("amount", 0))))), key=f"ed_tt_{eid_ed}")
                                    ed_cash = ec_5.text_input("Cash (₹)", value=str(int(round(num(orig_e.get("cash", 0))))), key=f"ed_cs_{eid_ed}")
                                    ed_pp = ec_6.text_input("PhonePe (₹)", value=str(int(round(num(orig_e.get("phonepe", 0))))), key=f"ed_pp_{eid_ed}")
                                    updated_payloads.append((orig_e, ed_dt, ed_type, ed_desc, ed_tot, ed_cash, ed_pp))

                                sb1, sb2 = st.columns([2, 1])
                                save_clicked = sb1.form_submit_button("💾 Save Edited Activities", type="primary", use_container_width=True)
                                cancel_clicked = sb2.form_submit_button("✖️ Cancel Edit", use_container_width=True)

                                if cancel_clicked:
                                    st.session_state.pop("led_edit_ids", None)
                                    st.rerun()

                                if save_clicked:
                                    upd_ok = 0
                                    for idx_u, (orig_e, ed_dt, ed_type, ed_desc, ed_tot, ed_cash, ed_pp) in enumerate(updated_payloads):
                                        eid_r = str(orig_e.get("entry_id"))
                                        if is_date_locked(orig_e.get("date", ""), active_staff, handovers):
                                            st.error(f"🔒 {eid_r} date is locked by Handover.")
                                            continue
                                        n_tot = zint(ed_tot)
                                        n_c = zint(ed_cash)
                                        n_p = zint(ed_pp)
                                        et_r = ed_type.strip() or str(orig_e.get("entry_type", ""))
                                        n_desc = ed_desc.strip()
                                        if et_r not in ("Advance", "Reg Fee", "Registration Charges") and (n_c + n_p > 0 or max(0, n_tot - (n_c + n_p)) > 0):
                                            n_desc = f"{n_desc} [Adv: ₹{n_c + n_p:,}, Bal: ₹{max(0, n_tot - (n_c + n_p)):,}]"
                                        res_u = api_call({
                                            "action": "update_entry",
                                            "entry_id": eid_r,
                                            "date": ed_dt.strip() or orig_e.get("date", ""),
                                            "entry_type": et_r,
                                            "unit_basis": orig_e.get("unit_basis") or "Fixed",
                                            "qty_val": 1,
                                            "rate": n_tot,
                                            "amount": n_tot,
                                            "description": n_desc,
                                            "cash": n_c,
                                            "phonepe": n_p,
                                            "staff_name": active_staff,
                                        }, refresh_cache=(idx_u == len(updated_payloads) - 1))
                                        if res_u.get("ok"):
                                            upd_ok += 1
                                    if upd_ok:
                                        st.session_state.pop("led_edit_ids", None)
                                        st.success(f"Saved {upd_ok} edited entry(s)!")
                                        st.rerun()
                else:
                    st.caption("No entries yet for this patient.")

# ==============================================================================
# PAGE 3: ESTIMATE, FINAL BILL (2 TYPES), CUSTOM DAILY RATES & BREAK-UP BILL
# ==============================================================================
elif cur_page == "🧾 Final Bill & Break-Up Bill":
    render_back_bar("🧾 Estimate, Final Bill (2 Types) & Break-Up Bill")

    if not patients:
        st.info("No patient records found.")
    else:
        all_opts = ["Select"] + [
            f"{p['ip_no']} — {p['patient_name']} ({p['status']} | Room {p['unit_id']})"
            for p in reversed(patients)
        ]
        sel_b_lbl = st.selectbox("Select Patient (Admitted or Discharged)", all_opts, index=0, key="bill_pt_sel")
        if sel_b_lbl == "Select":
            st.info("Please select a patient from the dropdown above.")
        else:
            b_ip = sel_b_lbl.split("—")[0].strip()
            b_pt = next(p for p in patients if str(p.get("ip_no", "")).strip() == b_ip)
            folder_hint = sanitize_folder_name(b_ip, b_pt.get("patient_name", ""))

            top_b1, top_b2, top_b3 = st.columns([1.4, 1.4, 2.2])
            default_dis = parse_ddmmyyyy(b_pt.get("discharge_date", "")) or now_ist().date()
            dis_dt_in = top_b1.date_input("Discharge / Bill Date", value=default_dis, format="DD-MM-YYYY", key="fb_dis_dt")
            dis_dt_str = fmt_ddmmyyyy(dis_dt_in)
            auto_days = calc_stay_days(b_pt.get("admit_date", ""), dis_dt_str)
            stay_days_str = top_b2.text_input(
                "Room Days (e.g., 5 or 0.5)",
                value=str(int(auto_days) if auto_days.is_integer() else auto_days),
                key=f"fb_days_{b_ip}_{dis_dt_str}",
            )
            top_b3.caption(f"📁 Patient Folder: **`{folder_hint}`** | Admit Date: **{b_pt.get('admit_date', '')}**")

            stay_days = max(0.5, zfloat(stay_days_str, 1.0))
            def_rm_rt, def_dr_rt, def_duty_rt, def_nurs_rt = get_room_daily_breakdown(b_pt, room_map, rate_map)
            base_rm_rt = room_rate_map.get(str(b_pt.get("unit_id", "")).strip(), 0.0)
            b_tx = get_patient_entries(b_ip, b_pt, entries)

            # Easy Daily Package Customizer & Day-Specific Fee Control (e.g., Day 1 Room-Only)
            with st.expander("⚙️ Customize Daily Rates / Admission Day Room-Only (Optional)", expanded=False):
                st.caption("Edit daily Room / Dr. Ram Kumar / Duty Doctor / Nursing rates, or exclude default doctor/nursing charges on specific dates (e.g., Admission Day Room-Only).")
                cr1, cr2, cr3, cr4 = st.columns(4)
                cust_rm_rt = zfloat(cr1.text_input("Room Rate/Day (₹)", value=str(int(def_rm_rt)), key=f"c_rm_{b_ip}"))
                cust_dr_rt = zfloat(cr2.text_input("Dr. Ram Kumar/Day (₹)", value=str(int(def_dr_rt)), key=f"c_dr_{b_ip}"))
                cust_duty_rt = zfloat(cr3.text_input("Duty Doctor/Day (₹)", value=str(int(def_duty_rt)), key=f"c_du_{b_ip}"))
                cust_nurs_rt = zfloat(cr4.text_input("Nursing/Day (₹)", value=str(int(def_nurs_rt)), key=f"c_nu_{b_ip}"))

                d1_obj = parse_ddmmyyyy(b_pt.get("admit_date", ""))
                cand_dates = []
                if d1_obj:
                    for i in range(max(1, int(round(stay_days)))):
                        cand_dates.append((d1_obj + timedelta(days=i)).strftime("%d-%m-%Y"))
                skip_days_sel = st.multiselect(
                    "Room-Only Dates (Exclude Dr. Ram Kumar, Duty Dr & Nursing on selected dates)",
                    options=cand_dates,
                    default=[],
                    key=f"skip_days_{b_ip}",
                )

            mx = build_datewise_matrix(
                pt_obj=b_pt,
                tx_list=b_tx,
                dis_d=dis_dt_str,
                s_days=stay_days,
                d_rate=cust_rm_rt,
                rate_map=rate_map,
                room_map=room_map,
                custom_daily_rates=(cust_rm_rt, cust_dr_rt, cust_duty_rt, cust_nurs_rt),
                skip_default_days=set(skip_days_sel),
            )

            # Quick Balance / Dues Clearance Section right above Bill Tabs
            disc_default_v = int(num(b_pt.get("discount", 0)))
            hosp_due_now = max(0, int(round(mx["hosp_total"])) - disc_default_v - int(round(mx["hosp_advance"])))
            med_due_now = max(0, int(round(mx["med_balance"])))
            lab_due_now = max(0, int(round(mx["lab_balance"])))
            tot_due_now = hosp_due_now + med_due_now + lab_due_now

            with st.expander(
                f"💰 Clear Remaining Balance / Dues (Hospital Due: ₹{hosp_due_now:,} | Medicine Due: ₹{med_due_now:,} | Lab Due: ₹{lab_due_now:,} | Total Due: ₹{tot_due_now:,})",
                expanded=(tot_due_now > 0),
            ):
                if tot_due_now <= 0:
                    st.success("✅ All Hospital, Medicine, and Lab balances are completely cleared (Bill ends cleanly with Total & Paid only)!")
                else:
                    st.caption("Enter the balance amount collected below and click **OK — Clear Balance** so the bill immediately removes Balance Due rows.")
                    cl1, cl2, cl3, cl4, cl5 = st.columns([1.3, 1.1, 1.1, 1.1, 1.4])
                    cl_dept = cl1.selectbox("Clear Due For", ["Hospital", "Medicine", "Lab / Scan"], index=0, key=f"cl_dept_{b_ip}")
                    def_due_amt = hosp_due_now if cl_dept == "Hospital" else (med_due_now if cl_dept == "Medicine" else lab_due_now)
                    cl_cash = cl2.text_input("Cash Paid (₹)", value=str(def_due_amt), key=f"cl_cash_{b_ip}_{cl_dept}")
                    cl_pp = cl3.text_input("PhonePe Paid (₹)", value="0", key=f"cl_pp_{b_ip}_{cl_dept}")
                    cl_dt = cl4.date_input("Payment Date", value=dis_dt_in, format="DD-MM-YYYY", key=f"cl_dt_{b_ip}")
                    with cl5:
                        st.markdown("<div style='height:27px'></div>", unsafe_allow_html=True)
                        if st.button("✅ OK — Clear Balance", type="primary", use_container_width=True, key=f"btn_clear_due_{b_ip}"):
                            c_val = zint(cl_cash)
                            p_val = zint(cl_pp)
                            if c_val + p_val <= 0:
                                st.warning("Enter Cash or PhonePe amount greater than 0.")
                            else:
                                cl_eid = make_ip_entry_id(b_ip, entries, 0)
                                note_txt = (
                                    "Hospital Final Balance Settlement" if cl_dept == "Hospital"
                                    else ("Medicine Balance Settlement" if cl_dept == "Medicine" else "Lab / Scan Balance Settlement")
                                )
                                res_cl = api_call({
                                    "action": "add_entry",
                                    "entry_id": cl_eid,
                                    "custom_entry_id": cl_eid,
                                    "date": fmt_ddmmyyyy(cl_dt),
                                    "ip_no": b_ip,
                                    "patient_name": b_pt["patient_name"],
                                    "unit_id": b_pt["unit_id"],
                                    "entry_type": "Advance",
                                    "description": note_txt,
                                    "unit_basis": "Fixed",
                                    "qty_val": 1,
                                    "rate": 0,
                                    "amount": 0,
                                    "cash": c_val,
                                    "phonepe": p_val,
                                    "staff_name": active_staff,
                                }, refresh_cache=True)
                                if res_cl.get("ok"):
                                    st.success(f"Cleared ₹{c_val + p_val:,} for {cl_dept}! Bill is now updated.")
                                    st.rerun()
                                else:
                                    st.error(res_cl.get("error"))

            b_tab_est, b_tab1, b_tab2, b_tab3 = st.tabs([
                "📋 1. Estimate Bill",
                "📊 2. Final Bill (Type 1 & Type 2)",
                "📝 3. Hospital Break-Up Bill (+ Add Rows)",
                "🏁 4. Discharge & Bed Release",
            ])

            with b_tab_est:
                est_disc = zint(st.text_input("Estimate Discount (₹)", value=str(int(num(b_pt.get("discount", 0)))), key="est_disc"))
                if b_tx:
                    with st.expander("📋 View Patient Activities / Transactions Included in Estimate", expanded=False):
                        tx_disp = []
                        for tx in b_tx:
                            tx_disp.append({
                                "Entry ID": tx.get("entry_id", ""),
                                "Date": tx.get("date", ""),
                                "Type": tx.get("entry_type", ""),
                                "Details": re.sub(r"\s*\[Adv:[^\]]*\]", "", str(tx.get("description", "")).strip()),
                                "Amount (₹)": int(round(num(tx.get("amount", 0)))),
                                "Paid (₹)": int(round(num(tx.get("cash", 0)) + num(tx.get("phonepe", 0)))),
                            })
                        st.dataframe(pd.DataFrame(tx_disp), use_container_width=True, hide_index=True)

                est_excel_bytes = generate_final_bill_excel(
                    pt_obj=b_pt,
                    mx=mx,
                    dis_d=dis_dt_str,
                    disc_a=est_disc,
                    hospital_only=False,
                    auth_staff=active_staff,
                    bill_title="ESTIMATE BILL",
                )
                est_c1, est_c2 = st.columns([2, 3])
                est_c1.download_button(
                    label=f"📥 Save Estimate Bill as Excel (.xlsx) → {folder_hint}",
                    data=est_excel_bytes,
                    file_name=f"{folder_hint}_Estimate_Bill.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key=f"dl_est_xlsx_{b_ip}",
                )
                est_c2.info(f"Save inside patient folder **`{folder_hint}`** (Zero-value rows & empty dates excluded).")

                est_html = build_final_bill_html(
                    pt_obj=b_pt,
                    mx=mx,
                    dis_d=dis_dt_str,
                    disc_a=est_disc,
                    bill_mode="ESTIMATE",
                    base_room_rate=base_rm_rt,
                    auth_staff=active_staff,
                )
                render_print_html(f"Estimate Bill — {b_ip}", est_html, logo_b64, letterhead_mode=True)

            with b_tab1:
                fb_c1, fb_c2 = st.columns([2.4, 1.2])
                fb_type = fb_c1.radio(
                    "Select Final Bill Type",
                    [
                        "Type 1: Hospital Charges Only",
                        "Type 2: Complete Final Bill (Hospital + Medicine + Lab — Insurance)",
                    ],
                    horizontal=True,
                    key="fb_type_radio",
                )
                disc_in = fb_c2.text_input("Doctor Discount on Hospital Bill (₹)", value=str(int(num(b_pt.get("discount", 0)))), key="fb_disc")
                disc_v = zint(disc_in)
                hosp_net = max(0.0, mx["hosp_total"] - disc_v)
                is_hosp_only = fb_type.startswith("Type 1")

                dl_col1, dl_col2 = st.columns([2, 3])
                excel_bytes = generate_final_bill_excel(
                    pt_obj=b_pt,
                    mx=mx,
                    dis_d=dis_dt_str,
                    disc_a=disc_v,
                    hospital_only=is_hosp_only,
                    auth_staff=active_staff,
                )
                dl_col1.download_button(
                    label=f"📥 Save Final Bill as Excel (.xlsx) → {folder_hint}",
                    data=excel_bytes,
                    file_name=f"{folder_hint}_{'Hospital_Only' if is_hosp_only else 'Complete'}_Final_Bill.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
                dl_col2.info(f"Save inside patient folder **`{folder_hint}`** (Single-line rows, no zero due rows when paid).")

                fb_html = build_final_bill_html(
                    pt_obj=b_pt,
                    mx=mx,
                    dis_d=dis_dt_str,
                    disc_a=disc_v,
                    bill_mode="HOSPITAL_ONLY" if is_hosp_only else "FULL",
                    base_room_rate=base_rm_rt,
                    auth_staff=active_staff,
                )
                render_print_html(f"Final Bill — {b_ip}", fb_html, logo_b64, letterhead_mode=True)

            with b_tab2:
                st.caption("Particulars 1 ('HOSPITAL BILL AND CONSULTATION CHARGES') auto-fetches Hospital Charges from Final Bill Type 1. Click **➕ Add Particular Row** to add more rows; zero-value rows are excluded.")
                bu_h1, bu_h2 = st.columns([1.4, 1.4])
                bu_date = bu_h1.date_input("Break-Up Bill Date", value=dis_dt_in, format="DD-MM-YYYY", key="bu_dt")
                bu_date_str = fmt_ddmmyyyy(bu_date)

                extra_key = f"bu_extra_rows_{b_ip}"
                if extra_key not in st.session_state:
                    st.session_state[extra_key] = 2

                with bu_h2:
                    st.markdown("<div style='height:27px'></div>", unsafe_allow_html=True)
                    if st.button("➕ Add Particular Row", use_container_width=True, key=f"btn_add_bu_{b_ip}"):
                        st.session_state[extra_key] += 1
                        st.rerun()

                default_bu_rows = [
                    ("HOSPITAL BILL AND CONSULTATION CHARGES", int(round(hosp_net))),
                    ("MEDICINES BILL", int(round(mx["med_total"]))),
                    ("LAB INVESTIGATIONS", int(round(mx["lab_total"]))),
                ]
                for l_desc, l_amt in mx["lab_items_detail"]:
                    if l_desc.upper() != "LAB INVESTIGATIONS" and l_amt > 0:
                        default_bu_rows.append((l_desc.upper(), int(round(l_amt))))

                for _ in range(st.session_state[extra_key]):
                    default_bu_rows.append(("", 0))

                edited_bu_items = []
                for idx, (def_lbl, def_amt) in enumerate(default_bu_rows):
                    bc1, bc2 = st.columns([3.5, 1.5])
                    if idx == 0:
                        lbl_v = bc1.text_input("Particulars 1 (Auto-Linked from Final Bill 1)", value=def_lbl, key=f"bu_lbl_{b_ip}_0")
                        amt_v = bc2.text_input("Amount (₹) 1", value=str(int(round(hosp_net))), key=f"bu_amt_{b_ip}_0_{int(round(hosp_net))}")
                    else:
                        lbl_v = bc1.text_input(f"Particulars {idx + 1}", value=def_lbl, placeholder="e.g., U/S ABDOMEN & X-RAY CHEST PA VIEW", key=f"bu_lbl_{b_ip}_{idx}")
                        amt_v = bc2.text_input(f"Amount (₹) {idx + 1}", value=str(def_amt) if def_amt > 0 else "", placeholder="0.00", key=f"bu_amt_{b_ip}_{idx}")
                    if zfloat(amt_v) > 0:
                        edited_bu_items.append((lbl_v.strip() or f"CHARGES {idx + 1}", zfloat(amt_v)))

                docx_bytes = generate_breakup_bill_docx(b_pt, bu_date_str, edited_bu_items)
                wd1, wd2 = st.columns([2, 3])
                wd1.download_button(
                    label=f"📥 Save Break-Up Bill as MS Word (.docx) → {folder_hint}",
                    data=docx_bytes,
                    file_name=f"{folder_hint}_BreakUp_Bill.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True,
                )
                wd2.info(f"Save inside patient folder **`{folder_hint}`** (Zero-value rows are automatically excluded).")

                bu_html = build_breakup_bill_html(b_pt, bu_date_str, edited_bu_items)
                render_print_html(f"Hospital Break Up Bill — {b_ip}", bu_html, logo_b64, letterhead_mode=True)

            with b_tab3:
                if str(b_pt.get("status", "")).strip() != "Admitted":
                    st.success(f"Patient **{b_ip}** is already Discharged on {b_pt.get('discharge_date')}.")
                else:
                    s1, s2, s3 = st.columns(3)
                    d_disc = s1.text_input("Final Doctor Discount (₹)", value=str(disc_v), key="d_fin_disc")
                    d_cash = s2.text_input("Final Settlement Cash (₹)", value="", placeholder="0", key="d_fin_cash")
                    d_pp = s3.text_input("Final Settlement PhonePe (₹)", value="", placeholder="0", key="d_fin_pp")

                    dv = zint(d_disc)
                    fc = zint(d_cash)
                    fp = zint(d_pp)
                    net_pay = max(0.0, mx["grand_total"] - dv)
                    paid_tot = mx["grand_advance"] + fc + fp
                    bal_due = net_pay - paid_tot

                    st.info(
                        f"**Grand Total (Hosp + Med + Lab):** ₹{int(round(mx['grand_total'])):,} | "
                        f"**Discount:** ₹{dv:,} | **Net Payable:** ₹{int(round(net_pay)):,} | "
                        f"**Total Paid:** ₹{int(round(paid_tot)):,} | **Balance Due:** ₹{int(round(bal_due)):,}"
                    )

                    if st.button("🏁 Complete Final Discharge & Release Bed", type="primary", use_container_width=True):
                        res = api_call({
                            "action": "discharge_patient",
                            "ip_no": b_ip,
                            "discharge_date": dis_dt_str,
                            "diagnosis": "",
                            "discharge_summary": "",
                            "follow_up_date": "",
                            "total_bill": mx["grand_total"],
                            "discount": dv,
                            "net_payable": net_pay,
                            "paid_total": paid_tot,
                            "balance_due": bal_due,
                            "final_cash": fc,
                            "final_phonepe": fp,
                            "staff_name": active_staff,
                        }, refresh_cache=True)
                        if res.get("ok"):
                            st.success(f"Discharged {b_ip}! Room {b_pt['unit_id']} is now Vacant.")
                            st.rerun()
                        else:
                            st.error(res.get("error"))

# ==============================================================================
# PAGE 4: EXPENDITURE & OWNER HANDOVER
# ==============================================================================
elif cur_page == "💸 Expenditure & Handover":
    render_back_bar("💸 Expenditure & Owner Handover")
    ho_dt = st.date_input("Select Date", value=now_ist().date(), format="DD-MM-YYYY", key="ho_dt")
    ho_dt_str = fmt_ddmmyyyy(ho_dt)

    day_entries = [x for x in entries if str(x.get("date", "")).strip() == ho_dt_str and str(x.get("entry_type", "")).strip().upper() != "DELETED"]
    day_exps = [x for x in expenses if str(x.get("date", "")).strip() == ho_dt_str]

    cash_in = sum(num(x.get("cash")) for x in day_entries)
    phonepe_in = sum(num(x.get("phonepe")) for x in day_entries)
    cash_exp = sum(num(x.get("cash")) for x in day_exps)
    pp_exp = sum(num(x.get("phonepe")) for x in day_exps)
    expected_cash = cash_in - cash_exp

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Cash Collected", f"₹{int(cash_in):,}")
    m2.metric("PhonePe Collected", f"₹{int(phonepe_in):,}")
    m3.metric("Cash Expenditure", f"₹{int(cash_exp):,}", f"PhonePe Exp: ₹{int(pp_exp):,}")
    m4.metric("Net Cash to Handover", f"₹{int(expected_cash):,}")

    col_left, col_right = st.columns(2)
    with col_left:
        st.markdown("#### ➕ Add IP / Ward Expenditure")
        exp_fk = st.session_state.get("exp_form_seq", 0)
        with st.form(f"exp_form_{exp_fk}"):
            ex_cat = st.selectbox(
                "Expense Category",
                ["Select", "Medicine Purchase", "Oxygen Refill", "Housekeeping / Cleaning", "Lab / Outsource", "Staff Tea / Snacks", "Maintenance", "Other"],
                index=0,
            )
            ex_desc = st.text_input("Details", value="", placeholder="Enter expense details")
            ex_c, ex_p = st.columns(2)
            ex_cash = ex_c.text_input("Cash Paid (₹)", value="", placeholder="0")
            ex_pp = ex_p.text_input("PhonePe Paid (₹)", value="", placeholder="0")
            if st.form_submit_button("💾 Save Expenditure", use_container_width=True):
                if ex_cat == "Select":
                    st.warning("Please select an Expense Category.")
                else:
                    res = api_call({
                        "action": "add_expense", "date": ho_dt_str, "category": ex_cat,
                        "description": ex_desc.strip(), "cash": zint(ex_cash), "phonepe": zint(ex_pp), "staff_name": active_staff,
                    }, refresh_cache=True)
                    if res.get("ok"):
                        st.session_state["exp_form_seq"] = exp_fk + 1
                        st.success("Expenditure saved!")
                        st.rerun()

    with col_right:
        st.markdown("#### 🤝 Handover Cash to Owner (Dr K.V.Ram Kumar)")
        ho_fk = st.session_state.get("ho_form_seq", 0)
        with st.form(f"ho_form_{ho_fk}"):
            handed_amt = st.text_input("Cash Handed Over to Owner (₹)", value="", placeholder=str(max(0, int(expected_cash))))
            ho_notes = st.text_input("Handover Notes", value="", placeholder="e.g., Evening shift closing")
            if st.form_submit_button("✅ Save Owner Handover", use_container_width=True):
                h_val = zint(handed_amt)
                pending = expected_cash - h_val
                res = api_call({
                    "action": "add_handover", "date": ho_dt_str, "staff_name": active_staff,
                    "cash_collected": cash_in, "phonepe_collected": phonepe_in, "cash_expenses": cash_exp,
                    "expected_cash": expected_cash, "handed_over_owner": h_val, "pending_cash": pending, "notes": ho_notes.strip(),
                }, refresh_cache=True)
                if res.get("ok"):
                    st.session_state["ho_form_seq"] = ho_fk + 1
                    st.session_state["last_ho_whatsapp"] = {
                        "date": ho_dt_str, "staff": active_staff, "cash_in": int(cash_in), "phonepe_in": int(phonepe_in),
                        "cash_exp": int(cash_exp), "expected_cash": int(expected_cash), "handed": int(h_val),
                        "pending": int(pending), "notes": ho_notes.strip(),
                    }
                    st.success(f"Handover saved! Pending Cash: ₹{int(pending):,}")
                    st.rerun()

    st.divider()
    st.markdown(f"#### 📋 Expenditure Entries on {ho_dt_str} (Tick Checkboxes → Edit / Save / Delete)")
    if day_exps:
        exp_table_rows = []
        for ex in day_exps:
            exp_table_rows.append({
                "Select": False,
                "Exp ID": ex.get("exp_id", ""),
                "Date": ex.get("date", ""),
                "Category": ex.get("category", ""),
                "Details": ex.get("description", ""),
                "Cash (₹)": int(round(num(ex.get("cash", 0)))),
                "PhonePe (₹)": int(round(num(ex.get("phonepe", 0)))),
                "Total (₹)": int(round(num(ex.get("amount", 0)) or (num(ex.get("cash", 0)) + num(ex.get("phonepe", 0))))),
                "Staff": ex.get("staff_name", ""),
            })
        sel_all_ex_day = st.checkbox("☑️ Select All Expenditures", value=False, key=f"sel_all_ex_day_{ho_dt_str}")
        df_ex_day = pd.DataFrame(exp_table_rows)
        if sel_all_ex_day:
            df_ex_day["Select"] = True

        edited_ex_day = st.data_editor(
            df_ex_day,
            use_container_width=True,
            hide_index=True,
            disabled=["Exp ID", "Date", "Category", "Details", "Cash (₹)", "PhonePe (₹)", "Total (₹)", "Staff"],
            column_config={
                "Select": st.column_config.CheckboxColumn("Select", default=False),
            },
            key=f"ex_day_editor_{ho_dt_str}_{sel_all_ex_day}",
        )
        checked_ex_day = edited_ex_day[edited_ex_day["Select"] == True]
        ec1, ec2, _ = st.columns([1.2, 1.2, 3.6])
        with ec1:
            if st.button("✏️ Edit Selected", type="primary", disabled=checked_ex_day.empty, use_container_width=True, key="btn_open_edit_ex_day"):
                st.session_state["day_ex_edit_ids"] = list(checked_ex_day["Exp ID"].astype(str))
                st.rerun()

        with ec2:
            if st.button("🗑️ Delete Selected", disabled=checked_ex_day.empty, use_container_width=True, key="btn_del_ex_day"):
                del_cnt = 0
                for idx_r, r_ex in checked_ex_day.iterrows():
                    res_d = api_call({
                        "action": "delete_row",
                        "sheet_name": "IP_Expenses",
                        "ref_id": str(r_ex["Exp ID"]),
                        "hard_delete": True,
                    }, refresh_cache=(idx_r == checked_ex_day.index[-1]))
                    if res_d.get("ok"):
                        del_cnt += 1
                if del_cnt:
                    st.session_state.pop("day_ex_edit_ids", None)
                    st.success(f"Deleted {del_cnt} expenditure row(s)!")
                    st.rerun()

        day_ex_edit_active = [xid for xid in st.session_state.get("day_ex_edit_ids", []) if any(str(ex.get("exp_id")) == xid for ex in day_exps)]
        if day_ex_edit_active:
            with st.container(border=True):
                st.markdown("#### ✏️ Edit Selected Expenditures")
                with st.form("form_edit_day_ex"):
                    ex_payloads = []
                    for xid in day_ex_edit_active:
                        orig_x = next(ex for ex in day_exps if str(ex.get("exp_id")) == xid)
                        st.markdown(f"**Exp ID: `{xid}`**")
                        x1, x2, x3, x4, x5 = st.columns([1.1, 1.4, 2.0, 1.0, 1.0])
                        nx_dt = x1.text_input("Date", value=str(orig_x.get("date", "")), key=f"dx_dt_{xid}")
                        nx_cat = x2.text_input("Category", value=str(orig_x.get("category", "")), key=f"dx_ct_{xid}")
                        nx_ds = x3.text_input("Details", value=str(orig_x.get("description", "")), key=f"dx_ds_{xid}")
                        nx_cs = x4.text_input("Cash (₹)", value=str(int(round(num(orig_x.get("cash", 0))))), key=f"dx_cs_{xid}")
                        nx_pp = x5.text_input("PhonePe (₹)", value=str(int(round(num(orig_x.get("phonepe", 0))))), key=f"dx_pp_{xid}")
                        ex_payloads.append((xid, nx_dt, nx_cat, nx_ds, nx_cs, nx_pp))

                    xb1, xb2 = st.columns([2, 1])
                    sv_x = xb1.form_submit_button("💾 Save Edited Expenditures", type="primary", use_container_width=True)
                    cn_x = xb2.form_submit_button("✖️ Cancel", use_container_width=True)
                    if cn_x:
                        st.session_state.pop("day_ex_edit_ids", None)
                        st.rerun()
                    if sv_x:
                        ok_cnt = 0
                        for idx_u, (xid, nx_dt, nx_cat, nx_ds, nx_cs, nx_pp) in enumerate(ex_payloads):
                            c_x = zint(nx_cs)
                            p_x = zint(nx_pp)
                            res_u = api_call({
                                "action": "update_expense",
                                "exp_id": xid,
                                "date": nx_dt.strip() or ho_dt_str,
                                "category": nx_cat.strip(),
                                "description": nx_ds.strip(),
                                "cash": c_x,
                                "phonepe": p_x,
                                "amount": c_x + p_x,
                                "staff_name": active_staff,
                            }, refresh_cache=(idx_u == len(ex_payloads) - 1))
                            if res_u.get("ok"):
                                ok_cnt += 1
                            else:
                                api_call({"action": "delete_row", "sheet_name": "IP_Expenses", "ref_id": xid, "hard_delete": True})
                                res_re = api_call({
                                    "action": "add_expense",
                                    "date": nx_dt.strip() or ho_dt_str,
                                    "category": nx_cat.strip(),
                                    "description": nx_ds.strip(),
                                    "cash": c_x,
                                    "phonepe": p_x,
                                    "staff_name": active_staff,
                                }, refresh_cache=(idx_u == len(ex_payloads) - 1))
                                if res_re.get("ok"):
                                    ok_cnt += 1
                        if ok_cnt:
                            st.session_state.pop("day_ex_edit_ids", None)
                            st.success(f"Saved {ok_cnt} expenditure row(s)!")
                            st.rerun()
    else:
        st.caption(f"No expenditure entries recorded on {ho_dt_str}.")

    st.divider()
    ho_info = st.session_state.get("last_ho_whatsapp") or {
        "date": ho_dt_str, "staff": active_staff, "cash_in": int(cash_in), "phonepe_in": int(phonepe_in),
        "cash_exp": int(cash_exp), "expected_cash": int(expected_cash), "handed": int(expected_cash),
        "pending": 0, "notes": "",
    }
    wa_lines = [
        "*Lakshmi Gayatri Hospital — IP & OT Handover*",
        f"Date: {ho_info['date']} | Staff: {ho_info['staff']}",
        "-----------------------------",
        f"Cash Collected: ₹{ho_info['cash_in']:,}",
        f"PhonePe Collected: ₹{ho_info['phonepe_in']:,}",
        f"Cash Expenditure: ₹{ho_info['cash_exp']:,}",
        f"Net Cash Expected: ₹{ho_info['expected_cash']:,}",
        f"Handed Over to Owner: ₹{ho_info['handed']:,}",
        f"Pending Cash: ₹{ho_info['pending']:,}",
        f"Notes: {ho_info['notes'] or '-'}",
    ]
    wa_url = f"https://wa.me/{OWNER_WHATSAPP}?text={quote(chr(10).join(wa_lines))}"
    st.markdown(f'<a class="wa-btn" href="{wa_url}" target="_blank">📲 Send Handover Report on WhatsApp</a>', unsafe_allow_html=True)

# ==============================================================================
# PAGE 5: 1-MONTH HISTORY, REFERRAL DOCTORS MASTER & TARIFFS
# ==============================================================================
elif cur_page == "📂 1-Month History & Edit":
    render_back_bar("📂 1-Month History, Referral Doctors & Tariffs")

    h_tab1, h_tab2, h_tab3, h_tab4, h_tab5 = st.tabs([
        "🛏️ Patients & Admission Slip",
        "💳 Entries / Charges",
        "💸 Expenses & Handovers",
        "👨‍⚕️ Referral Doctors Master",
        "⚙️ Tariffs & Rooms",
    ])

    with h_tab1:
        p_1m = [p for p in patients if is_within_1_month(p.get("admit_date", ""))]
        st.caption(f"Showing {len(p_1m)} patient records from the last 30 days — Tick checkboxes → click **Edit Selected** to modify & Save, or **Delete Selected**")
        if p_1m:
            p_rows = []
            for p in reversed(p_1m):
                p_rows.append({
                    "Select": False,
                    "ip_no": p.get("ip_no", ""),
                    "admit_date": p.get("admit_date", ""),
                    "patient_name": p.get("patient_name", ""),
                    "age_sex": p.get("age_sex", ""),
                    "phone": p.get("phone", ""),
                    "doctor_name": p.get("doctor_name", ""),
                    "unit_id": p.get("unit_id", ""),
                    "room_category": p.get("room_category", ""),
                    "daily_rate_snapshot": int(round(num(p.get("daily_rate_snapshot", 0)))),
                    "reg_fee": int(round(num(p.get("reg_fee", 0)))),
                    "advance_paid": int(round(num(p.get("advance_paid", 0)))),
                    "status": p.get("status", ""),
                    "discharge_date": p.get("discharge_date", ""),
                })
            sel_all_p = st.checkbox("☑️ Select All Patients", value=False, key="hist_sel_all_p")
            df_p = pd.DataFrame(p_rows)
            if sel_all_p:
                df_p["Select"] = True

            edited_p = st.data_editor(
                df_p,
                use_container_width=True,
                hide_index=True,
                disabled=[c for c in df_p.columns if c != "Select"],
                column_config={"Select": st.column_config.CheckboxColumn("Select", default=False)},
                key=f"hist_p_editor_{sel_all_p}",
            )
            checked_p = edited_p[edited_p["Select"] == True]
            pc1, pc2, _ = st.columns([1.2, 1.2, 3.6])
            with pc1:
                if st.button("✏️ Edit Selected", type="primary", disabled=checked_p.empty, use_container_width=True, key="btn_hist_p_open_edit"):
                    st.session_state["hist_p_edit_ids"] = list(checked_p["ip_no"].astype(str))
                    st.rerun()

            with pc2:
                if st.button("🗑️ Delete Selected", disabled=checked_p.empty, use_container_width=True, key="btn_hist_p_del"):
                    del_p = 0
                    for idx_r, r_p in checked_p.iterrows():
                        hip = str(r_p["ip_no"]).strip()
                        res_d = api_call({
                            "action": "delete_row",
                            "sheet_name": "IP_Patients",
                            "ref_id": hip,
                            "hard_delete": True,
                        }, refresh_cache=(idx_r == checked_p.index[-1]))
                        if res_d.get("ok"):
                            del_p += 1
                    if del_p:
                        st.session_state.pop("hist_p_edit_ids", None)
                        st.success(f"Deleted {del_p} patient record(s)!")
                        st.rerun()

            hist_p_active = [hip for hip in st.session_state.get("hist_p_edit_ids", []) if any(str(p.get("ip_no")).strip() == hip for p in p_1m)]
            if hist_p_active:
                with st.container(border=True):
                    st.markdown("#### ✏️ Edit Selected Patient Records & Activities")
                    with st.form("form_hist_p_edit"):
                        p_payloads = []
                        for hip in hist_p_active:
                            orig_p = next(p for p in p_1m if str(p.get("ip_no")).strip() == hip)
                            st.markdown(f"**IP No: `{hip}`** (Admit: {orig_p.get('admit_date', '')} | Status: {orig_p.get('status', '')})")
                            ep1, ep2, ep3, ep4 = st.columns([1.8, 1.0, 1.2, 1.4])
                            np_nm = ep1.text_input("Patient Name", value=str(orig_p.get("patient_name", "")), key=f"hp_nm_{hip}")
                            np_ag = ep2.text_input("Age / Sex", value=str(orig_p.get("age_sex", "")), key=f"hp_ag_{hip}")
                            np_ph = ep3.text_input("Phone", value=str(orig_p.get("phone", "")), key=f"hp_ph_{hip}")
                            np_dr = ep4.text_input("Doctor", value=str(orig_p.get("doctor_name", "")), key=f"hp_dr_{hip}")

                            ep5, ep6, ep7, ep8 = st.columns([1.0, 1.2, 1.2, 1.2])
                            np_rm = ep5.text_input("Room / Unit", value=str(orig_p.get("unit_id", "")), key=f"hp_rm_{hip}")
                            np_rt = ep6.text_input("Daily Rate (₹)", value=str(int(round(num(orig_p.get("daily_rate_snapshot", 0))))), key=f"hp_rt_{hip}")
                            np_rg = ep7.text_input("Reg Fee (₹)", value=str(int(round(num(orig_p.get("reg_fee", 0))))), key=f"hp_rg_{hip}")
                            np_ad = ep8.text_input("Advance Paid (₹)", value=str(int(round(num(orig_p.get("advance_paid", 0))))), key=f"hp_ad_{hip}")
                            p_payloads.append((orig_p, np_nm, np_ag, np_ph, np_dr, np_rm, np_rt, np_rg, np_ad))

                        pb1, pb2 = st.columns([2, 1])
                        sv_p = pb1.form_submit_button("💾 Save Patient Changes", type="primary", use_container_width=True)
                        cn_p = pb2.form_submit_button("✖️ Cancel", use_container_width=True)
                        if cn_p:
                            st.session_state.pop("hist_p_edit_ids", None)
                            st.rerun()
                        if sv_p:
                            saved_p = 0
                            for idx_u, (orig_p, np_nm, np_ag, np_ph, np_dr, np_rm, np_rt, np_rg, np_ad) in enumerate(p_payloads):
                                hip = str(orig_p.get("ip_no")).strip()
                                if is_date_locked(orig_p.get("admit_date", ""), active_staff, handovers):
                                    st.error(f"🔒 {hip} date is locked by Handover.")
                                    continue
                                res_u = api_call({
                                    "action": "update_patient",
                                    "ip_no": hip,
                                    "new_ip_no": hip,
                                    "patient_name": np_nm.strip(),
                                    "age_sex": np_ag.strip(),
                                    "phone": np_ph.strip(),
                                    "address": orig_p.get("address", ""),
                                    "aadhar_no": orig_p.get("aadhar_no", ""),
                                    "unit_id": np_rm.strip(),
                                    "doctor_name": np_dr.strip(),
                                    "daily_rate_snapshot": zint(np_rt),
                                    "reg_fee": zint(np_rg),
                                    "advance_paid": zint(np_ad),
                                    "diagnosis": "",
                                    "discharge_summary": "",
                                    "staff_name": active_staff,
                                }, refresh_cache=(idx_u == len(p_payloads) - 1))
                                if res_u.get("ok"):
                                    saved_p += 1
                            if saved_p:
                                st.session_state.pop("hist_p_edit_ids", None)
                                st.success(f"Updated {saved_p} patient record(s)!")
                                st.rerun()

    with h_tab2:
        e_1m = [x for x in entries if is_within_1_month(x.get("date", "")) and str(x.get("entry_type", "")).strip().upper() != "DELETED"]
        st.caption(f"Showing {len(e_1m)} active entries from the last 30 days — Tick checkboxes → click **Edit Selected** to modify & Save, or **Delete Selected**")
        if e_1m:
            e_rows = []
            for x in reversed(e_1m):
                e_rows.append({
                    "Select": False,
                    "entry_id": x.get("entry_id", ""),
                    "date": x.get("date", ""),
                    "ip_no": x.get("ip_no", ""),
                    "patient_name": x.get("patient_name", ""),
                    "unit_id": x.get("unit_id", ""),
                    "entry_type": x.get("entry_type", ""),
                    "description": x.get("description", ""),
                    "amount": int(round(num(x.get("amount", 0)))),
                    "cash": int(round(num(x.get("cash", 0)))),
                    "phonepe": int(round(num(x.get("phonepe", 0)))),
                    "staff_name": x.get("staff_name", ""),
                })
            sel_all_e = st.checkbox("☑️ Select All Entries", value=False, key="hist_sel_all_e")
            df_e = pd.DataFrame(e_rows)
            if sel_all_e:
                df_e["Select"] = True

            edited_e = st.data_editor(
                df_e,
                use_container_width=True,
                hide_index=True,
                disabled=[c for c in df_e.columns if c != "Select"],
                column_config={"Select": st.column_config.CheckboxColumn("Select", default=False)},
                key=f"hist_e_editor_{sel_all_e}",
            )
            checked_e = edited_e[edited_e["Select"] == True]
            ec1, ec2, _ = st.columns([1.2, 1.2, 3.6])
            with ec1:
                if st.button("✏️ Edit Selected", type="primary", disabled=checked_e.empty, use_container_width=True, key="btn_hist_e_open_edit"):
                    st.session_state["hist_e_edit_ids"] = list(checked_e["entry_id"].astype(str))
                    st.rerun()

            with ec2:
                if st.button("🗑️ Delete Selected", disabled=checked_e.empty, use_container_width=True, key="btn_hist_e_del"):
                    del_e = 0
                    for idx_r, r_e in checked_e.iterrows():
                        heid = str(r_e["entry_id"]).strip()
                        res_d = api_call({
                            "action": "delete_row",
                            "sheet_name": "IP_Entries",
                            "ref_id": heid,
                            "hard_delete": True,
                        }, refresh_cache=(idx_r == checked_e.index[-1]))
                        if res_d.get("ok"):
                            del_e += 1
                    if del_e:
                        st.session_state.pop("hist_e_edit_ids", None)
                        st.success(f"Deleted {del_e} entry(s)!")
                        st.rerun()

            hist_e_active = [heid for heid in st.session_state.get("hist_e_edit_ids", []) if any(str(x.get("entry_id")).strip() == heid for x in e_1m)]
            if hist_e_active:
                with st.container(border=True):
                    st.markdown("#### ✏️ Edit Selected Entries")
                    with st.form("form_hist_e_edit"):
                        e_payloads = []
                        for heid in hist_e_active:
                            orig_e = next(x for x in e_1m if str(x.get("entry_id")).strip() == heid)
                            st.markdown(f"**Entry ID: `{heid}`** — IP: {orig_e.get('ip_no', '')} ({orig_e.get('patient_name', '')})")
                            ee1, ee2, ee3, ee4, ee5, ee6 = st.columns([1.1, 1.2, 1.8, 1.0, 1.0, 1.0])
                            ne_dt = ee1.text_input("Date", value=str(orig_e.get("date", "")), key=f"he_dt_{heid}")
                            ne_tp = ee2.text_input("Type", value=str(orig_e.get("entry_type", "")), key=f"he_tp_{heid}")
                            ne_ds = ee3.text_input("Details", value=str(orig_e.get("description", "")), key=f"he_ds_{heid}")
                            ne_am = ee4.text_input("Amount (₹)", value=str(int(round(num(orig_e.get("amount", 0))))), key=f"he_am_{heid}")
                            ne_cs = ee5.text_input("Cash (₹)", value=str(int(round(num(orig_e.get("cash", 0))))), key=f"he_cs_{heid}")
                            ne_pp = ee6.text_input("PhonePe (₹)", value=str(int(round(num(orig_e.get("phonepe", 0))))), key=f"he_pp_{heid}")
                            e_payloads.append((orig_e, ne_dt, ne_tp, ne_ds, ne_am, ne_cs, ne_pp))

                        eb1, eb2 = st.columns([2, 1])
                        sv_e = eb1.form_submit_button("💾 Save Entry Changes", type="primary", use_container_width=True)
                        cn_e = eb2.form_submit_button("✖️ Cancel", use_container_width=True)
                        if cn_e:
                            st.session_state.pop("hist_e_edit_ids", None)
                            st.rerun()
                        if sv_e:
                            saved_e = 0
                            for idx_u, (orig_e, ne_dt, ne_tp, ne_ds, ne_am, ne_cs, ne_pp) in enumerate(e_payloads):
                                heid = str(orig_e.get("entry_id")).strip()
                                if is_date_locked(orig_e.get("date", ""), active_staff, handovers):
                                    st.error(f"🔒 {heid} date is locked by Handover.")
                                    continue
                                upd_amt = zint(ne_am)
                                res_u = api_call({
                                    "action": "update_entry",
                                    "entry_id": heid,
                                    "date": ne_dt.strip() or orig_e.get("date", ""),
                                    "entry_type": ne_tp.strip(),
                                    "unit_basis": orig_e.get("unit_basis") or "Fixed",
                                    "qty_val": 1,
                                    "rate": upd_amt,
                                    "amount": upd_amt,
                                    "description": ne_ds.strip(),
                                    "cash": zint(ne_cs),
                                    "phonepe": zint(ne_pp),
                                    "staff_name": active_staff,
                                }, refresh_cache=(idx_u == len(e_payloads) - 1))
                                if res_u.get("ok"):
                                    saved_e += 1
                            if saved_e:
                                st.session_state.pop("hist_e_edit_ids", None)
                                st.success(f"Updated {saved_e} entry(s)!")
                                st.rerun()

    with h_tab3:
        ex_1m = [x for x in expenses if is_within_1_month(x.get("date", ""))]
        ho_1m = [x for x in handovers if is_within_1_month(x.get("date", ""))]
        st.markdown(f"**Expenses (Last 30 Days — {len(ex_1m)}) — Tick checkboxes → Edit / Save / Delete**")
        if ex_1m:
            ex_rows = []
            for x in reversed(ex_1m):
                ex_rows.append({
                    "Select": False,
                    "exp_id": x.get("exp_id", ""),
                    "date": x.get("date", ""),
                    "category": x.get("category", ""),
                    "description": x.get("description", ""),
                    "cash": int(round(num(x.get("cash", 0)))),
                    "phonepe": int(round(num(x.get("phonepe", 0)))),
                    "amount": int(round(num(x.get("amount", 0)) or (num(x.get("cash", 0)) + num(x.get("phonepe", 0))))),
                    "staff_name": x.get("staff_name", ""),
                })
            sel_all_ex = st.checkbox("☑️ Select All Expenses", value=False, key="hist_sel_all_ex")
            df_ex = pd.DataFrame(ex_rows)
            if sel_all_ex:
                df_ex["Select"] = True

            edited_ex = st.data_editor(
                df_ex,
                use_container_width=True,
                hide_index=True,
                disabled=[c for c in df_ex.columns if c != "Select"],
                column_config={"Select": st.column_config.CheckboxColumn("Select", default=False)},
                key=f"hist_ex_editor_{sel_all_ex}",
            )
            checked_ex = edited_ex[edited_ex["Select"] == True]
            exc1, exc2, _ = st.columns([1.2, 1.2, 3.6])
            with exc1:
                if st.button("✏️ Edit Selected", type="primary", disabled=checked_ex.empty, use_container_width=True, key="btn_hist_ex_open_edit"):
                    st.session_state["hist_ex_edit_ids"] = list(checked_ex["exp_id"].astype(str))
                    st.rerun()

            with exc2:
                if st.button("🗑️ Delete Selected", disabled=checked_ex.empty, use_container_width=True, key="btn_hist_ex_del"):
                    del_ex = 0
                    for idx_r, r_ex in checked_ex.iterrows():
                        ex_id = str(r_ex["exp_id"]).strip()
                        res_d = api_call({
                            "action": "delete_row",
                            "sheet_name": "IP_Expenses",
                            "ref_id": ex_id,
                            "hard_delete": True,
                        }, refresh_cache=(idx_r == checked_ex.index[-1]))
                        if res_d.get("ok"):
                            del_ex += 1
                    if del_ex:
                        st.session_state.pop("hist_ex_edit_ids", None)
                        st.success(f"Deleted {del_ex} expense(s)!")
                        st.rerun()

            hist_ex_active = [exid for exid in st.session_state.get("hist_ex_edit_ids", []) if any(str(x.get("exp_id")).strip() == exid for x in ex_1m)]
            if hist_ex_active:
                with st.container(border=True):
                    st.markdown("#### ✏️ Edit Selected Expenses")
                    with st.form("form_hist_ex_edit"):
                        ex_p_list = []
                        for exid in hist_ex_active:
                            orig_ex = next(x for x in ex_1m if str(x.get("exp_id")).strip() == exid)
                            st.markdown(f"**Exp ID: `{exid}`**")
                            ex1, ex2, ex3, ex4, ex5 = st.columns([1.1, 1.4, 2.0, 1.0, 1.0])
                            hx_dt = ex1.text_input("Date", value=str(orig_ex.get("date", "")), key=f"hx_dt_{exid}")
                            hx_ct = ex2.text_input("Category", value=str(orig_ex.get("category", "")), key=f"hx_ct_{exid}")
                            hx_ds = ex3.text_input("Details", value=str(orig_ex.get("description", "")), key=f"hx_ds_{exid}")
                            hx_cs = ex4.text_input("Cash (₹)", value=str(int(round(num(orig_ex.get("cash", 0))))), key=f"hx_cs_{exid}")
                            hx_pp = ex5.text_input("PhonePe (₹)", value=str(int(round(num(orig_ex.get("phonepe", 0))))), key=f"hx_pp_{exid}")
                            ex_p_list.append((exid, hx_dt, hx_ct, hx_ds, hx_cs, hx_pp))

                        exb1, exb2 = st.columns([2, 1])
                        sv_hx = exb1.form_submit_button("💾 Save Expense Changes", type="primary", use_container_width=True)
                        cn_hx = exb2.form_submit_button("✖️ Cancel", use_container_width=True)
                        if cn_hx:
                            st.session_state.pop("hist_ex_edit_ids", None)
                            st.rerun()
                        if sv_hx:
                            saved_ex = 0
                            for idx_u, (ex_id, hx_dt, hx_ct, hx_ds, hx_cs, hx_pp) in enumerate(ex_p_list):
                                c_v = zint(hx_cs)
                                p_v = zint(hx_pp)
                                res_u = api_call({
                                    "action": "update_expense",
                                    "exp_id": ex_id,
                                    "date": hx_dt.strip(),
                                    "category": hx_ct.strip(),
                                    "description": hx_ds.strip(),
                                    "cash": c_v,
                                    "phonepe": p_v,
                                    "amount": c_v + p_v,
                                    "staff_name": active_staff,
                                }, refresh_cache=(idx_u == len(ex_p_list) - 1))
                                if res_u.get("ok"):
                                    saved_ex += 1
                                else:
                                    api_call({"action": "delete_row", "sheet_name": "IP_Expenses", "ref_id": ex_id, "hard_delete": True})
                                    res_re = api_call({
                                        "action": "add_expense",
                                        "date": hx_dt.strip(),
                                        "category": hx_ct.strip(),
                                        "description": hx_ds.strip(),
                                        "cash": c_v,
                                        "phonepe": p_v,
                                        "staff_name": active_staff,
                                    }, refresh_cache=(idx_u == len(ex_p_list) - 1))
                                    if res_re.get("ok"):
                                        saved_ex += 1
                            if saved_ex:
                                st.session_state.pop("hist_ex_edit_ids", None)
                                st.success(f"Updated {saved_ex} expense(s)!")
                                st.rerun()

        st.divider()
        st.markdown(f"**Owner Handovers (Last 30 Days — {len(ho_1m)})**")
        if ho_1m:
            st.dataframe(pd.DataFrame(ho_1m), use_container_width=True, hide_index=True)

    with h_tab4:
        st.markdown("#### 👨‍⚕️ Active Referral Doctors List (Appears in Daily Charges Dropdown & Final Bill)")
        st.caption("All active pen-ticked Referral Doctors are preloaded below (Name & Specialty only). Add any new Referral Doctor anytime.")
        rd_c1, rd_c2 = st.columns([2.2, 1.5])
        with rd_c1:
            st.dataframe(
                pd.DataFrame([{"#": i + 1, "Referral Doctor Name": d} for i, d in enumerate(referral_doctors)]),
                use_container_width=True,
                hide_index=True,
            )
        with rd_c2:
            with st.form("add_ref_dr_master_form"):
                new_dr_in = st.text_input(
                    "New Referral Doctor Name *",
                    value="",
                    placeholder="e.g., DR SANTHOSH (PHY)",
                )
                if st.form_submit_button("➕ Add Referral Doctor", type="primary", use_container_width=True):
                    clean_dr = new_dr_in.strip().upper()
                    if not clean_dr:
                        st.warning("Please enter Doctor Name.")
                    elif clean_dr in [d.upper() for d in referral_doctors]:
                        st.info(f"{clean_dr} is already in the list.")
                    else:
                        custom_list = list(st.session_state.get("custom_ref_doctors", []))
                        custom_list.append(clean_dr)
                        st.session_state["custom_ref_doctors"] = custom_list
                        safe_rk = "REF_DR_" + re.sub(r"[^A-Z0-9]+", "_", clean_dr).strip("_")[:28]
                        api_call({
                            "action": "update_rate",
                            "rate_key": safe_rk,
                            "label": clean_dr,
                            "amount": 0,
                        }, refresh_cache=True)
                        st.success(f"Added **{clean_dr}** to Referral Doctors dropdown!")
                        st.rerun()

    with h_tab5:
        st.info(
            "Updated Hospital Tariff & Common Daily Charges (Auto-Applied to All Patients): "
            "General Ward ₹1,500 + Dr ₹800 + Duty ₹400 + Nursing ₹300 = ₹3,000/day | "
            "Single Room ₹3,000 (+₹500 A/C on req) + Dr ₹1,000 + Duty ₹600 + Nursing ₹400 = ₹5,000/day | "
            "Deluxe A/C ₹4,500 + Dr ₹1,000 + Duty ₹600 + Nursing ₹400 = ₹6,500/day."
        )

        if st.button("☁️ Sync & Upload Updated Room Master + Common Daily Charges to Google Sheets", type="primary", use_container_width=True, key="btn_sync_master_tariffs"):
            existing_rm_nos = {get_room_no(r) for r in data.get("rooms", [])}
            rm_synced = 0
            for rm_def in DEFAULT_ROOM_TARIFFS:
                payload_rm = {
                    "action": "update_room" if rm_def["room_no"] in existing_rm_nos else "add_room",
                    "room_no": rm_def["room_no"],
                    "floor": rm_def["floor"],
                    "category": rm_def["category"],
                    "daily_rate": rm_def["daily_rate"],
                    "dr_rate": rm_def["dr_rate"],
                    "duty_rate": rm_def["duty_rate"],
                    "nursing_rate": rm_def["nursing_rate"],
                    "status": next((r.get("status", "Vacant") for r in data.get("rooms", []) if get_room_no(r) == rm_def["room_no"]), "Vacant"),
                }
                res_rm = api_call(payload_rm)
                if not res_rm.get("ok"):
                    payload_rm["action"] = "update_room"
                    res_rm = api_call(payload_rm)
                if res_rm.get("ok"):
                    rm_synced += 1

            rt_synced = 0
            for idx_d, rt_def in enumerate(DEFAULT_COMMON_RATES):
                res_rt = api_call({
                    "action": "update_rate",
                    "rate_key": rt_def["rate_key"],
                    "label": rt_def["label"],
                    "amount": rt_def["amount"],
                }, refresh_cache=(idx_d == len(DEFAULT_COMMON_RATES) - 1))
                if res_rt.get("ok"):
                    rt_synced += 1

            st.success(f"Synced {rm_synced} rooms and {rt_synced} tariff rates to Google Sheets!")
            st.rerun()

        t1, t2 = st.columns(2)
        with t1:
            st.markdown("**Rooms Master (Edit Room Rate / Status)**")
            rm_display = []
            seen_rms = set()
            for r in rooms:
                rno = get_room_no(r)
                if rno:
                    seen_rms.add(rno)
                    rm_display.append(r)
            for dr in DEFAULT_ROOM_TARIFFS:
                if dr["room_no"] not in seen_rms:
                    rm_display.append(dr)

            st.dataframe(pd.DataFrame(rm_display), use_container_width=True, hide_index=True)
            rm_opts_e = ["Select"] + [f"{get_room_no(r)} | {clean_category(r.get('category'))} (₹{r.get('daily_rate')}/day | {r.get('status')})" for r in rm_display]
            sel_rm_e = st.selectbox("Select Room to Edit", rm_opts_e, index=0, key="edit_rm_sel")
            if sel_rm_e != "Select":
                rno_e = sel_rm_e.split("|")[0].strip()
                rm_e_obj = next(r for r in rm_display if get_room_no(r) == rno_e)
                with st.form(f"edit_room_master_{rno_e}"):
                    rc1, rc2, rc3 = st.columns(3)
                    nrm_cat = rc1.text_input("Category", value=clean_category(rm_e_obj.get("category", "")))
                    nrm_rt = rc2.text_input("Daily Rate (₹)", value=str(int(num(rm_e_obj.get("daily_rate", 0)))))
                    nrm_st = rc3.selectbox("Status", ["Vacant", "Occupied"], index=0 if str(rm_e_obj.get("status", "Vacant")).strip() != "Occupied" else 1)
                    if st.form_submit_button("💾 Save Room Settings", use_container_width=True):
                        res = api_call({
                            "action": "update_room", "room_no": rno_e,
                            "category": nrm_cat.strip(), "daily_rate": zint(nrm_rt), "status": nrm_st,
                        }, refresh_cache=True)
                        if res.get("ok"):
                            st.success(f"Room {rno_e} updated!")
                            st.rerun()
        with t2:
            st.markdown("**Service Tariffs & Common Daily Charges (Editable Anytime)**")
            display_rates = []
            seen_keys = set()
            for r in rates:
                rk = r.get("rate_key")
                if rk and not str(rk).startswith("REF_DR_"):
                    seen_keys.add(rk)
                    display_rates.append(r)
            for dr in DEFAULT_COMMON_RATES:
                if dr["rate_key"] not in seen_keys:
                    display_rates.append(dr)

            st.dataframe(pd.DataFrame(display_rates), use_container_width=True, hide_index=True)
            rt_opts_e = ["Select"] + [f"{r.get('rate_key')} | {r.get('label')} (₹{int(num(r.get('amount')))})" for r in display_rates]
            sel_rt_e = st.selectbox("Select Tariff to Edit", rt_opts_e, index=0, key="edit_rt_sel")
            if sel_rt_e != "Select":
                rkey_e = sel_rt_e.split("|")[0].strip()
                rt_e_obj = next(r for r in display_rates if r.get("rate_key") == rkey_e)
                with st.form(f"edit_rate_cfg_{rkey_e}"):
                    rtc1, rtc2 = st.columns([2, 1])
                    nrt_lbl = rtc1.text_input("Label", value=rt_e_obj.get("label", ""))
                    nrt_amt = rtc2.text_input("Amount (₹)", value=str(int(num(rt_e_obj.get("amount", 0)))))
                    if st.form_submit_button("💾 Save Tariff Rate", use_container_width=True):
                        res = api_call({
                            "action": "update_rate", "rate_key": rkey_e, "label": nrt_lbl.strip(), "amount": zint(nrt_amt),
                        }, refresh_cache=True)
                        if res.get("ok"):
                            st.success(f"{rkey_e} rate updated!")
                            st.rerun()
