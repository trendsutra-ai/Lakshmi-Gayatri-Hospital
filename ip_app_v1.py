import base64
import io
import html as html_lib
import os
import re
import zipfile
import json
from datetime import datetime, timedelta, timezone
from urllib.parse import quote
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
import requests
import streamlit as st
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

# Pen-ticked active running Referral Doctors (Specialty/Degree inside single parentheses only)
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
    "DR SUNIL (ORTHO)",
    "DR VENKATESH (PHY)",
]

# Standard date-wise matrix rows matching hospital printed Final Bill
MATRIX_ROWS = [
    ("REG_FEE", "REGISTRATION CHARGES"),
    ("ROOM", "ROOM CHARGES"),
    ("DR_RAM", "DR. K V RAM KUMAR MD"),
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
    {"rate_key": "DR_RAM_DAILY", "label": "Dr. K V Ram Kumar MD (Daily Consultation)", "amount": 800},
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


def format_ref_doctor_label(raw_name: str) -> str:
    """Normalizes referral doctor text so ONLY the degree/specialty is inside single parentheses and no double parentheses '))' occur."""
    s = str(raw_name or "").strip().upper()
    if not s:
        return ""
    while s.startswith("(") and s.endswith(")") and s.count("(") == s.count(")"):
        s = s[1:-1].strip()
    s = re.sub(r"\)\s*\)+", ")", s)
    s = re.sub(r"\(\s*\(+", "(", s)
    return s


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


@st.cache_resource
def get_shared_store() -> dict:
    return {}


def api_call(payload: dict, refresh_cache: bool = False):
    url = get_script_url()
    if not url:
        return {"ok": False, "error": "Apps Script Web App URL not configured."}
    if refresh_cache:
        payload = dict(payload)
        payload["return_all"] = True
    try:
        r = get_http_session().post(url, json=payload, timeout=(5, 12))
        r.raise_for_status()
        res = r.json()
        if payload.get("action") != "get_all":
            get_shared_store().clear()  # data changed: drop the shared copy
        if res.get("ok") and "data" in res:
            now_t = now_ist()
            st.session_state["ip_data"] = res["data"]
            st.session_state["ip_last_sync"] = now_t
            get_shared_store().update(url=url, data=res["data"], at=now_t)
        return res
    except requests.exceptions.Timeout:
        return {"ok": False, "error": "Server timeout (Apps Script slow). Click Sync to retry."}
    except Exception as e:
        return {"ok": False, "error": str(e)}


def load_data(force: bool = False):
    last = st.session_state.get("ip_last_sync")
    stale = last is None or (now_ist() - last).total_seconds() > 300
    if force or "ip_data" not in st.session_state or stale:
        shared = get_shared_store()
        url = get_script_url()
        if not force and shared.get("url") == url and (now_ist() - shared["at"]).total_seconds() < 120:
            st.session_state["ip_data"] = shared["data"]
            st.session_state["ip_last_sync"] = shared["at"]
            return shared["data"]
        res = api_call({"action": "get_all"})
        if res.get("ok"):
            st.session_state["ip_data"] = res
            st.session_state["ip_last_sync"] = now_ist()
            shared.update(url=url, data=res, at=now_ist())
        else:
            st.session_state.setdefault(
                "ip_data",
                {"ok": False, "rooms": [], "rates": [], "patients": [], "entries": [], "expenses": [], "handovers": []},
            )
            if get_script_url():
                st.warning(f"⚠️ Connection notice: {res.get('error')} — Click 'Sync' if data looks empty.")
    return st.session_state["ip_data"]


def get_referral_doctors_list(rates_list: list) -> list:
    """Combines DEFAULT_REFERRAL_DOCTORS + custom REF_DR_* saved in Sheets/session, minus any removed ones."""
    removed_set = {format_ref_doctor_label(x) for x in st.session_state.get("removed_ref_doctors", [])}
    docs = []
    seen = set()
    for d in DEFAULT_REFERRAL_DOCTORS:
        fd = format_ref_doctor_label(d)
        if fd and fd not in removed_set and fd not in seen:
            seen.add(fd)
            docs.append(fd)
    for r in rates_list:
        rk = str(r.get("rate_key", "")).strip().upper()
        lbl = format_ref_doctor_label(r.get("label", ""))
        if rk.startswith("REF_DR_") and lbl and lbl not in removed_set and lbl not in seen:
            seen.add(lbl)
            docs.append(lbl)
    for d in st.session_state.get("custom_ref_doctors", []):
        fd = format_ref_doctor_label(d)
        if fd and fd not in removed_set and fd not in seen:
            seen.add(fd)
            docs.append(fd)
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
        "receipt_print_data",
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
        if st.button("⬅️ Back to Home", key=f"back_{current_title}", width="stretch"):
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
# DATE-WISE MATRIX & DAY-BY-DAY EDITABLE ENGINE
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
    day_overrides: dict | None = None,
) -> dict:
    """
    - Generates exact billable dates from Admit Date + Room Days.
    - Supports day-by-day overrides (Room, Dr. K V Ram Kumar MD, Duty Doctor, Nursing) so editing Day 1 never alters Day 2+.
    - Formats Referral Doctor names cleanly with specialty/degree inside single parentheses only.
    """
    admit_s = str(pt_obj.get("admit_date", "")).strip()
    d1 = parse_ddmmyyyy(admit_s)

    billable_count = max(1, int(round(s_days))) if s_days >= 1 else 1
    date_cols = []
    if d1:
        for i in range(billable_count):
            date_cols.append((d1 + timedelta(days=i)).strftime("%d-%m-%Y"))
    if not date_cols:
        date_cols = [admit_s or today_ddmmyyyy()]

    overrides = day_overrides or {}
    shift_entries = [x for x in tx_list if str(x.get("entry_type", "")).strip() == "Room Shift"]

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

    for dt in date_cols:
        ov = overrides.get(dt, {})
        matrix["ROOM"][dt] = num(ov["ROOM"]) if "ROOM" in ov else room_by_date.get(dt, 0.0)
        matrix["DR_RAM"][dt] = num(ov["DR_RAM"]) if "DR_RAM" in ov else (dr_ram_daily if s_days >= 1 else round(dr_ram_daily * s_days))
        matrix["DUTY_DR"][dt] = num(ov["DUTY_DR"]) if "DUTY_DR" in ov else (duty_dr_daily if s_days >= 1 else round(duty_dr_daily * s_days))
        matrix["NURSING"][dt] = num(ov["NURSING"]) if "NURSING" in ov else (nursing_daily if s_days >= 1 else round(nursing_daily * s_days))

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
                dr_clean = format_ref_doctor_label(clean_desc.split("|")[0].strip())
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
                # No outer brackets around doctor names; only degree/specialty stays in brackets
                disp_lbl = f"REFERRAL: {', '.join(referral_doc_names)}"
            active_rows.append((rk, disp_lbl, matrix[rk], row_sum))

    col_totals = {dt: sum(r[2][dt] for r in active_rows) for dt in date_cols}
    hosp_total = sum(r[3] for r in active_rows)

    reg_paid = sum(num(x.get("cash")) + num(x.get("phonepe")) for x in reg_entries) if reg_entries else reg_v

    adv_entries = [x for x in tx_list if str(x.get("entry_type", "")).strip() in ("Advance", "Part Payment", "Final Settlement")]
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
        if et_low in ("reg fee", "registration charges", "advance", "part payment", "final settlement", "medicine", "lab / scan", "lab", "scan"):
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
# PRINTABLE HTML TEMPLATES (TPA / INSURANCE AUDIT COMPLIANT, ONE-PAGE FIT)
# ==============================================================================
def build_payment_receipt_html(rec_data: dict) -> str:
    tot_v = int(round(num(rec_data.get("total", 0))))
    cash_v = int(round(num(rec_data.get("cash", 0))))
    pp_v = int(round(num(rec_data.get("phonepe", 0))))
    modes = []
    if cash_v > 0:
        modes.append(f"Cash (₹{cash_v:,})")
    if pp_v > 0:
        modes.append(f"PhonePe / UPI (₹{pp_v:,})")
    mode_str = " + ".join(modes) if modes else "Cash / UPI"
    rec_title = str(rec_data.get("receipt_title") or "HOSPITAL PAYMENT RECEIPT").upper()

    return f"""
    <div class="doc-badge" style="background:#dcfce7;color:#166534;">{rec_title}</div>
    <table>
      <tr><th>Receipt / Entry ID</th><td><strong>{rec_data.get('entry_id', '-')}</strong></td><th>Payment Date</th><td><strong>{rec_data.get('date', '-')}</strong></td></tr>
      <tr><th>IP Number</th><td><strong>{rec_data.get('ip_no', '-')}</strong></td><th>Room / Bed</th><td><strong>{rec_data.get('unit_id', '-')}</strong></td></tr>
      <tr><th>Patient Name</th><td colspan="3"><strong>{str(rec_data.get('patient_name', '-')).upper()}</strong></td></tr>
      <tr><th>Payment Mode</th><td colspan="3"><strong>{mode_str}</strong></td></tr>
      <tr><th>Total Amount Paid</th><td colspan="3"><strong style="font-size:15px;">₹{tot_v:,}</strong><br/><span style="font-size:11px;">({amount_to_words_inr(tot_v)})</span></td></tr>
      <tr><th>Particulars / Remarks</th><td colspan="3">{rec_data.get('notes') or 'Hospital Payment'}</td></tr>
    </table>
    """


def merge_blank_middle(html: str) -> str:
    """Join the empty middle cells of consecutive summary rows into one box."""
    blank = re.compile(r"""<td colspan=(["'])(\d+)\1></td>""")
    parts = re.split(r"(<tr[^>]*>.*?</tr>)", html, flags=re.S)
    run = []

    def close_run():
        if len(run) > 1:
            first = run[0]
            parts[first] = blank.sub(lambda m: f"<td rowspan='{len(run)}' colspan='{m.group(2)}'></td>", parts[first], count=1)
            for i in run[1:]:
                parts[i] = blank.sub("", parts[i], count=1)
        run.clear()

    for i, part in enumerate(parts):
        if i % 2 and blank.search(part):
            run.append(i)
        elif i % 2 or part.strip():
            close_run()
    close_run()
    return "".join(parts)


def build_final_bill_html(
    pt_obj: dict,
    mx: dict,
    dis_d: str,
    disc_a: float = 0.0,
    bill_mode: str = "FULL",
    base_room_rate: float = 0.0,
    auth_staff: str = "",
    insurance_info: dict | None = None,
) -> str:
    room_disp = format_room_display(pt_obj, base_room_rate)
    display_cols = list(mx["date_cols"])
    ip_no_str = str(pt_obj.get("ip_no", "")).strip()
    bill_no_str = f"FB-{ip_no_str}" if bill_mode != "ESTIMATE" else f"EST-{ip_no_str}"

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
    first_col = "DATE"
    daywise_html = ""
    if len(display_cols) > 10:
        # Keep a single unified date-wise matrix table (same format as v12)
        daywise_html = ""
    disc_tr = ""
    if disc_v > 0:
        disc_tr = f"<tr><td class='lbl-col'><strong>DOCTOR DISCOUNT</strong></td><td colspan='{col_span_mid}'></td><td class='r'><strong>- {disc_v:,}</strong></td></tr>"

    ins = insurance_info or {}
    is_ins_mode = (bill_mode == "INSURANCE")
    ins_approved_v = int(round(max(0.0, num(ins.get("approved_amount", 0))))) if is_ins_mode else 0

    if bill_mode == "ESTIMATE":
        title_badge = "ESTIMATE BILL"
    elif is_ins_mode:
        title_badge = "INSURANCE FINAL BILL"
    else:
        title_badge = "FINAL BILL"

    now_str = now_ist()

    # Optional Insurance / TPA Header Strip
    ins_meta_rows = ""
    if is_ins_mode:
        tpa_nm = str(ins.get("tpa_name", "")).strip().upper() or "-"
        pol_no = str(ins.get("policy_no", "")).strip().upper() or "-"
        clm_id = str(ins.get("claim_id", "")).strip().upper() or "-"
        ins_meta_rows = f"""
        <tr>
          <td><strong>INSURANCE / TPA:</strong> {tpa_nm}</td>
          <td><strong>POLICY NO:</strong> {pol_no}</td>
          <td class="r"><strong>CLAIM / PRE-AUTH ID:</strong> {clm_id}</td>
        </tr>
        """

    # Clean single summary block (NO duplicate bottom summary rows; Amount in Words directly on Grand Total row!)
    if bill_mode == "HOSPITAL_ONLY":
        summary_html = f"""
          <tr>
            <th class="lbl-col">GRAND TOTAL AMOUNT (HOSPITAL)</th>
            <td colspan="{col_span_mid}" style="text-align:center;font-size:11px;font-weight:700;">
              {amount_to_words_inr(hosp_net_v)}
            </td>
            <th class="r">{hosp_net_v:,}</th>
          </tr>
          <tr>
            <td class="lbl-col"><strong>TOTAL PAID BY PATIENT</strong></td>
            <td colspan="{col_span_mid}"></td>
            <td class="r"><strong>{hosp_adv_v:,}</strong></td>
          </tr>
          <tr>
            <th class="lbl-col">NET BALANCE DUE</th>
            <td colspan="{col_span_mid}"></td>
            <th class="r">{hosp_bal_v:,}</th>
          </tr>
        """
    elif bill_mode == "ESTIMATE":
        gross_tot_v = hosp_net_v + med_tot_v + lab_tot_v
        grand_paid_v = hosp_adv_v + med_adv_v + lab_adv_v
        net_bal_v = hosp_bal_v + med_bal_v + lab_bal_v
        gap_tr = f"<tr><td colspan='{col_span_mid + 2}' style='height:9px;background:#e2e8f0;padding:0;'></td></tr>"

        summary_html = f"""
          <tr>
            <td class="lbl-col"><strong>TOTAL AMOUNT</strong></td>
            <td colspan="{col_span_mid}"></td>
            <td class="r"><strong>{hosp_net_v:,}</strong></td>
          </tr>
          <tr>
            <td class="lbl-col"><strong>ADVANCE AMOUNT</strong></td>
            <td colspan="{col_span_mid}"></td>
            <td class="r"><strong>{hosp_adv_v:,}</strong></td>
          </tr>
          <tr>
            <th class="lbl-col">BALANCE AMOUNT</th>
            <td colspan="{col_span_mid}"></td>
            <th class="r">{hosp_bal_v:,}</th>
          </tr>
          {gap_tr}
          <tr>
            <td class="lbl-col"><strong>MEDICINE TOTAL AMOUNT</strong></td>
            <td colspan="{col_span_mid}"></td>
            <td class="r"><strong>{med_tot_v:,}</strong></td>
          </tr>
          <tr>
            <td class="lbl-col"><strong>ADVANCE AMOUNT</strong></td>
            <td colspan="{col_span_mid}"></td>
            <td class="r"><strong>{med_adv_v:,}</strong></td>
          </tr>
          <tr>
            <th class="lbl-col">BALANCE AMOUNT</th>
            <td colspan="{col_span_mid}"></td>
            <th class="r">{med_bal_v:,}</th>
          </tr>
          {gap_tr}
          <tr>
            <td class="lbl-col"><strong>LAB TOTAL AMOUNT</strong></td>
            <td colspan="{col_span_mid}"></td>
            <td class="r"><strong>{lab_tot_v:,}</strong></td>
          </tr>
          <tr>
            <td class="lbl-col"><strong>ADVANCE AMOUNT</strong></td>
            <td colspan="{col_span_mid}"></td>
            <td class="r"><strong>{lab_adv_v:,}</strong></td>
          </tr>
          <tr>
            <th class="lbl-col">BALANCE AMOUNT</th>
            <td colspan="{col_span_mid}"></td>
            <th class="r">{lab_bal_v:,}</th>
          </tr>
          {gap_tr}
          <tr>
            <th class="lbl-col">TOTAL AMOUNT:(HOSPITAL,MEDICINE,LAB)</th>
            <td colspan="{col_span_mid}" style="text-align:center;font-size:10.5px;font-weight:700;">
              {amount_to_words_inr(gross_tot_v)}
            </td>
            <th class="r">{gross_tot_v:,}</th>
          </tr>
          <tr>
            <th class="lbl-col">TOTAL BALANCE AMOUNT:(HOSPITAL, MEDICINE , LAB)</th>
            <td colspan="{col_span_mid}" style="text-align:center;font-size:10.5px;font-weight:700;">
              (PAID: ₹{grand_paid_v:,})
            </td>
            <th class="r">{net_bal_v:,}</th>
          </tr>
          {gap_tr}
          <tr>
            <td class="lbl-col"><strong>HOSPITAL AMOUNT</strong></td>
            <td colspan="{col_span_mid}"></td>
            <td class="r"><strong>{hosp_bal_v:,}</strong></td>
          </tr>
          <tr>
            <td class="lbl-col"><strong>MEDICINE AMOUNT</strong></td>
            <td colspan="{col_span_mid}"></td>
            <td class="r"><strong>{med_bal_v:,}</strong></td>
          </tr>
          <tr>
            <td class="lbl-col"><strong>LAB AMOUNT</strong></td>
            <td colspan="{col_span_mid}"></td>
            <td class="r"><strong>{lab_bal_v:,}</strong></td>
          </tr>
          <tr>
            <th class="lbl-col">TOTAL BALANCE AMOUNT</th>
            <td colspan="{col_span_mid}" style="text-align:center;font-size:10.5px;font-weight:700;">
              {amount_to_words_inr(net_bal_v)}
            </td>
            <th class="r">{net_bal_v:,}</th>
          </tr>
        """
    else:
        gross_tot_v = hosp_net_v + med_tot_v + lab_tot_v
        grand_paid_v = hosp_adv_v + med_adv_v + lab_adv_v
        net_bal_v = max(0, gross_tot_v - ins_approved_v - grand_paid_v)

        dept_rows = f"""
          <tr>
            <td class="lbl-col"><strong>HOSPITAL CHARGES (NET)</strong></td>
            <td colspan="{col_span_mid}"></td>
            <td class="r"><strong>{hosp_net_v:,}</strong></td>
          </tr>
        """
        if med_tot_v > 0 or med_adv_v > 0:
            dept_rows += f"""
              <tr>
                <td class="lbl-col"><strong>MEDICINE CHARGES</strong></td>
                <td colspan="{col_span_mid}"></td>
                <td class="r"><strong>{med_tot_v:,}</strong></td>
              </tr>
            """
        if lab_tot_v > 0 or lab_adv_v > 0:
            dept_rows += f"""
              <tr>
                <td class="lbl-col"><strong>LAB / INVESTIGATION CHARGES</strong></td>
                <td colspan="{col_span_mid}"></td>
                <td class="r"><strong>{lab_tot_v:,}</strong></td>
              </tr>
            """

        ins_appr_row = ""
        if is_ins_mode or ins_approved_v > 0:
            ins_appr_row = f"""
              <tr>
                <td class="lbl-col"><strong>INSURANCE APPROVED AMOUNT (CASHLESS)</strong></td>
                <td colspan="{col_span_mid}"></td>
                <td class="r"><strong>{ins_approved_v:,}</strong></td>
              </tr>
            """

        summary_html = f"""
          {dept_rows}
          <tr>
            <th class="lbl-col">GROSS TOTAL AMOUNT</th>
            <td colspan="{col_span_mid}" style="text-align:center;font-size:11px;font-weight:700;">
              {amount_to_words_inr(gross_tot_v)}
            </td>
            <th class="r">{gross_tot_v:,}</th>
          </tr>
          {ins_appr_row}
          <tr>
            <td class="lbl-col"><strong>TOTAL PAID BY PATIENT</strong></td>
            <td colspan="{col_span_mid}"></td>
            <td class="r"><strong>{grand_paid_v:,}</strong></td>
          </tr>
          <tr>
            <th class="lbl-col">NET BALANCE DUE</th>
            <td colspan="{col_span_mid}"></td>
            <th class="r">{net_bal_v:,}</th>
          </tr>
        """

    bill_html = f"""
    <div class="doc-badge">{title_badge}</div>
    <table class="meta-tbl">
      <tr>
        <td><strong>NAME:</strong> {str(pt_obj.get('patient_name', '')).upper()}</td>
        <td><strong>AGE/SEX:</strong> {str(pt_obj.get('age_sex', '')).upper()}</td>
        <td class="r"><strong>IPNO:</strong> {ip_no_str} &nbsp;|&nbsp; <strong>BILL NO:</strong> {bill_no_str}</td>
      </tr>
      <tr>
        <td><strong>DATE OF ADMISSION:</strong> {fmt_ordinal_date(pt_obj.get('admit_date', ''))}</td>
        <td><strong>ROOM NO:</strong> {room_disp}</td>
        <td class="r"><strong>DATE OF DISCHARGE:</strong> {fmt_ordinal_date(dis_d)}</td>
      </tr>
      {ins_meta_rows}
    </table>

    <table class="matrix-tbl">
      <tr>
        <th class="lbl-col">{first_col}</th>
        {th_dates}
        <th class="r" style="width:12%;">TOTAL</th>
      </tr>
      {body_rows}
      <tr>
        <th class="lbl-col">SUBTOTAL (HOSPITAL)</th>
        {col_tot_tds}
        <th class="r">{hosp_tot_v:,}</th>
      </tr>
      {disc_tr}
      {summary_html}
    </table>
    {daywise_html}

    <div style="display:flex;justify-content:space-between;align-items:flex-end;margin-top:26px;font-size:11px;">
      <div>
        <strong>PRINTED DATE:</strong> {now_str.strftime('%d.%m.%Y')} &nbsp;|&nbsp;
        <strong>TIME:</strong> {now_str.strftime('%I:%M %p')}<br/>
        <strong>PREPARED BY:</strong> {str(auth_staff or 'RECEPTION').upper()}
      </div>
      <div style="text-align:center;min-width:230px;">
        <div style="height:42px;"></div>
        <div style="border-top:1px solid #111827;padding-top:4px;font-weight:800;font-size:11.5px;">
          Authorized Signatory &amp; Hospital Stamp
        </div>
      </div>
    </div>
    """
    return merge_blank_middle(bill_html)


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
    ip_no_str = str(pt_obj.get("ip_no", "")).strip()
    return f"""
    <table class="meta-tbl" style="margin-bottom:14px;">
      <tr>
        <td><strong>NAME:</strong> {str(pt_obj.get('patient_name', '')).upper()}</td>
        <td><strong>AGE:</strong> {str(pt_obj.get('age_sex', '')).upper()}</td>
        <td class="r"><strong>IP NO:</strong> {ip_no_str} &nbsp;|&nbsp; <strong>BILL NO:</strong> BU-{ip_no_str}</td>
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
      DR. K V RAM KUMAR MD<br/>
      LAKSHMI GAYATRI HOSPITAL<br/>
      <span style="font-size:11px;font-weight:600;">Authorized Signatory &amp; Hospital Stamp</span>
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
        '<div class="sig"><span>Doctor / Authorized Sign</span><span>Authorized Signatory &amp; Hospital Stamp</span></div>'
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
      .sheet {{ border: 1.5px solid #111827; padding: 12px 14px; max-width: 860px; margin: auto; background: #fff; }}
      .lh-spacer {{ height: 52mm; width: 100%; border-bottom: 1px dashed #cbd5e1; margin-bottom: 6px; box-sizing: border-box; }}
      .hdr {{ display: flex; align-items: center; justify-content: center; text-align: center; gap: 14px; border-bottom: 1.5px solid #111827; padding-bottom: 8px; margin-bottom: 8px; }}
      .hdr-title {{ font-size: 22px; font-weight: 800; color: #111827; letter-spacing: 0.4px; }}
      .hdr-sub {{ font-size: 11.5px; color: #1f2937; margin-top: 2px; line-height: 1.35; }}
      .doc-badge {{ text-align: center; font-weight: 800; font-size: 14.5px; border: 1px solid #111827; padding: 4px; margin-bottom: 6px; letter-spacing: 0.5px; }}
      table {{ width: 100%; border-collapse: collapse; font-size: 11px; margin-top: 4px; }}
      th, td {{ border: 1px solid #111827; padding: 3.5px 5px; text-align: left; color: #111827; }}
      th {{ background: #f1f5f9; font-weight: 700; }}
      .lbl-col {{ white-space: nowrap; width: 28%; font-size: 10.5px; }}
      .meta-tbl td {{ border: none; padding: 2.5px 4px; font-size: 11.5px; }}
      .meta-tbl {{ border: 1px solid #111827; margin-bottom: 6px; }}
      .r {{ text-align: right; white-space: nowrap; }}
      .c {{ text-align: center; white-space: nowrap; }}
      .sig {{ display: flex; justify-content: space-between; margin-top: 28px; font-size: 12px; font-weight: 700; }}
      tr, table.daywise {{ break-inside: avoid; page-break-inside: avoid; }}
      @page {{
        size: auto;
        margin: 0mm;
      }}
      @media print {{
        .no-print {{ display: none !important; }}
        html, body {{ padding: 0 !important; margin: 0 !important; }}
        .sheet {{ border: none !important; padding: 8mm 10mm 6mm 10mm !important; max-width: 100% !important; }}
        .lh-spacer {{ height: 46mm !important; border-bottom: none !important; }}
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
    st.iframe(html, height=740 if letterhead_mode else 640)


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
    insurance_info: dict | None = None,
) -> bytes:
    """A4 portrait, ready to print on the letterhead without any adjustment."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = bill_title.title().replace(" ", "_")[:31]

    thin = Side(border_style="thin", color="000000")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill("solid", fgColor="D9E1F2")
    tot_fill = PatternFill("solid", fgColor="F2F2F2")

    date_cols = list(mx["date_cols"])
    long_stay = len(date_cols) > 8  # too many dates for one row of A4
    n_mid = 8 if long_stay else max(1, len(date_cols))
    last = n_mid + 2
    ip_no_str = str(pt_obj.get("ip_no", "")).strip()
    bill_no_str = f"EST-{ip_no_str}" if "ESTIMATE" in bill_title.upper() else f"FB-{ip_no_str}"

    # column widths: together they fill the width of an A4 page
    total_w = 13
    date_w = min(15.0, max(7.6, 48 / n_mid))
    label_w = max(31.0, 101 - total_w - date_w * n_mid)
    ws.column_dimensions["A"].width = label_w
    for col in range(2, last):
        ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = date_w
    ws.column_dimensions[openpyxl.utils.get_column_letter(last)].width = total_w

    def put(row, col, value, bold=False, align="left", fill=None, end=None, size=10.5, fmt=None, wrap=False):
        if end and end > col:
            ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=end)
        c = ws.cell(row, col, value)
        c.font = Font(name="Calibri", size=size, bold=bold)
        c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap, shrink_to_fit=not wrap)
        if fmt:
            c.number_format = fmt
        if fill:
            for k in range(col, (end or col) + 1):
                ws.cell(row, k).fill = fill
        return c

    def box(row, height=18):
        ws.row_dimensions[row].height = height
        for col in range(1, last + 1):
            ws.cell(row, col).border = border_all

    put(1, 1, bill_title, bold=True, align="center", end=last, size=14)
    ws.row_dimensions[1].height = 24
    head = [
        (f"NAME: {str(pt_obj.get('patient_name', '')).upper()}",
         f"AGE/SEX: {str(pt_obj.get('age_sex', '')).upper()}    IPNO: {ip_no_str}    BILL NO: {bill_no_str}"),
        (f"DATE OF ADMISSION: {fmt_ordinal_date(pt_obj.get('admit_date', ''))}",
         f"ROOM NO: {pt_obj.get('unit_id', '')}    DATE OF DISCHARGE: {fmt_ordinal_date(dis_d)}"),
    ]
    ins = insurance_info or {}
    if "INSURANCE" in bill_title.upper():
        head.append((f"INSURANCE: {str(ins.get('tpa_name', '') or '').upper()}",
                     f"POLICY NO: {ins.get('policy_no', '') or ''}    CLAIM ID: {ins.get('claim_id', '') or ''}"))
    r = 2
    for left, right in head:
        r += 1
        put(r, 1, left, bold=True, wrap=True)
        put(r, 2, right, bold=True, align="right", end=last)
        ws.row_dimensions[r].height = 28 if len(left) > label_w * 1.1 else 18

    rows = [(lbl, dmap, total) for _, lbl, dmap, total in mx["active_rows"] if total > 0]
    r += 2
    put(r, 1, "PARTICULARS" if long_stay else "DATE", bold=True, fill=hdr_fill)
    if long_stay:
        put(r, 2, "NO. OF DAYS", bold=True, align="center", end=last - 1, fill=hdr_fill)
    else:
        for i, dt in enumerate(date_cols):
            put(r, i + 2, fmt_short_dot(dt), bold=True, align="center", fill=hdr_fill)
    put(r, last, "TOTAL", bold=True, align="right", fill=hdr_fill)
    box(r)

    for lbl, dmap, total in rows:
        r += 1
        put(r, 1, lbl, bold=True, wrap=True)
        if long_stay:
            put(r, 2, sum(1 for d in date_cols if dmap.get(d, 0) > 0), align="center", end=last - 1)
        else:
            for i, dt in enumerate(date_cols):
                val = round(dmap.get(dt, 0))
                put(r, i + 2, val if val > 0 else None, align="center", fmt="#,##0")
        put(r, last, round(total), bold=True, align="right", fmt="#,##0")
        box(r, 28 if len(lbl) > label_w * 0.95 else 18)

    r += 1
    put(r, 1, "SUBTOTAL (HOSPITAL)", bold=True, fill=tot_fill)
    if long_stay:
        put(r, 2, None, end=last - 1, fill=tot_fill)
    else:
        for i, dt in enumerate(date_cols):
            put(r, i + 2, round(mx["col_totals"][dt]), bold=True, align="center", fill=tot_fill, fmt="#,##0")
    put(r, last, round(mx["hosp_total"]), bold=True, align="right", fill=tot_fill, fmt="#,##0")
    box(r)

    hosp_tot_v = round(mx["hosp_total"])
    hosp_adv_v = round(mx["hosp_advance"])
    disc_v = round(max(0.0, disc_a))
    hosp_net_v = max(0, hosp_tot_v - disc_v)
    hosp_bal_v = max(0, hosp_net_v - hosp_adv_v)

    med_tot_v = round(mx["med_total"])
    med_adv_v = round(mx["med_adv"])
    lab_tot_v = round(mx["lab_total"])
    lab_adv_v = round(mx["lab_adv"])

    ins = insurance_info or {}
    ins_appr_v = round(max(0.0, num(ins.get("approved_amount", 0))))

    if hospital_only:
        summary_blocks = [
            ("GRAND TOTAL AMOUNT (HOSPITAL)", hosp_net_v, amount_to_words_inr(hosp_net_v)),
            ("TOTAL PAID BY PATIENT", hosp_adv_v, ""),
            ("NET BALANCE DUE", hosp_bal_v, ""),
        ]
    else:
        gross_tot_v = hosp_net_v + med_tot_v + lab_tot_v
        grand_paid_v = hosp_adv_v + med_adv_v + lab_adv_v
        net_bal_v = max(0, gross_tot_v - ins_appr_v - grand_paid_v)
        summary_blocks = [
            ("HOSPITAL CHARGES (NET)", hosp_net_v, ""),
        ]
        if med_tot_v > 0 or med_adv_v > 0:
            summary_blocks.append(("MEDICINE CHARGES", med_tot_v, ""))
        if lab_tot_v > 0 or lab_adv_v > 0:
            summary_blocks.append(("LAB / INVESTIGATION CHARGES", lab_tot_v, ""))
        summary_blocks.append(("GROSS TOTAL AMOUNT", gross_tot_v, amount_to_words_inr(gross_tot_v)))
        if ins_appr_v > 0:
            summary_blocks.append(("INSURANCE APPROVED AMOUNT (CASHLESS)", ins_appr_v, ""))
        if "ESTIMATE" in bill_title.upper():
            med_bal_v = max(0, med_tot_v - med_adv_v)
            lab_bal_v = max(0, lab_tot_v - lab_adv_v)
            est_net_bal = hosp_bal_v + med_bal_v + lab_bal_v
            summary_blocks = [
                ("TOTAL AMOUNT", hosp_net_v, ""),
                ("ADVANCE AMOUNT", hosp_adv_v, ""),
                ("BALANCE AMOUNT", hosp_bal_v, ""),
                ("", None, ""),
                ("MEDICINE TOTAL AMOUNT", med_tot_v, ""),
                ("ADVANCE AMOUNT", med_adv_v, ""),
                ("BALANCE AMOUNT", med_bal_v, ""),
                ("", None, ""),
                ("LAB TOTAL AMOUNT", lab_tot_v, ""),
                ("ADVANCE AMOUNT", lab_adv_v, ""),
                ("BALANCE AMOUNT", lab_bal_v, ""),
                ("", None, ""),
                ("TOTAL AMOUNT:(HOSPITAL,MEDICINE,LAB)", gross_tot_v, amount_to_words_inr(gross_tot_v)),
                ("TOTAL BALANCE AMOUNT:(HOSPITAL, MEDICINE , LAB)", est_net_bal, f"(PAID: ₹{grand_paid_v:,})"),
                ("", None, ""),
                ("HOSPITAL AMOUNT", hosp_bal_v, ""),
                ("MEDICINE AMOUNT", med_bal_v, ""),
                ("LAB AMOUNT", lab_bal_v, ""),
                ("TOTAL BALANCE AMOUNT", est_net_bal, amount_to_words_inr(est_net_bal)),
            ]
        else:
            summary_blocks.append(("TOTAL PAID BY PATIENT", grand_paid_v, ""))
            summary_blocks.append(("NET BALANCE DUE", net_bal_v, ""))

    if disc_v > 0:
        summary_blocks.insert(0, ("DOCTOR DISCOUNT", -disc_v, ""))

    for lbl, val, words_txt in summary_blocks:
        r += 1
        if lbl == "" and val is None:
            box(r, 8)
            for col in range(1, last + 1):
                ws.cell(r, col).fill = PatternFill("solid", fgColor="D9D9D9")
            continue
        fill = tot_fill if ("TOTAL" in lbl or "BALANCE" in lbl) else None
        put(r, 1, lbl, bold=True, fill=fill, wrap=True)
        put(r, 2, words_txt or None, bold=True, align="center", end=last - 1, wrap=True)
        put(r, last, val, bold=True, align="right", fill=fill, fmt="#,##0")
        mid_w = date_w * n_mid
        box(r, 30 if (len(lbl) > label_w * 0.95 or len(words_txt or "") > mid_w * 0.95) else 18)

    r += 3
    now_str = now_ist()
    put(r, 1, f"PRINTED DATE: {now_str.strftime('%d.%m.%Y')} | TIME: {now_str.strftime('%I:%M %p')}", size=10)
    put(r, max(2, last - 3), "Authorized Signatory & Hospital Stamp", bold=True, align="center", end=last)
    r += 1
    put(r, 1, f"PREPARED BY: {str(auth_staff or '').upper()}", size=10)

    if long_stay:
        from openpyxl.worksheet.pagebreak import Break
        ws.row_breaks.append(Break(id=r + 1))  # date-wise details start on a new page
        r += 2
        put(r, 1, "DATE-WISE DETAILS", bold=True, align="center", end=last, size=12)
        for start in range(0, len(date_cols), 8):
            days = date_cols[start:start + 8]
            r += 2
            put(r, 1, "DATE", bold=True, fill=hdr_fill)
            for i in range(8):
                put(r, i + 2, fmt_short_dot(days[i]) if i < len(days) else None, bold=True, align="center", fill=hdr_fill)
            put(r, last, "TOTAL", bold=True, align="right", fill=hdr_fill)
            box(r)
            for lbl, dmap, _total in rows:
                part = sum(dmap.get(d, 0) for d in days)
                if part <= 0:
                    continue
                r += 1
                put(r, 1, lbl, wrap=True)
                for i, d in enumerate(days):
                    val = round(dmap.get(d, 0))
                    put(r, i + 2, val if val > 0 else None, align="center", fmt="#,##0")
                put(r, last, round(part), bold=True, align="right", fmt="#,##0")
                box(r, 28 if len(lbl) > label_w * 0.95 else 18)

    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.3
    ws.page_margins.top = 2.17     # 55 mm for the letterhead
    ws.page_margins.bottom = 1.18  # 30 mm for the footer
    ws.page_margins.header = ws.page_margins.footer = 0
    ws.print_area = f"A1:{openpyxl.utils.get_column_letter(last)}{r}"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def generate_breakup_bill_docx(pt_obj: dict, bill_date: str, breakup_items: list) -> bytes:
    from docx.shared import Mm
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Mm(210), Mm(297)
    sec.top_margin, sec.bottom_margin = Mm(60), Mm(30)  # space for the letterhead
    sec.left_margin = sec.right_margin = Mm(20)
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(12)

    def heading(text, size, before=0, after=6):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(before), Pt(after)
        run = p.add_run(text)
        run.bold = run.underline = True
        run.font.size = Pt(size)

    heading("HOSPITAL BREAK UP BILL", 15, after=16)
    for line in (f"NAME: {str(pt_obj.get('patient_name', '')).upper()}\tAGE/SEX: {str(pt_obj.get('age_sex', '')).upper()}",
                 f"IP NO: {pt_obj.get('ip_no', '')}\tDATE: {fmt_ordinal_date(bill_date)}"):
        p = doc.add_paragraph()
        p.paragraph_format.tab_stops.add_tab_stop(Mm(115))
        p.paragraph_format.space_after = Pt(4)
        p.add_run(line).bold = True
    heading("DETAILS OF HOSPITAL BILLS", 12, before=14, after=8)

    valid_rows = [(str(lbl or "CHARGES").strip().upper(), num(amt)) for lbl, amt in breakup_items if num(amt) > 0]
    if not valid_rows:
        valid_rows = [("HOSPITAL BILL AND CONSULTATION CHARGES", 0.0)]
    grand_tot = sum(v for _, v in valid_rows)
    tbl = doc.add_table(rows=len(valid_rows) + 3, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = "Table Grid"

    def cell(c, text, align=None):
        p = c.paragraphs[0]
        p.paragraph_format.space_before = p.paragraph_format.space_after = Pt(5)
        if align is not None:
            p.alignment = align
        p.add_run(text).bold = True

    table_rows = [("PARTICULARS", "AMOUNT (Rs.)")] + [(l, f"{v:,.2f}") for l, v in valid_rows] + [("TOTAL AMOUNT", f"{grand_tot:,.2f}")]
    for i, (left, right) in enumerate(table_rows):
        cell(tbl.rows[i].cells[0], left)
        cell(tbl.rows[i].cells[1], right, WD_ALIGN_PARAGRAPH.RIGHT)
    for row in tbl.rows:
        row.cells[0].width, row.cells[1].width = Mm(125), Mm(45)
    words = tbl.rows[-1].cells[0].merge(tbl.rows[-1].cells[1])
    cell(words, amount_to_words_inr(grand_tot), WD_ALIGN_PARAGRAPH.CENTER)

    _signature(doc, ["DR. K V RAM KUMAR MD", "LAKSHMI GAYATRI HOSPITAL", "Authorized Signatory & Hospital Stamp"], before=60, bold=True)
    _printed_by(doc)
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


# ---------------- THEME CSS (works in light & dark) ----------------
st.markdown(
    """
    <style>
      html, body, h1, h2, h3, h4, h5, input, textarea, button p, label p, [data-testid="stMarkdownContainer"] p {
        font-family: 'Figtree', 'Segoe UI', sans-serif !important;
      }
      header[data-testid="stHeader"] {
        background: transparent !important;
        pointer-events: none !important;
        z-index: 99999 !important;
      }
      [data-testid="stToolbarActions"], button[data-testid="stBaseButton-header"],
      .stAppDeployButton, [data-testid="stDecoration"], footer, #MainMenu { display: none !important; }
      /* Move Streamlit status / running / saving widget from top-right to left side of banner */
      [data-testid="stStatusWidget"] {
        position: fixed !important;
        top: 22px !important;
        left: 22px !important;
        right: auto !important;
        z-index: 100000 !important;
        background: #ffffff !important;
        color: #0f4c5c !important;
        border: 2px solid #e5484d !important;
        border-radius: 10px !important;
        padding: 4px 10px !important;
        box-shadow: 0 4px 12px rgba(0, 0, 0, 0.25) !important;
        pointer-events: auto !important;
      }
      [data-testid="stStatusWidget"] label,
      [data-testid="stStatusWidget"] span,
      [data-testid="stStatusWidget"] div,
      [data-testid="stStatusWidget"] button {
        color: #0f4c5c !important;
        font-weight: 700 !important;
      }
      .block-container { padding-top: 1.2rem !important; padding-bottom: 1.5rem !important; max-width: 1320px; }
      .hosp-banner {
        display: flex; align-items: center; gap: 16px; flex-wrap: wrap;
        background: #0f4c5c; border-radius: 16px; padding: 14px 20px 14px 145px; margin-bottom: 14px;
        border-bottom: 4px solid #e5484d;
        position: relative;
      }
      .hosp-name { font-size: clamp(19px, 2.6vw, 28px); font-weight: 800; color: #fff; line-height: 1.2; }
      .hosp-addr { font-size: 12.5px; color: #cfe8ec; margin-top: 3px; }
      .stButton button, .stFormSubmitButton button, .stDownloadButton button {
        border-radius: 10px; min-height: 42px; font-weight: 600;
      }
      button[data-testid="stBaseButton-primary"], button[data-testid="stBaseButton-primaryFormSubmit"] {
        background: #0f7c8c; border-color: #0f7c8c; color: #fff;
      }
      [data-testid="stForm"] { border-radius: 14px; }
      [data-testid="stMetric"] {
        border: 1px solid rgba(128,128,128,.25); border-radius: 12px; padding: 10px 14px;
      }
      input::placeholder, textarea::placeholder {
        color: #8b929c !important; -webkit-text-fill-color: #8b929c !important;
        opacity: 0.42 !important; font-weight: 300 !important;
      }
      input:disabled, textarea:disabled { opacity: 1 !important; font-weight: 700 !important; }
      .bed-card {
        border-radius: 12px; padding: 10px 12px; margin-bottom: 10px; font-size: 12.5px; line-height: 1.5;
        border: 1px solid rgba(128,128,128,.25); border-left-width: 5px;
      }
      .bed-vacant { border-left-color: #16a34a; background: rgba(22,163,74,.08); }
      .bed-occ    { border-left-color: #e5484d; background: rgba(229,72,77,.10); }
      .bed-ot     { border-left-color: #2563eb; background: rgba(37,99,235,.09); }
      .wa-btn {
        display: inline-block; background: #15803d; color: #fff !important; font-weight: 700;
        padding: 10px 18px; border-radius: 10px; text-decoration: none; font-size: 14px;
      }
      .wa-btn:hover { background: #166534; }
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
    l1, l2, l3 = st.columns([1.2, 2, 1.2])
    with l2:
        st.markdown("### 🔐 Reception Login")
        with st.form("staff_login_form"):
            sel_user = st.selectbox("Select Name", ["Select"] + list(staff_pins.keys()), index=0)
            pin_in = st.text_input("Enter 4-Digit PIN", type="password", placeholder="****")
            if not get_script_url():
                url_in = st.text_input("Apps Script Web App URL", placeholder="https://script.google.com/macros/s/.../exec")
            else:
                url_in = ""
            if st.form_submit_button("🔓 Login", width="stretch"):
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

# ---------------- LOCKED HEADER BAR + CLEAR NAVIGATION ----------------
top1, top2, top3 = st.columns([5, 1, 1], vertical_alignment="center")
top1.markdown(f"👤 **{active_staff}**  |  📅 {today_ddmmyyyy()}")
if top2.button("🔄 Sync", width="stretch"):
    clear_transient_slips()
    load_data(force=True)
    st.rerun()
if top3.button("🚪 Logout", width="stretch"):
    clear_transient_slips()
    del st.session_state["locked_staff"]
    st.rerun()



# ==============================================================================
# DISCHARGE SUMMARY, DISCHARGE MEDICINES & IP-NAME FOLDER ZIP EXPORT
# ==============================================================================
def _safe_folder_segment(val: str, fallback: str = "Patient") -> str:
    cleaned = re.sub(r'[\\/:*?"<>|]+', "_", str(val or "").strip())
    cleaned = re.sub(r"\s+", "_", cleaned).strip("_")
    return cleaned or fallback

MED_COLS = ["type", "name", "mor", "aft", "night", "dose", "days", "note"]
MED_TYPES = ["TAB", "CAP", "SYP", "INJ", "OINT", "DROPS"]
FAV_KEY = "DMED_FAVS"  # stored as one row in the rates sheet


def _clean_med(m: dict) -> dict:
    out = {k: (bool(m.get(k)) if k in ("mor", "aft", "night") else str(m.get(k) if m.get(k) is not None else "").strip())
           for k in MED_COLS}
    for k in ("type", "name", "note", "dose"):
        out[k] = "" if out[k] in ("None", "nan") else out[k].upper()
    out["days"] = "" if out["days"] in ("None", "nan") else out["days"]
    out["type"] = out["type"] or "TAB"
    return out


def _get_patient_discharge_meds(ip_no: str) -> list:
    store = st.session_state.setdefault("discharge_meds_by_ip", {})
    return [m for m in store.setdefault(str(ip_no or "").strip(), []) if m.get("name")]


def _load_fav_meds() -> list:
    if "fav_meds" not in st.session_state:
        raw = next((r.get("label") for r in load_data().get("rates", []) if r.get("rate_key") == FAV_KEY), "")
        try:
            st.session_state["fav_meds"] = [_clean_med(m) for m in json.loads(raw or "[]")]
        except Exception:
            st.session_state["fav_meds"] = []
    return st.session_state["fav_meds"]


def _save_fav_meds(favs: list) -> bool:
    res = api_call({"action": "update_rate", "rate_key": FAV_KEY, "label": json.dumps(favs), "amount": 0}, refresh_cache=True)
    if res.get("ok"):
        st.session_state["fav_meds"] = favs
        return True
    st.error(f"Regular medicines సేవ్ కాలేదు: {res.get('error', '')}")
    return False


def _med_label(m: dict) -> str:
    times = " - ".join(t for t, on in (("MOR", m["mor"]), ("AFT", m["aft"]), ("NIGHT", m["night"])) if on)
    return " ".join(x for x in (f"{m['type']}: {m['name']}", m["dose"], times, f"({m['days']})" if m["days"] else "", m["note"]) if x)


def _med_inputs(prefix: str, m: dict) -> dict:
    a, b = st.columns([1, 3])
    typ = a.selectbox("Type", MED_TYPES, index=MED_TYPES.index(m["type"]) if m.get("type") in MED_TYPES else 0, key=f"{prefix}_t")
    name = b.text_input("Medicine name", value=m.get("name", ""), key=f"{prefix}_n")
    c = st.columns([1, 1, 1, 1.4, 1])
    mor = c[0].checkbox("MOR", value=m.get("mor", False), key=f"{prefix}_m")
    aft = c[1].checkbox("AFT", value=m.get("aft", False), key=f"{prefix}_a")
    night = c[2].checkbox("NIGHT", value=m.get("night", False), key=f"{prefix}_ni")
    dose = c[3].text_input("Dose (syrup: 5ML)", value=m.get("dose", ""), key=f"{prefix}_d")
    days = c[4].text_input("Days", value=m.get("days", ""), key=f"{prefix}_dy")
    note = st.text_input("Note (e.g. WITH WATER)", value=m.get("note", ""), key=f"{prefix}_no")
    return _clean_med({"type": typ, "name": name, "mor": mor, "aft": aft, "night": night, "dose": dose, "days": days, "note": note})


def _long_date(d_str: str) -> str:
    d = parse_ddmmyyyy(str(d_str or ""))
    if not d:
        return str(d_str or "")
    sfx = "TH" if 11 <= d.day <= 13 else {1: "ST", 2: "ND", 3: "RD"}.get(d.day % 10, "TH")
    return f"{d.day}{sfx} {d.strftime('%b %Y').upper()}"


def _get_patient_summary_data(pt: dict) -> dict:
    ip_no = str(pt.get("ip_no", "")).strip()
    store = st.session_state.setdefault("discharge_summary_by_ip", {})
    if ip_no not in store:
        age, _, sex = str(pt.get("age_sex", "") or "").partition("/")
        age = "".join(ch for ch in age if ch.isdigit())
        sex = {"M": "MALE", "F": "FEMALE"}.get(sex.strip().upper()[:1], "")
        name = str(pt.get("patient_name", "") or "").upper()
        admit = _long_date(pt.get("admit_date", ""))
        store[ip_no] = {
            "diagnosis": str(pt.get("diagnosis", "") or ""),
            "consultants": "DR K V RAM KUMAR M.D.(GEN.MEDICINE)",
            "discharge_summary": f"{name} AGED {age} YEARS {sex} IS ADMITTED IN HOSPITAL ON {admit} WITH COMPLAIN OF ",
            "investigations": "ENCLOSED",
            "treatment": "",
            "condition_at_discharge": "STABLE",
            "diet_advice": "SOFT DIET",
            "follow_up_date": "REVIEW AFTER 5 DAYS",
        }
    return store[ip_no]


def _new_discharge_doc():
    from docx.shared import Mm, Pt
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Mm(210), Mm(297)
    sec.top_margin, sec.bottom_margin = Mm(60), Mm(25)  # space for the letterhead
    sec.left_margin = sec.right_margin = Mm(25)
    normal = doc.styles["Normal"]
    normal.font.name, normal.font.size = "Calibri", Pt(12)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = 1.05
    return doc


def _line(doc, text="", indent=0, tabs=(), bold=False, align=None, before=0, first=0):
    from docx.shared import Mm, Pt
    p = doc.add_paragraph()
    f = p.paragraph_format
    f.left_indent, f.space_before = Mm(indent), Pt(before)
    if first:
        f.first_line_indent = Mm(first)
    for t in tabs:
        f.tab_stops.add_tab_stop(Mm(t))
    if align is not None:
        p.alignment = align
    p.add_run(text).bold = bold
    return p


def _docx_bytes(doc) -> bytes:
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def _build_discharge_summary_docx(pt: dict, summary: dict) -> bytes:
    from docx.shared import Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    doc = _new_discharge_doc()
    val = lambda k: str(summary.get(k, "") or "").strip().upper()
    title = _line(doc, "DISCHARGE SUMMARY", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    title.runs[0].font.size = Pt(16)
    _line(doc, f"PATIENT NAME:  {str(pt.get('patient_name', '')).upper()}\tAGE/SEX: {str(pt.get('age_sex', '')).upper()}", tabs=(115,), before=28)
    _line(doc, f"IPNO:\t{pt.get('ip_no', '')}", tabs=(20,))
    dis = str(pt.get("discharge_date", "") or "").strip() or today_ddmmyyyy()
    _line(doc, f"DATE OF ADMISSION:  {_long_date(pt.get('admit_date', ''))}\tDATE OF DISCHARGE: {_long_date(dis)}", tabs=(90,))
    _line(doc, f"DIAGNOSE:\t{val('diagnosis')}", indent=28, first=-28, tabs=(28,), before=16)
    names = [n.strip() for n in val("consultants").split("\n") if n.strip()] or [""]
    _line(doc, f"CONSULTANT:\t{names[0]}", tabs=(33,), before=16)
    for n in names[1:]:
        _line(doc, n, indent=33)
    _line(doc, val("discharge_summary"), first=50, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=34)
    _line(doc, f"INVESTIGATIONS:\t{val('investigations')}", tabs=(50,), before=48)
    _line(doc, "TREATMENT GIVEN:", before=48)
    for t in val("treatment").split("\n"):
        if t.strip():
            _line(doc, t.strip(), indent=50)
    _line(doc, "(PTO)", align=WD_ALIGN_PARAGRAPH.RIGHT, before=24)
    _printed_by(doc)
    return _docx_bytes(doc)


def _build_discharge_medicines_docx(meds: list, summary: dict) -> bytes:
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    doc = _new_discharge_doc()
    val = lambda k: str(summary.get(k, "") or "").strip().upper()
    _line(doc, "CONDITION AT DISCHARGE:")
    _line(doc, val("condition_at_discharge"), indent=40, before=16)
    _line(doc, "DISCHARGE MEDICATION:", before=40)
    first = True
    for m in meds:
        m = _clean_med(m)
        syrup_dose = m["type"] == "SYP" and m["dose"]
        name = f"{m['type']}: {m['name']}" + (f"  {m['note']}" if m["note"] else "")
        dose = "" if syrup_dose else m["dose"]
        slots = [(m["dose"] if syrup_dose else t) if m[k] else "" for t, k in (("MOR", "mor"), ("AFT", "aft"), ("NIGHT", "night"))]
        if syrup_dose and not any(slots):
            slots = [m["dose"], "", ""]
        row = "\t".join([dose] + slots + [f"({m['days']})" if m["days"] else ""])
        stops = (76, 100, 117, 134, 150)  # dosage, MOR, AFT, NIGHT, days
        gap = 16 if first else 12
        first = False
        if len(name) > 27:  # long name: dosage and timings go on the next line
            _line(doc, name, indent=10, before=gap).paragraph_format.keep_with_next = True
            _line(doc, "\t" + row, indent=10, tabs=stops, before=2)
        else:
            _line(doc, name + "\t" + row, indent=10, tabs=stops, before=gap)
    _line(doc, val("diet_advice"), indent=28, before=22)
    _line(doc, val("follow_up_date"), indent=28, before=14)
    _signature(doc, ["Dr K V RAM KUMAR", "LAKSHMI GAYATRI HOSPITAL"], before=70)
    _printed_by(doc)
    return _docx_bytes(doc)


def _bill_signature(pt_entries_list: list) -> str:
    return f"{len(pt_entries_list)}-{sum(num(t.get('amount', 0)) for t in pt_entries_list)}-{today_ddmmyyyy()}"


def _remember_bill(ip_no: str, kind: str, data: bytes):
    """Keeps the bill exactly as prepared on the Billing page, for the ZIP."""
    tx = get_patient_entries(ip_no, {"ip_no": ip_no}, load_data().get("entries", []))
    st.session_state.setdefault("bill_cache", {}).setdefault(str(ip_no), {})[kind] = (_bill_signature(tx), data)


def _staff_name() -> str:
    return str(st.session_state.get("locked_staff", "") or "").upper()


def _printed_by(doc):
    """Date, time and staff name at the bottom left of every Word file."""
    now = now_ist()
    _line(doc, f"PRINTED DATE: {now.strftime('%d.%m.%Y')}  |  TIME: {now.strftime('%I:%M %p')}", before=30).runs[0].font.size = Pt(9)
    _line(doc, f"PREPARED BY: {_staff_name()}").runs[0].font.size = Pt(9)


def _signature(doc, lines, before=60, bold=False):
    """Signature block on the right side, each line centred under the other."""
    sec = doc.sections[0]
    indent = (sec.page_width - sec.left_margin - sec.right_margin) / 36000 - 80  # mm, block is 80 mm wide
    for i, text in enumerate(lines):
        p = _line(doc, text, indent=indent, align=WD_ALIGN_PARAGRAPH.CENTER, before=before if i == 0 else 0, bold=bold)
        p.paragraph_format.keep_with_next = i < len(lines) - 1


def _build_slip_docx(title: str, rows: list) -> bytes:
    from docx.shared import Mm
    doc = _new_discharge_doc()
    doc.sections[0].top_margin = Mm(15)  # printed on plain paper, with our own header
    name_line = _line(doc, HOSPITAL_NAME, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    name_line.runs[0].font.size = Pt(18)
    _line(doc, HOSPITAL_ADDRESS, align=WD_ALIGN_PARAGRAPH.CENTER).runs[0].font.size = Pt(9.5)
    contact = _line(doc, HOSPITAL_CONTACT, align=WD_ALIGN_PARAGRAPH.CENTER)
    contact.runs[0].font.size = Pt(9.5)
    contact.paragraph_format.space_after = Pt(16)
    head = _line(doc, title, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    head.runs[0].font.size = Pt(15)
    head.paragraph_format.space_after = Pt(14)
    tbl = doc.add_table(rows=len(rows), cols=2)
    tbl.style = "Table Grid"
    for row, (label, value) in zip(tbl.rows, rows):
        row.cells[0].width, row.cells[1].width = Mm(55), Mm(105)
        for cell, text, bold in ((row.cells[0], label, True), (row.cells[1], str(value or "-"), False)):
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = p.paragraph_format.space_after = Pt(4)
            p.add_run(text).bold = bold
    _signature(doc, ["Authorized Signatory", "LAKSHMI GAYATRI HOSPITAL"], before=50)
    _printed_by(doc)
    return _docx_bytes(doc)


def _slip_files(pt: dict, tx: list) -> dict:
    """Admission slip plus one receipt for every payment of this patient."""
    money = lambda t: num(t.get("cash", 0)) + num(t.get("phonepe", 0))
    ip_no = str(pt.get("ip_no", "")).strip()
    name = str(pt.get("patient_name", "")).upper()
    paid = [t for t in tx if money(t) > 0]
    files = {"00_Admission_Slip.docx": _build_slip_docx("IN-PATIENT ADMISSION SLIP", [
        ("IP Number", ip_no), ("Admit Date", pt.get("admit_date")), ("Patient Name", name),
        ("Age / Sex", str(pt.get("age_sex", "")).upper()), ("Room / Bed", pt.get("unit_id")),
        ("Mobile Number", pt.get("phone")), ("Aadhar Number", pt.get("aadhar_no")),
        ("Consulting Doctor", pt.get("doctor_name")), ("Address", pt.get("address")),
        ("Reg Fee", f"Rs. {int(num(pt.get('reg_fee', 0))):,}"),
        ("Total Paid Till Date", f"Rs. {int(round(sum(money(t) for t in paid))):,}"),
    ])}
    for i, t in enumerate(paid, start=1):
        cash, upi = int(round(num(t.get("cash", 0)))), int(round(num(t.get("phonepe", 0))))
        mode = " + ".join(x for x in (f"Cash Rs. {cash:,}" if cash else "", f"PhonePe / UPI Rs. {upi:,}" if upi else "") if x)
        notes = re.sub(r"\s*\[Adv:[^\]]*\]", "", str(t.get("description", ""))).strip()
        safe_date = re.sub(r"[^0-9A-Za-z-]+", "-", str(t.get("date", "")))
        pay_name = _payment_name(t)
        safe_name = re.sub(r"[^0-9A-Za-z]+", "_", pay_name)
        files[f"Receipts/{i:02d}_{safe_name}_{safe_date}.docx"] = _build_slip_docx(f"{pay_name.upper()} RECEIPT", [
            ("Payment For", pay_name),
            ("Receipt / Entry ID", t.get("entry_id")), ("Payment Date", t.get("date")), ("IP Number", ip_no),
            ("Patient Name", name), ("Room / Bed", pt.get("unit_id")), ("Payment Mode", mode),
            ("Amount Paid", f"Rs. {cash + upi:,}"), ("Amount in Words", amount_to_words_inr(cash + upi)),
            ("Particulars", f"{t.get('entry_type', '')} - {notes}"),
        ])
    return files


def _payment_name(t: dict) -> str:
    """What this payment was for: registration, advance, medicine, lab or settlement."""
    text = f"{t.get('entry_type', '')} {re.sub(r'\[Adv:[^\]]*\]', '', str(t.get('description', '')))}".lower()
    dept = "Medicine" if "medicine" in text else ("Lab" if re.search(r"\b(lab|scan)", text) else "")
    if re.search(r"\breg(istration)?\b", text):
        return "Registration Fee"
    if "settlement" in text:
        return f"{dept or 'Hospital'} Final Settlement"
    if dept:
        return f"{dept} Payment"
    return "Advance"


def _print_footer_html() -> str:
    now = now_ist()
    return (f"<div style='margin-top:34px;font-size:11px;'>PRINTED DATE: {now.strftime('%d.%m.%Y')} | TIME: {now.strftime('%I:%M %p')}"
            f"<br/>PREPARED BY: {html_lib.escape(_staff_name())}</div>")


def _discharge_summary_html(pt: dict, summary: dict) -> str:
    val = lambda k: html_lib.escape(str(summary.get(k, "") or "").strip().upper())
    up = lambda v: html_lib.escape(str(v or "").upper())
    dis = str(pt.get("discharge_date", "") or "").strip() or today_ddmmyyyy()
    lines = lambda k: val(k).replace("\n", "<br/>")
    row = lambda a, b: f"<div style='display:flex;justify-content:space-between;gap:12px;'><span>{a}</span><span>{b}</span></div>"
    block = lambda label, body, top=16: f"<div style='display:flex;margin-top:{top}px;'><div style='width:150px;flex:none;'>{label}</div><div>{body}</div></div>"
    return (
        "<div style='font-size:13.5px;line-height:1.55;padding:0 8mm;'>"
        "<div style='text-align:center;font-weight:800;font-size:18px;margin-bottom:22px;'>DISCHARGE SUMMARY</div>"
        + row(f"PATIENT NAME: {up(pt.get('patient_name'))}", f"AGE/SEX: {up(pt.get('age_sex'))}")
        + f"<div>IPNO: {up(pt.get('ip_no'))}</div>"
        + row(f"DATE OF ADMISSION: {_long_date(pt.get('admit_date', ''))}", f"DATE OF DISCHARGE: {_long_date(dis)}")
        + block("DIAGNOSE:", val("diagnosis"))
        + block("CONSULTANT:", lines("consultants"))
        + f"<div style='text-indent:45mm;text-align:justify;margin-top:28px;'>{val('discharge_summary')}</div>"
        + block("INVESTIGATIONS:", val("investigations"), 36)
        + block("TREATMENT GIVEN:", lines("treatment"), 36)
        + "<div style='text-align:right;margin-top:24px;'>(PTO)</div>"
        + _print_footer_html() + "</div>"
    )


def _discharge_medicines_html(meds: list, summary: dict) -> str:
    val = lambda k: html_lib.escape(str(summary.get(k, "") or "").strip().upper())
    rows = ""
    for m in meds:
        m = _clean_med(m)
        syrup = m["type"] == "SYP" and m["dose"]
        slots = [(m["dose"] if syrup else t) if m[k] else "" for t, k in (("MOR", "mor"), ("AFT", "aft"), ("NIGHT", "night"))]
        if syrup and not any(slots):
            slots = [m["dose"], "", ""]
        cells = [f"{m['type']}: {m['name']}" + (f"  {m['note']}" if m["note"] else ""), "" if syrup else m["dose"],
                 *slots, f"({m['days']})" if m["days"] else ""]
        rows += "<tr>" + "".join(f"<td>{html_lib.escape(c)}</td>" for c in cells) + "</tr>"
    return (
        "<style>.med td{border:none;font-size:13.5px;padding:6px 4px;vertical-align:top;}</style>"
        "<div style='font-size:13.5px;line-height:1.55;padding:0 8mm;'>"
        f"<div>CONDITION AT DISCHARGE:</div><div style='margin:12px 0 0 30mm;'>{val('condition_at_discharge')}</div>"
        "<div style='margin:30px 0 8px;'>DISCHARGE MEDICATION:</div>"
        f"<table class='med' style='margin-left:6mm;width:96%;'>{rows}</table>"
        f"<div style='margin:22px 0 0 10mm;'>{val('diet_advice')}</div><div style='margin:12px 0 0 10mm;'>{val('follow_up_date')}</div>"
        "<div style='width:80mm;margin:64px 0 0 auto;text-align:center;'>Dr K V RAM KUMAR<br/>LAKSHMI GAYATRI HOSPITAL</div>"
        + _print_footer_html() + "</div>"
    )


def _build_complete_patient_zip(pt: dict, pt_entries_list: list, meds: list, summary: dict, rate_map: dict, room_map: dict, active_staff: str) -> tuple[bytes, str]:
    ip_no = str(pt.get("ip_no", "IP")).strip()
    folder_name = sanitize_folder_name(ip_no, str(pt.get("patient_name", "Patient")).strip())
    admit_d = str(pt.get("admit_date", "")).strip() or today_ddmmyyyy()
    dis_d = str(pt.get("discharge_date", "")).strip() or today_ddmmyyyy()
    tx = get_patient_entries(ip_no, pt, load_data().get("entries", []))
    disc_a = num(pt.get("discount", 0))
    mx = build_datewise_matrix(
        pt_obj=pt, tx_list=tx, dis_d=dis_d, s_days=calc_stay_days(admit_d, dis_d),
        d_rate=num(pt.get("daily_rate_snapshot", 0)), rate_map=rate_map or {}, room_map=room_map or {},
    )
    cache = st.session_state.get("bill_cache", {}).get(ip_no, {})

    def saved(kind, make):
        sig, data = cache.get(kind, (None, None))
        return data if sig == _bill_signature(tx) else make()

    def excel(title):
        return generate_final_bill_excel(pt_obj=pt, mx=mx, dis_d=dis_d, disc_a=disc_a, hospital_only=False,
                                         auth_staff=active_staff, bill_title=title)

    breakup = [("HOSPITAL BILL AND CONSULTATION CHARGES", max(0.0, mx["hosp_total"] - disc_a)),
               ("MEDICINES BILL", mx["med_total"]), ("LAB INVESTIGATIONS", mx["lab_total"])]
    files = {
        "01_Estimate_Bill.xlsx": saved("est", lambda: excel("ESTIMATE BILL")),
        "02_Final_Bill.xlsx": saved("final", lambda: excel("FINAL BILL")),
        "03_Insurance_Bill.xlsx": saved("ins", lambda: excel("INSURANCE FINAL BILL")),
        "04_BreakUp_Bill.docx": saved("breakup", lambda: generate_breakup_bill_docx(pt, dis_d, [b for b in breakup if b[1] > 0])),
        "05_Discharge_Summary.docx": _build_discharge_summary_docx(pt, summary),
        "06_Discharge_Medicines.docx": _build_discharge_medicines_docx(meds, summary),
    }
    files.update(_slip_files(pt, tx))
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for fname, data in files.items():
            zf.writestr(f"{folder_name}/{fname}", data)
    return zip_buf.getvalue(), f"{folder_name}.zip"


def _build_patient_folder_zip(pt: dict, entries_df, meds: list, summary: dict) -> tuple[bytes, str]:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from docx import Document
    from docx.shared import Inches, Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    ip_no = str(pt.get("ip_no", "IP")).strip()
    pt_name = str(pt.get("patient_name", "Patient")).strip()
    folder_name = f"{_safe_folder_segment(ip_no, 'IP')}_{_safe_folder_segment(pt_name, 'Patient')}"

    # --- 1. Build Excel (.xlsx) ---
    wb = openpyxl.Workbook()
    ws_sum = wb.active
    ws_sum.title = "Discharge_Summary"
    hdr_fill = PatternFill("solid", fgColor="0B3D91")
    sub_fill = PatternFill("solid", fgColor="E8EEF8")
    hdr_font = Font(color="FFFFFF", bold=True, size=11)
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws_sum.merge_cells("A1:D1")
    ws_sum["A1"] = "LAKSHMI GAYATRI CLINIC & IP — DISCHARGE RECORD"
    ws_sum["A1"].fill = hdr_fill
    ws_sum["A1"].font = Font(color="FFFFFF", bold=True, size=13)
    ws_sum["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_sum.row_dimensions[1].height = 28

    meta_rows = [
        ("IP Number", ip_no, "Doctor", "DR. K V RAM KUMAR MD"),
        ("Patient Name", pt_name, "Age / Sex", str(pt.get("age_sex", ""))),
        ("Room / Unit", str(pt.get("unit_id", "")), "Phone", str(pt.get("phone", ""))),
        ("Admit Date", str(pt.get("admit_date", "")), "Discharge Date", str(pt.get("discharge_date", "") or "Pending")),
        ("Diagnosis", summary.get("diagnosis", ""), "Follow-up Date", summary.get("follow_up_date", "")),
        ("Condition", summary.get("condition_at_discharge", ""), "Status", str(pt.get("status", ""))),
    ]
    for r_idx, (k1, v1, k2, v2) in enumerate(meta_rows, start=3):
        ws_sum.cell(r_idx, 1, k1).fill = sub_fill
        ws_sum.cell(r_idx, 1).font = Font(bold=True)
        ws_sum.cell(r_idx, 2, v1)
        ws_sum.cell(r_idx, 3, k2).fill = sub_fill
        ws_sum.cell(r_idx, 3).font = Font(bold=True)
        ws_sum.cell(r_idx, 4, v2)
        for c in range(1, 5):
            ws_sum.cell(r_idx, c).border = border
            ws_sum.cell(r_idx, c).alignment = Alignment(wrap_text=True, vertical="top")

    ws_sum.cell(10, 1, "Clinical Summary").font = Font(bold=True)
    ws_sum.merge_cells("B10:D10")
    ws_sum["B10"] = summary.get("discharge_summary", "")
    ws_sum["B10"].alignment = Alignment(wrap_text=True, vertical="top")
    ws_sum.row_dimensions[10].height = 60

    ws_sum.cell(11, 1, "Diet & Advice").font = Font(bold=True)
    ws_sum.merge_cells("B11:D11")
    ws_sum["B11"] = f"{summary.get('diet_advice', '')} | {summary.get('special_instructions', '')}"
    ws_sum["B11"].alignment = Alignment(wrap_text=True, vertical="top")

    for col_letter, width in [("A", 22), ("B", 34), ("C", 22), ("D", 34)]:
        ws_sum.column_dimensions[col_letter].width = width

    # Discharge Medicines Sheet
    ws_med = wb.create_sheet("Discharge_Medicines")
    med_headers = ["S.No", "Medicine", "Dosage", "Timing", "Duration", "Notes"]
    ws_med.append(med_headers)
    for c in range(1, len(med_headers) + 1):
        cell = ws_med.cell(1, c)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.border = border
    for i, m in enumerate(meds, start=1):
        row_vals = [i, m.get("medicine", ""), m.get("dosage", ""), m.get("timing", ""), m.get("duration", ""), m.get("notes", "")]
        ws_med.append(row_vals)
        for c in range(1, len(med_headers) + 1):
            ws_med.cell(i + 1, c).border = border
            ws_med.cell(i + 1, c).alignment = Alignment(wrap_text=True, vertical="top")
    for col_letter, width in [("A", 8), ("B", 46), ("C", 14), ("D", 20), ("E", 14), ("F", 28)]:
        ws_med.column_dimensions[col_letter].width = width

    # Billing Ledger Sheet
    ws_bill = wb.create_sheet("Billing_Ledger")
    bill_headers = ["Date", "Type", "Description", "Qty", "Rate", "Amount", "Cash", "PhonePe"]
    ws_bill.append(bill_headers)
    for c in range(1, len(bill_headers) + 1):
        cell = ws_bill.cell(1, c)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.border = border
    if entries_df is not None and not entries_df.empty:
        for _, erow in entries_df.iterrows():
            vals = [
                str(erow.get("date", "")),
                str(erow.get("entry_type", "")),
                str(erow.get("description", "")),
                str(erow.get("qty_val", "")),
                str(erow.get("rate", "")),
                str(erow.get("amount", "")),
                str(erow.get("cash", "")),
                str(erow.get("phonepe", "")),
            ]
            ws_bill.append(vals)
    for col_letter, width in [("A", 14), ("B", 18), ("C", 36), ("D", 10), ("E", 12), ("F", 14), ("G", 12), ("H", 12)]:
        ws_bill.column_dimensions[col_letter].width = width

    xlsx_buf = io.BytesIO()
    wb.save(xlsx_buf)
    xlsx_bytes = xlsx_buf.getvalue()

    # --- 2. Build Word (.docx) with A4 margins ---
    doc = Document()
    for sec in doc.sections:
        sec.page_width = Inches(8.27)
        sec.page_height = Inches(11.69)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.7)
        sec.right_margin = Inches(0.7)

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_t = title.add_run("LAKSHMI GAYATRI CLINIC & IP — DISCHARGE SUMMARY & BILL")
    run_t.bold = True
    run_t.font.size = Pt(14)
    run_t.font.color.rgb = RGBColor(0x0B, 0x3D, 0x91)

    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub.add_run("Consultant: DR. K V RAM KUMAR MD  |  Akkayyapalem, Visakhapatnam - 530016").italic = True

    tbl = doc.add_table(rows=4, cols=4)
    tbl.style = "Table Grid"
    grid_data = [
        ("IP No", ip_no, "Patient Name", pt_name),
        ("Age / Sex", str(pt.get("age_sex", "")), "Room / Unit", str(pt.get("unit_id", ""))),
        ("Admit Date", str(pt.get("admit_date", "")), "Discharge Date", str(pt.get("discharge_date", "") or "Pending")),
        ("Diagnosis", summary.get("diagnosis", ""), "Follow-up", summary.get("follow_up_date", "")),
    ]
    for r_i, row_tuple in enumerate(grid_data):
        for c_i, val in enumerate(row_tuple):
            cell = tbl.cell(r_i, c_i)
            cell.text = str(val)
            if c_i in (0, 2):
                for p in cell.paragraphs:
                    for run in p.runs:
                        run.bold = True

    doc.add_heading("Clinical Summary & Course", level=2)
    doc.add_paragraph(summary.get("discharge_summary", "") or "-")

    doc.add_heading("Discharge Medicines", level=2)
    m_tbl = doc.add_table(rows=1, cols=5)
    m_tbl.style = "Table Grid"
    hdrs = ["#", "Medicine", "Dosage", "Timing", "Duration"]
    for idx_h, h_text in enumerate(hdrs):
        m_tbl.rows[0].cells[idx_h].text = h_text
    for i, m in enumerate(meds, start=1):
        cells = m_tbl.add_row().cells
        cells[0].text = str(i)
        cells[1].text = str(m.get("medicine", ""))
        cells[2].text = str(m.get("dosage", ""))
        cells[3].text = str(m.get("timing", ""))
        cells[4].text = str(m.get("duration", ""))

    doc.add_heading("Advice & Precautions", level=2)
    doc.add_paragraph(f"Diet: {summary.get('diet_advice', '')}")
    doc.add_paragraph(f"Instructions: {summary.get('special_instructions', '')}")

    docx_buf = io.BytesIO()
    doc.save(docx_buf)
    docx_bytes = docx_buf.getvalue()

    # --- 3. Package into ZIP with <IP_No>_<Patient_Name>/ folder ---
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(f"{folder_name}/{folder_name}_Discharge_Packet.xlsx", xlsx_bytes)
        zf.writestr(f"{folder_name}/{folder_name}_Discharge_Summary.docx", docx_bytes)
    return zip_buf.getvalue(), f"{folder_name}.zip"

def _render_discharge_summary_page(patients_df, entries_df):
    st.caption("Consultant: **DR. K V RAM KUMAR MD** — Editable discharge summary.")
    if patients_df is None or patients_df.empty:
        st.info("No IP patients available.")
        return
    include_dis_s = st.checkbox("Include Discharged Patients", value=True, key="ds_inc_dis")
    if not include_dis_s and "status" in patients_df.columns:
        patients_df = patients_df[patients_df["status"].astype(str) == "Admitted"].reset_index(drop=True)
        if patients_df.empty:
            st.info("No active IP patients available.")
            return
    options = [
        f"{r.get('ip_no','')} — {r.get('patient_name','')} ({r.get('unit_id','')})"
        for _, r in patients_df.iterrows()
    ]
    sel = st.selectbox("Select Patient (IP No & Name)", options, key="ds_patient_sel")
    sel_idx = options.index(sel)
    pt = patients_df.iloc[sel_idx].to_dict()
    ip_no = str(pt.get("ip_no", "")).strip()
    summary = _get_patient_summary_data(pt)
    meds = _get_patient_discharge_meds(ip_no)

    c1, c2 = st.columns(2)
    with c1:
        diag = st.text_input("Diagnosis", value=summary.get("diagnosis", ""), key=f"ds_diag_{ip_no}")
        cons = st.text_area("Consultants (one per line)", value=summary.get("consultants", ""), height=90, key=f"ds_cons_{ip_no}")
        cond = st.text_input("Condition at Discharge", value=summary.get("condition_at_discharge", ""), key=f"ds_cond_{ip_no}")
    with c2:
        inv = st.text_input("Investigations", value=summary.get("investigations", ""), key=f"ds_inv_{ip_no}")
        treat = st.text_area("Treatment Given (one per line)", value=summary.get("treatment", ""), height=90,
                             placeholder="PAIN MANAGEMENT\nIV ANTIBIOTICS", key=f"ds_treat_{ip_no}")
        diet = st.text_input("Diet Advice", value=summary.get("diet_advice", ""), key=f"ds_diet_{ip_no}")
    course = st.text_area("Summary paragraph", value=summary.get("discharge_summary", ""), height=120, key=f"ds_course_{ip_no}")
    fup = st.text_input("Review", value=summary.get("follow_up_date", ""), key=f"ds_fup_{ip_no}")
    # kept as typed, so the ZIP always has what is on screen
    summary.update({"diagnosis": diag, "consultants": cons, "condition_at_discharge": cond, "investigations": inv,
                    "treatment": treat, "diet_advice": diet, "discharge_summary": course, "follow_up_date": fup})

    st.markdown("#### 🖨️ Print Discharge Summary")
    render_print_html(f"Discharge Summary — {ip_no}", _discharge_summary_html(pt, summary), get_logo_b64(), letterhead_mode=True)

def _render_discharge_medicines_page(patients_df, entries_df):
    st.caption("Manage discharge medications (Add / Remove / Edit).")
    if patients_df is None or patients_df.empty:
        st.info("No IP patients available.")
        return
    options = [
        f"{r.get('ip_no','')} — {r.get('patient_name','')} ({r.get('unit_id','')})"
        for _, r in patients_df.iterrows()
    ]
    sel = st.selectbox("Select Patient (IP No & Name)", options, key="dm_patient_sel")
    sel_idx = options.index(sel)
    pt = patients_df.iloc[sel_idx].to_dict()
    ip_no = str(pt.get("ip_no", "")).strip()
    summary = _get_patient_summary_data(pt)

    ip_meds = st.session_state.setdefault("discharge_meds_by_ip", {})
    current = ip_meds.setdefault(ip_no, [])
    vers = st.session_state.setdefault("med_table_ver", {})

    def add_to_patient(items):
        have = {(m["type"], m["name"]) for m in ip_meds[ip_no]}
        ip_meds[ip_no] = [m for m in ip_meds[ip_no] if m.get("name")] + [dict(m) for m in items if (m["type"], m["name"]) not in have]
        vers[ip_no] = vers.get(ip_no, 0) + 1

    favs = _load_fav_meds()
    st.markdown("#### ⭐ Regular medicines")
    f1, f2 = st.columns([4, 1.2], vertical_alignment="bottom")
    picked = f1.multiselect("Select medicines for this patient", range(len(favs)), format_func=lambda i: _med_label(favs[i]), key=f"fav_pick_{ip_no}")
    if f2.button("⬇️ Add selected", type="primary", width="stretch", key=f"fav_add_{ip_no}", disabled=not picked):
        add_to_patient([favs[i] for i in picked])
        st.rerun()

    with st.expander("⚙️ Regular medicines — Add / Edit / Delete"):
        fv = st.session_state.get("fav_form_ver", 0)
        choice = st.selectbox("Medicine", [-1] + list(range(len(favs))),
                              format_func=lambda i: "➕ New medicine" if i < 0 else _med_label(favs[i]), key=f"fav_sel_{fv}")
        entry = _med_inputs(f"fav_{fv}_{choice}", favs[choice] if choice >= 0 else {"mor": True, "night": True})
        s1, s2 = st.columns(2)
        do_save = s1.button("💾 Save", key="fav_save", width="stretch")
        do_del = s2.button("🗑️ Delete", key="fav_del", width="stretch", disabled=choice < 0)
        if do_save or do_del:
            if do_save and not entry["name"]:
                st.warning("Medicine name రాయండి.")
            else:
                new_favs = list(favs)
                if do_del:
                    new_favs.pop(choice)
                elif choice >= 0:
                    new_favs[choice] = entry
                else:
                    new_favs.append(entry)
                if _save_fav_meds(new_favs):
                    st.session_state["fav_form_ver"] = fv + 1
                    st.rerun()

    with st.expander("➕ Other medicine (only for this patient)"):
        ov = vers.get(ip_no, 0)
        other = _med_inputs(f"one_{ip_no}_{ov}", {"mor": True, "night": True})
        if st.button("➕ Add Medicine", key=f"one_add_{ip_no}") and other["name"]:
            add_to_patient([other])
            st.rerun()

    st.markdown("#### 💊 This patient's medicines")
    st.caption("టేబుల్‌లోనే మార్చవచ్చు. తీసేయడానికి వరుస సెలెక్ట్ చేసి 🗑️ నొక్కండి.")
    editor_key = f"med_table_{ip_no}_{vers.get(ip_no, 0)}"
    base = st.session_state.setdefault("med_table_base", {})
    if editor_key not in st.session_state or editor_key not in base:
        base[editor_key] = pd.DataFrame(current, columns=MED_COLS).astype(
            {k: (bool if k in ("mor", "aft", "night") else str) for k in MED_COLS})
    edited = st.data_editor(
        base[editor_key], num_rows="dynamic", width="stretch", hide_index=True, key=editor_key,
        column_config={
            "type": st.column_config.SelectboxColumn("Type", options=MED_TYPES, default="TAB"),
            "name": st.column_config.TextColumn("Medicine", width="large"),
            "mor": st.column_config.CheckboxColumn("MOR", default=False),
            "aft": st.column_config.CheckboxColumn("AFT", default=False),
            "night": st.column_config.CheckboxColumn("NIGHT", default=False),
            "dose": st.column_config.TextColumn("Dose", default=""),
            "days": st.column_config.TextColumn("Days", default=""),
            "note": st.column_config.TextColumn("Note", default=""),
        },
    )
    ip_meds[ip_no] = [_clean_med(r) for r in edited.fillna("").to_dict("records")]
    meds = _get_patient_discharge_meds(ip_no)

    st.markdown("#### 🖨️ Print Discharge Medicines")
    render_print_html(f"Discharge Medicines — {ip_no}", _discharge_medicines_html(meds, summary), get_logo_b64(), letterhead_mode=True)


PAGES = [
    "🏠 Home",
    "💉 Daily Charges & Room Shift",
    "🧾 Billing & Discharge",
    "📋 Discharge Summary",
    "💊 Discharge Medicines",
    "💸 Expenditure & Handover",
    "📂 Discharged Archive & Settings",
]
if "nav_page" not in st.session_state or st.session_state["nav_page"] not in PAGES:
    st.session_state["nav_page"] = PAGES[0]

nav_cols = st.columns(len(PAGES))
for i, pg in enumerate(PAGES):
    btn_type = "primary" if st.session_state["nav_page"] == pg else "secondary"
    if nav_cols[i].button(pg, key=f"nav_{i}", type=btn_type, width="stretch"):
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
active_pts = [p for p in patients if str(p.get("status", "")).strip() == "Admitted"]
discharged_pts = [p for p in patients if str(p.get("status", "")).strip() != "Admitted"]
cur_page = st.session_state["nav_page"]

# ==============================================================================
# PAGE 1: HOME — ACTIVE PATIENT SEARCH / QUICK ADVANCE / NEW ADMISSION / BEDS
# ==============================================================================
if cur_page == "🏠 Home":
    sr_c1, sr_c2, sr_c3 = st.columns([2.2, 2.6, 1.4])
    ip_search_q = sr_c1.text_input(
        "🔍 Search Active Patient (IP No / Name)",
        value="",
        placeholder="e.g., 587/26 or Jagannadha",
        key="home_ip_search",
    ).strip()

    with sr_c3:
        st.markdown("<div style='height:27px'></div>", unsafe_allow_html=True)
        if st.button("💳 Quick Advance Payment", type="primary", width="stretch", key="btn_toggle_quick_adv"):
            st.session_state.pop("home_adv_slip", None)
            st.session_state["show_quick_adv"] = not st.session_state.get("show_quick_adv", False)

    if st.session_state.get("show_quick_adv", False):
        with st.container(border=True):
            st.markdown("#### 💳 Quick Advance Payment (Active Patients)")
            if not active_pts:
                st.info("No active admitted patients available.")
            else:
                qa_opts = ["Select"] + [f"{p['ip_no']} — {p['patient_name']} (Room {p['unit_id']})" for p in active_pts]
                q1, q2, q3, q4, q5 = st.columns([2.2, 1.1, 1.0, 1.0, 1.5])
                qa_sel = q1.selectbox("Select Active Patient *", qa_opts, index=0, key="qa_pt_sel")
                qa_dt = q2.date_input("Date", value=now_ist().date(), format="DD-MM-YYYY", key="qa_dt")
                qa_cash = q3.text_input("Cash (₹)", value="", placeholder="0", key="qa_cash")
                qa_pp = q4.text_input("PhonePe (₹)", value="", placeholder="0", key="qa_pp")
                qa_note = q5.text_input("Notes", value="", placeholder="Hospital Advance", key="qa_note")

                qb1, qb2 = st.columns([3, 1])
                with qb1:
                    if st.button("✅ Save & Print Advance Receipt", type="primary", width="stretch", key="btn_save_qa"):
                        tot_qa = zint(qa_cash) + zint(qa_pp)
                        if qa_sel == "Select":
                            st.warning("Please select a patient.")
                        elif tot_qa <= 0:
                            st.warning("Enter Cash or PhonePe advance amount greater than 0.")
                        else:
                            q_ip = qa_sel.split("—")[0].strip()
                            q_pt = next(p for p in active_pts if p["ip_no"] == q_ip)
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
                                    "receipt_title": "HOSPITAL ADVANCE RECEIPT",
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
                    if st.button("✖️ Close", width="stretch", key="btn_close_qa"):
                        st.session_state["show_quick_adv"] = False
                        st.rerun()

    if "home_adv_slip" in st.session_state:
        hs = st.session_state["home_adv_slip"]
        rc_top1, rc_top2 = st.columns([4, 1])
        rc_top1.success(f"Payment Receipt Ready for **{hs['ip_no']} — {hs['patient_name']}**")
        if rc_top2.button("⬅️ Back / Close Receipt", type="primary", width="stretch", key="btn_close_home_adv_slip"):
            del st.session_state["home_adv_slip"]
            st.rerun()
        render_print_html(f"Payment Receipt — {hs['ip_no']}", build_payment_receipt_html(hs), logo_b64)

    if ip_search_q:
        matched_pts = [
            p for p in reversed(active_pts)
            if ip_search_q.lower() in str(p.get("ip_no", "")).lower()
            or ip_search_q.lower() in str(p.get("patient_name", "")).lower()
        ]
        if not matched_pts:
            st.warning(f"No Active patient found matching '{ip_search_q}'. Check 'Discharged Archive & Settings' for discharged patients.")
        else:
            sel_s_lbl = sr_c2.selectbox(
                "Matching Active Patients",
                [f"{p['ip_no']} — {p['patient_name']} (Active | Room {p['unit_id']})" for p in matched_pts],
                key="home_search_pick",
            )
            picked_ip = sel_s_lbl.split("—")[0].strip()
            picked_pt = next(p for p in matched_pts if str(p.get("ip_no", "")).strip() == picked_ip)
            p_tx = get_patient_entries(picked_ip, picked_pt, entries)

            sd1, sd2, sd3 = st.columns([1.4, 1.3, 1.3])
            default_ref_d = now_ist().date()
            ref_dt_in = sd1.date_input("Estimate Bill Date", value=default_ref_d, format="DD-MM-YYYY", key=f"home_bill_dt_{picked_ip}")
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

            with st.expander(f"📝 Edit Patient Details & IP Slip (Phone, Aadhar, Room Rate, etc.) — {picked_ip}", expanded=True):
                with st.form(f"home_summary_edit_{picked_ip}"):
                    qe1, qe2, qe3, qe4 = st.columns([1.8, 1.0, 1.2, 1.2])
                    qe_name = qe1.text_input("Patient Name", value=picked_pt.get("patient_name", ""))
                    qe_age = qe2.text_input("Age / Sex", value=picked_pt.get("age_sex", ""))
                    qe_ph = qe3.text_input("Mobile Number", value=picked_pt.get("phone", ""))
                    qe_aa = qe4.text_input("Aadhar Number", value=picked_pt.get("aadhar_no", ""))

                    qe5, qe6, qe7, qe8 = st.columns([2.0, 1.0, 1.0, 1.0])
                    qe_addr = qe5.text_input("Address", value=picked_pt.get("address", ""))
                    qe_rt = qe6.text_input("Room Rate/Day (₹)", value=str(int(num(picked_pt.get("daily_rate_snapshot", 0)))))
                    qe_reg = qe7.text_input("Reg Fee (₹)", value=str(int(num(picked_pt.get("reg_fee", 0)))))
                    qe_disc = qe8.text_input("Discount (₹)", value=str(zint(est_disc_in)))

                    sb_edit1, sb_edit2 = st.columns([2.5, 1.5])
                    save_pt_clicked = sb_edit1.form_submit_button("💾 Save Patient & IP Slip Changes", type="primary", width="stretch")
                    reprint_slip_clicked = sb_edit2.form_submit_button("🖨️ Reprint IP Admission Slip", width="stretch")

                    if save_pt_clicked or reprint_slip_clicked:
                        clean_ph = qe_ph.strip()
                        clean_aa = qe_aa.strip().replace(" ", "")
                        if clean_ph and (not clean_ph.isdigit() or len(clean_ph) != 10):
                            st.warning("Mobile Number must be 10 digits.")
                        elif clean_aa and (not clean_aa.isdigit() or len(clean_aa) != 12):
                            st.warning("Aadhar Number must be 12 digits.")
                        else:
                            if save_pt_clicked:
                                res = api_call({
                                    "action": "update_patient",
                                    "ip_no": picked_ip,
                                    "new_ip_no": picked_ip,
                                    "patient_name": qe_name.strip(),
                                    "age_sex": qe_age.strip(),
                                    "phone": clean_ph,
                                    "address": qe_addr.strip(),
                                    "aadhar_no": clean_aa,
                                    "unit_id": picked_pt.get("unit_id", ""),
                                    "doctor_name": picked_pt.get("doctor_name", ""),
                                    "daily_rate_snapshot": zint(qe_rt),
                                    "reg_fee": zint(qe_reg),
                                    "advance_paid": zint(picked_pt.get("advance_paid", 0)),
                                    "discount": zint(qe_disc),
                                    "staff_name": active_staff,
                                }, refresh_cache=True)
                                if not res.get("ok"):
                                    st.error(res.get("error"))
                                    st.stop()
                                st.success("Patient details updated!")

                            st.session_state["print_slip_data"] = {
                                "ip_no": picked_ip,
                                "admit_date": picked_pt.get("admit_date", ""),
                                "patient_name": qe_name.strip(),
                                "age_sex": qe_age.strip(),
                                "phone": clean_ph,
                                "address": qe_addr.strip(),
                                "aadhar_no": clean_aa,
                                "doctor_name": picked_pt.get("doctor_name", ""),
                                "unit_id": picked_pt.get("unit_id", ""),
                                "room_category": picked_pt.get("room_category", ""),
                                "is_ac": is_patient_ac(picked_pt, room_rate_map.get(str(picked_pt.get("unit_id", "")).strip(), 0.0)),
                                "reg_fee": zint(qe_reg),
                                "advance": int(round(mx_live["grand_advance"])),
                            }
                            st.rerun()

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
                    st.dataframe(pd.DataFrame(act_rows), width="stretch", hide_index=True)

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
                    width="stretch",
                    key=f"dl_home_est_xlsx_{picked_ip}",
                )
                he2.info(f"Save inside patient folder **`{home_folder_hint}`**.")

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

    # New IP Admission
    with st.expander("➕ New IP Admission (Admit Patient & Print IP Slip)", expanded=True):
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

            if st.form_submit_button("✅ Save Admission & Generate IP Slip", type="primary", width="stretch"):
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
        sl1.success(f"IP Admission Slip Ready for **{s['ip_no']} — {s['patient_name']}**")
        if sl2.button("⬅️ Back / Close Slip", type="primary", width="stretch", key="btn_close_admit_slip"):
            del st.session_state["print_slip_data"]
            st.rerun()
        room_lbl = format_room_display(s, room_rate_map.get(str(s.get("unit_id", "")).strip(), 0.0))
        body = f"""
        <div class="doc-badge">IN-PATIENT ADMISSION SLIP</div>
        <table>
          <tr><th>IP Number</th><td><strong>{s['ip_no']}</strong></td><th>Admit Date</th><td><strong>{s['admit_date']}</strong></td></tr>
          <tr><th>Patient Name</th><td><strong>{str(s['patient_name']).upper()}</strong></td><th>Age / Sex</th><td>{str(s['age_sex']).upper()}</td></tr>
          <tr><th>Room / Bed</th><td><strong>{room_lbl}</strong></td><th>Mobile Number</th><td>{s['phone'] or '-'}</td></tr>
          <tr><th>Aadhar Number</th><td><strong>{s.get('aadhar_no') or '-'}</strong></td><th>Consulting Doctor</th><td>{s['doctor_name']}</td></tr>
          <tr><th>Address</th><td colspan="3">{s.get('address') or '-'}</td></tr>
          <tr><th>Reg Fee Paid</th><td>₹{int(s['reg_fee']):,}</td><th>Advance Paid</th><td><strong>₹{int(s['advance']):,}</strong></td></tr>
        </table>
        """
        render_print_html(f"IP Admission Slip — {s['ip_no']}", body, logo_b64)

    st.divider()
    st.subheader(f"Floor-Wise Rooms & Beds (Active Patients: {len(active_pts)})")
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
            pt_match = next((p for p in active_pts if str(p.get("ip_no", "")).strip() == cip), None)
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
# PAGE 2: DAILY CHARGES, REFERRAL DOCTORS (ADD/REMOVE) & ROOM SHIFT
# ==============================================================================
elif cur_page == "💉 Daily Charges & Room Shift":
    render_back_bar("💉 Daily Charges, Referral Doctors & Room Shift")
    if not active_pts:
        st.info("No active admitted patients found.")
    else:
        pt_opts = ["Select"] + [f"{p['ip_no']} — {p['patient_name']} (Room {p['unit_id']})" for p in active_pts]
        sel_pt_lbl = st.selectbox("Select Active Patient", pt_opts, index=0, key="chg_pt")
        if sel_pt_lbl == "Select":
            st.info("Please select an active patient from the dropdown above.")
        else:
            sel_ip = sel_pt_lbl.split("—")[0].strip()
            cur_pt = next(p for p in active_pts if p["ip_no"] == sel_ip)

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

                if st.button("✅ Confirm Room / Tariff Shift", width="stretch", key="btn_room_shift"):
                    final_sh_rate = zint(sh_rate_in) or calc_sh_rate
                    ac_flag = bool(is_sh_deluxe or (sh_ac and is_sh_single))
                    sh_cat = f"{clean_category(new_rm_obj.get('category'))}{' (A/C)' if ac_flag else ''}"
                    sh_eid = make_ip_entry_id(cur_pt["ip_no"], entries, 0)
                    res_sh = api_call({"action": "batch", "ops": [
                        {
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
                        },
                        {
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
                        },
                    ]}, refresh_cache=True)
                    if res_sh.get("ok"):
                        st.success(f"Room shifted to **{new_rm_no} ({sh_cat})** @ **₹{final_sh_rate:,}/day** from {fmt_ddmmyyyy(sh_dt)}.")
                        st.rerun()
                    else:
                        st.error(res_sh.get("error"))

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
                        ref_opts = ["Select Referral Doctor"] + referral_doctors + [
                            "➕ Add New Referral Doctor...",
                            "🗑️ Remove a Referral Doctor from List...",
                        ]
                        rd1, rd2, rd3, rd4, rd5 = st.columns([2.2, 1.0, 1.0, 1.0, 1.2])
                        sel_ref_dr = rd1.selectbox("Select Referral Doctor *", ref_opts, index=0, key=f"ref_dr_sel_{entry_fk}")
                        custom_new_dr_name = ""
                        if sel_ref_dr == "➕ Add New Referral Doctor...":
                            custom_new_dr_name = format_ref_doctor_label(rd1.text_input(
                                "New Doctor Name & Degree (e.g., DR ANIL (CHEST.PHY))",
                                value="",
                                placeholder="DR NAME (DEGREE)",
                                key=f"new_ref_dr_in_{entry_fk}",
                            ))
                        elif sel_ref_dr == "🗑️ Remove a Referral Doctor from List...":
                            rem_pick = rd1.selectbox("Select Doctor to Remove", ["Select"] + referral_doctors, index=0, key=f"rem_ref_dr_in_{entry_fk}")
                            if rd1.button("🗑️ Confirm Remove Doctor", key=f"btn_rem_ref_inline_{entry_fk}") and rem_pick != "Select":
                                rem_list = list(st.session_state.get("removed_ref_doctors", []))
                                if rem_pick not in rem_list:
                                    rem_list.append(rem_pick)
                                    st.session_state["removed_ref_doctors"] = rem_list
                                st.success(f"Removed {rem_pick} from dropdown!")
                                st.rerun()

                        rf_tot_s = rd2.text_input("Fee Amount (₹)", value="", placeholder="800", key=f"tot_{entry_fk}_{chg}")
                        rf_cash_s = rd3.text_input("Cash Paid (₹)", value="", placeholder="0", key=f"cash_{entry_fk}_{chg}")
                        rf_pp_s = rd4.text_input("PhonePe Paid (₹)", value="", placeholder="0", key=f"pp_{entry_fk}_{chg}")
                        rf_note = rd5.text_input("Visit Note", value="", placeholder="Visit / Consult", key=f"n_{entry_fk}_{chg}")

                        chosen_dr_final = custom_new_dr_name if sel_ref_dr == "➕ Add New Referral Doctor..." else (
                            "" if sel_ref_dr in ("Select Referral Doctor", "🗑️ Remove a Referral Doctor from List...") else format_ref_doctor_label(sel_ref_dr)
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

                if st.button("💾 Save Charges", type="primary", width="stretch", key=f"save_chg_btn_{entry_fk}"):
                    missing_ref = any(chg == "Referral Dr" and not str(c_note).strip() for chg, _, _, _, _, c_note, _ in per_charge_rows)
                    if missing_ref:
                        st.warning("Please select or enter the Referral Doctor Name before saving.")
                    else:
                        batch_ops = []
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
                                batch_ops.append({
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

                            batch_ops.append(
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
                            )
                            res = {"ok": True}  # real result comes from the batch below
                            if res.get("ok"):
                                saved_count += 1
                                total_bill_saved += bill_amt
                                if is_reg and tot_v > 0:
                                    new_reg_total = int(round(num(cur_pt.get("reg_fee", 0)))) + tot_v
                                    batch_ops.append({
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
                                    })
                                if is_adv and adv_v > 0:
                                    st.session_state["p2_adv_slip"] = {
                                        "receipt_title": "HOSPITAL ADVANCE RECEIPT",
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

                        if batch_ops:
                            res_b = api_call({"action": "batch", "ops": batch_ops}, refresh_cache=True)
                            if not res_b.get("ok"):
                                saved_count = sum(1 for o in batch_ops[: res_b.get("done", 0)] if o["action"] == "add_entry")
                                last_err = res_b.get("error", "Save failed")
                                st.session_state.pop("p2_adv_slip", None)

                        if saved_count == len(per_charge_rows):
                            st.session_state["entry_form_seq"] = entry_fk + 1
                            st.success(f"Saved {saved_count} entry(s) for {cur_pt['ip_no']} — Total Billed: ₹{total_bill_saved:,}")
                            st.rerun()
                        else:
                            st.error(f"Saved {saved_count}/{len(per_charge_rows)}. Error: {last_err}")

            if st.session_state.get("p2_adv_slip", {}).get("ip_no") == sel_ip:
                p2_s = st.session_state["p2_adv_slip"]
                p2c1, p2c2 = st.columns([4, 1])
                p2c1.success(f"Payment Receipt Ready for **{p2_s['ip_no']}**")
                if p2c2.button("⬅️ Back / Close Receipt", type="primary", width="stretch", key="btn_close_p2_slip"):
                    del st.session_state["p2_adv_slip"]
                    st.rerun()
                render_print_html(f"Payment Receipt — {p2_s['ip_no']}", build_payment_receipt_html(p2_s), logo_b64)

            with st.expander(f"📋 Current Ledger (Edit / Delete / Print Payment Receipt) — {cur_pt['ip_no']} ({cur_pt['patient_name']})", expanded=True):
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
                        width="stretch",
                        hide_index=True,
                        disabled=["Entry ID", "Date", "Type", "Details", "Total (₹)", "Cash (₹)", "PhonePe (₹)", "Advance (₹)", "Balance (₹)"],
                        column_config={
                            "Select": st.column_config.CheckboxColumn("Select", default=False),
                        },
                        key=f"led_editor_{sel_ip}_{sel_all_led}",
                    )

                    checked_led = edited_led[edited_led["Select"] == True]
                    ac1, ac2, ac3, _ = st.columns([1.2, 1.4, 1.2, 2.2])
                    with ac1:
                        if st.button("✏️ Edit Selected", type="primary", disabled=checked_led.empty, width="stretch", key=f"btn_led_open_edit_{sel_ip}"):
                            st.session_state["led_edit_ids"] = list(checked_led["Entry ID"].astype(str))
                            st.rerun()

                    with ac2:
                        if st.button("🖨️ Print Payment Receipt", disabled=checked_led.empty, width="stretch", key=f"btn_led_print_rec_{sel_ip}"):
                            first_row = checked_led.iloc[0]
                            paid_amt = int(first_row["Cash (₹)"]) + int(first_row["PhonePe (₹)"])
                            if paid_amt <= 0:
                                paid_amt = int(first_row["Advance (₹)"]) or int(first_row["Total (₹)"])
                            st.session_state["receipt_print_data"] = {
                                "receipt_title": "HOSPITAL PAYMENT RECEIPT",
                                "entry_id": str(first_row["Entry ID"]),
                                "date": str(first_row["Date"]),
                                "ip_no": cur_pt["ip_no"],
                                "unit_id": cur_pt["unit_id"],
                                "patient_name": cur_pt["patient_name"],
                                "cash": int(first_row["Cash (₹)"]),
                                "phonepe": int(first_row["PhonePe (₹)"]),
                                "total": paid_amt,
                                "notes": f"{first_row['Type']} — {first_row['Details']}",
                            }
                            st.rerun()

                    with ac3:
                        if st.button("🗑️ Delete Selected", disabled=checked_led.empty, width="stretch", key=f"btn_led_del_{sel_ip}"):
                            res_d = api_call({"action": "batch", "ops": [
                                {"action": "delete_row", "sheet_name": "IP_Entries", "ref_id": str(row_r["Entry ID"])}
                                for _, row_r in checked_led.iterrows()
                            ]}, refresh_cache=True)
                            del_ok = res_d.get("done", 0)
                            if not res_d.get("ok"):
                                st.error(f"Deleted {del_ok}. Error: {res_d.get('error')}")
                            if del_ok:
                                st.session_state.pop("led_edit_ids", None)
                                st.success(f"Deleted {del_ok} selected row(s)!")
                                st.rerun()

                    if st.session_state.get("receipt_print_data", {}).get("ip_no") == sel_ip:
                        rp = st.session_state["receipt_print_data"]
                        rp1, rp2 = st.columns([4, 1])
                        rp1.success(f"Payment Receipt Ready — Entry ID **{rp['entry_id']}**")
                        if rp2.button("✖️ Close Receipt", width="stretch", key=f"btn_close_rp_{sel_ip}"):
                            del st.session_state["receipt_print_data"]
                            st.rerun()
                        render_print_html(f"Payment Receipt — {rp['entry_id']}", build_payment_receipt_html(rp), logo_b64)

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
                                save_clicked = sb1.form_submit_button("💾 Save Edited Activities", type="primary", width="stretch")
                                cancel_clicked = sb2.form_submit_button("✖️ Cancel Edit", width="stretch")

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
# PAGE 3: BILLING & DISCHARGE (DAY-BY-DAY EDIT GRID, INSURANCE BILL, RECEIPTS)
# ==============================================================================
elif cur_page == "🧾 Billing & Discharge":
    render_back_bar("🧾 Billing, Day-by-Day Edit, Insurance Bill & Discharge")

    bill_pool = active_pts
    show_dis_in_bill = st.checkbox("Include Discharged Patients in Dropdown (for Re-print)", value=False, key="bill_inc_dis")
    if show_dis_in_bill:
        bill_pool = patients

    if not bill_pool:
        st.info("No active patient records found.")
    else:
        all_opts = ["Select"] + [
            f"{p['ip_no']} — {p['patient_name']} ({'Active' if p['status'] == 'Admitted' else p['status']} | Room {p['unit_id']})"
            for p in reversed(bill_pool)
        ]
        sel_b_lbl = st.selectbox("Select Patient", all_opts, index=0, key="bill_pt_sel")
        if sel_b_lbl == "Select":
            st.info("Please select a patient from the dropdown above.")
        else:
            b_ip = sel_b_lbl.split("—")[0].strip()
            b_pt = next(p for p in bill_pool if str(p.get("ip_no", "")).strip() == b_ip)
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
            top_b3.caption(f"📁 Folder: **`{folder_hint}`** | Admit: **{b_pt.get('admit_date', '')}** | Status: **{'Active' if b_pt.get('status') == 'Admitted' else b_pt.get('status')}**")

            stay_days = max(0.5, zfloat(stay_days_str, 1.0))
            def_rm_rt, def_dr_rt, def_duty_rt, def_nurs_rt = get_room_daily_breakdown(b_pt, room_map, rate_map)
            base_rm_rt = room_rate_map.get(str(b_pt.get("unit_id", "")).strip(), 0.0)
            b_tx = get_patient_entries(b_ip, b_pt, entries)

            # Day-by-Day Editable Daily Charges Grid (Edit Day 1 without affecting Day 2+)
            with st.expander("✏️ Edit Day-by-Day Room / Doctor / Nursing Charges (Optional — Day-Wise Control)", expanded=False):
                st.caption("Edit any individual date's Room Rent, Dr. K V Ram Kumar MD, Duty Doctor, or Nursing fee directly in the table below. Changing one date updates ONLY that date.")
                d1_obj = parse_ddmmyyyy(b_pt.get("admit_date", ""))
                cand_dates = []
                if d1_obj:
                    for i in range(max(1, int(round(stay_days)))):
                        cand_dates.append((d1_obj + timedelta(days=i)).strftime("%d-%m-%Y"))
                if not cand_dates:
                    cand_dates = [b_pt.get("admit_date", "") or today_ddmmyyyy()]

                grid_rows = []
                for dt_c in cand_dates:
                    grid_rows.append({
                        "Date": dt_c,
                        "Room Charges (₹)": int(round(def_rm_rt if stay_days >= 1 else def_rm_rt * stay_days)),
                        "Dr. K V Ram Kumar MD (₹)": int(round(def_dr_rt if stay_days >= 1 else def_dr_rt * stay_days)),
                        "Duty Doctor (₹)": int(round(def_duty_rt if stay_days >= 1 else def_duty_rt * stay_days)),
                        "Nursing (₹)": int(round(def_nurs_rt if stay_days >= 1 else def_nurs_rt * stay_days)),
                    })

                df_day_grid = pd.DataFrame(grid_rows)
                edited_day_grid = st.data_editor(
                    df_day_grid,
                    width="stretch",
                    hide_index=True,
                    disabled=["Date"],
                    key=f"day_grid_editor_{b_ip}_{len(cand_dates)}_{int(def_rm_rt)}",
                )

                day_overrides = {}
                for _, r_dg in edited_day_grid.iterrows():
                    dt_k = str(r_dg["Date"]).strip()
                    day_overrides[dt_k] = {
                        "ROOM": num(r_dg["Room Charges (₹)"]),
                        "DR_RAM": num(r_dg["Dr. K V Ram Kumar MD (₹)"]),
                        "DUTY_DR": num(r_dg["Duty Doctor (₹)"]),
                        "NURSING": num(r_dg["Nursing (₹)"]),
                    }

            mx = build_datewise_matrix(
                pt_obj=b_pt,
                tx_list=b_tx,
                dis_d=dis_dt_str,
                s_days=stay_days,
                d_rate=def_rm_rt,
                rate_map=rate_map,
                room_map=room_map,
                day_overrides=day_overrides,
            )

            # Quick Balance / Dues Clearance Section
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
                    st.success("✅ All Hospital, Medicine, and Lab balances are completely cleared!")
                else:
                    cl1, cl2, cl3, cl4, cl5 = st.columns([1.3, 1.1, 1.1, 1.1, 1.4])
                    cl_dept = cl1.selectbox("Clear Due For", ["Hospital", "Medicine", "Lab / Scan"], index=0, key=f"cl_dept_{b_ip}")
                    def_due_amt = hosp_due_now if cl_dept == "Hospital" else (med_due_now if cl_dept == "Medicine" else lab_due_now)
                    cl_cash = cl2.text_input("Cash Paid (₹)", value=str(def_due_amt), key=f"cl_cash_{b_ip}_{cl_dept}")
                    cl_pp = cl3.text_input("PhonePe Paid (₹)", value="0", key=f"cl_pp_{b_ip}_{cl_dept}")
                    cl_dt = cl4.date_input("Payment Date", value=dis_dt_in, format="DD-MM-YYYY", key=f"cl_dt_{b_ip}")
                    with cl5:
                        st.markdown("<div style='height:27px'></div>", unsafe_allow_html=True)
                        if st.button("✅ OK — Clear Balance", type="primary", width="stretch", key=f"btn_clear_due_{b_ip}"):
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
                                    st.success(f"Cleared ₹{c_val + p_val:,} for {cl_dept}!")
                                    st.rerun()
                                else:
                                    st.error(res_cl.get("error"))

            b_tab_est, b_tab1, b_tab2, b_tab_rec, b_tab3 = st.tabs([
                "📋 1. Estimate Bill",
                "📊 2. Final Bill & Insurance Bill",
                "📝 3. Hospital Break-Up Bill",
                "🧾 4. Payment Receipts",
                "🏁 5. Discharge & Bed Release",
            ])

            with b_tab_est:
                est_disc = zint(st.text_input("Estimate Discount (₹)", value=str(int(num(b_pt.get("discount", 0)))), key="est_disc"))
                est_excel_bytes = generate_final_bill_excel(
                    pt_obj=b_pt,
                    mx=mx,
                    dis_d=dis_dt_str,
                    disc_a=est_disc,
                    hospital_only=False,
                    auth_staff=active_staff,
                    bill_title="ESTIMATE BILL",
                )
                _remember_bill(b_ip, "est", est_excel_bytes)
                est_c1, est_c2 = st.columns([2, 3])
                est_c1.download_button(
                    label=f"📥 Save Estimate Bill (.xlsx) → {folder_hint}",
                    data=est_excel_bytes,
                    file_name=f"{folder_hint}_Estimate_Bill.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    width="stretch",
                    key=f"dl_est_xlsx_{b_ip}",
                )
                est_c2.info(f"Save inside patient folder **`{folder_hint}`**.")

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
                fb_c1, fb_c2 = st.columns([2.6, 1.2])
                fb_type = fb_c1.radio(
                    "Select Final Bill Mode",
                    [
                        "Regular Final Bill (Hospital + Medicine + Lab)",
                        "Hospital Charges Only Final Bill",
                        "Insurance Final Bill (TPA / Cashless Audit Format)",
                    ],
                    horizontal=True,
                    key="fb_type_radio",
                )
                disc_in = fb_c2.text_input("Doctor Discount (₹)", value=str(int(num(b_pt.get("discount", 0)))), key="fb_disc")
                disc_v = zint(disc_in)
                hosp_net = max(0.0, mx["hosp_total"] - disc_v)

                is_hosp_only = fb_type.startswith("Hospital Charges Only")
                is_ins_bill = fb_type.startswith("Insurance Final Bill")
                ins_payload = {}
                if is_ins_bill:
                    ic1, ic2, ic3, ic4 = st.columns([1.6, 1.3, 1.3, 1.2])
                    ins_tpa = ic1.text_input("Insurance Company / TPA Name", value="", placeholder="e.g., Star Health / Medi Assist", key=f"ins_tpa_{b_ip}")
                    ins_pol = ic2.text_input("Policy Number", value="", placeholder="Policy No", key=f"ins_pol_{b_ip}")
                    ins_clm = ic3.text_input("Claim / Pre-Auth ID", value="", placeholder="Pre-Auth / Claim ID", key=f"ins_clm_{b_ip}")
                    ins_app = ic4.text_input("Insurance Approved (₹)", value="", placeholder="0", key=f"ins_app_{b_ip}")
                    ins_payload = {
                        "tpa_name": ins_tpa,
                        "policy_no": ins_pol,
                        "claim_id": ins_clm,
                        "approved_amount": zint(ins_app),
                    }

                dl_col1, dl_col2 = st.columns([2, 3])
                bill_title_xl = "INSURANCE FINAL BILL" if is_ins_bill else "FINAL BILL"
                excel_bytes = generate_final_bill_excel(
                    pt_obj=b_pt,
                    mx=mx,
                    dis_d=dis_dt_str,
                    disc_a=disc_v,
                    hospital_only=is_hosp_only,
                    auth_staff=active_staff,
                    bill_title=bill_title_xl,
                    insurance_info=ins_payload,
                )
                _remember_bill(b_ip, "ins" if is_ins_bill else "final", excel_bytes)
                dl_col1.download_button(
                    label=f"📥 Save {bill_title_xl} (.xlsx) → {folder_hint}",
                    data=excel_bytes,
                    file_name=f"{folder_hint}_{bill_title_xl.replace(' ', '_')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    width="stretch",
                )
                dl_col2.info(f"Bill No: **`FB-{b_ip}`** | Save inside patient folder **`{folder_hint}`**.")

                mode_code = "HOSPITAL_ONLY" if is_hosp_only else ("INSURANCE" if is_ins_bill else "FULL")
                fb_html = build_final_bill_html(
                    pt_obj=b_pt,
                    mx=mx,
                    dis_d=dis_dt_str,
                    disc_a=disc_v,
                    bill_mode=mode_code,
                    base_room_rate=base_rm_rt,
                    auth_staff=active_staff,
                    insurance_info=ins_payload,
                )
                render_print_html(f"{bill_title_xl} — {b_ip}", fb_html, logo_b64, letterhead_mode=True)

            with b_tab2:
                st.caption("Particulars 1 auto-links Hospital Charges. Click **➕ Add Particular Row** to add more rows; zero-value rows are excluded.")
                bu_h1, bu_h2 = st.columns([1.4, 1.4])
                bu_date = bu_h1.date_input("Break-Up Bill Date", value=dis_dt_in, format="DD-MM-YYYY", key="bu_dt")
                bu_date_str = fmt_ddmmyyyy(bu_date)

                extra_key = f"bu_extra_rows_{b_ip}"
                if extra_key not in st.session_state:
                    st.session_state[extra_key] = 2

                with bu_h2:
                    st.markdown("<div style='height:27px'></div>", unsafe_allow_html=True)
                    if st.button("➕ Add Particular Row", width="stretch", key=f"btn_add_bu_{b_ip}"):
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
                        lbl_v = bc1.text_input("Particulars 1", value=def_lbl, key=f"bu_lbl_{b_ip}_0")
                        amt_v = bc2.text_input("Amount (₹) 1", value=str(int(round(hosp_net))), key=f"bu_amt_{b_ip}_0_{int(round(hosp_net))}")
                    else:
                        lbl_v = bc1.text_input(f"Particulars {idx + 1}", value=def_lbl, placeholder="e.g., U/S ABDOMEN & X-RAY CHEST", key=f"bu_lbl_{b_ip}_{idx}")
                        amt_v = bc2.text_input(f"Amount (₹) {idx + 1}", value=str(def_amt) if def_amt > 0 else "", placeholder="0.00", key=f"bu_amt_{b_ip}_{idx}")
                    if zfloat(amt_v) > 0:
                        edited_bu_items.append((lbl_v.strip() or f"CHARGES {idx + 1}", zfloat(amt_v)))

                docx_bytes = generate_breakup_bill_docx(b_pt, bu_date_str, edited_bu_items)
                _remember_bill(b_ip, "breakup", docx_bytes)
                wd1, wd2 = st.columns([2, 3])
                wd1.download_button(
                    label=f"📥 Save Break-Up Bill (.docx) → {folder_hint}",
                    data=docx_bytes,
                    file_name=f"{folder_hint}_BreakUp_Bill.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    width="stretch",
                )
                wd2.info(f"Save inside patient folder **`{folder_hint}`**.")

                bu_html = build_breakup_bill_html(b_pt, bu_date_str, edited_bu_items)
                render_print_html(f"Hospital Break Up Bill — {b_ip}", bu_html, logo_b64, letterhead_mode=True)

            with b_tab_rec:
                st.markdown("#### 🧾 Print Individual Payment Receipt (Advance / Settlement)")
                paid_txs = [
                    tx for tx in b_tx
                    if (num(tx.get("cash", 0)) + num(tx.get("phonepe", 0))) > 0
                    or str(tx.get("entry_type", "")).strip() in ("Advance", "Reg Fee", "Registration Charges", "Part Payment", "Final Settlement")
                ]
                if not paid_txs:
                    st.info("No payment entries recorded yet for this patient.")
                else:
                    rec_opts = [
                        f"{tx.get('entry_id')} | {tx.get('date')} | {tx.get('entry_type')} | ₹{int(round(num(tx.get('cash', 0)) + num(tx.get('phonepe', 0)) or num(tx.get('amount', 0)))):,}"
                        for tx in paid_txs
                    ]
                    sel_rec_lbl = st.selectbox("Select Payment Entry to Print Receipt", rec_opts, key=f"sel_rec_print_{b_ip}")
                    sel_rec_eid = sel_rec_lbl.split("|")[0].strip()
                    sel_tx = next(tx for tx in paid_txs if str(tx.get("entry_id")).strip() == sel_rec_eid)
                    c_amt = int(round(num(sel_tx.get("cash", 0))))
                    p_amt = int(round(num(sel_tx.get("phonepe", 0))))
                    tot_r_amt = (c_amt + p_amt) or int(round(num(sel_tx.get("amount", 0))))
                    clean_r_desc = re.sub(r"\s*\[Adv:[^\]]*\]", "", str(sel_tx.get("description", "")).strip()).strip()
                    rec_obj = {
                        "receipt_title": "HOSPITAL PAYMENT RECEIPT",
                        "entry_id": sel_rec_eid,
                        "date": str(sel_tx.get("date", "")),
                        "ip_no": b_ip,
                        "unit_id": b_pt.get("unit_id", ""),
                        "patient_name": b_pt.get("patient_name", ""),
                        "cash": c_amt,
                        "phonepe": p_amt,
                        "total": tot_r_amt,
                        "notes": f"{sel_tx.get('entry_type', '')} — {clean_r_desc}",
                    }
                    render_print_html(f"Payment Receipt — {sel_rec_eid}", build_payment_receipt_html(rec_obj), logo_b64)

            with b_tab3:
                if str(b_pt.get("status", "")).strip() != "Admitted":
                    st.success(f"Patient **{b_ip}** is already Discharged on {b_pt.get('discharge_date')}. Ledger entries remain archived for insurance audits.")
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
                    st.caption("ℹ️ Completing discharge releases the room/bed and moves the patient to **Discharged Archive** without deleting any ledger entries.")

                    if st.button("🏁 Complete Final Discharge & Release Bed", type="primary", width="stretch"):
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
                            st.success(f"Discharged {b_ip}! Room {b_pt['unit_id']} is now Vacant, and all ledger entries are safely archived.")
                            st.rerun()
                        else:
                            st.error(res.get("error"))

# ==============================================================================
# PAGE 4: EXPENDITURE & OWNER HANDOVER
# ==============================================================================
elif cur_page == "📋 Discharge Summary":
    render_back_bar("📋 Discharge Summary")
    p_df = pd.DataFrame(patients) if patients else None
    e_df = pd.DataFrame(entries) if entries else None
    _render_discharge_summary_page(p_df, e_df)
elif cur_page == "💊 Discharge Medicines":
    render_back_bar("💊 Discharge Medicines")
    p_df = pd.DataFrame(patients) if patients else None
    e_df = pd.DataFrame(entries) if entries else None
    _render_discharge_medicines_page(p_df, e_df)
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
            if st.form_submit_button("💾 Save Expenditure", width="stretch"):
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
        st.markdown("#### 🤝 Handover Cash to Owner (Dr. K V Ram Kumar MD)")
        ho_fk = st.session_state.get("ho_form_seq", 0)
        with st.form(f"ho_form_{ho_fk}"):
            handed_amt = st.text_input("Cash Handed Over to Owner (₹)", value="", placeholder=str(max(0, int(expected_cash))))
            ho_notes = st.text_input("Handover Notes", value="", placeholder="e.g., Evening shift closing")
            if st.form_submit_button("✅ Save Owner Handover", width="stretch"):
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
            width="stretch",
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
            if st.button("✏️ Edit Selected", type="primary", disabled=checked_ex_day.empty, width="stretch", key="btn_open_edit_ex_day"):
                st.session_state["day_ex_edit_ids"] = list(checked_ex_day["Exp ID"].astype(str))
                st.rerun()

        with ec2:
            if st.button("🗑️ Delete Selected", disabled=checked_ex_day.empty, width="stretch", key="btn_del_ex_day"):
                res_d = api_call({"action": "batch", "ops": [
                    {
                        "action": "delete_row",
                        "sheet_name": "IP_Expenses",
                        "ref_id": str(r_ex["Exp ID"]),
                        "hard_delete": True,
                    }
                    for _, r_ex in checked_ex_day.iterrows()
                ]}, refresh_cache=True)
                del_cnt = res_d.get("done", 0)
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
                    sv_x = xb1.form_submit_button("💾 Save Edited Expenditures", type="primary", width="stretch")
                    cn_x = xb2.form_submit_button("✖️ Cancel", width="stretch")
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
# PAGE 5: DISCHARGED ARCHIVE, AUDIT HISTORY, REFERRAL DOCTORS & TARIFFS
# ==============================================================================
elif cur_page == "📂 Discharged Archive & Settings":
    render_back_bar("📂 Discharged Archive, Audit Records & Master Settings")

    h_tab1, h_tab2, h_tab3, h_tab4, h_zip, h_tab5 = st.tabs([
        "📁 Discharged Patients & Reprint",
        "💳 All Ledger Entries (Edit)",
        "💸 Expenses & Handovers",
        "👨‍⚕️ Referral Doctors (Add / Remove)",
        "📦 All Bills ZIP",
        "⚙️ Tariffs & Rooms",
    ])

    with h_tab1:
        st.markdown("#### 📁 Discharged Patients Archive (Insurance Audit Safe — Zero Deletion)")
        st.caption(f"Total Discharged Patients Archived: **{len(discharged_pts)}** | All ledger entries remain intact for insurance audits and anytime bill reprinting.")

        arch_q = st.text_input("🔍 Search Discharged Patients by IP Number or Name", value="", placeholder="e.g., 100/26 or Balu", key="arch_search_q").strip()
        filtered_dis = [
            p for p in reversed(discharged_pts)
            if not arch_q
            or arch_q.lower() in str(p.get("ip_no", "")).lower()
            or arch_q.lower() in str(p.get("patient_name", "")).lower()
        ]

        if filtered_dis:
            pick_arch_lbl = st.selectbox(
                "Select Discharged Patient to Reprint Final Bill / Break-Up Bill / Receipt",
                ["Select"] + [f"{p['ip_no']} — {p['patient_name']} (Discharged: {p.get('discharge_date', '-')})" for p in filtered_dis],
                key="arch_reprint_pick",
            )
            if pick_arch_lbl != "Select":
                a_ip = pick_arch_lbl.split("—")[0].strip()
                a_pt = next(p for p in filtered_dis if str(p.get("ip_no", "")).strip() == a_ip)
                a_tx = get_patient_entries(a_ip, a_pt, entries)
                a_dis_d = str(a_pt.get("discharge_date", "")).strip() or today_ddmmyyyy()
                a_days = calc_stay_days(a_pt.get("admit_date", ""), a_dis_d)
                a_mx = build_datewise_matrix(a_pt, a_tx, a_dis_d, a_days, num(a_pt.get("daily_rate_snapshot", 0)), rate_map, room_map)

                rp_mode = st.radio(
                    "Reprint Format",
                    ["Regular Final Bill", "Insurance Final Bill", "Hospital Break-Up Bill"],
                    horizontal=True,
                    key=f"arch_rp_mode_{a_ip}",
                )
                if rp_mode == "Hospital Break-Up Bill":
                    bu_items_a = [
                        ("HOSPITAL BILL AND CONSULTATION CHARGES", int(round(max(0.0, a_mx["hosp_total"] - num(a_pt.get("discount", 0)))))),
                        ("MEDICINES BILL", int(round(a_mx["med_total"]))),
                        ("LAB INVESTIGATIONS", int(round(a_mx["lab_total"]))),
                    ]
                    render_print_html(f"Reprint Break-Up Bill — {a_ip}", build_breakup_bill_html(a_pt, a_dis_d, bu_items_a), logo_b64, letterhead_mode=True)
                else:
                    render_print_html(
                        f"Reprint Final Bill — {a_ip}",
                        build_final_bill_html(
                            pt_obj=a_pt,
                            mx=a_mx,
                            dis_d=a_dis_d,
                            disc_a=num(a_pt.get("discount", 0)),
                            bill_mode="INSURANCE" if rp_mode == "Insurance Final Bill" else "FULL",
                            base_room_rate=room_rate_map.get(str(a_pt.get("unit_id", "")).strip(), 0.0),
                            auth_staff=active_staff,
                        ),
                        logo_b64,
                        letterhead_mode=True,
                    )

        st.divider()
        st.markdown("#### 🛏️ All Patient Records (Active & Discharged — Edit Phone, Aadhar, Status, etc.)")
        if patients:
            p_rows = []
            for p in reversed(patients):
                p_rows.append({
                    "Select": False,
                    "ip_no": p.get("ip_no", ""),
                    "status": "Active" if str(p.get("status", "")).strip() == "Admitted" else str(p.get("status", "")),
                    "admit_date": p.get("admit_date", ""),
                    "discharge_date": p.get("discharge_date", ""),
                    "patient_name": p.get("patient_name", ""),
                    "age_sex": p.get("age_sex", ""),
                    "phone": p.get("phone", ""),
                    "aadhar_no": p.get("aadhar_no", ""),
                    "unit_id": p.get("unit_id", ""),
                    "daily_rate_snapshot": int(round(num(p.get("daily_rate_snapshot", 0)))),
                    "reg_fee": int(round(num(p.get("reg_fee", 0)))),
                })
            sel_all_p = st.checkbox("☑️ Select All Patients", value=False, key="hist_sel_all_p")
            df_p = pd.DataFrame(p_rows)
            if sel_all_p:
                df_p["Select"] = True

            edited_p = st.data_editor(
                df_p,
                width="stretch",
                hide_index=True,
                disabled=[c for c in df_p.columns if c != "Select"],
                column_config={"Select": st.column_config.CheckboxColumn("Select", default=False)},
                key=f"hist_p_editor_{sel_all_p}",
            )
            checked_p = edited_p[edited_p["Select"] == True]
            if st.button("✏️ Edit Selected Patient Details", type="primary", disabled=checked_p.empty, key="btn_hist_p_open_edit"):
                st.session_state["hist_p_edit_ids"] = list(checked_p["ip_no"].astype(str))
                st.rerun()

            hist_p_active = [hip for hip in st.session_state.get("hist_p_edit_ids", []) if any(str(p.get("ip_no")).strip() == hip for p in patients)]
            if hist_p_active:
                with st.container(border=True):
                    st.markdown("#### ✏️ Edit Selected Patient Records (Includes Mobile & Aadhar Number)")
                    with st.form("form_hist_p_edit"):
                        p_payloads = []
                        for hip in hist_p_active:
                            orig_p = next(p for p in patients if str(p.get("ip_no")).strip() == hip)
                            st.markdown(f"**IP No: `{hip}`** (Admit: {orig_p.get('admit_date', '')} | Status: {orig_p.get('status', '')})")
                            ep1, ep2, ep3, ep4 = st.columns([1.8, 1.0, 1.2, 1.4])
                            np_nm = ep1.text_input("Patient Name", value=str(orig_p.get("patient_name", "")), key=f"hp_nm_{hip}")
                            np_ag = ep2.text_input("Age / Sex", value=str(orig_p.get("age_sex", "")), key=f"hp_ag_{hip}")
                            np_ph = ep3.text_input("Mobile Number", value=str(orig_p.get("phone", "")), key=f"hp_ph_{hip}")
                            np_aa = ep4.text_input("Aadhar Number", value=str(orig_p.get("aadhar_no", "")), key=f"hp_aa_{hip}")

                            ep5, ep6, ep7, ep8 = st.columns([1.8, 1.0, 1.1, 1.1])
                            np_ad_str = ep5.text_input("Address", value=str(orig_p.get("address", "")), key=f"hp_addr_{hip}")
                            np_rm = ep6.text_input("Room / Unit", value=str(orig_p.get("unit_id", "")), key=f"hp_rm_{hip}")
                            np_rt = ep7.text_input("Daily Rate (₹)", value=str(int(round(num(orig_p.get("daily_rate_snapshot", 0))))), key=f"hp_rt_{hip}")
                            np_rg = ep8.text_input("Reg Fee (₹)", value=str(int(round(num(orig_p.get("reg_fee", 0))))), key=f"hp_rg_{hip}")
                            p_payloads.append((orig_p, np_nm, np_ag, np_ph, np_aa, np_ad_str, np_rm, np_rt, np_rg))

                        pb1, pb2 = st.columns([2, 1])
                        sv_p = pb1.form_submit_button("💾 Save Patient Changes", type="primary", width="stretch")
                        cn_p = pb2.form_submit_button("✖️ Cancel", width="stretch")
                        if cn_p:
                            st.session_state.pop("hist_p_edit_ids", None)
                            st.rerun()
                        if sv_p:
                            saved_p = 0
                            for idx_u, (orig_p, np_nm, np_ag, np_ph, np_aa, np_ad_str, np_rm, np_rt, np_rg) in enumerate(p_payloads):
                                hip = str(orig_p.get("ip_no")).strip()
                                res_u = api_call({
                                    "action": "update_patient",
                                    "ip_no": hip,
                                    "new_ip_no": hip,
                                    "patient_name": np_nm.strip(),
                                    "age_sex": np_ag.strip(),
                                    "phone": np_ph.strip(),
                                    "address": np_ad_str.strip(),
                                    "aadhar_no": np_aa.strip().replace(" ", ""),
                                    "unit_id": np_rm.strip(),
                                    "doctor_name": orig_p.get("doctor_name", ""),
                                    "daily_rate_snapshot": zint(np_rt),
                                    "reg_fee": zint(np_rg),
                                    "advance_paid": zint(orig_p.get("advance_paid", 0)),
                                    "staff_name": active_staff,
                                }, refresh_cache=(idx_u == len(p_payloads) - 1))
                                if res_u.get("ok"):
                                    saved_p += 1
                            if saved_p:
                                st.session_state.pop("hist_p_edit_ids", None)
                                st.success(f"Updated {saved_p} patient record(s)!")
                                st.rerun()

    with h_tab2:
        active_entries_all = [x for x in entries if str(x.get("entry_type", "")).strip().upper() != "DELETED"]
        st.caption(f"Showing {len(active_entries_all)} preserved ledger entries — Tick checkboxes → click **Edit Selected** to modify & Save")
        if active_entries_all:
            e_rows = []
            for x in reversed(active_entries_all):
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
                })
            df_e = pd.DataFrame(e_rows)
            edited_e = st.data_editor(
                df_e,
                width="stretch",
                hide_index=True,
                disabled=[c for c in df_e.columns if c != "Select"],
                column_config={"Select": st.column_config.CheckboxColumn("Select", default=False)},
                key="hist_e_editor",
            )
            checked_e = edited_e[edited_e["Select"] == True]
            if st.button("✏️ Edit Selected Entries", type="primary", disabled=checked_e.empty, key="btn_hist_e_open_edit"):
                st.session_state["hist_e_edit_ids"] = list(checked_e["entry_id"].astype(str))
                st.rerun()

            hist_e_active = [heid for heid in st.session_state.get("hist_e_edit_ids", []) if any(str(x.get("entry_id")).strip() == heid for x in active_entries_all)]
            if hist_e_active:
                with st.container(border=True):
                    st.markdown("#### ✏️ Edit Selected Entries")
                    with st.form("form_hist_e_edit"):
                        e_payloads = []
                        for heid in hist_e_active:
                            orig_e = next(x for x in active_entries_all if str(x.get("entry_id")).strip() == heid)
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
                        sv_e = eb1.form_submit_button("💾 Save Entry Changes", type="primary", width="stretch")
                        cn_e = eb2.form_submit_button("✖️ Cancel", width="stretch")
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
        st.markdown(f"**Expenses ({len(expenses)}) & Handovers ({len(handovers)})**")
        if expenses:
            st.dataframe(pd.DataFrame(list(reversed(expenses))), width="stretch", hide_index=True)
        st.divider()
        if handovers:
            st.dataframe(pd.DataFrame(list(reversed(handovers))), width="stretch", hide_index=True)

    with h_tab4:
        st.markdown("#### 👨‍⚕️ Referral Doctors List (Add or Remove Doctors)")
        st.caption("Specialty/Degree is placed inside single parentheses only — e.g., `DR PRAVEEN (CHEST.PHY)`.")
        rd_c1, rd_c2 = st.columns([2.2, 1.5])
        with rd_c1:
            st.dataframe(
                pd.DataFrame([{"#": i + 1, "Referral Doctor Name & Specialty": d} for i, d in enumerate(referral_doctors)]),
                width="stretch",
                hide_index=True,
            )
        with rd_c2:
            with st.form("add_ref_dr_master_form"):
                st.markdown("**➕ Add Referral Doctor**")
                new_dr_name_only = st.text_input("Doctor Name *", value="", placeholder="e.g., DR SANTHOSH")
                new_dr_deg_only = st.text_input("Degree / Specialty", value="", placeholder="e.g., CHEST.PHY")
                if st.form_submit_button("➕ Add to List", type="primary", width="stretch"):
                    nm_clean = new_dr_name_only.strip().upper()
                    dg_clean = new_dr_deg_only.strip().upper().strip("()")
                    if not nm_clean:
                        st.warning("Please enter Doctor Name.")
                    else:
                        full_dr_lbl = format_ref_doctor_label(f"{nm_clean} ({dg_clean})" if dg_clean else nm_clean)
                        rem_list = list(st.session_state.get("removed_ref_doctors", []))
                        if full_dr_lbl in rem_list:
                            rem_list.remove(full_dr_lbl)
                            st.session_state["removed_ref_doctors"] = rem_list
                        custom_list = list(st.session_state.get("custom_ref_doctors", []))
                        if full_dr_lbl not in custom_list:
                            custom_list.append(full_dr_lbl)
                            st.session_state["custom_ref_doctors"] = custom_list
                        safe_rk = "REF_DR_" + re.sub(r"[^A-Z0-9]+", "_", full_dr_lbl).strip("_")[:28]
                        api_call({
                            "action": "update_rate",
                            "rate_key": safe_rk,
                            "label": full_dr_lbl,
                            "amount": 0,
                        }, refresh_cache=True)
                        st.success(f"Added **{full_dr_lbl}**!")
                        st.rerun()

            st.markdown("---")
            st.markdown("**🗑️ Remove Referral Doctor**")
            del_dr_sel = st.selectbox("Select Doctor to Remove", ["Select"] + referral_doctors, index=0, key="master_del_ref_dr")
            if st.button("🗑️ Remove Selected Doctor", width="stretch", key="btn_master_del_ref_dr"):
                if del_dr_sel == "Select":
                    st.warning("Select a doctor to remove.")
                else:
                    rem_list = list(st.session_state.get("removed_ref_doctors", []))
                    if del_dr_sel not in rem_list:
                        rem_list.append(del_dr_sel)
                        st.session_state["removed_ref_doctors"] = rem_list
                    custom_list = [d for d in st.session_state.get("custom_ref_doctors", []) if format_ref_doctor_label(d) != del_dr_sel]
                    st.session_state["custom_ref_doctors"] = custom_list
                    st.success(f"Removed **{del_dr_sel}** from active list!")
                    st.rerun()

    with h_zip:
        st.markdown("#### 📦 Patient's All Bills — one ZIP")
        zip_pts = discharged_pts[::-1] + active_pts
        if not zip_pts:
            st.info("No patients yet.")
        else:
            zi = st.selectbox("Select Patient", range(len(zip_pts)), key="zip_pt_sel",
                              format_func=lambda i: f"{zip_pts[i].get('ip_no')} — {zip_pts[i].get('patient_name')} ({zip_pts[i].get('status')})")
            zpt = zip_pts[zi]
            zip_ip = str(zpt.get("ip_no", "")).strip()
            zmeds = _get_patient_discharge_meds(zip_ip)
            if not zmeds:
                st.warning("Discharge medicines ఇంకా పెట్టలేదు. Discharge Medicines పేజీలో పెట్టాక ZIP తయారు చేయండి.")
            if st.button("🛠️ Prepare ZIP", type="primary", key="zip_make"):
                data_z, name_z = _build_complete_patient_zip(
                    zpt, [], zmeds, _get_patient_summary_data(zpt), rate_map, room_map, active_staff)
                st.session_state["ready_zip"] = (zip_ip, name_z, data_z)
            ready = st.session_state.get("ready_zip")
            if ready and ready[0] == zip_ip:
                st.download_button(f"📥 Download {ready[1]}", data=ready[2], file_name=ready[1], mime="application/zip", key="zip_dl")

    with h_tab5:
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

            st.dataframe(pd.DataFrame(rm_display), width="stretch", hide_index=True)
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
                    if st.form_submit_button("💾 Save Room Settings", width="stretch"):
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
                if rk and not str(rk).startswith(("REF_DR_", "DMED_")):
                    seen_keys.add(rk)
                    display_rates.append(r)
            for dr in DEFAULT_COMMON_RATES:
                if dr["rate_key"] not in seen_keys:
                    display_rates.append(dr)

            st.dataframe(pd.DataFrame(display_rates), width="stretch", hide_index=True)
            rt_opts_e = ["Select"] + [f"{r.get('rate_key')} | {r.get('label')} (₹{int(num(r.get('amount')))})" for r in display_rates]
            sel_rt_e = st.selectbox("Select Tariff to Edit", rt_opts_e, index=0, key="edit_rt_sel")
            if sel_rt_e != "Select":
                rkey_e = sel_rt_e.split("|")[0].strip()
                rt_e_obj = next(r for r in display_rates if r.get("rate_key") == rkey_e)
                with st.form(f"edit_rate_cfg_{rkey_e}"):
                    rtc1, rtc2 = st.columns([2, 1])
                    nrt_lbl = rtc1.text_input("Label", value=rt_e_obj.get("label", ""))
                    nrt_amt = rtc2.text_input("Amount (₹)", value=str(int(num(rt_e_obj.get("amount", 0)))))
                    if st.form_submit_button("💾 Save Tariff Rate", width="stretch"):
                        res = api_call({
                            "action": "update_rate", "rate_key": rkey_e, "label": nrt_lbl.strip(), "amount": zint(nrt_amt),
                        }, refresh_cache=True)
                        if res.get("ok"):
                            st.success(f"{rkey_e} rate updated!")
                            st.rerun()
