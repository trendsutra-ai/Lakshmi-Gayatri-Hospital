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
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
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

# Standard date-wise matrix rows matching hospital printed Final Bill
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


def parse_ddmmyyyy(s: str):
    try:
        return datetime.strptime(str(s or "").strip()[:10], "%d-%m-%Y").date()
    except Exception:
        return None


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
    adapter = requests.adapters.HTTPAdapter(pool_connections=10, pool_maxsize=10, max_retries=2)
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
        r = get_http_session().post(url, json=payload, timeout=20)
        res = r.json()
        if res.get("ok") and "data" in res:
            st.session_state["ip_data"] = res["data"]
            st.session_state["ip_last_sync"] = now_ist()
        return res
    except Exception as e:
        return {"ok": False, "error": str(e)}


def load_data(force: bool = False):
    last = st.session_state.get("ip_last_sync")
    stale = last is None or (now_ist() - last).total_seconds() > 45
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
                st.error(f"Sync Error: {res.get('error')}")
    return st.session_state["ip_data"]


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
    if "(a/c)" in raw_cat or "(ac)" in raw_cat:
        return True
    snap_rt = num(pt_obj.get("daily_rate_snapshot", 0))
    if base_room_rate > 0 and snap_rt > base_room_rate:
        return True
    return False


def format_room_display(pt_obj: dict, base_room_rate: float = 0.0) -> str:
    unit_id = str(pt_obj.get("unit_id", "")).strip()
    return f"{unit_id} (A/C)" if is_patient_ac(pt_obj, base_room_rate) else unit_id


def fmt_days(days_val: float) -> str:
    if abs(days_val - round(days_val)) < 1e-6:
        return f"{int(round(days_val))} Day(s)"
    return f"{days_val:g} Day(s)"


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


def is_date_locked(dt_str: str, staff: str) -> bool:
    if staff == "Dr K.V.Ram Kumar":
        return False
    d_clean = str(dt_str or "").strip()
    return any(str(h.get("date", "")).strip() == d_clean for h in handovers)


def calc_stay_days(admit_ddmmyyyy: str, dis_ddmmyyyy: str) -> float:
    d1 = parse_ddmmyyyy(admit_ddmmyyyy)
    d2 = parse_ddmmyyyy(dis_ddmmyyyy)
    if d1 and d2:
        diff = (d2 - d1).days
        return float(max(1, diff))
    return 1.0


def go_to_page(page_name: str):
    st.session_state["nav_page"] = page_name
    st.rerun()


def render_back_bar(current_title: str):
    b1, b2 = st.columns([1.3, 6.7])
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
        # Ignore any soft-deleted rows if still present in sheet
        if str(x.get("entry_type", "")).strip().upper() == "DELETED":
            continue
        if pt_nm_low and str(x.get("patient_name", "")).strip() and str(x.get("patient_name", "")).strip().lower() != pt_nm_low:
            continue
        ed = parse_ddmmyyyy(x.get("date", ""))
        if admit_d_obj and ed and ed < admit_d_obj:
            continue
        out.append(x)
    return out


# ==============================================================================
# DATE-WISE MATRIX & FINANCIAL ENGINE (MATCHING PRINTED FINAL BILL & BREAKUP)
# ==============================================================================
def build_datewise_matrix(
    pt_obj: dict,
    tx_list: list,
    dis_d: str,
    s_days: float,
    d_rate: float,
    rate_map: dict,
    extra_paid_now: float = 0.0,
) -> dict:
    admit_s = str(pt_obj.get("admit_date", "")).strip()
    d1 = parse_ddmmyyyy(admit_s)
    d2 = parse_ddmmyyyy(dis_d) or d1

    date_cols = []
    if d1 and d2 and d2 >= d1:
        span = min((d2 - d1).days + 1, 31)
        for i in range(span):
            date_cols.append((d1 + timedelta(days=i)).strftime("%d-%m-%Y"))
    if not date_cols:
        date_cols = [admit_s or today_ddmmyyyy()]

    # Room / Shift segments (handles AC <-> Non-AC or General <-> Single Room shifts!)
    shift_entries = [x for x in tx_list if str(x.get("entry_type", "")).strip() == "Room Shift"]
    room_by_date = {dt: 0.0 for dt in date_cols}

    if shift_entries:
        # Sort room shifts chronologically and apply active daily rate per date
        sorted_shifts = sorted(shift_entries, key=lambda x: parse_ddmmyyyy(x.get("date", "")) or datetime.min.date())
        # Initial rate from admission snapshot
        cur_rt = d_rate
        shift_map = {}
        for sh in sorted_shifts:
            sdt = str(sh.get("date", "")).strip()
            srt = num(sh.get("rate", 0)) or num(sh.get("amount", 0))
            if sdt and srt > 0:
                shift_map[sdt] = srt
        # Bill days: if stay_days is e.g. 4 for 07..11 (5 calendar columns), bill the stay_days or active dates
        billable_count = max(1, int(round(s_days))) if s_days >= 1 else 1
        for idx, dt in enumerate(date_cols):
            if dt in shift_map:
                cur_rt = shift_map[dt]
            if idx < billable_count:
                room_by_date[dt] = cur_rt if s_days >= 1 else round(cur_rt * s_days)
    else:
        billable_count = max(1, int(round(s_days))) if s_days >= 1 else 1
        for idx, dt in enumerate(date_cols):
            if idx < billable_count:
                room_by_date[dt] = d_rate if s_days >= 1 else round(d_rate * s_days)

    # Also add any explicit "Half Day Room" entries on their specific date
    for x in tx_list:
        if str(x.get("entry_type", "")).strip() == "Half Day Room":
            dt = str(x.get("date", "")).strip()
            if dt not in room_by_date:
                date_cols.append(dt)
                room_by_date[dt] = 0.0
            room_by_date[dt] += num(x.get("amount", 0))

    # Map every charge into matrix row keys by date
    matrix = {rk: {dt: 0.0 for dt in date_cols} for rk, _ in MATRIX_ROWS}

    # Registration Fee on Admit Date
    reg_v = num(pt_obj.get("reg_fee", 0))
    if reg_v > 0:
        matrix["REG_FEE"][date_cols[0]] = reg_v

    # Room Charges per day
    for dt, val in room_by_date.items():
        matrix["ROOM"][dt] = val

    # Default daily doctor/nursing package if configured in Rates_Config, else 0 unless entered
    dr_ram_daily = num(rate_map.get("DR_RAM_DAILY", 0))
    duty_dr_daily = num(rate_map.get("DUTY_DR_DAILY", 0))
    nursing_daily = num(rate_map.get("NURSING_DAILY", 0))
    billable_count = max(1, int(round(s_days))) if s_days >= 1 else 1
    for idx, dt in enumerate(date_cols):
        if idx < billable_count:
            if dr_ram_daily > 0:
                matrix["DR_RAM"][dt] += dr_ram_daily
            if duty_dr_daily > 0:
                matrix["DUTY_DR"][dt] += duty_dr_daily
            if nursing_daily > 0:
                matrix["NURSING"][dt] += nursing_daily

    med_total = 0.0
    med_adv = 0.0
    lab_total = 0.0
    lab_adv = 0.0
    lab_items_detail = []

    non_charge_types = ("Reg Fee", "Advance", "Part Payment", "Final Settlement", "Room Shift", "Half Day Room")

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
        item_adv, _ = parse_adv_bal(x.get("description", ""), amt)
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
        elif "duty" in et_low:
            matrix["DUTY_DR"][dt] += amt
        elif "ram" in et_low or "doctor" in et_low:
            matrix["DR_RAM"][dt] += amt
        else:
            # Nursing / Extra or general hospital charges
            matrix["NURSING"][dt] += amt

    # Keep only rows that have non-zero total (plus standard core rows)
    core_keys = {"REG_FEE", "ROOM", "DR_RAM", "DUTY_DR", "NURSING", "RBS", "ECG"}
    active_rows = []
    for rk, rlabel in MATRIX_ROWS:
        row_sum = sum(matrix[rk].values())
        if row_sum > 0 or rk in core_keys:
            active_rows.append((rk, rlabel, matrix[rk], row_sum))

    col_totals = {dt: sum(r[2][dt] for r in active_rows) for dt in date_cols}
    hosp_total = sum(r[3] for r in active_rows)

    # Advances & Payments
    reg_entries = [x for x in tx_list if str(x.get("entry_type", "")).strip() == "Reg Fee"]
    reg_paid = sum(num(x.get("cash")) + num(x.get("phonepe")) for x in reg_entries) if reg_entries else reg_v

    adv_entries = [x for x in tx_list if str(x.get("entry_type", "")).strip() == "Advance"]
    if adv_entries:
        gen_adv = sum((num(x.get("cash")) + num(x.get("phonepe"))) or num(x.get("amount")) for x in adv_entries)
    else:
        gen_adv = num(pt_obj.get("advance_paid", 0))

    part_paid = sum(
        num(x.get("cash")) + num(x.get("phonepe"))
        for x in tx_list
        if str(x.get("entry_type", "")).strip() not in ("Reg Fee", "Advance")
    )

    hosp_advance = reg_paid + gen_adv + part_paid + extra_paid_now
    hosp_balance = hosp_total - hosp_advance

    med_balance = max(0.0, med_total - med_adv)
    lab_balance = max(0.0, lab_total - lab_adv)

    grand_total = hosp_total + med_total + lab_total
    grand_advance = hosp_advance + med_adv + lab_adv
    grand_balance = grand_total - grand_advance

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
        "grand_total": grand_total,
        "grand_advance": grand_advance,
        "grand_balance": grand_balance,
        "shift_entries": shift_entries,
    }


# ==============================================================================
# PRINTABLE HTML TEMPLATES (FINAL BILL + BREAK UP BILL + ADVANCE RECEIPT)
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
    is_provisional: bool = False,
    base_room_rate: float = 0.0,
    auth_staff: str = "",
) -> str:
    room_disp = format_room_display(pt_obj, base_room_rate)
    date_cols = mx["date_cols"]
    # Pad at least 5 columns like printed sheet for visual balance
    display_cols = list(date_cols)
    while len(display_cols) < 5:
        display_cols.append("")

    th_dates = "".join(f"<th class='c'>{fmt_short_dot(dt) if dt else '&nbsp;'}</th>" for dt in display_cols)

    body_rows = ""
    for _, rlabel, dmap, rsum in mx["active_rows"]:
        tds = ""
        for dt in display_cols:
            if dt and dmap.get(dt, 0) > 0:
                tds += f"<td class='c'>{int(round(dmap[dt])):,}</td>"
            else:
                tds += "<td class='c'>&nbsp;</td>"
        rsum_str = f"{int(round(rsum)):,}" if rsum > 0 else "0"
        body_rows += f"<tr><td><strong>{rlabel}</strong></td>{tds}<td class='r'><strong>{rsum_str}</strong></td></tr>"

    col_tot_tds = "".join(
        f"<th class='c'>{int(round(mx['col_totals'][dt])):,}</th>" if dt else "<th class='c'>&nbsp;</th>"
        for dt in display_cols
    )
    hosp_tot_v = int(round(mx["hosp_total"]))
    hosp_adv_v = int(round(mx["hosp_advance"]))
    disc_v = int(round(max(0.0, disc_a)))
    hosp_net_v = max(0, hosp_tot_v - disc_v)
    hosp_bal_v = hosp_net_v - hosp_adv_v

    med_tot_v = int(round(mx["med_total"]))
    med_adv_v = int(round(mx["med_adv"]))
    med_bal_v = int(round(mx["med_balance"]))

    lab_tot_v = int(round(mx["lab_total"]))
    lab_adv_v = int(round(mx["lab_adv"]))
    lab_bal_v = int(round(mx["lab_balance"]))

    grand_tot_v = hosp_net_v + med_tot_v + lab_tot_v
    grand_bal_v = hosp_bal_v + med_bal_v + lab_bal_v
    col_span_mid = len(display_cols)

    disc_tr = ""
    if disc_v > 0:
        disc_tr = f"<tr><td><strong>DOCTOR DISCOUNT</strong></td><td colspan='{col_span_mid}'></td><td class='r'><strong>- {disc_v:,}</strong></td></tr>"

    title_badge = "ESTIMATE / RUNNING FINAL BILL" if is_provisional else "FINAL BILL"
    now_str = now_ist()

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
        <th style="width:30%;">DATE</th>
        {th_dates}
        <th class="r" style="width:12%;">TOTAL</th>
      </tr>
      {body_rows}
      <tr>
        <th>TOTAL</th>
        {col_tot_tds}
        <th class="r">{hosp_tot_v:,}</th>
      </tr>
      {disc_tr}
      <tr>
        <td><strong>HOSPITAL TOTAL AMOUNT</strong></td>
        <td colspan="{col_span_mid}" rowspan="3" style="vertical-align:middle;text-align:center;font-size:11.5px;color:#334155;">
          {amount_to_words_inr(grand_tot_v)}
        </td>
        <td class="r"><strong>{hosp_net_v:,}</strong></td>
      </tr>
      <tr>
        <td><strong>ADVANCE AMOUNT</strong></td>
        <td class="r"><strong>{hosp_adv_v:,}</strong></td>
      </tr>
      <tr>
        <td><strong>BALANCE AMOUNT</strong></td>
        <td class="r"><strong>{hosp_bal_v:,}</strong></td>
      </tr>

      <tr>
        <td><strong>MEDICINE TOTAL AMOUNT</strong></td>
        <td colspan="{col_span_mid}" rowspan="3"></td>
        <td class="r"><strong>{med_tot_v:,}</strong></td>
      </tr>
      <tr>
        <td><strong>ADVANCE AMOUNT</strong></td>
        <td class="r"><strong>{med_adv_v:,}</strong></td>
      </tr>
      <tr>
        <td><strong>BALANCE AMOUNT</strong></td>
        <td class="r"><strong>{med_bal_v:,}</strong></td>
      </tr>

      <tr>
        <td><strong>LAB TOTAL AMOUNT</strong></td>
        <td colspan="{col_span_mid}" rowspan="3"></td>
        <td class="r"><strong>{lab_tot_v:,}</strong></td>
      </tr>
      <tr>
        <td><strong>ADVANCE AMOUNT</strong></td>
        <td class="r"><strong>{lab_adv_v:,}</strong></td>
      </tr>
      <tr>
        <td><strong>BALANCE AMOUNT</strong></td>
        <td class="r"><strong>{lab_bal_v:,}</strong></td>
      </tr>

      <tr>
        <th colspan="{col_span_mid + 1}">TOTAL AMOUNT : (HOSPITAL, MEDICINE, LAB)</th>
        <th class="r">{grand_tot_v:,}</th>
      </tr>
      <tr>
        <th colspan="{col_span_mid + 1}">TOTAL BALANCE AMOUNT : (HOSPITAL, MEDICINE, LAB)</th>
        <th class="r">{grand_bal_v:,}</th>
      </tr>
      <tr>
        <td><strong>HOSPITAL AMOUNT</strong></td>
        <td colspan="{col_span_mid}" rowspan="4" style="vertical-align:bottom;text-align:center;padding-bottom:8px;">
          <strong>AUTHORIZED</strong><br/>{str(auth_staff or 'K.SHARON').upper()}
        </td>
        <td class="r">{hosp_net_v:,}</td>
      </tr>
      <tr>
        <td><strong>MEDICINE AMOUNT</strong></td>
        <td class="r">{med_tot_v:,}</td>
      </tr>
      <tr>
        <td><strong>LAB AMOUNT</strong></td>
        <td class="r">{lab_tot_v:,}</td>
      </tr>
      <tr>
        <th>TOTAL BALANCE AMOUNT</th>
        <th class="r">{grand_bal_v:,}</th>
      </tr>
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
        if not str(label).strip() and num(amt) <= 0:
            continue
        v = num(amt)
        grand_tot += v
        rows_html += (
            f"<tr>"
            f"<td style='padding:8px 10px;'><strong>{str(label).upper()}</strong></td>"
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


def render_print_html(title: str, body_html: str, logo_b64: str, show_footer_sig: bool = False):
    logo_tag = (
        f'<img src="data:image/png;base64,{logo_b64}" style="width:70px;height:70px;object-fit:contain;" />'
        if logo_b64
        else '<div style="width:64px;height:64px;border:2px solid #0b3d91;border-radius:50%;display:flex;align-items:center;justify-content:center;font-weight:800;color:#d32f2f;font-size:20px;">LG</div>'
    )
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
      .sheet {{ border: 1.5px solid #111827; padding: 14px 16px; max-width: 820px; margin: auto; background: #fff; }}
      .hdr {{ display: flex; align-items: center; justify-content: center; text-align: center; gap: 14px; border-bottom: 1.5px solid #111827; padding-bottom: 8px; margin-bottom: 8px; }}
      .hdr-title {{ font-size: 22px; font-weight: 800; color: #111827; letter-spacing: 0.4px; }}
      .hdr-sub {{ font-size: 11.5px; color: #1f2937; margin-top: 2px; line-height: 1.35; }}
      .doc-badge {{ text-align: center; font-weight: 800; font-size: 15px; border: 1px solid #111827; padding: 5px; margin-bottom: 8px; letter-spacing: 0.5px; }}
      table {{ width: 100%; border-collapse: collapse; font-size: 12px; margin-top: 6px; }}
      th, td {{ border: 1px solid #111827; padding: 4px 6px; text-align: left; color: #111827; }}
      th {{ background: #f1f5f9; font-weight: 700; }}
      .meta-tbl td {{ border: none; padding: 3px 4px; font-size: 12px; }}
      .meta-tbl {{ border: 1px solid #111827; margin-bottom: 8px; }}
      .r {{ text-align: right; }}
      .c {{ text-align: center; }}
      .sig {{ display: flex; justify-content: space-between; margin-top: 32px; font-size: 12.5px; font-weight: 700; }}
      @media print {{ .no-print {{ display: none !important; }} body {{ padding: 0; }} .sheet {{ border: none; }} }}
    </style>
    </head>
    <body>
      <div class="no-print">
        <span style="font-size:12.5px;font-weight:700;color:#1e3a8a;">🖨️ {title}</span>
        <button class="print-btn" onclick="window.print()">Print Now</button>
      </div>
      <div class="sheet">
        <div class="hdr">
          {logo_tag}
          <div>
            <div class="hdr-title">{HOSPITAL_NAME}</div>
            <div class="hdr-sub">{HOSPITAL_ADDRESS}<br/><strong>{HOSPITAL_CONTACT}</strong></div>
          </div>
        </div>
        {body_html}
        {sig_html}
      </div>
    </body>
    </html>
    """
    components.html(html, height=660, scrolling=True)


# ==============================================================================
# EXCEL (.XLSX) & MS WORD (.DOCX) FILE GENERATORS FOR LOCAL PATIENT FOLDERS
# ==============================================================================
def generate_final_bill_excel(
    pt_obj: dict,
    mx: dict,
    dis_d: str,
    disc_a: float = 0.0,
    auth_staff: str = "K.SHARON",
) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Final_Bill"

    thin = Side(border_style="thin", color="000000")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill("solid", fgColor="D9E1F2")
    tot_fill = PatternFill("solid", fgColor="F2F2F2")
    f_title = Font(name="Calibri", size=14, bold=True)
    f_sub = Font(name="Calibri", size=11, bold=True)
    f_bold = Font(name="Calibri", size=10, bold=True)
    f_reg = Font(name="Calibri", size=10, bold=False)

    date_cols = list(mx["date_cols"])
    while len(date_cols) < 5:
        date_cols.append("")
    last_col_idx = len(date_cols) + 2  # Col 1 = Label, Cols 2..N+1 = Dates, Col N+2 = TOTAL

    # Row 1: Hospital Name
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col_idx)
    ws.cell(1, 1, HOSPITAL_NAME).font = f_title
    ws.cell(1, 1).alignment = Alignment(horizontal="center", vertical="center")

    # Row 2: FINAL BILL
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col_idx)
    ws.cell(2, 1, "FINAL BILL").font = f_sub
    ws.cell(2, 1).alignment = Alignment(horizontal="center", vertical="center")

    # Row 3 & 4: Patient Metadata
    ws.cell(3, 1, f"NAME: {str(pt_obj.get('patient_name', '')).upper()}").font = f_bold
    ws.cell(3, 3, f"AGE/SEX: {str(pt_obj.get('age_sex', '')).upper()}").font = f_bold
    ws.cell(3, last_col_idx - 1, f"IPNO: {pt_obj.get('ip_no', '')}").font = f_bold

    ws.cell(4, 1, f"DATE OF ADMISSION: {fmt_ordinal_date(pt_obj.get('admit_date', ''))}").font = f_bold
    ws.cell(4, 3, f"ROOM NO: {pt_obj.get('unit_id', '')}").font = f_bold
    ws.cell(4, last_col_idx - 1, f"DATE OF DISCHARGE: {fmt_ordinal_date(dis_d)}").font = f_bold

    # Row 6: Table Header
    r_idx = 6
    ws.cell(r_idx, 1, "DATE").font = f_bold
    ws.cell(r_idx, 1).fill = hdr_fill
    for i, dt in enumerate(date_cols):
        c = ws.cell(r_idx, i + 2, fmt_short_dot(dt) if dt else "")
        c.font = f_bold
        c.fill = hdr_fill
        c.alignment = Alignment(horizontal="center")
    c_tot = ws.cell(r_idx, last_col_idx, "TOTAL")
    c_tot.font = f_bold
    c_tot.fill = hdr_fill
    c_tot.alignment = Alignment(horizontal="right")
    for col_i in range(1, last_col_idx + 1):
        ws.cell(r_idx, col_i).border = border_all

    # Matrix Rows
    for _, rlabel, dmap, rsum in mx["active_rows"]:
        r_idx += 1
        ws.cell(r_idx, 1, rlabel).font = f_bold
        for i, dt in enumerate(date_cols):
            val = round(dmap.get(dt, 0)) if dt else None
            cell = ws.cell(r_idx, i + 2, val if (val and val > 0) else None)
            cell.font = f_reg
            cell.alignment = Alignment(horizontal="center")
            if val and val > 0:
                cell.number_format = "#,##0"
        c_end = ws.cell(r_idx, last_col_idx, round(rsum))
        c_end.font = f_bold
        c_end.number_format = "#,##0"
        for col_i in range(1, last_col_idx + 1):
            ws.cell(r_idx, col_i).border = border_all

    # Column Totals Row
    r_idx += 1
    ws.cell(r_idx, 1, "TOTAL").font = f_bold
    ws.cell(r_idx, 1).fill = tot_fill
    for i, dt in enumerate(date_cols):
        c = ws.cell(r_idx, i + 2, round(mx["col_totals"][dt]) if dt else None)
        c.font = f_bold
        c.fill = tot_fill
        c.alignment = Alignment(horizontal="center")
        if dt:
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
    hosp_bal_v = hosp_net_v - hosp_adv_v

    med_tot_v = round(mx["med_total"])
    med_adv_v = round(mx["med_adv"])
    med_bal_v = round(mx["med_balance"])

    lab_tot_v = round(mx["lab_total"])
    lab_adv_v = round(mx["lab_adv"])
    lab_bal_v = round(mx["lab_balance"])

    grand_tot_v = hosp_net_v + med_tot_v + lab_tot_v
    grand_bal_v = hosp_bal_v + med_bal_v + lab_bal_v

    summary_blocks = [
        ("HOSPITAL TOTAL AMOUNT", hosp_net_v),
        ("ADVANCE AMOUNT", hosp_adv_v),
        ("BALANCE AMOUNT", hosp_bal_v),
        ("MEDICINE TOTAL AMOUNT", med_tot_v),
        ("MEDICINE ADVANCE AMOUNT", med_adv_v),
        ("MEDICINE BALANCE AMOUNT", med_bal_v),
        ("LAB TOTAL AMOUNT", lab_tot_v),
        ("LAB ADVANCE AMOUNT", lab_adv_v),
        ("LAB BALANCE AMOUNT", lab_bal_v),
        ("TOTAL AMOUNT : (HOSPITAL, MEDICINE, LAB)", grand_tot_v),
        ("TOTAL BALANCE AMOUNT : (HOSPITAL, MEDICINE, LAB)", grand_bal_v),
        ("HOSPITAL AMOUNT", hosp_net_v),
        ("MEDICINE AMOUNT", med_tot_v),
        ("LAB AMOUNT", lab_tot_v),
        ("TOTAL BALANCE AMOUNT", grand_bal_v),
    ]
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
    ws.cell(r_idx, last_col_idx - 1, f"AUTHORIZED: {str(auth_staff).upper()}").font = f_bold

    ws.column_dimensions["A"].width = 34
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

    # Header
    p_hdr = doc.add_paragraph()
    p_hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_h = p_hdr.add_run(HOSPITAL_NAME + "\n")
    r_h.bold = True
    r_h.font.size = Pt(18)
    r_h.font.color.rgb = RGBColor(11, 61, 145)
    r_sub = p_hdr.add_run(f"{HOSPITAL_ADDRESS}\n{HOSPITAL_CONTACT}")
    r_sub.font.size = Pt(10)
    # Patient Info
    p_meta = doc.add_paragraph()
    p_meta.paragraph_format.space_before = Pt(8)
    # Patient Info
    p_meta = doc.add_paragraph()
    p_meta.paragraph_format.space_before = Pt(8)
    r_m1 = p_meta.add_run(
        f"NAME: {str(pt_obj.get('patient_name', '')).upper()}        "
        f"AGE: {str(pt_obj.get('age_sex', '')).upper()}        "
        f"IP NO: {pt_obj.get('ip_no', '')}\n"
        f"DOA: {pt_obj.get('admit_date', '')}        "
        f"DOD: {pt_obj.get('discharge_date', '')}        "
        f"ROOM: {pt_obj.get('unit_id', '')}"
    )
    r_m1.bold = True
    r_m1.font.size = Pt(10.5)

    # Title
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

    valid_rows = [(str(lbl).strip().upper(), num(amt)) for lbl, amt in breakup_items if str(lbl).strip() or num(amt) > 0]
    tbl = doc.add_table(rows=len(valid_rows) + 2, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = "Table Grid"

    grand_tot = 0.0
    for idx, (lbl, v) in enumerate(valid_rows):
        grand_tot += v
        row = tbl.rows[idx]
        row.cells[0].width = Inches(5.0)
        row.cells[1].width = Inches(1.8)
        p0 = row.cells[0].paragraphs[0]
        p0.add_run(lbl).bold = True
        p1 = row.cells[1].paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p1.add_run(f"{v:,.2f}").bold = True

    # Total row
    r_tot = tbl.rows[len(valid_rows)]
    r_tot.cells[0].paragraphs[0].add_run("TOTAL AMOUNT").bold = True
    pt_r = r_tot.cells[1].paragraphs[0]
    pt_r.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pt_r.add_run(f"{grand_tot:,.2f}").bold = True

    # Words row
    r_w = tbl.rows[len(valid_rows) + 1]
    merged = r_w.cells[0].merge(r_w.cells[1])
    pw = merged.paragraphs[0]
    pw.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pw.add_run(amount_to_words_inr(grand_tot)).bold = True

    # Doctor Sign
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
        padding-top: 1.6rem !important;
        padding-bottom: 1.5rem !important;
        max-width: 1300px;
      }
      .hosp-banner {
        display: flex; align-items: center; justify-content: center; text-align: center; gap: 20px;
        background: linear-gradient(90deg, #0f172a 0%, #1e3a8a 50%, #0f172a 100%);
        border: 2px solid #3b82f6; border-radius: 12px;
        padding: 14px 22px; margin: 2px auto 12px auto; box-shadow: 0 4px 14px rgba(15,23,42,0.35);
      }
      .hosp-name { font-size: 30px; font-weight: 900; color: #ffffff !important; margin: 0; line-height: 1.2; }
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
    f'<img src="data:image/png;base64,{logo_b64}" style="width:76px;height:76px;object-fit:contain;background:#fff;border-radius:50%;padding:3px;flex-shrink:0;" />'
    if logo_b64
    else '<div style="width:70px;height:70px;border:2.5px solid #60a5fa;border-radius:50%;background:#fff;display:flex;align-items:center;justify-content:center;font-weight:900;color:#dc2626;font-size:22px;flex-shrink:0;">LG</div>'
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
        load_data(force=True)
        st.rerun()
with top4:
    st.markdown("<div style='height:27px'></div>", unsafe_allow_html=True)
    if st.button("🚪 Logout", use_container_width=True):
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
rooms = data.get("rooms", [])
rates = data.get("rates", [])
patients = data.get("patients", [])
entries = data.get("entries", [])
expenses = data.get("expenses", [])
handovers = data.get("handovers", [])

rate_map = {r.get("rate_key"): num(r.get("amount")) for r in rates}
room_rate_map = {get_room_no(r): num(r.get("daily_rate", 0)) for r in rooms}
admitted_pts = [p for p in patients if str(p.get("status", "")).strip() == "Admitted"]
cur_page = st.session_state["nav_page"]

# ==============================================================================
# PAGE 1: HOME — IP SEARCH BAR + LIVE PATIENT BALANCE + ROOMS + NEW ADMISSION
# ==============================================================================
if cur_page == "🏠 Home":
    # --- LIVE IP SEARCH BAR ON HOME SCREEN ---
    st.subheader("🔍 Search Patient by IP Number / Name (Live Status & Balance)")
    s_col1, s_col2 = st.columns([2.2, 3.8])
    ip_search_q = s_col1.text_input(
        "Enter IP Number or Patient Name",
        value="",
        placeholder="e.g., 573/26 or Chiranjeevi",
        key="home_ip_search",
    ).strip()

    if ip_search_q:
        matched_pts = [
            p for p in reversed(patients)
            if ip_search_q.lower() in str(p.get("ip_no", "")).lower()
            or ip_search_q.lower() in str(p.get("patient_name", "")).lower()
        ]
        if not matched_pts:
            st.warning(f"No patient found matching '{ip_search_q}'.")
        else:
            sel_s_lbl = s_col2.selectbox(
                "Matching Patient Records",
                [f"{p['ip_no']} — {p['patient_name']} ({p['status']} | Room {p['unit_id']})" for p in matched_pts],
                key="home_search_pick",
            )
            picked_ip = sel_s_lbl.split("—")[0].strip()
            picked_pt = next(p for p in matched_pts if str(p.get("ip_no", "")).strip() == picked_ip)
            p_tx = get_patient_entries(picked_ip, picked_pt, entries)
            dis_ref = picked_pt.get("discharge_date") or today_ddmmyyyy()
            s_days = calc_stay_days(picked_pt.get("admit_date", ""), dis_ref)
            d_rt = num(picked_pt.get("daily_rate_snapshot", 0))
            mx_live = build_datewise_matrix(picked_pt, p_tx, dis_ref, s_days, d_rt, rate_map)

            m1, m2, m3, m4, m5 = st.columns(5)
            m1.metric("Hospital Total", f"₹{int(round(mx_live['hosp_total'])):,}")
            m2.metric("Medicine Total", f"₹{int(round(mx_live['med_total'])):,}")
            m3.metric("Lab Total", f"₹{int(round(mx_live['lab_total'])):,}")
            m4.metric("Total Paid / Advance", f"₹{int(round(mx_live['grand_advance'])):,}")
            m5.metric("Net Balance Due", f"₹{int(round(mx_live['grand_balance'])):,}")

            with st.expander(f"📄 Live Final Bill Preview — {picked_ip} ({picked_pt['patient_name']})", expanded=True):
                live_html = build_final_bill_html(
                    pt_obj=picked_pt,
                    mx=mx_live,
                    dis_d=dis_ref,
                    disc_a=num(picked_pt.get("discount", 0)),
                    is_provisional=(str(picked_pt.get("status", "")).strip() == "Admitted"),
                    base_room_rate=room_rate_map.get(str(picked_pt.get("unit_id", "")).strip(), 0.0),
                    auth_staff=active_staff,
                )
                render_print_html(f"Patient Statement — {picked_ip}", live_html, logo_b64)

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
                ac_tag = " | A/C" if is_patient_ac(pt_match, float(rt)) else ""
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

    st.divider()
    st.subheader("➕ New IP Admission")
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
        custom_ip_no = a0.text_input("IP Number *", value="", placeholder="e.g., 574/26")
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

        ac_col, c1, c2, c3, c4 = st.columns([1.25, 1.1, 1.2, 1.2, 1.25])
        single_ac_req = ac_col.checkbox("AC Room (+₹500/day)", value=False)
        reg_amt = c1.text_input("Reg Fee (₹)", value="", placeholder=str(int(rate_map.get("REG_FEE", 200))))
        adv_cash = c2.text_input("Advance Cash (₹)", value="", placeholder="0")
        adv_phonepe = c3.text_input("Advance PhonePe (₹)", value="", placeholder="0")
        override_rate = c4.text_input("Custom Room Rate/Day (₹)", value="", placeholder="0")

        if st.form_submit_button("✅ Save Admission", use_container_width=True):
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
                is_single = "single" in str(rm_obj.get("category", "")).lower()
                c_rt = zint(override_rate)
                ac_selected = bool(single_ac_req and is_single)
                if c_rt == 0 and base_rt > 0:
                    c_rt = base_rt + (500 if ac_selected else 0)
                r_fee = zint(reg_amt) if str(reg_amt).strip() else int(rate_map.get("REG_FEE", 200))
                a_cash = zint(adv_cash)
                a_pp = zint(adv_phonepe)
                chosen_reg_mode = "PhonePe" if reg_mode == "PhonePe" else "Cash"
                room_cat_tag = "Single (A/C)" if ac_selected else clean_category(rm_obj.get("category", ""))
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
                    "reg_cash": r_fee if chosen_reg_mode == "Cash" else 0,
                    "reg_phonepe": r_fee if chosen_reg_mode == "PhonePe" else 0,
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

# ==============================================================================
# PAGE 2: DAILY CHARGES, AUTO-BALANCE & ROOM / AC SHIFTING
# ==============================================================================
elif cur_page == "💉 Daily Charges & Room Shift":
    render_back_bar("💉 Daily Charges, Advance & Room / AC Shift")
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

            # --- ROOM / AC SHIFTING PANEL (General <-> Single Room / AC <-> Non-AC) ---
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
                sh_ac = sh3.checkbox("A/C (+₹500/day)", value=False, key="sh_ac")
                new_rm_no = sh_rm_lbl.split("|")[0].strip()
                new_rm_obj = next((r for r in rooms if get_room_no(r) == new_rm_no), {})
                calc_sh_rate = int(num(new_rm_obj.get("daily_rate", 0))) + (500 if sh_ac else 0)
                sh_rate_in = sh4.text_input("New Daily Rate (₹)", value=str(calc_sh_rate), key=f"sh_rt_{new_rm_no}_{sh_ac}")

                if st.button("✅ Confirm Room / Tariff Shift", use_container_width=True, key="btn_room_shift"):
                    final_sh_rate = zint(sh_rate_in) or calc_sh_rate
                    sh_cat = f"{clean_category(new_rm_obj.get('category'))}{' (A/C)' if sh_ac else ''}"
                    sh_eid = make_ip_entry_id(cur_pt["ip_no"], entries, 0)
                    # 1. Log Room Shift entry so Final Bill calculates exact day-by-day tariff automatically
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
                    # 2. Update Patient active room & snapshot rate (Apps Script also frees old bed if unit_id changed)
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
                        "is_ac": sh_ac,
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
                "Medicine",
                "Oxygen",
                "Nebulization",
                "Blood Transfusion",
                "ECG",
                "OT Charge",
                "RBS",
                "Lab / Scan",
                "Referral Dr",
                "Duty Doctor",
                "Dr. Ram Kumar MD",
                "Half Day Room",
                "Nursing / Extra",
                "Advance",
            ]

            st.markdown("#### Select Charges / Tests")
            chk_cols = st.columns(4)
            selected_types = []
            for i, chg in enumerate(charge_options):
                if chk_cols[i % 4].checkbox(chg, key=f"chk_chg_{chg}"):
                    selected_types.append(chg)

            entry_fk = st.session_state.get("entry_form_seq", 0)
            e_dt = st.date_input("Entry Date", value=now_ist().date(), format="DD-MM-YYYY", key=f"edt_{entry_fk}")

            # Live auto-calculating rows outside st.form so Balance updates immediately as you type!
            per_charge_rows = []
            total_cash_auto = 0
            total_pp_auto = 0

            if not selected_types:
                st.caption("Tick one or more charges/tests above to enter details.")
            else:
                for chg in selected_types:
                    st.markdown(f"**{chg}**")
                    if chg == "Advance":
                        a1, a2, a3, a4 = st.columns([1.1, 1.1, 1.1, 2.2])
                        adv_c_s = a1.text_input("Cash Advance (₹)", value="", placeholder="0", key=f"advc_{entry_fk}_{chg}")
                        adv_p_s = a2.text_input("PhonePe Advance (₹)", value="", placeholder="0", key=f"advp_{entry_fk}_{chg}")
                        adv_tot_v = zint(adv_c_s) + zint(adv_p_s)
                        a3.text_input("Total Advance (Auto)", value=str(adv_tot_v), disabled=True, key=f"advt_{entry_fk}_{chg}")
                        c_note = a4.text_input("Advance Notes", value="", placeholder="Hospital / Medicine / Lab Advance", key=f"n_{entry_fk}_{chg}")
                        total_cash_auto += zint(adv_c_s)
                        total_pp_auto += zint(adv_p_s)
                        per_charge_rows.append((chg, adv_tot_v, zint(adv_c_s), zint(adv_p_s), 0, c_note.strip()))
                    else:
                        r1, r2, r3, r4, r5 = st.columns([1.0, 1.0, 1.0, 1.0, 1.8])
                        c_tot_s = r1.text_input("Total Amount (₹)", value="", placeholder="0", key=f"tot_{entry_fk}_{chg}")
                        c_cash_s = r2.text_input("Cash Paid (₹)", value="", placeholder="0", key=f"cash_{entry_fk}_{chg}")
                        c_pp_s = r3.text_input("PhonePe Paid (₹)", value="", placeholder="0", key=f"pp_{entry_fk}_{chg}")
                        tot_v = zint(c_tot_s)
                        adv_v = zint(c_cash_s) + zint(c_pp_s)
                        bal_v = max(0, tot_v - adv_v)
                        # Automatic Balance box!
                        r4.text_input("Balance (Auto ₹)", value=str(bal_v), disabled=True, key=f"bal_{entry_fk}_{chg}")
                        c_note = r5.text_input("Details / Notes", value="", placeholder=f"Enter {chg} details", key=f"n_{entry_fk}_{chg}")
                        total_cash_auto += zint(c_cash_s)
                        total_pp_auto += zint(c_pp_s)
                        per_charge_rows.append((chg, tot_v, zint(c_cash_s), zint(c_pp_s), bal_v, c_note.strip()))

                st.info(
                    f"**Auto Payment Summary:** Total Cash = **₹{total_cash_auto:,}** | "
                    f"Total PhonePe = **₹{total_pp_auto:,}** | Total Collected Now = **₹{total_cash_auto + total_pp_auto:,}**"
                )

                if st.button("💾 Save Charges", type="primary", use_container_width=True, key=f"save_chg_btn_{entry_fk}"):
                    saved_count = 0
                    total_bill_saved = 0
                    last_err = ""

                    for idx, (chg, tot_v, cash_v, pp_v, bal_v, c_note) in enumerate(per_charge_rows):
                        adv_v = cash_v + pp_v
                        is_adv = chg == "Advance"
                        bill_amt = 0 if is_adv else tot_v
                        custom_eid = make_ip_entry_id(cur_pt["ip_no"], entries, idx)
                        note_full = c_note or chg
                        if not is_adv and (adv_v > 0 or bal_v > 0):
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
                                "entry_type": chg,
                                "description": note_full,
                                "unit_basis": "Fixed",
                                "qty_val": 1,
                                "rate": bill_amt,
                                "amount": bill_amt,
                                "cash": cash_v,
                                "phonepe": pp_v,
                                "staff_name": active_staff,
                            },
                            refresh_cache=(idx == len(per_charge_rows) - 1),
                        )
                        if res.get("ok"):
                            saved_count += 1
                            total_bill_saved += bill_amt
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

            # Automatic Advance Receipt Print Box
            if st.session_state.get("p2_adv_slip", {}).get("ip_no") == sel_ip:
                p2_s = st.session_state["p2_adv_slip"]
                render_print_html(f"Advance Receipt — {p2_s['ip_no']}", build_advance_receipt_html(p2_s), logo_b64)

            with st.expander(f"📋 View / Edit Current Ledger for {cur_pt['ip_no']} — {cur_pt['patient_name']}", expanded=True):
                pt_entries = get_patient_entries(sel_ip, cur_pt, entries)
                if pt_entries:
                    led_rows = []
                    for x in pt_entries:
                        tot_v = int(round(num(x.get("amount", 0))))
                        et = str(x.get("entry_type", "")).strip()
                        if et in ("Reg Fee", "Advance", "Part Payment", "Final Settlement"):
                            paid_v = int(round(num(x.get("cash", 0)) + num(x.get("phonepe", 0)))) or tot_v
                            adv_v = paid_v
                            bal_v = 0
                        else:
                            a_parsed, b_parsed = parse_adv_bal(x.get("description", ""), float(tot_v))
                            adv_v = int(round(a_parsed))
                            bal_v = int(round(b_parsed))
                        clean_d = re.sub(r"\s*\[Adv:[^\]]*\]", "", str(x.get("description", "")).strip()).strip()
                        led_rows.append({
                            "Entry ID": x.get("entry_id", ""),
                            "Date": x.get("date", ""),
                            "Type": et,
                            "Details": clean_d,
                            "Total (₹)": tot_v,
                            "Advance (₹)": adv_v,
                            "Balance (₹)": bal_v,
                            "Cash (₹)": int(round(num(x.get("cash", 0)))),
                            "PhonePe (₹)": int(round(num(x.get("phonepe", 0)))),
                            "Staff": x.get("staff_name", ""),
                        })
                    st.dataframe(pd.DataFrame(led_rows), use_container_width=True, hide_index=True)

                    adv_led_list = [x for x in pt_entries if str(x.get("entry_type", "")).strip() == "Advance"]
                    if adv_led_list:
                        st.markdown("##### 🧾 Print Any Advance Receipt Slip")
                        adv_slip_opts = ["Select"] + [
                            f"{x['entry_id']} | {x['date']} | ₹{int(round((num(x.get('cash', 0)) + num(x.get('phonepe', 0))) or num(x.get('amount', 0)))):,}"
                            for x in reversed(adv_led_list)
                        ]
                        sel_adv_p = st.selectbox("Select Advance Entry", adv_slip_opts, index=0, key="p2_adv_print_sel")
                        if sel_adv_p != "Select":
                            aeid = sel_adv_p.split("|")[0].strip()
                            aobj = next(x for x in adv_led_list if x["entry_id"] == aeid)
                            ac_v = num(aobj.get("cash", 0))
                            ap_v = num(aobj.get("phonepe", 0))
                            at_v = (ac_v + ap_v) or num(aobj.get("amount", 0))
                            slip_obj = {
                                "entry_id": aeid,
                                "date": aobj.get("date", ""),
                                "ip_no": cur_pt["ip_no"],
                                "unit_id": cur_pt["unit_id"],
                                "patient_name": cur_pt["patient_name"],
                                "cash": ac_v if (ac_v + ap_v) > 0 else at_v,
                                "phonepe": ap_v,
                                "total": at_v,
                                "notes": aobj.get("description", "Hospital Advance"),
                            }
                            render_print_html(f"Advance Receipt — {aeid}", build_advance_receipt_html(slip_obj), logo_b64)
                else:
                    st.caption("No entries yet for this patient.")

# ==============================================================================
# PAGE 3: FINAL BILL (EXCEL DOWNLOAD) & HOSPITAL BREAK-UP BILL (WORD .DOCX)
# ==============================================================================
elif cur_page == "🧾 Final Bill & Break-Up Bill":
    render_back_bar("🧾 Final Bill (Excel) & Hospital Break-Up Bill (Word)")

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
            st.caption(f"📁 Recommended Local Patient Folder Name: **`{folder_hint}`**")

            b_tab1, b_tab2, b_tab3 = st.tabs([
                "📊 1. Final Bill (Date-Wise Matrix & Excel)",
                "📝 2. Hospital Break-Up Bill (Auto-Linked & MS Word)",
                "🏁 3. Discharge & Bed Release",
            ])

            default_dis = parse_ddmmyyyy(b_pt.get("discharge_date", "")) or now_ist().date()
            dis_dt_in = st.date_input("Bill / Discharge Date", value=default_dis, format="DD-MM-YYYY", key="fb_dis_dt")
            dis_dt_str = fmt_ddmmyyyy(dis_dt_in)
            auto_days = calc_stay_days(b_pt.get("admit_date", ""), dis_dt_str)
            stay_days_str = st.text_input(
                "Room Days (use 0.5 for half day)",
                value=str(int(auto_days) if auto_days.is_integer() else auto_days),
                key="fb_days",
            )
            stay_days = max(0.5, zfloat(stay_days_str, 1.0))
            daily_rt = num(b_pt.get("daily_rate_snapshot", 0))
            base_rm_rt = room_rate_map.get(str(b_pt.get("unit_id", "")).strip(), 0.0)
            b_tx = get_patient_entries(b_ip, b_pt, entries)

            mx = build_datewise_matrix(
                pt_obj=b_pt,
                tx_list=b_tx,
                dis_d=dis_dt_str,
                s_days=stay_days,
                d_rate=daily_rt,
                rate_map=rate_map,
            )

            # --- TAB 1: FINAL BILL (PRINT + EXCEL .XLSX DOWNLOAD) ---
            with b_tab1:
                disc_in = st.text_input("Doctor Discount on Hospital Bill (₹)", value=str(int(num(b_pt.get("discount", 0)))), key="fb_disc")
                disc_v = zint(disc_in)
                hosp_net = max(0.0, mx["hosp_total"] - disc_v)

                dl_col1, dl_col2 = st.columns([2, 3])
                excel_bytes = generate_final_bill_excel(
                    pt_obj=b_pt,
                    mx=mx,
                    dis_d=dis_dt_str,
                    disc_a=disc_v,
                    auth_staff=active_staff,
                )
                dl_col1.download_button(
                    label=f"📥 Save Final Bill as Excel (.xlsx) → {folder_hint}",
                    data=excel_bytes,
                    file_name=f"{folder_hint}_Final_Bill.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
                dl_col2.info(f"Save inside patient folder **`{folder_hint}`** on your computer so you can re-open or edit in Excel anytime.")

                fb_html = build_final_bill_html(
                    pt_obj=b_pt,
                    mx=mx,
                    dis_d=dis_dt_str,
                    disc_a=disc_v,
                    is_provisional=(str(b_pt.get("status", "")).strip() == "Admitted"),
                    base_room_rate=base_rm_rt,
                    auth_staff=active_staff,
                )
                render_print_html(f"Final Bill — {b_ip}", fb_html, logo_b64)

            # --- TAB 2: HOSPITAL BREAK UP BILL (AUTO-LINKED + MS WORD .DOCX DOWNLOAD) ---
            with b_tab2:
                st.caption("Hospital Bill & Consultation Charges are automatically linked from the Final Bill above. You can edit or add custom test rows below.")
                bu_date = st.date_input("Break-Up Bill Date", value=dis_dt_in, format="DD-MM-YYYY", key="bu_dt")
                bu_date_str = fmt_ddmmyyyy(bu_date)

                # Pre-populate auto-linked rows
                default_bu_rows = [
                    ("HOSPITAL BILL AND CONSULTATION CHARGES", int(round(hosp_net))),
                    ("MEDICINES BILL", int(round(mx["med_total"]))),
                    ("LAB INVESTIGATIONS", int(round(mx["lab_total"]))),
                ]
                # Add specific lab/scan descriptions if entered
                for l_desc, l_amt in mx["lab_items_detail"]:
                    if l_desc.upper() != "LAB INVESTIGATIONS":
                        default_bu_rows.append((l_desc.upper(), int(round(l_amt))))

                while len(default_bu_rows) < 6:
                    default_bu_rows.append(("", 0))

                edited_bu_items = []
                for idx, (def_lbl, def_amt) in enumerate(default_bu_rows):
                    bc1, bc2 = st.columns([3.5, 1.5])
                    lbl_v = bc1.text_input(
                        f"Particulars {idx + 1}",
                        value=def_lbl,
                        placeholder="e.g., U/S ABDOMEN & X-RAY CHEST PA VIEW",
                        key=f"bu_lbl_{b_ip}_{idx}",
                    )
                    amt_v = bc2.text_input(
                        f"Amount (₹) {idx + 1}",
                        value=str(def_amt) if def_amt > 0 else "",
                        placeholder="0.00",
                        key=f"bu_amt_{b_ip}_{idx}",
                    )
                    if lbl_v.strip() or zfloat(amt_v) > 0:
                        edited_bu_items.append((lbl_v.strip(), zfloat(amt_v)))

                docx_bytes = generate_breakup_bill_docx(b_pt, bu_date_str, edited_bu_items)
                wd1, wd2 = st.columns([2, 3])
                wd1.download_button(
                    label=f"📥 Save Break-Up Bill as MS Word (.docx) → {folder_hint}",
                    data=docx_bytes,
                    file_name=f"{folder_hint}_BreakUp_Bill.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True,
                )
                wd2.info(f"Save inside patient folder **`{folder_hint}`** on your computer to edit in MS Word anytime.")

                bu_html = build_breakup_bill_html(b_pt, bu_date_str, edited_bu_items)
                render_print_html(f"Hospital Break Up Bill — {b_ip}", bu_html, logo_b64)

            # --- TAB 3: CLEAN DISCHARGE (NO DIAGNOSIS / DISCHARGE SUMMARY) ---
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

    ho_info = st.session_state.get("last_ho_whatsapp") or {
        "date": ho_dt_str, "staff": active_staff, "cash_in": int(cash_in), "phonepe_in": int(phonepe_in),
        "cash_exp": int(cash_exp), "expected_cash": int(expected_cash), "handed": int(expected_cash),
        "pending": 0, "notes": "",
    }
    wa_text = "\n".join([
                "*Lakshmi Gayatri Hospital – IP & OT Handover*",
                f"Date: {ho_info['date']} | Staff: {ho_info['staff']}",
                "---------------------------------",
                f"Cash Collected: ₹{ho_info['cash_in']:,}",
                f"PhonePe Collected: ₹{ho_info['phonepe_in']:,}",
                f"Cash Expenditure: ₹{ho_info['cash_exp']:,}",
                f"Net Cash Expected: ₹{ho_info['expected_cash']:,}",
                f"Handed Over to Owner: ₹{ho_info['handed']:,}",
                f"Pending Cash: ₹{ho_info['pending']:,}",
                f"Notes: {ho_info['notes'] or '-'}",
            ])
    wa_url = f"https://wa.me/{OWNER_WHATSAPP}?text={quote(wa_text)}"
    st.markdown(f'<a class="wa-btn" href="{wa_url}" target="_blank">📲 Send Handover Report on WhatsApp</a>', unsafe_allow_html=True)

# ==============================================================================
# PAGE 5: 1-MONTH HISTORY & EDIT / CLEAN DELETE
# ==============================================================================
elif cur_page == "📂 1-Month History & Edit":
    render_back_bar("📂 1-Month History & Edit / Clean Delete")

    h_tab1, h_tab2, h_tab3, h_tab4 = st.tabs([
        "🛏️ Patients & Admission Slip",
        "💳 Entries / Charges",
        "💸 Expenses & Handovers",
        "⚙️ Tariffs & Rooms",
    ])

    with h_tab1:
        p_1m = [p for p in patients if is_within_1_month(p.get("admit_date", ""))]
        st.caption(f"Showing {len(p_1m)} patient records from the last 30 days")
        if p_1m:
            # Clean columns without diagnosis/discharge_summary clutter
            clean_p_cols = ["ip_no", "admit_date", "patient_name", "age_sex", "phone", "doctor_name", "unit_id", "room_category", "daily_rate_snapshot", "reg_fee", "advance_paid", "status", "discharge_date"]
            df_p = pd.DataFrame(p_1m)
            avail_p_cols = [c for c in clean_p_cols if c in df_p.columns]
            st.dataframe(df_p[avail_p_cols], use_container_width=True, hide_index=True)

            p_opts = ["Select"] + [f"{p['ip_no']} — {p['patient_name']} (Room {p['unit_id']} | {p['status']})" for p in reversed(p_1m)]
            sel_p = st.selectbox("Select Patient to Edit or Delete", p_opts, index=0, key="hist_p_sel")
            if sel_p != "Select":
                hip = sel_p.split("—")[0].strip()
                hobj = next(p for p in p_1m if p["ip_no"] == hip)

                c1, c2 = st.columns([2.3, 1])
                with c1:
                    with st.form(f"edit_patient_form_{hip}"):
                        ep0, ep1, ep2, ep3 = st.columns([1.2, 1.8, 1, 1.2])
                        n_ip = ep0.text_input("IP Number", value=hobj.get("ip_no", ""))
                        n_name = ep1.text_input("Patient Name", value=hobj.get("patient_name", ""))
                        n_age = ep2.text_input("Age / Sex", value=hobj.get("age_sex", ""))
                        n_ph = ep3.text_input("Phone", value=hobj.get("phone", ""))

                        ead1, ead2 = st.columns([2.5, 1.5])
                        n_addr = ead1.text_input("Patient Address", value=hobj.get("address", ""))
                        n_aadhar = ead2.text_input("Aadhar Number", value=hobj.get("aadhar_no", ""))

                        ep4, ep5, ep6 = st.columns(3)
                        all_u = [get_room_no(r) for r in rooms]
                        u_i = all_u.index(hobj["unit_id"]) if hobj.get("unit_id") in all_u else 0
                        n_unit = ep4.selectbox("Room / Bed", all_u, index=u_i)
                        n_doc = ep5.text_input("Doctor", value=hobj.get("doctor_name", ""))
                        n_rt = ep6.text_input("Daily Rate (₹)", value=str(int(num(hobj.get("daily_rate_snapshot", 0)))))

                        ef1, ef2 = st.columns(2)
                        n_reg = ef1.text_input("Reg Fee (₹)", value=str(int(num(hobj.get("reg_fee", 0)))))
                        n_adv = ef2.text_input("Advance Paid (₹)", value=str(int(num(hobj.get("advance_paid", 0)))))

                        if st.form_submit_button("💾 Save Patient Changes", use_container_width=True):
                            if is_date_locked(hobj.get("admit_date", ""), active_staff):
                                st.error("🔒 Handover completed for this date. Only Dr K.V.Ram Kumar can edit.")
                            else:
                                res = api_call({
                                    "action": "update_patient", "ip_no": hip, "new_ip_no": n_ip.strip(),
                                    "patient_name": n_name.strip(), "age_sex": n_age.strip(), "phone": n_ph.strip(),
                                    "address": n_addr.strip(), "aadhar_no": n_aadhar.strip(),
                                    "unit_id": n_unit, "doctor_name": n_doc.strip(), "daily_rate_snapshot": zint(n_rt),
                                    "reg_fee": zint(n_reg), "advance_paid": zint(n_adv),
                                    "diagnosis": "", "discharge_summary": "", "staff_name": active_staff,
                                }, refresh_cache=True)
                                if res.get("ok"):
                                    st.success("Patient details updated!")
                                    st.rerun()
                                else:
                                    st.error(res.get("error"))
                with c2:
                    st.warning(f"Delete **{hip}** ({hobj.get('patient_name')}) completely?")
                    chk_p = st.checkbox("Confirm Permanent Delete", key="chk_del_pt")
                    if st.button("🗑️ Delete Patient Row", disabled=not chk_p, use_container_width=True):
                        res = api_call({
                            "action": "delete_row",
                            "sheet_name": "IP_Patients",
                            "ref_id": hip,
                            "hard_delete": True,
                        }, refresh_cache=True)
                        if res.get("ok"):
                            st.success("Patient row permanently deleted & bed freed.")
                            st.rerun()

    with h_tab2:
        e_1m = [x for x in entries if is_within_1_month(x.get("date", "")) and str(x.get("entry_type", "")).strip().upper() != "DELETED"]
        st.caption(f"Showing {len(e_1m)} active entries from the last 30 days")
        if e_1m:
            clean_e_cols = ["entry_id", "date", "ip_no", "patient_name", "unit_id", "entry_type", "description", "amount", "cash", "phonepe", "staff_name"]
            df_e = pd.DataFrame(e_1m)
            avail_e_cols = [c for c in clean_e_cols if c in df_e.columns]
            st.dataframe(df_e[avail_e_cols], use_container_width=True, hide_index=True)

            e_opts = ["Select"] + [f"{x['entry_id']} | {x['ip_no']} | {x['entry_type']} (₹{x['amount']})" for x in reversed(e_1m)]
            sel_e = st.selectbox("Select Entry to Edit or Permanently Delete", e_opts, index=0, key="hist_e_sel")
            if sel_e != "Select":
                heid = sel_e.split("|")[0].strip()
                eobj = next(x for x in e_1m if x["entry_id"] == heid)
                with st.form(f"edit_hist_entry_form_{heid}"):
                    u1, u2, u3, u4 = st.columns([1.05, 1.05, 1.05, 2.35])
                    namt = u1.text_input("Total Amount", value=str(int(num(eobj.get("amount", 0)))))
                    nc = u2.text_input("Cash (₹)", value=str(int(num(eobj.get("cash", 0)))))
                    np = u3.text_input("PhonePe (₹)", value=str(int(num(eobj.get("phonepe", 0)))))
                    nd = u4.text_input("Details / Notes", value=eobj.get("description", ""))
                    if st.form_submit_button("💾 Save Entry Changes", use_container_width=True):
                        if is_date_locked(eobj.get("date", ""), active_staff):
                            st.error("🔒 Handover completed for this date. Only Dr K.V.Ram Kumar can edit.")
                        else:
                            upd_amt = zint(namt)
                            res = api_call({
                                "action": "update_entry", "entry_id": heid, "entry_type": eobj.get("entry_type"),
                                "unit_basis": eobj.get("unit_basis") or "Fixed", "qty_val": 1, "rate": upd_amt,
                                "amount": upd_amt, "description": nd.strip(),
                                "cash": zint(nc), "phonepe": zint(np), "staff_name": active_staff,
                            }, refresh_cache=True)
                            if res.get("ok"):
                                st.success("Entry updated!")
                                st.rerun()
                chk_e = st.checkbox(f"Confirm Permanent Delete of {heid} (No 'DELETED' row left behind)", key="chk_del_hist_e")
                if st.button("🗑️ Permanently Delete Entry", disabled=not chk_e):
                    res = api_call({
                        "action": "delete_row",
                        "sheet_name": "IP_Entries",
                        "ref_id": heid,
                        "hard_delete": True,
                    }, refresh_cache=True)
                    if res.get("ok"):
                        st.success("Entry row permanently deleted!")
                        st.rerun()

    with h_tab3:
        ex_1m = [x for x in expenses if is_within_1_month(x.get("date", ""))]
        ho_1m = [x for x in handovers if is_within_1_month(x.get("date", ""))]
        st.markdown(f"**Expenses (Last 30 Days — {len(ex_1m)})**")
        if ex_1m:
            st.dataframe(pd.DataFrame(ex_1m), use_container_width=True, hide_index=True)
            ex_ids = ["Select"] + [f"{x['exp_id']} | {x['date']} | {x['category']} (₹{x['amount']})" for x in reversed(ex_1m)]
            sel_ex = st.selectbox("Select Expense to Delete", ex_ids, index=0, key="del_ex_sel")
            if sel_ex != "Select":
                ex_id_val = sel_ex.split("|")[0].strip()
                chk_ex = st.checkbox(f"Confirm Permanent Delete {ex_id_val}", key="chk_del_ex")
                if st.button("🗑️ Delete Expense Row", disabled=not chk_ex):
                    res = api_call({"action": "delete_row", "sheet_name": "IP_Expenses", "ref_id": ex_id_val, "hard_delete": True}, refresh_cache=True)
                    if res.get("ok"):
                        st.success("Expense deleted!")
                        st.rerun()

        st.markdown(f"**Owner Handovers (Last 30 Days — {len(ho_1m)})**")
        if ho_1m:
            st.dataframe(pd.DataFrame(ho_1m), use_container_width=True, hide_index=True)

    with h_tab4:
        t1, t2 = st.columns(2)
        with t1:
            st.markdown("**Rooms Master (Edit Room Rate / Status)**")
            if rooms:
                st.dataframe(pd.DataFrame(rooms), use_container_width=True, hide_index=True)
                rm_opts_e = ["Select"] + [f"{get_room_no(r)} | {clean_category(r.get('category'))} (₹{r.get('daily_rate')}/day | {r.get('status')})" for r in rooms]
                sel_rm_e = st.selectbox("Select Room to Edit", rm_opts_e, index=0, key="edit_rm_sel")
                if sel_rm_e != "Select":
                    rno_e = sel_rm_e.split("|")[0].strip()
                    rm_e_obj = next(r for r in rooms if get_room_no(r) == rno_e)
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
            st.markdown("**Service Tariffs (Edit Standard Rates)**")
            if rates:
                st.dataframe(pd.DataFrame(rates), use_container_width=True, hide_index=True)
                rt_opts_e = ["Select"] + [f"{r.get('rate_key')} | {r.get('label')} (₹{r.get('amount')})" for r in rates]
                sel_rt_e = st.selectbox("Select Tariff to Edit", rt_opts_e, index=0, key="edit_rt_sel")
                if sel_rt_e != "Select":
                    rkey_e = sel_rt_e.split("|")[0].strip()
                    rt_e_obj = next(r for r in rates if r.get("rate_key") == rkey_e)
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
