import base64
import os
from datetime import datetime, timedelta, timezone
from urllib.parse import quote
import pandas as pd
import requests
import streamlit as st
import streamlit.components.v1 as components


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

HOSPITAL_NAME = "Lakshmi Gayatri Hospital"
HOSPITAL_ADDRESS = "D. NO. 45-47-36/2/2, Madeti Gardens, Akkayyapalem, Visakhapatnam-530016, Andhrapradesh"
HOSPITAL_CONTACT = "Contact : 9090324252"
OWNER_WHATSAPP = "919090324252"

DEFAULT_STAFF_PINS = {
    "Sharon": "5555",
    "Venkatalakshmi": "6666",
    "Eswara Rao": "2222",
    "Dr K.V.Ram Kumar": "1111",
}
DOCTOR_LIST = ["Dr K.V.Ram Kumar", "Duty Doctor", "Referral Doctor"]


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


def is_within_1_month(date_str: str) -> bool:
    d = parse_ddmmyyyy(date_str)
    if not d:
        return True
    return d >= (now_ist().date() - timedelta(days=31))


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


def format_room_display(pt_obj: dict, base_room_rate: float = 0.0) -> str:
    unit_id = str(pt_obj.get("unit_id", "")).strip()
    raw_cat = str(pt_obj.get("room_category", "")).lower()
    snap_rt = num(pt_obj.get("daily_rate_snapshot", 0))
    is_ac = ("a/c" in raw_cat or "ac" in raw_cat or "deluxe" in raw_cat) and "non" not in raw_cat
    if base_room_rate > 0 and snap_rt > base_room_rate:
        is_ac = True
    return f"{unit_id} (AC)" if is_ac else unit_id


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


def fmt_days(days_val: float) -> str:
    if abs(days_val - round(days_val)) < 1e-6:
        return f"{int(round(days_val))} Day(s)"
    return f"{days_val:g} Day(s)"


def make_ip_entry_id(ip_no: str, all_entries: list, offset: int = 0) -> str:
    clean_ip = str(ip_no or "").strip()
    existing = [
        x for x in all_entries
        if str(x.get("ip_no", "")).strip() == clean_ip
        or str(x.get("entry_id", "")).strip().startswith(f"{clean_ip}-")
    ]
    seq = len(existing) + 1 + offset
    return f"{clean_ip}-{seq:02d}"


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


def build_bill_html(
    pt_obj: dict,
    tx_list: list,
    dis_d: str,
    s_days: float,
    d_rate: float,
    disc_a: float,
    extra_paid_now: float = 0.0,
    is_provisional: bool = False,
    base_room_rate: float = 0.0,
) -> str:
    r_tot = round(s_days * d_rate)
    non_charge_types = ("Reg Fee", "Advance", "Part Payment", "Final Settlement")
    charge_tx = [x for x in tx_list if x.get("entry_type") not in non_charge_types]

    extra_rows = ""
    for x in charge_tx:
        qv = num(x.get("qty_val", 1))
        q_str = str(int(qv)) if qv == int(qv) else f"{qv:g}"
        ub = str(x.get("unit_basis", "")).strip()
        rt_v = int(round(num(x.get("rate", 0))))
        amt_v = int(round(num(x.get("amount", 0))))
        desc_v = str(x.get("description", "")).strip()
        lbl = f"{x.get('entry_type', '')}"
        if desc_v and desc_v.lower() != lbl.lower():
            lbl += f" — {desc_v}"
        extra_rows += (
            f"<tr>"
            f"<td>{x.get('date', '')}</td>"
            f"<td>{lbl}</td>"
            f"<td class='r'>{q_str} {ub}</td>"
            f"<td class='r'>₹{rt_v:,}</td>"
            f"<td class='r'>₹{amt_v:,}</td>"
            f"</tr>"
        )

    reg_v = num(pt_obj.get("reg_fee", 0))
    calc_g_bill = reg_v + r_tot + sum(num(x.get("amount")) for x in charge_tx)
    if not is_provisional and num(pt_obj.get("total_bill")) > 0:
        g_bill = num(pt_obj.get("total_bill"))
    else:
        g_bill = calc_g_bill

    n_pay = max(0.0, g_bill - disc_a)

    adv_paid = num(pt_obj.get("advance_paid", 0))
    subsequent_paid = sum(
        num(x.get("cash")) + num(x.get("phonepe"))
        for x in tx_list
        if x.get("description") not in ("IP Registration Fee", "Admission Advance")
    )
    calc_paid = reg_v + adv_paid + subsequent_paid + extra_paid_now

    if not is_provisional and num(pt_obj.get("paid_total")) > 0:
        p_tot = num(pt_obj.get("paid_total"))
    else:
        p_tot = calc_paid

    b_due = n_pay - p_tot
    room_disp = format_room_display(pt_obj, base_room_rate)

    if is_provisional:
        badge_txt = "ESTIMATE BILL"
        badge_bg = "#fef3c7"
        badge_col = "#92400e"
        meta_rows = f"""
        <tr><th>IP Number</th><td><strong>{pt_obj['ip_no']}</strong></td><th>Room / Bed</th><td><strong>{room_disp}</strong></td></tr>
        <tr><th>Patient Name</th><td><strong>{pt_obj['patient_name']}</strong></td><th>Age / Sex</th><td>{pt_obj.get('age_sex') or '-'}</td></tr>
        <tr><th>Admit Date</th><td><strong>{pt_obj['admit_date']}</strong></td><th>Bill Date</th><td><strong>{dis_d}</strong></td></tr>
        <tr><th>Consulting Doctor</th><td colspan="3">{pt_obj.get('doctor_name') or '-'}</td></tr>
        """
    else:
        badge_txt = "DISCHARGE SUMMARY & FINAL BILL"
        badge_bg = "#e0e7ff"
        badge_col = "#1e3a8a"
        meta_rows = f"""
        <tr><th>IP Number</th><td><strong>{pt_obj['ip_no']}</strong></td><th>Room / Bed</th><td><strong>{room_disp}</strong></td></tr>
        <tr><th>Patient Name</th><td><strong>{pt_obj['patient_name']}</strong></td><th>Age / Sex</th><td>{pt_obj.get('age_sex') or '-'}</td></tr>
        <tr><th>Phone</th><td>{pt_obj.get('phone') or '-'}</td><th>Aadhar Number</th><td>{pt_obj.get('aadhar_no') or '-'}</td></tr>
        <tr><th>Address</th><td colspan="3">{pt_obj.get('address') or '-'}</td></tr>
        <tr><th>Admit Date</th><td><strong>{pt_obj['admit_date']}</strong></td><th>Discharge Date</th><td><strong>{dis_d}</strong></td></tr>
        <tr><th>Consulting Doctor</th><td colspan="3">{pt_obj.get('doctor_name') or '-'}</td></tr>
        <tr><th>Follow-Up Date</th><td colspan="3"><strong>{pt_obj.get('follow_up_date') or '-'}</strong></td></tr>
        <tr><th>Diagnosis</th><td colspan="3">{pt_obj.get('diagnosis') or '-'}</td></tr>
        <tr><th>Clinical Summary & Advice</th><td colspan="3" style="white-space:pre-line;">{pt_obj.get('discharge_summary') or '-'}</td></tr>
        """

    advance_row = ""
    if adv_paid > 0:
        advance_row = f"<tr><td colspan='4' class='r'>Less: Advance / Payments Adjusted</td><td class='r'>- ₹{int(round(adv_paid + subsequent_paid + extra_paid_now)):,}</td></tr>"

    return f"""
    <div class="doc-badge" style="background:{badge_bg};color:{badge_col};">{badge_txt}</div>
    <table>
      {meta_rows}
    </table>
    <table>
      <tr>
        <th style="width:14%;">Date</th>
        <th style="width:44%;">Particulars / Tests & Charges</th>
        <th class="r" style="width:14%;">Qty / Unit</th>
        <th class="r" style="width:14%;">Rate (₹)</th>
        <th class="r" style="width:14%;">Amount (₹)</th>
      </tr>
      <tr>
        <td>{pt_obj['admit_date']}</td>
        <td>IP Registration Fee</td>
        <td class="r">1 Fixed</td>
        <td class="r">₹{int(round(reg_v)):,}</td>
        <td class="r">₹{int(round(reg_v)):,}</td>
      </tr>
      <tr>
        <td>{dis_d}</td>
        <td>Room & Nursing Package</td>
        <td class="r">{fmt_days(s_days)}</td>
        <td class="r">₹{int(round(d_rate)):,}</td>
        <td class="r">₹{int(round(r_tot)):,}</td>
      </tr>
      {extra_rows}
      <tr><th colspan="4" class="r">Gross Bill Total</th><th class="r">₹{int(round(g_bill)):,}</th></tr>
      <tr><td colspan="4" class="r">Doctor / Hospital Discount</td><td class="r">- ₹{int(round(disc_a)):,}</td></tr>
      <tr><th colspan="4" class="r">Net Payable Bill</th><th class="r">₹{int(round(n_pay)):,}</th></tr>
      <tr><td colspan="4" class="r">Total Paid (Reg + Advance + Payments)</td><td class="r">₹{int(round(p_tot)):,}</td></tr>
      {advance_row}
      <tr><th colspan="4" class="r">Balance Due</th><th class="r">₹{int(round(b_due)):,}</th></tr>
    </table>
    """


def render_print_html(title: str, body_html: str, logo_b64: str, show_signatures: bool = True):
    logo_tag = (
        f'<img src="data:image/png;base64,{logo_b64}" style="width:74px;height:74px;object-fit:contain;" />'
        if logo_b64
        else '<div style="width:68px;height:68px;border:2px solid #0b3d91;border-radius:50%;display:flex;align-items:center;justify-content:center;font-weight:800;color:#d32f2f;font-size:22px;">LG</div>'
    )
    sig_html = (
        """
        <div class="sig">
          <span>Doctor / Authorized Sign</span>
          <span>Reception / Cashier Sign</span>
        </div>
        """
        if show_signatures
        else ""
    )
    html = f"""
    <!DOCTYPE html>
    <html>
    <head>
    <meta charset="utf-8" />
    <style>
      body {{ font-family: Arial, sans-serif; color: #111827; background: #ffffff; margin: 0; padding: 10px; border-radius: 8px; }}
      .no-print {{ display: flex; justify-content: space-between; align-items: center; margin-bottom: 10px; background: #dbeafe; padding: 8px 12px; border-radius: 6px; border: 1px solid #93c5fd; }}
      .print-btn {{ background: #1d4ed8; color: #fff; border: none; padding: 7px 14px; border-radius: 5px; font-weight: 700; cursor: pointer; }}
      .sheet {{ border: 1.5px solid #1e3a8a; border-radius: 8px; padding: 14px 18px; max-width: 820px; margin: auto; background: #fff; }}
      .hdr {{ display: flex; align-items: center; justify-content: center; text-align: center; gap: 16px; border-bottom: 2px solid #1e3a8a; padding-bottom: 10px; margin-bottom: 12px; }}
      .hdr-title {{ font-size: 24px; font-weight: 800; color: #0b3d91; }}
      .hdr-sub {{ font-size: 12.5px; color: #1f2937; margin-top: 3px; line-height: 1.4; }}
      .doc-badge {{ text-align: center; font-weight: 800; font-size: 14px; background: #e0e7ff; color: #1e3a8a; padding: 6px; border-radius: 4px; margin-bottom: 10px; }}
      table {{ width: 100%; border-collapse: collapse; font-size: 12.5px; margin-top: 8px; }}
      th, td {{ border: 1px solid #cbd5e1; padding: 6px 8px; text-align: left; color: #111827; }}
      th {{ background: #f1f5f9; font-weight: 700; }}
      .r {{ text-align: right; }}
      .sig {{ display: flex; justify-content: space-between; margin-top: 36px; font-size: 13px; font-weight: 700; color: #111827; }}
      @media print {{ .no-print {{ display: none !important; }} body {{ padding: 0; }} }}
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
    components.html(html, height=620, scrolling=True)


# ---------------- ADAPTIVE DARK / LIGHT CSS ----------------
st.markdown(
    """
    <style>
      header[data-testid="stHeader"] { background: transparent !important; }
      [data-testid="stToolbarActions"],
      button[data-testid="stBaseButton-header"],
      .stAppDeployButton,
      [data-testid="stDecoration"] { display: none !important; }
      #MainMenu { visibility: visible !important; display: block !important; }
      .block-container {
        padding-top: 2.0rem !important;
        padding-bottom: 1.5rem !important;
        max-width: 1300px;
      }
      .hosp-banner {
        display: flex; align-items: center; justify-content: center; text-align: center; gap: 20px;
        background: linear-gradient(90deg, #0f172a 0%, #1e3a8a 50%, #0f172a 100%);
        border: 2px solid #3b82f6; border-radius: 12px;
        padding: 15px 22px; margin: 2px auto 12px auto; box-shadow: 0 4px 14px rgba(15,23,42,0.35);
      }
      .hosp-name { font-size: 31px; font-weight: 900; color: #ffffff !important; margin: 0; line-height: 1.2; }
      .hosp-addr { font-size: 13.5px; color: #e2e8f0 !important; margin: 4px 0 0 0; line-height: 1.35; }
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
    f'<img src="data:image/png;base64,{logo_b64}" style="width:80px;height:80px;object-fit:contain;background:#fff;border-radius:50%;padding:3px;flex-shrink:0;" />'
    if logo_b64
    else '<div style="width:74px;height:74px;border:2.5px solid #60a5fa;border-radius:50%;background:#fff;display:flex;align-items:center;justify-content:center;font-weight:900;color:#dc2626;font-size:24px;flex-shrink:0;">LG</div>'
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
    "💉 Daily Charges",
    "🧾 Discharge & Re-Print",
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
# PAGE 1: HOME & NEW ADMISSION
# ==============================================================================
if cur_page == "🏠 Home":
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
                pt_rt = int(num(pt_match.get("daily_rate_snapshot", rt)))
                ac_tag = " | AC" if ("single" in str(raw_cat).lower() and pt_rt > rt) else ""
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

    if admitted_pts:
        with st.expander("⚡ Quick Payment / Charge (For Occupied Rooms)", expanded=False):
            qp1, qp2, qp3, qp4, qp5 = st.columns([2.2, 1.3, 1.1, 1.1, 1.5])
            qp_opts = ["Select"] + [f"{p['ip_no']} — {p['patient_name']} (Room {p['unit_id']})" for p in admitted_pts]
            qp_sel = qp1.selectbox("Patient", qp_opts, index=0, key="qp_pt_sel")
            qp_type = qp2.selectbox(
                "Type",
                ["Select", "Part Payment", "Advance", "Medicine", "Oxygen", "RBS", "Referral Dr", "OT Charge"],
                index=0,
                key="qp_type_sel",
            )
            qp_cash = qp3.text_input("Cash (₹)", value="", placeholder="0", key="qp_cash")
            qp_pp = qp4.text_input("PhonePe (₹)", value="", placeholder="0", key="qp_pp")
            qp_note = qp5.text_input("Notes", value="", placeholder="Optional note", key="qp_note")
            if st.button("⚡ Save Quick Entry", use_container_width=True, key="qp_save_btn"):
                if qp_sel == "Select" or qp_type == "Select":
                    st.warning("Please select both Patient and Type.")
                else:
                    q_ip = qp_sel.split("—")[0].strip()
                    q_pt = next(p for p in admitted_pts if p["ip_no"] == q_ip)
                    qc, qpp = zint(qp_cash), zint(qp_pp)
                    is_pay = qp_type in ("Part Payment", "Advance")
                    amt_v = 0 if is_pay else (qc + qpp)
                    custom_eid = make_ip_entry_id(q_pt["ip_no"], entries, 0)
                    res = api_call({
                        "action": "add_entry",
                        "entry_id": custom_eid,
                        "custom_entry_id": custom_eid,
                        "date": today_ddmmyyyy(),
                        "ip_no": q_pt["ip_no"],
                        "patient_name": q_pt["patient_name"],
                        "unit_id": q_pt["unit_id"],
                        "entry_type": qp_type,
                        "description": qp_note.strip() or qp_type,
                        "unit_basis": "Fixed",
                        "qty_val": 1,
                        "rate": amt_v,
                        "amount": amt_v,
                        "cash": qc,
                        "phonepe": qpp,
                        "staff_name": active_staff,
                    }, refresh_cache=True)
                    if res.get("ok"):
                        st.success(f"Saved {qp_type} ({custom_eid}) for {q_pt['patient_name']}.")
                        st.rerun()
                    else:
                        st.error(res.get("error"))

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
                if c_rt == 0 and base_rt > 0:
                    c_rt = base_rt + (500 if (single_ac_req and is_single) else 0)
                r_fee = zint(reg_amt) if str(reg_amt).strip() else int(rate_map.get("REG_FEE", 200))
                a_cash = zint(adv_cash)
                a_pp = zint(adv_phonepe)
                chosen_reg_mode = "PhonePe" if reg_mode == "PhonePe" else "Cash"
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
                        "reg_fee": r_fee,
                        "advance": a_cash + a_pp,
                    }
                    st.success(f"Admitted! IP Number: **{res['ip_no']}** (Room {unit_id})")
                    st.rerun()
                else:
                    st.error(res.get("error"))

    if "print_slip_data" in st.session_state:
        s = st.session_state["print_slip_data"]
        body = f"""
        <div class="doc-badge">IN-PATIENT ADMISSION SLIP</div>
        <table>
          <tr><th>IP Number</th><td><strong>{s['ip_no']}</strong></td><th>Admit Date</th><td><strong>{s['admit_date']}</strong></td></tr>
          <tr><th>Patient Name</th><td>{s['patient_name']}</td><th>Age / Sex</th><td>{s['age_sex']}</td></tr>
          <tr><th>Room / Bed</th><td><strong>{s['unit_id']}</strong></td><th>Phone</th><td>{s['phone']}</td></tr>
          <tr><th>Aadhar Number</th><td>{s.get('aadhar_no') or '-'}</td><th>Doctor</th><td>{s['doctor_name']}</td></tr>
          <tr><th>Address</th><td colspan="3">{s.get('address') or '-'}</td></tr>
          <tr><th>Reg Fee Paid</th><td>₹{int(s['reg_fee']):,}</td><th>Advance Paid</th><td><strong>₹{int(s['advance']):,}</strong></td></tr>
        </table>
        """
        render_print_html(f"Admission Slip — {s['ip_no']}", body, logo_b64, show_signatures=True)

# ==============================================================================
# PAGE 2: DAILY CHARGES & ADVANCE (CHECKBOXES + SEARCH + MEDICINE + HALF DAY)
# ==============================================================================
elif cur_page == "💉 Daily Charges":
    render_back_bar("💉 Daily Charges & Advance")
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

            charge_defaults = {
                "Medicine": (0, "Fixed"),
                "Oxygen": (int(rate_map.get("OXYGEN", 150)), "Hour"),
                "OT Charge": (int(rate_map.get("OT_CHARGE", 5000)), "Hour"),
                "RBS": (int(rate_map.get("RBS", 100)), "Test"),
                "Lab / Scan": (0, "Test"),
                "Referral Dr": (int(rate_map.get("REFERRAL_DR", 1000)), "Visit"),
                "Half Day Room": (int(round(num(cur_pt.get("daily_rate_snapshot", 0)) * 0.5)), "Half Day"),
                "Nursing / Extra": (0, "Day"),
                "Advance": (0, "Fixed"),
            }

            st.markdown("#### Select Charges / Tests")
            search_q = st.text_input("Search charge / test", value="", placeholder="Type to filter (e.g., Medicine, Oxygen, RBS, Half Day)", key="chg_search")
            filtered_charges = [k for k in charge_defaults.keys() if search_q.strip().lower() in k.lower()] or list(charge_defaults.keys())

            selected_types = []
            chk_cols = st.columns(3)
            for i, chg in enumerate(filtered_charges):
                checked = chk_cols[i % 3].checkbox(chg, key=f"chk_chg_{chg}")
                if checked:
                    selected_types.append(chg)

            unit_choices = ["Select", "Half Day", "Hour", "Day", "Visit", "Test", "Fixed"]
            entry_fk = st.session_state.get("entry_form_seq", 0)

            with st.form(f"entry_form_{entry_fk}"):
                e_dt = st.date_input("Date", value=now_ist().date(), format="DD-MM-YYYY")
                per_charge_rows = []

                if not selected_types:
                    st.caption("Tick one or more charges/tests above to enter details.")
                else:
                    for chg in selected_types:
                        c_def_rt, c_def_unit = charge_defaults[chg]
                        c_u_idx = unit_choices.index(c_def_unit) if c_def_unit in unit_choices else 0
                        default_qty = "0.5" if chg == "Half Day Room" else "1"
                        st.markdown(f"**{chg}**")
                        r1, r2, r3, r4 = st.columns([1.15, 0.95, 1.15, 2.25])
                        c_unit = r1.selectbox("Unit", unit_choices, index=c_u_idx, key=f"u_{entry_fk}_{chg}")
                        c_qty = r2.text_input("Qty", value=default_qty, placeholder="1", key=f"q_{entry_fk}_{chg}")
                        c_rate = r3.text_input(
                            "Rate (₹)",
                            value=str(c_def_rt) if c_def_rt > 0 else "",
                            placeholder="0",
                            key=f"rt_{entry_fk}_{chg}",
                        )
                        c_note = r4.text_input(
                            "Details / Notes",
                            value="",
                            placeholder=f"Enter {chg} details",
                            key=f"n_{entry_fk}_{chg}",
                        )
                        per_charge_rows.append((chg, c_unit, c_qty, c_rate, c_note.strip()))

                f2, f3 = st.columns(2)
                e_cash = f2.text_input("Total Cash Paid (₹)", value="", placeholder="0")
                e_phonepe = f3.text_input("Total PhonePe Paid (₹)", value="", placeholder="0")

                if st.form_submit_button("💾 Save Charges", use_container_width=True):
                    if not per_charge_rows:
                        st.warning("Please tick at least one charge or test.")
                    elif any(r[1] == "Select" for r in per_charge_rows):
                        st.warning("Please select a Unit for all checked items.")
                    else:
                        total_cash_v = zint(e_cash)
                        total_pp_v = zint(e_phonepe)
                        saved_count = 0
                        total_bill_saved = 0.0
                        last_err = ""

                        for idx, (chg, c_unit, c_qty_str, c_rate_str, c_note) in enumerate(per_charge_rows):
                            qty_v = max(0.5, zfloat(c_qty_str, 1.0))
                            rt_val = zint(c_rate_str)
                            is_adv = chg == "Advance"
                            bill_amt = 0 if is_adv else round(qty_v * rt_val, 2)
                            cash_share = total_cash_v if idx == 0 else 0
                            pp_share = total_pp_v if idx == 0 else 0
                            custom_eid = make_ip_entry_id(cur_pt["ip_no"], entries, idx)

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
                                    "description": c_note or chg,
                                    "unit_basis": c_unit,
                                    "qty_val": qty_v,
                                    "rate": rt_val,
                                    "amount": bill_amt,
                                    "cash": cash_share,
                                    "phonepe": pp_share,
                                    "staff_name": active_staff,
                                },
                                refresh_cache=(idx == len(per_charge_rows) - 1),
                            )
                            if res.get("ok"):
                                saved_count += 1
                                total_bill_saved += bill_amt
                            else:
                                last_err = res.get("error", "Save failed")

                        if saved_count == len(per_charge_rows):
                            st.session_state["entry_form_seq"] = entry_fk + 1
                            st.success(f"Saved {saved_count} entry(s) for {cur_pt['ip_no']} — Total: ₹{int(round(total_bill_saved)):,}")
                            st.rerun()
                        else:
                            st.error(f"Saved {saved_count}/{len(per_charge_rows)}. Error: {last_err}")

            with st.expander(f"📋 View / Edit Current Ledger for {cur_pt['ip_no']} — {cur_pt['patient_name']}", expanded=True):
                pt_entries = [x for x in entries if str(x.get("ip_no", "")).strip() == sel_ip]
                if pt_entries:
                    df_led = pd.DataFrame(pt_entries)
                    keep_cols = [
                        c for c in ["entry_id", "date", "entry_type", "description", "unit_basis", "qty_val", "rate", "amount", "cash", "phonepe", "staff_name"]
                        if c in df_led.columns
                    ]
                    st.dataframe(df_led[keep_cols], use_container_width=True, hide_index=True)

                    st.markdown("##### ✏️ Quick Edit Ledger Entry")
                    led_opts = ["Select"] + [f"{x['entry_id']} | {x['date']} | {x['entry_type']} (₹{x['amount']})" for x in reversed(pt_entries)]
                    sel_led_e = st.selectbox("Select Entry to Edit", led_opts, index=0, key="p2_edit_sel")
                    if sel_led_e != "Select":
                        p2_eid = sel_led_e.split("|")[0].strip()
                        p2_eobj = next(x for x in pt_entries if x["entry_id"] == p2_eid)
                        with st.form(f"p2_inline_edit_{p2_eid}"):
                            pe1, pe2, pe3, pe4 = st.columns(4)
                            p2_nb = pe1.selectbox(
                                "Unit",
                                unit_choices,
                                index=unit_choices.index(p2_eobj.get("unit_basis")) if p2_eobj.get("unit_basis") in unit_choices else 0,
                            )
                            p2_nq = pe2.text_input("Qty", value=str(p2_eobj.get("qty_val", 1)))
                            p2_nr = pe3.text_input("Rate (₹)", value=str(int(num(p2_eobj.get("rate", 0)))))
                            p2_nd = pe4.text_input("Notes", value=p2_eobj.get("description", ""))
                            pe5, pe6 = st.columns(2)
                            p2_nc = pe5.text_input("Cash Paid (₹)", value=str(int(num(p2_eobj.get("cash", 0)))))
                            p2_np = pe6.text_input("PhonePe Paid (₹)", value=str(int(num(p2_eobj.get("phonepe", 0)))))
                            if st.form_submit_button("💾 Update Entry", use_container_width=True):
                                if p2_nb == "Select":
                                    st.warning("Please select a Unit.")
                                elif is_date_locked(p2_eobj.get("date", ""), active_staff):
                                    st.error("🔒 Handover completed for this date. Only Dr K.V.Ram Kumar can edit.")
                                else:
                                    res = api_call({
                                        "action": "update_entry",
                                        "entry_id": p2_eid,
                                        "entry_type": p2_eobj.get("entry_type"),
                                        "unit_basis": p2_nb,
                                        "qty_val": max(0.5, zfloat(p2_nq, 1.0)),
                                        "rate": zint(p2_nr),
                                        "description": p2_nd.strip(),
                                        "cash": zint(p2_nc),
                                        "phonepe": zint(p2_np),
                                        "staff_name": active_staff,
                                    }, refresh_cache=True)
                                    if res.get("ok"):
                                        st.success("Entry updated!")
                                        st.rerun()
                else:
                    st.caption("No entries yet for this patient.")

# ==============================================================================
# PAGE 3: DISCHARGE (ESTIMATE BILL + FINAL DISCHARGE BILL)
# ==============================================================================
elif cur_page == "🧾 Discharge & Re-Print":
    render_back_bar("🧾 Estimate Bill, Final Discharge & Re-Print")

    mode_sub = st.radio(
        "Select Action",
        ["🏁 Estimate Bill & Patient Discharge", "🖨️ Re-Print Admission Slip / Discharge Summary"],
        horizontal=True,
    )

    if mode_sub == "🏁 Estimate Bill & Patient Discharge":
        if not admitted_pts:
            st.info("No admitted patients to discharge.")
        else:
            d_opts = ["Select"] + [
                f"{p['ip_no']} — {p['patient_name']} (Room {p['unit_id']} | Admit: {p['admit_date']})"
                for p in admitted_pts
            ]
            sel_d_lbl = st.selectbox("Select Patient to Bill / Discharge", d_opts, index=0, key="dis_pt")
            if sel_d_lbl == "Select":
                st.info("Please select a patient from the dropdown above.")
            else:
                d_ip = sel_d_lbl.split("—")[0].strip()
                d_pt = next(p for p in admitted_pts if p["ip_no"] == d_ip)

                dis_dt = st.date_input("Bill / Discharge Date", value=now_ist().date(), format="DD-MM-YYYY", key="dis_dt_in")
                dis_dt_str = fmt_ddmmyyyy(dis_dt)
                auto_days = calc_stay_days(d_pt["admit_date"], dis_dt_str)
                daily_rt = num(d_pt.get("daily_rate_snapshot", 0))
                base_rm_rt = room_rate_map.get(str(d_pt.get("unit_id", "")).strip(), 0.0)

                admit_d_obj = parse_ddmmyyyy(d_pt.get("admit_date", ""))
                pt_tx = []
                for x in entries:
                    if str(x.get("ip_no", "")).strip() != d_ip:
                        continue
                    if str(x.get("patient_name", "")).strip().lower() != str(d_pt.get("patient_name", "")).strip().lower():
                        continue
                    ed = parse_ddmmyyyy(x.get("date", ""))
                    if admit_d_obj and ed and ed < admit_d_obj:
                        continue
                    pt_tx.append(x)

                non_charge_types = ("Reg Fee", "Advance", "Part Payment", "Final Settlement")
                extra_charges = sum(num(x.get("amount")) for x in pt_tx if x.get("entry_type") not in non_charge_types)

                base_paid = num(d_pt.get("reg_fee", 0)) + num(d_pt.get("advance_paid", 0))
                subsequent_paid = sum(
                    num(x.get("cash")) + num(x.get("phonepe"))
                    for x in pt_tx
                    if x.get("description") not in ("IP Registration Fee", "Admission Advance")
                )
                already_paid = base_paid + subsequent_paid

                c1, c2, c3, c4 = st.columns(4)
                stay_days_str = c1.text_input("Room Days (use 0.5 for half day)", value=str(int(auto_days) if auto_days.is_integer() else auto_days), placeholder="1")
                stay_days = max(0.5, zfloat(stay_days_str, 1.0))
                room_total = stay_days * daily_rt
                c2.metric("Room Package Total", f"₹{int(round(room_total)):,}", f"{fmt_days(stay_days)} × ₹{int(round(daily_rt)):,}")
                c3.metric("Medicines / Tests / Extras", f"₹{int(round(extra_charges)):,}")
                c4.metric("Advance & Paid", f"₹{int(round(already_paid)):,}")

                gross_bill = num(d_pt.get("reg_fee", 0)) + room_total + extra_charges
                balance_after_advance = gross_bill - already_paid

                if st.button("📄 Generate Estimate Bill", use_container_width=True):
                    st.session_state["show_prov_bill_ip"] = d_ip

                if st.session_state.get("show_prov_bill_ip") == d_ip:
                    prov_html = build_bill_html(
                        pt_obj=d_pt,
                        tx_list=pt_tx,
                        dis_d=dis_dt_str,
                        s_days=stay_days,
                        d_rate=daily_rt,
                        disc_a=0,
                        extra_paid_now=0,
                        is_provisional=True,
                        base_room_rate=base_rm_rt,
                    )
                    render_print_html(f"Estimate Bill — {d_ip}", prov_html, logo_b64, show_signatures=False)

                st.markdown("#### ✅ Final Settlement & Discharge (After Doctor Discount)")
                dis_fk = st.session_state.get("dis_form_seq", 0)
                with st.form(f"discharge_form_{dis_fk}"):
                    s1, s2, s3 = st.columns(3)
                    discount = s1.text_input("Doctor Discount (₹)", value="", placeholder="0")
                    final_cash = s2.text_input("Final Settlement Cash (₹)", value="", placeholder="0")
                    final_phonepe = s3.text_input("Final Settlement PhonePe (₹)", value="", placeholder="0")

                    disc_v = zint(discount)
                    fc_v = zint(final_cash)
                    fp_v = zint(final_phonepe)
                    net_payable = max(0.0, gross_bill - disc_v)
                    paid_total = already_paid + fc_v + fp_v
                    balance_due = net_payable - paid_total

                    st.info(
                        f"**Gross Bill:** ₹{int(round(gross_bill)):,} | **Advance/Paid:** ₹{int(round(already_paid)):,} | "
                        f"**Balance After Advance:** ₹{int(round(balance_after_advance)):,} | **Net Payable:** ₹{int(round(net_payable)):,} | "
                        f"**Balance Due:** ₹{int(round(balance_due)):,}"
                    )

                    diag = st.text_input("Final Diagnosis", value="", placeholder="Enter final diagnosis")
                    summary_txt = st.text_area("Discharge Summary & Advice / Medications", value="", height=110, placeholder="Treatment given, discharge medicines, advice...")
                    fup_dt = st.date_input("Follow-up Date", value=now_ist().date() + timedelta(days=5), format="DD-MM-YYYY")

                    if st.form_submit_button("🏁 Complete Final Discharge & Release Bed", use_container_width=True):
                        res = api_call({
                            "action": "discharge_patient",
                            "ip_no": d_ip,
                            "discharge_date": dis_dt_str,
                            "diagnosis": diag.strip(),
                            "discharge_summary": summary_txt.strip(),
                            "follow_up_date": fmt_ddmmyyyy(fup_dt),
                            "total_bill": gross_bill,
                            "discount": disc_v,
                            "net_payable": net_payable,
                            "paid_total": paid_total,
                            "balance_due": balance_due,
                            "final_cash": fc_v,
                            "final_phonepe": fp_v,
                            "staff_name": active_staff,
                        }, refresh_cache=True)
                        if res.get("ok"):
                            st.session_state["dis_form_seq"] = dis_fk + 1
                            st.session_state["reprint_target_ip"] = d_ip
                            st.session_state.pop("show_prov_bill_ip", None)
                            st.success(f"Discharged {d_ip}! Bed {d_pt['unit_id']} is now Vacant.")
                            st.rerun()
                        else:
                            st.error(res.get("error"))

    if patients:
        st.divider()
        st.subheader("🖨️ Re-Print Admission Slip / Final Discharge Bill")
        all_opts = ["Select"] + [f"{p['ip_no']} — {p['patient_name']} ({p['status']} | Room {p['unit_id']})" for p in reversed(patients)]
        default_idx = 0
        if "reprint_target_ip" in st.session_state:
            for i, lbl in enumerate(all_opts):
                if lbl.startswith(st.session_state["reprint_target_ip"]):
                    default_idx = i
                    break
        rp_lbl = st.selectbox("Select Patient Record to Re-Print", all_opts, index=default_idx, key="rp_sel")
        if rp_lbl != "Select":
            rp_ip = rp_lbl.split("—")[0].strip()
            rp_pt = next(p for p in patients if p["ip_no"] == rp_ip)
            rp_tx = [
                x for x in entries
                if str(x.get("ip_no", "")).strip() == rp_ip
                and str(x.get("patient_name", "")).strip().lower() == str(rp_pt.get("patient_name", "")).strip().lower()
            ]
            base_rm_rt = room_rate_map.get(str(rp_pt.get("unit_id", "")).strip(), 0.0)

            doc_choice = st.radio("Document Type", ["Discharge Summary & Final Bill", "Admission Slip"], horizontal=True)
            if doc_choice == "Admission Slip":
                body = f"""
                <div class="doc-badge">IN-PATIENT ADMISSION SLIP</div>
                <table>
                  <tr><th>IP Number</th><td><strong>{rp_pt['ip_no']}</strong></td><th>Admit Date</th><td><strong>{rp_pt['admit_date']}</strong></td></tr>
                  <tr><th>Patient Name</th><td>{rp_pt['patient_name']}</td><th>Age / Sex</th><td>{rp_pt['age_sex']}</td></tr>
                  <tr><th>Room / Bed</th><td><strong>{format_room_display(rp_pt, base_rm_rt)}</strong></td><th>Phone</th><td>{rp_pt['phone']}</td></tr>
                  <tr><th>Aadhar Number</th><td>{rp_pt.get('aadhar_no') or '-'}</td><th>Doctor</th><td>{rp_pt['doctor_name']}</td></tr>
                  <tr><th>Address</th><td colspan="3">{rp_pt.get('address') or '-'}</td></tr>
                  <tr><th>Reg Fee</th><td>₹{int(num(rp_pt['reg_fee'])):,}</td><th>Advance Paid</th><td><strong>₹{int(num(rp_pt['advance_paid'])):,}</strong></td></tr>
                </table>
                """
                render_print_html(f"Admission Slip — {rp_ip}", body, logo_b64, show_signatures=True)
            else:
                dis_d = rp_pt.get("discharge_date") or today_ddmmyyyy()
                s_days = calc_stay_days(rp_pt.get("admit_date", ""), dis_d)
                d_rate = num(rp_pt.get("daily_rate_snapshot", 0))
                disc_a = num(rp_pt.get("discount"))
                is_prov = str(rp_pt.get("status", "")).strip() == "Admitted"
                body = build_bill_html(
                    pt_obj=rp_pt,
                    tx_list=rp_tx,
                    dis_d=dis_d,
                    s_days=s_days,
                    d_rate=d_rate,
                    disc_a=disc_a,
                    extra_paid_now=0,
                    is_provisional=is_prov,
                    base_room_rate=base_rm_rt,
                )
                render_print_html(f"{'Estimate Bill' if is_prov else 'Final Bill & Summary'} — {rp_ip}", body, logo_b64, show_signatures=not is_prov)

# ==============================================================================
# PAGE 4: EXPENDITURE & OWNER HANDOVER
# ==============================================================================
elif cur_page == "💸 Expenditure & Handover":
    render_back_bar("💸 Expenditure & Owner Handover")
    ho_dt = st.date_input("Select Date", value=now_ist().date(), format="DD-MM-YYYY", key="ho_dt")
    ho_dt_str = fmt_ddmmyyyy(ho_dt)

    day_entries = [x for x in entries if str(x.get("date", "")).strip() == ho_dt_str]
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
    ])
    wa_url = f"https://wa.me/{OWNER_WHATSAPP}?text={quote(wa_text)}"
    st.markdown(f'<a class="wa-btn" href="{wa_url}" target="_blank">📲 Send Handover Report on WhatsApp</a>', unsafe_allow_html=True)

    if day_exps:
        st.markdown(f"#### Today's Expenditures ({ho_dt_str}) — View / Edit")
        st.dataframe(pd.DataFrame(day_exps), use_container_width=True, hide_index=True)
        ex_opts_p4 = ["Select"] + [f"{x['exp_id']} | {x['category']} — {x.get('description','')} (₹{x['amount']})" for x in reversed(day_exps)]
        sel_ex_p4 = st.selectbox("Select Expenditure to Edit", ex_opts_p4, index=0, key="p4_ex_edit_sel")
        if sel_ex_p4 != "Select":
            p4_ex_id = sel_ex_p4.split("|")[0].strip()
            p4_ex_obj = next(x for x in day_exps if x["exp_id"] == p4_ex_id)
            ex_cats = ["Medicine Purchase", "Oxygen Refill", "Housekeeping / Cleaning", "Lab / Outsource", "Staff Tea / Snacks", "Maintenance", "Other"]
            with st.form(f"p4_edit_exp_{p4_ex_id}"):
                ec1, ec2, ec3, ec4 = st.columns([1.4, 2, 1, 1])
                nex_cat = ec1.selectbox("Category", ex_cats, index=ex_cats.index(p4_ex_obj.get("category")) if p4_ex_obj.get("category") in ex_cats else 0)
                nex_desc = ec2.text_input("Details", value=p4_ex_obj.get("description", ""))
                nex_cash = ec3.text_input("Cash (₹)", value=str(int(num(p4_ex_obj.get("cash", 0)))))
                nex_pp = ec4.text_input("PhonePe (₹)", value=str(int(num(p4_ex_obj.get("phonepe", 0)))))
                if st.form_submit_button("💾 Save Expenditure Changes", use_container_width=True):
                    if is_date_locked(p4_ex_obj.get("date", ho_dt_str), active_staff):
                        st.error("🔒 Handover completed for this date. Only Dr K.V.Ram Kumar can edit.")
                    else:
                        res = api_call({
                            "action": "update_expense", "exp_id": p4_ex_id, "date": p4_ex_obj.get("date", ho_dt_str),
                            "category": nex_cat, "description": nex_desc.strip(), "cash": zint(nex_cash), "phonepe": zint(nex_pp),
                            "staff_name": active_staff,
                        }, refresh_cache=True)
                        if res.get("ok"):
                            st.success("Expenditure updated!")
                            st.rerun()

# ==============================================================================
# PAGE 5: 1-MONTH HISTORY & EDIT / SAVE / CONFIRM DELETE
# ==============================================================================
elif cur_page == "📂 1-Month History & Edit":
    render_back_bar("📂 1-Month History & Edit / Save")

    h_tab1, h_tab2, h_tab3, h_tab4 = st.tabs([
        "🛏️ Patients & Admission Slip",
        "💳 Entries / Charges",
        "💸 Expenses & Handovers",
        "⚙️ Tariffs",
    ])

    with h_tab1:
        p_1m = [p for p in patients if is_within_1_month(p.get("admit_date", ""))]
        st.caption(f"Showing {len(p_1m)} patient records from the last 30 days")
        if p_1m:
            st.dataframe(pd.DataFrame(p_1m), use_container_width=True, hide_index=True)
            st.markdown("#### ✏️ Edit Admission Slip / Patient / Summary or 🗑️ Confirm Delete")
            p_opts = ["Select"] + [f"{p['ip_no']} — {p['patient_name']} (Room {p['unit_id']} | {p['status']})" for p in reversed(p_1m)]
            sel_p = st.selectbox("Select Patient", p_opts, index=0, key="hist_p_sel")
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

                        n_diag = st.text_input("Diagnosis", value=hobj.get("diagnosis", ""))
                        n_sum = st.text_area("Discharge Summary", value=hobj.get("discharge_summary", ""), height=75)
                        if st.form_submit_button("💾 Save Admission / Patient Changes", use_container_width=True):
                            if is_date_locked(hobj.get("admit_date", ""), active_staff):
                                st.error("🔒 Handover completed for this date. Only Dr K.V.Ram Kumar can edit.")
                            else:
                                res = api_call({
                                    "action": "update_patient", "ip_no": hip, "new_ip_no": n_ip.strip(),
                                    "patient_name": n_name.strip(), "age_sex": n_age.strip(), "phone": n_ph.strip(),
                                    "address": n_addr.strip(), "aadhar_no": n_aadhar.strip(),
                                    "unit_id": n_unit, "doctor_name": n_doc.strip(), "daily_rate_snapshot": zint(n_rt),
                                    "reg_fee": zint(n_reg), "advance_paid": zint(n_adv),
                                    "diagnosis": n_diag.strip(), "discharge_summary": n_sum.strip(), "staff_name": active_staff,
                                }, refresh_cache=True)
                                if res.get("ok"):
                                    st.success("Admission / Patient details updated!")
                                    st.rerun()
                                else:
                                    st.error(res.get("error"))
                with c2:
                    st.warning(f"Delete **{hip}** ({hobj.get('patient_name')})?")
                    chk_p = st.checkbox("Confirm Delete Patient Record", key="chk_del_pt")
                    if st.button("🗑️ Delete Patient", disabled=not chk_p, use_container_width=True):
                        res = api_call({"action": "delete_row", "sheet_name": "IP_Patients", "ref_id": hip}, refresh_cache=True)
                        if res.get("ok"):
                            st.success("Patient record deleted & bed freed.")
                            st.rerun()

    with h_tab2:
        e_1m = [x for x in entries if is_within_1_month(x.get("date", ""))]
        st.caption(f"Showing {len(e_1m)} entries from the last 30 days")
        if e_1m:
            st.dataframe(pd.DataFrame(e_1m), use_container_width=True, hide_index=True)
            st.markdown("#### ✏️ Edit / Save or 🗑️ Confirm Delete Entry")
            e_opts = ["Select"] + [f"{x['entry_id']} | {x['ip_no']} | {x['entry_type']} (₹{x['amount']})" for x in reversed(e_1m)]
            sel_e = st.selectbox("Select Entry", e_opts, index=0, key="hist_e_sel")
            if sel_e != "Select":
                heid = sel_e.split("|")[0].strip()
                eobj = next(x for x in e_1m if x["entry_id"] == heid)
                unit_choices = ["Half Day", "Hour", "Day", "Visit", "Test", "Fixed"]
                with st.form(f"edit_hist_entry_form_{heid}"):
                    u1, u2, u3, u4 = st.columns(4)
                    nb = u1.selectbox("Unit", unit_choices, index=unit_choices.index(eobj.get("unit_basis", "Day")) if eobj.get("unit_basis") in unit_choices else 2)
                    nq = u2.text_input("Qty", value=str(eobj.get("qty_val", 1)))
                    nr = u3.text_input("Rate (₹)", value=str(int(num(eobj.get("rate", 0)))))
                    nd = u4.text_input("Description", value=eobj.get("description", ""))
                    u5, u6 = st.columns(2)
                    nc = u5.text_input("Cash (₹)", value=str(int(num(eobj.get("cash", 0)))))
                    np = u6.text_input("PhonePe (₹)", value=str(int(num(eobj.get("phonepe", 0)))))
                    if st.form_submit_button("💾 Save Entry Changes", use_container_width=True):
                        if is_date_locked(eobj.get("date", ""), active_staff):
                            st.error("🔒 Handover completed for this date. Only Dr K.V.Ram Kumar can edit.")
                        else:
                            res = api_call({
                                "action": "update_entry", "entry_id": heid, "entry_type": eobj.get("entry_type"),
                                "unit_basis": nb, "qty_val": max(0.5, zfloat(nq, 1.0)), "rate": zint(nr), "description": nd.strip(),
                                "cash": zint(nc), "phonepe": zint(np), "staff_name": active_staff,
                            }, refresh_cache=True)
                            if res.get("ok"):
                                st.success("Entry updated!")
                                st.rerun()
                chk_e = st.checkbox(f"Confirm Delete Entry {heid}", key="chk_del_hist_e")
                if st.button("🗑️ Delete Entry", disabled=not chk_e):
                    res = api_call({"action": "delete_row", "sheet_name": "IP_Entries", "ref_id": heid}, refresh_cache=True)
                    if res.get("ok"):
                        st.success("Entry deleted!")
                        st.rerun()

    with h_tab3:
        ex_1m = [x for x in expenses if is_within_1_month(x.get("date", ""))]
        ho_1m = [x for x in handovers if is_within_1_month(x.get("date", ""))]
        st.markdown(f"**Expenses (Last 30 Days — {len(ex_1m)})**")
        if ex_1m:
            st.dataframe(pd.DataFrame(ex_1m), use_container_width=True, hide_index=True)
            ex_ids = ["Select"] + [f"{x['exp_id']} | {x['date']} | {x['category']} (₹{x['amount']})" for x in reversed(ex_1m)]
            sel_ex = st.selectbox("Select Expense to Edit / Delete", ex_ids, index=0, key="del_ex_sel")
            if sel_ex != "Select":
                ex_id_val = sel_ex.split("|")[0].strip()
                ex_obj = next(x for x in ex_1m if x["exp_id"] == ex_id_val)
                ex_cats = ["Medicine Purchase", "Oxygen Refill", "Housekeeping / Cleaning", "Lab / Outsource", "Staff Tea / Snacks", "Maintenance", "Other"]
                with st.form(f"h_edit_exp_{ex_id_val}"):
                    he1, he2, he3, he4 = st.columns([1.4, 2, 1, 1])
                    hec = he1.selectbox("Category", ex_cats, index=ex_cats.index(ex_obj.get("category")) if ex_obj.get("category") in ex_cats else 0)
                    hed = he2.text_input("Details", value=ex_obj.get("description", ""))
                    heca = he3.text_input("Cash (₹)", value=str(int(num(ex_obj.get("cash", 0)))))
                    hepp = he4.text_input("PhonePe (₹)", value=str(int(num(ex_obj.get("phonepe", 0)))))
                    if st.form_submit_button("💾 Save Expense Changes", use_container_width=True):
                        res = api_call({
                            "action": "update_expense", "exp_id": ex_id_val, "date": ex_obj.get("date"),
                            "category": hec, "description": hed.strip(), "cash": zint(heca), "phonepe": zint(hepp),
                            "staff_name": active_staff,
                        }, refresh_cache=True)
                        if res.get("ok"):
                            st.success("Expense updated!")
                            st.rerun()
                chk_ex = st.checkbox(f"Confirm Delete {ex_id_val}", key="chk_del_ex")
                if st.button("🗑️ Delete Expense", disabled=not chk_ex):
                    res = api_call({"action": "delete_row", "sheet_name": "IP_Expenses", "ref_id": ex_id_val}, refresh_cache=True)
                    if res.get("ok"):
                        st.success("Expense deleted!")
                        st.rerun()

        st.markdown(f"**Owner Handovers (Last 30 Days — {len(ho_1m)})**")
        if ho_1m:
            st.dataframe(pd.DataFrame(ho_1m), use_container_width=True, hide_index=True)
            ho_ids = ["Select"] + [f"{x['handover_id']} | {x['date']} | Handed ₹{x['handed_over_owner']}" for x in reversed(ho_1m)]
            sel_ho = st.selectbox("Select Handover to Edit / Delete", ho_ids, index=0, key="edit_ho_sel")
            if sel_ho != "Select":
                ho_id_val = sel_ho.split("|")[0].strip()
                ho_obj = next(x for x in ho_1m if x["handover_id"] == ho_id_val)
                with st.form(f"h_edit_ho_{ho_id_val}"):
                    hh1, hh2 = st.columns([1.2, 2.5])
                    nho_amt = hh1.text_input("Handed Over to Owner (₹)", value=str(int(num(ho_obj.get("handed_over_owner", 0)))))
                    nho_notes = hh2.text_input("Notes", value=ho_obj.get("notes", ""))
                    if st.form_submit_button("💾 Save Handover Changes", use_container_width=True):
                        res = api_call({
                            "action": "update_handover", "handover_id": ho_id_val,
                            "handed_over_owner": zint(nho_amt), "notes": nho_notes.strip(), "staff_name": active_staff,
                        }, refresh_cache=True)
                        if res.get("ok"):
                            st.success("Handover updated!")
                            st.rerun()
                chk_ho = st.checkbox(f"Confirm Delete {ho_id_val}", key="chk_del_ho")
                if st.button("🗑️ Delete Handover", disabled=not chk_ho):
                    res = api_call({"action": "delete_row", "sheet_name": "IP_Handover", "ref_id": ho_id_val}, refresh_cache=True)
                    if res.get("ok"):
                        st.success("Handover deleted!")
                        st.rerun()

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
