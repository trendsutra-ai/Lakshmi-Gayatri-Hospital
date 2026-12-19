import base64
import os
from datetime import datetime, timedelta, timezone
from urllib.parse import quote
import pandas as pd
import requests
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(
    page_title="Lakshmi Gayatri Hospital — IP & OT",
    page_icon="🏥",
    layout="wide",
    initial_sidebar_state="collapsed",
)

IST = timezone(timedelta(hours=5, minutes=30))

HOSPITAL_NAME = "Lakshmi Gayatri Hospital"
HOSPITAL_ADDRESS = "D. NO. 45-47-36/2/2, Madeti Gardens, Akkayyapalem, Visakhapatnam-530016, Andhrapradesh"
HOSPITAL_CONTACT = "Contact : 9090324252"
OWNER_WHATSAPP = "919090324252"

# Exact Staff PINs requested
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
    for fname in ["lg_logo.png", "transparent.png", "logo.png"]:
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


def num(v) -> float:
    try:
        return float(str(v).replace(",", "").strip() or 0)
    except Exception:
        return 0.0


def zint(val) -> int:
    return int(val) if val is not None else 0


def calc_stay_days(admit_ddmmyyyy: str, dis_ddmmyyyy: str) -> int:
    d1 = parse_ddmmyyyy(admit_ddmmyyyy)
    d2 = parse_ddmmyyyy(dis_ddmmyyyy)
    if d1 and d2:
        return max(1, (d2 - d1).days)
    return 1


def suggest_next_ip(patients_list: list) -> str:
    yr = now_ist().strftime("%Y")
    max_n = 0
    for p in patients_list:
        s = str(p.get("ip_no", ""))
        if s.startswith(f"IP-{yr}"):
            tail = s.replace(f"IP-{yr}", "")
            if tail.isdigit():
                max_n = max(max_n, int(tail))
    return f"IP-{yr}{max_n + 1:03d}"


def go_to_page(page_name: str):
    st.session_state["nav_page"] = page_name
    st.rerun()


def render_back_bar(current_title: str):
    b1, b2 = st.columns([1.3, 6.7])
    with b1:
        if st.button("⬅️ Back to Home", key=f"back_{current_title}", use_container_width=True):
            go_to_page("🏠 Home (Beds & Admit)")
    with b2:
        st.markdown(f"### {current_title}")


def render_print_html(title: str, body_html: str, logo_b64: str):
    logo_tag = (
        f'<img src="data:image/png;base64,{logo_b64}" style="width:74px;height:74px;object-fit:contain;" />'
        if logo_b64
        else '<div style="width:68px;height:68px;border:2px solid #0b3d91;border-radius:50%;display:flex;align-items:center;justify-content:center;font-weight:800;color:#d32f2f;font-size:22px;">LG</div>'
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
      .doc-badge {{ text-align: center; font-weight: 800; font-size: 14px; background: #e0e7ff; color: #1e3a8a; padding: 5px; border-radius: 4px; margin-bottom: 10px; }}
      table {{ width: 100%; border-collapse: collapse; font-size: 12.5px; margin-top: 8px; }}
      th, td {{ border: 1px solid #cbd5e1; padding: 6px 8px; text-align: left; color: #111827; }}
      th {{ background: #f1f5f9; font-weight: 700; }}
      .r {{ text-align: right; }}
      .sig {{ display: flex; justify-content: space-between; margin-top: 28px; font-size: 12px; font-weight: 700; color: #111827; }}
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
        <div class="sig"><span>Reception / Cashier Sign</span><span>Authorized Signatory / Doctor</span></div>
      </div>
    </body>
    </html>
    """
    components.html(html, height=560, scrolling=True)


# ---------------- THEME TOGGLE (DEFAULT DARK, POLISHED LIGHT MODE) ----------------
if "ui_theme" not in st.session_state:
    st.session_state["ui_theme"] = "Dark"

is_dark = st.session_state["ui_theme"] == "Dark"

if is_dark:
    css_vars = """
      --bg: #0b1120; --surface: #111827; --input-bg: #0f172a;
      --text: #f1f5f9; --muted: #94a3b8; --border: #334155;
      --btn-sec-bg: #1e293b; --btn-sec-text: #f8fafc; --btn-sec-border: #475569;
      --vac-bg: #052e16; --vac-bdr: #22c55e; --occ-bg: #450a0a; --occ-bdr: #ef4444; --ot-bg: #172554; --ot-bdr: #3b82f6;
      --banner-bg: linear-gradient(90deg, #0f172a 0%, #1e3a8a 50%, #0f172a 100%);
    """
else:
    css_vars = """
      --bg: #f1f5f9; --surface: #ffffff; --input-bg: #ffffff;
      --text: #0f172a; --muted: #475569; --border: #cbd5e1;
      --btn-sec-bg: #ffffff; --btn-sec-text: #0f172a; --btn-sec-border: #94a3b8;
      --vac-bg: #dcfce7; --vac-bdr: #16a34a; --occ-bg: #fee2e2; --occ-bdr: #dc2626; --ot-bg: #dbeafe; --ot-bdr: #2563eb;
      --banner-bg: linear-gradient(90deg, #1e3a8a 0%, #1d4ed8 50%, #1e3a8a 100%);
    """

st.markdown(
    f"""
    <style>
      :root {{ {css_vars} }}
      html, body, [data-testid="stAppViewContainer"], [data-testid="stMain"], .stApp {{
        background-color: var(--bg) !important;
        color: var(--text) !important;
      }}
      header[data-testid="stHeader"] {{ background: transparent !important; }}
      div[data-testid="stToolbarActions"], button[data-testid="stHeaderActionButton"],
      a[data-testid="stHeaderActionButton"], .stAppDeployButton, [data-testid="stDecoration"] {{
        display: none !important;
      }}
      .block-container {{ padding-top: 2.0rem !important; padding-bottom: 1.5rem !important; max-width: 1300px; }}

      .hosp-banner {{
        display: flex; align-items: center; justify-content: center; text-align: center; gap: 20px;
        background: var(--banner-bg); border: 2px solid #2563eb; border-radius: 12px;
        padding: 15px 22px; margin: 2px auto 10px auto; box-shadow: 0 4px 12px rgba(15,23,42,0.22);
      }}
      .hosp-name {{ font-size: 31px; font-weight: 900; color: #ffffff; margin: 0; line-height: 1.2; }}
      .hosp-addr {{ font-size: 13.5px; color: #e2e8f0; margin: 4px 0 0 0; line-height: 1.35; }}

      /* Fix buttons in BOTH Dark and Light modes */
      button[kind="secondary"], .stButton > button:not([kind="primary"]) {{
        background-color: var(--btn-sec-bg) !important;
        color: var(--btn-sec-text) !important;
        border: 1px solid var(--btn-sec-border) !important;
        font-weight: 600 !important;
      }}
      button[kind="secondary"]:hover, .stButton > button:not([kind="primary"]):hover {{
        border-color: #2563eb !important;
        color: #2563eb !important;
      }}

      /* Fix inputs & disabled inputs in BOTH modes */
      input, textarea, select, [data-baseweb="select"] > div {{
        background-color: var(--input-bg) !important;
        color: var(--text) !important;
        border-color: var(--border) !important;
      }}
      input::placeholder, textarea::placeholder {{ color: var(--muted) !important; opacity: 1 !important; }}

      div[data-testid="stForm"] {{
        background-color: var(--surface) !important;
        border: 1px solid var(--border) !important;
        border-radius: 10px;
        padding: 14px !important;
      }}

      .bed-card {{
        border-radius: 8px; padding: 9px 11px; margin-bottom: 8px;
        border: 1.5px solid var(--border); font-size: 12.5px; line-height: 1.4;
        color: var(--text) !important;
      }}
      .bed-vacant {{ background: var(--vac-bg); border-color: var(--vac-bdr); }}
      .bed-occ    {{ background: var(--occ-bg); border-color: var(--occ-bdr); }}
      .bed-ot     {{ background: var(--ot-bg); border-color: var(--ot-bdr); }}

      .wa-btn {{
        display: inline-block; background: #16a34a; color: #ffffff !important;
        font-weight: 700; padding: 9px 16px; border-radius: 8px; text-decoration: none;
        font-size: 14px; border: 1px solid #22c55e;
      }}
      .wa-btn:hover {{ background: #15803d; }}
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

# Theme toggle row
t_col1, t_col2 = st.columns([8.2, 1.8])
with t_col2:
    theme_choice = st.radio(
        "Theme",
        ["Dark", "Light"],
        index=0 if is_dark else 1,
        horizontal=True,
        label_visibility="collapsed",
        key="theme_radio",
    )
    if theme_choice != st.session_state["ui_theme"]:
        st.session_state["ui_theme"] = theme_choice
        st.rerun()

# ---------------- LOGIN GATE (LOCKED STAFF NAME + REQUESTED PINS) ----------------
staff_pins = get_staff_pins()
if "locked_staff" not in st.session_state:
    st.markdown("### 🔐 Reception / Staff Login")
    l1, l2, l3 = st.columns([1.2, 2, 1.2])
    with l2:
        with st.form("staff_login_form"):
            sel_user = st.selectbox("Select Staff Name", list(staff_pins.keys()))
            pin_in = st.text_input("Enter 4-Digit PIN", type="password", placeholder="****")
            if not get_script_url():
                url_in = st.text_input("Apps Script Web App URL", placeholder="https://script.google.com/macros/s/.../exec")
            else:
                url_in = ""
            if st.form_submit_button("🔓 Login & Lock Name", use_container_width=True):
                if pin_in.strip() == str(staff_pins[sel_user]):
                    if url_in.strip():
                        st.session_state["ip_script_url"] = url_in.strip()
                    st.session_state["locked_staff"] = sel_user
                    st.session_state["nav_page"] = "🏠 Home (Beds & Admit)"
                    st.rerun()
                else:
                    st.error("తప్పు PIN! దయచేసి సరైన PIN ఎంటర్ చేయండి.")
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
    st.text_input("🔒 Logged-in Staff (Locked)", value=active_staff, disabled=True)
with top2:
    st.text_input("📅 Date (DD-MM-YYYY)", value=today_ddmmyyyy(), disabled=True)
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
    "🏠 Home (Beds & Admit)",
    "💉 Daily Charges (Hour / Day / OT)",
    "🧾 Discharge & Re-Print",
    "💸 Expenditure & Owner Handover",
    "📂 1-Month History & Edit/Delete",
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
admitted_pts = [p for p in patients if str(p.get("status", "")).strip() == "Admitted"]
cur_page = st.session_state["nav_page"]

# ==============================================================================
# PAGE 1: HOME (20 BEDS + OT & NEW ADMISSION WITH MANUAL IP NUMBER)
# ==============================================================================
if cur_page == "🏠 Home (Beds & Admit)":
    st.subheader("Floor-Wise Rooms & Beds (20 Beds + OT)")
    for flr in ["1st Floor", "2nd Floor", "3rd Floor", "OT Block"]:
        flr_rooms = [r for r in rooms if str(r.get("floor", "")).strip() == flr]
        if not flr_rooms:
            continue
        st.markdown(f"**{flr}**")
        cols = st.columns(4)
        for idx, rm in enumerate(flr_rooms):
            uid = rm.get("unit_id", "")
            cat = rm.get("category", "")
            rt = int(num(rm.get("daily_rate", 0)))
            stt = str(rm.get("status", "Vacant")).strip()
            cip = str(rm.get("current_ip_no", "")).strip()
            pt_match = next((p for p in admitted_pts if p.get("ip_no") == cip), None)
            pt_label = f"<br/><b>{cip}</b> — {pt_match.get('patient_name')}" if pt_match else ""
            css_cls = "bed-ot" if uid == "OT" else ("bed-occ" if stt == "Occupied" else "bed-vacant")
            badge = "🔵 OT" if uid == "OT" else ("🔴 Occupied" if stt == "Occupied" else "🟢 Vacant")
            with cols[idx % 4]:
                st.markdown(
                    f"""
                    <div class="bed-card {css_cls}">
                      <div style="display:flex;justify-content:space-between;">
                        <strong>Room {uid}</strong><span>{badge}</span>
                      </div>
                      <div>{cat} • <b>₹{rt:,}/day</b>{pt_label}</div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

    st.divider()
    st.subheader("➕ New IP Admission (Custom / Manual IP Number)")
    vacant_rooms = [
        r for r in rooms
        if str(r.get("status", "")).strip() != "Occupied" or str(r.get("unit_id", "")).strip() == "OT"
    ]
    room_options = [
        f"{r.get('unit_id')} | {r.get('floor')} | {r.get('category')} (₹{int(num(r.get('daily_rate')))}/day)"
        for r in vacant_rooms
    ]
    default_ip_suggestion = suggest_next_ip(patients)

    with st.form("admit_form", clear_on_submit=True):
        a0, a1, a2, a3 = st.columns([1.3, 2, 1, 1.5])
        custom_ip_no = a0.text_input("IP Number (Editable)*", value=default_ip_suggestion, placeholder="IP-2026001")
        pt_name = a1.text_input("Patient Name *", placeholder="Enter patient full name")
        age_sex = a2.text_input("Age / Sex *", placeholder="45 / M")
        phone = a3.text_input("Mobile Number", placeholder="9876543210")

        b0, b1, b2, b3 = st.columns([1.5, 2.3, 1.2, 1.1])
        doc_name = b0.selectbox("Consulting Doctor", DOCTOR_LIST)
        sel_room_lbl = b1.selectbox("Select Vacant Room / Bed *", room_options if room_options else ["No Vacant Rooms"])
        admit_dt = b2.date_input("Admit Date", value=now_ist().date(), format="DD-MM-YYYY")
        default_reg = int(rate_map.get("REG_FEE", 200))
        reg_mode = b3.selectbox("Reg Fee Mode", ["Cash", "PhonePe"])

        c1, c2, c3, c4 = st.columns(4)
        reg_amt = c1.number_input("Reg Fee (₹)", min_value=0, value=default_reg, step=50, placeholder="200")
        adv_cash = c2.number_input("Advance Cash (₹)", min_value=0, value=None, step=500, placeholder="0")
        adv_phonepe = c3.number_input("Advance PhonePe (₹)", min_value=0, value=None, step=500, placeholder="0")
        override_rate = c4.number_input("Custom Room Rate/Day (₹)", min_value=0, value=None, step=500, placeholder="0")

        if st.form_submit_button("✅ Save Admission", use_container_width=True):
            if not pt_name.strip() or not custom_ip_no.strip() or not room_options:
                st.warning("IP Number, Patient Name మరియు Vacant Room తప్పనిసరి.")
            else:
                unit_id = sel_room_lbl.split("|")[0].strip()
                r_fee = zint(reg_amt)
                a_cash = zint(adv_cash)
                a_pp = zint(adv_phonepe)
                c_rt = zint(override_rate)
                res = api_call({
                    "action": "admit_patient",
                    "ip_no": custom_ip_no.strip(),
                    "admit_date": fmt_ddmmyyyy(admit_dt),
                    "patient_name": pt_name.strip(),
                    "age_sex": age_sex.strip(),
                    "phone": phone.strip(),
                    "doctor_name": doc_name,
                    "unit_id": unit_id,
                    "daily_rate": c_rt,
                    "reg_cash": r_fee if reg_mode == "Cash" else 0,
                    "reg_phonepe": r_fee if reg_mode == "PhonePe" else 0,
                    "adv_cash": a_cash,
                    "adv_phonepe": a_pp,
                    "staff_name": active_staff,
                }, refresh_cache=True)
                if res.get("ok"):
                    st.session_state["print_slip_data"] = {
                        "ip_no": res["ip_no"],
                        "admit_date": fmt_ddmmyyyy(admit_dt),
                        "patient_name": pt_name.strip(),
                        "age_sex": age_sex.strip(),
                        "phone": phone.strip(),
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
          <tr><th>Doctor</th><td>{s['doctor_name']}</td><th>Reg Fee Paid</th><td>₹{int(s['reg_fee']):,}</td></tr>
          <tr><th>Advance Paid</th><td colspan="3"><strong>₹{int(s['advance']):,}</strong></td></tr>
        </table>
        """
        render_print_html(f"Admission Slip — {s['ip_no']}", body, logo_b64)

# ==============================================================================
# PAGE 2: DAILY CHARGES (HOUR / DAY / OT / ADVANCE) + EDIT/DELETE
# ==============================================================================
elif cur_page == "💉 Daily Charges (Hour / Day / OT)":
    render_back_bar("💉 Daily Charges (1 Hour / 1 Day / OT) & Advance")
    if not admitted_pts:
        st.info("ప్రస్తుతం Admitted పేషెంట్లు ఎవరూ లేరు.")
    else:
        pt_opts = [f"{p['ip_no']} — {p['patient_name']} (Room {p['unit_id']})" for p in admitted_pts]
        sel_pt_lbl = st.selectbox("Select Admitted Patient", pt_opts, key="chg_pt")
        sel_ip = sel_pt_lbl.split("—")[0].strip()
        cur_pt = next(p for p in admitted_pts if p["ip_no"] == sel_ip)

        charge_defaults = {
            "Oxygen": (int(rate_map.get("OXYGEN", 150)), "Hour"),
            "OT Charge": (int(rate_map.get("OT_CHARGE", 5000)), "Hour"),
            "RBS": (int(rate_map.get("RBS", 100)), "Test"),
            "Referral Dr": (int(rate_map.get("REFERRAL_DR", 1000)), "Visit"),
            "Advance": (0, "Fixed"),
            "Lab / Scan": (0, "Test"),
            "Nursing / Extra": (0, "Day"),
        }
        e_type = st.selectbox("Select Charge / Entry Type", list(charge_defaults.keys()), key="etype_sel")
        def_rt, def_unit = charge_defaults[e_type]
        unit_choices = ["Hour", "Day", "Visit", "Test", "Fixed"]
        u_idx = unit_choices.index(def_unit) if def_unit in unit_choices else 0

        with st.form("entry_form", clear_on_submit=True):
            e1, e2, e3, e4 = st.columns([1.2, 1.1, 1.1, 1.3])
            e_dt = e1.date_input("Date", value=now_ist().date(), format="DD-MM-YYYY")
            e_basis = e2.selectbox("Work Unit (1 Hour / 1 Day)", unit_choices, index=u_idx)
            e_qty = e3.number_input(f"Qty ({e_basis}s)", min_value=0.5, value=1.0, step=0.5)
            e_rate = e4.number_input(f"Rate per {e_basis} (₹)", min_value=0, value=def_rt if def_rt > 0 else None, step=50, placeholder="0")

            f1, f2, f3 = st.columns([2, 1, 1])
            e_desc = f1.text_input("Notes / Procedure / Doctor Name", placeholder="e.g., Oxygen 3 Hours / OT 2 Hours")
            e_cash = f2.number_input("Paid Cash Now (₹)", min_value=0, value=None, step=100, placeholder="0")
            e_phonepe = f3.number_input("Paid PhonePe Now (₹)", min_value=0, value=None, step=100, placeholder="0")

            if st.form_submit_button("💾 Save Charge / Entry", use_container_width=True):
                rt_val = zint(e_rate)
                bill_amt = 0 if e_type == "Advance" else round(float(e_qty) * rt_val, 2)
                res = api_call({
                    "action": "add_entry",
                    "date": fmt_ddmmyyyy(e_dt),
                    "ip_no": cur_pt["ip_no"],
                    "patient_name": cur_pt["patient_name"],
                    "unit_id": cur_pt["unit_id"],
                    "entry_type": e_type,
                    "description": e_desc.strip() or f"{e_type} ({e_qty} {e_basis})",
                    "unit_basis": e_basis,
                    "qty_val": e_qty,
                    "rate": rt_val,
                    "amount": bill_amt,
                    "cash": zint(e_cash),
                    "phonepe": zint(e_phonepe),
                    "staff_name": active_staff,
                }, refresh_cache=True)
                if res.get("ok"):
                    st.success(f"Saved {e_type} ({e_qty} {e_basis} × ₹{rt_val} = ₹{int(bill_amt):,})!")
                    st.rerun()
                else:
                    st.error(res.get("error"))

        pt_entries = [x for x in entries if x.get("ip_no") == sel_ip]
        if pt_entries:
            st.markdown(f"#### Ledger for {cur_pt['ip_no']} — {cur_pt['patient_name']}")
            st.dataframe(pd.DataFrame(pt_entries), use_container_width=True, hide_index=True)

            with st.expander("✏️ Edit or 🗑️ Delete an Entry in this Ledger"):
                ent_ids = [f"{x['entry_id']} | {x['date']} | {x['entry_type']} (₹{x['amount']})" for x in pt_entries]
                sel_ent_lbl = st.selectbox("Select Entry", ent_ids, key="ed_ent_sel")
                sel_eid = sel_ent_lbl.split("|")[0].strip()
                ed_obj = next(x for x in pt_entries if x["entry_id"] == sel_eid)

                c_ed, c_del = st.columns([2, 1])
                with c_ed:
                    with st.form("edit_entry_form"):
                        u1, u2, u3 = st.columns(3)
                        new_basis = u1.selectbox("Unit", unit_choices, index=unit_choices.index(ed_obj.get("unit_basis", "Day")) if ed_obj.get("unit_basis") in unit_choices else 1)
                        new_qty = u2.number_input("Qty", min_value=0.5, value=max(0.5, num(ed_obj.get("qty_val", 1))), step=0.5)
                        new_rt = u3.number_input("Rate (₹)", min_value=0, value=int(num(ed_obj.get("rate", 0))), step=50)
                        u4, u5, u6 = st.columns([2, 1, 1])
                        new_desc = u4.text_input("Description", value=ed_obj.get("description", ""))
                        new_cash = u5.number_input("Cash (₹)", min_value=0, value=int(num(ed_obj.get("cash", 0))))
                        new_pp = u6.number_input("PhonePe (₹)", min_value=0, value=int(num(ed_obj.get("phonepe", 0))))
                        if st.form_submit_button("💾 Update & Save Entry", use_container_width=True):
                            res = api_call({
                                "action": "update_entry",
                                "entry_id": sel_eid,
                                "entry_type": ed_obj.get("entry_type"),
                                "unit_basis": new_basis,
                                "qty_val": new_qty,
                                "rate": new_rt,
                                "description": new_desc,
                                "cash": new_cash,
                                "phonepe": new_pp,
                                "staff_name": active_staff,
                            }, refresh_cache=True)
                            if res.get("ok"):
                                st.success("Entry updated!")
                                st.rerun()
                with c_del:
                    st.warning(f"Delete **{sel_eid}**?")
                    confirm_ent_del = st.checkbox("Yes, confirm delete this entry", key="chk_del_ent")
                    if st.button("🗑️ Delete Entry", disabled=not confirm_ent_del, use_container_width=True):
                        res = api_call({"action": "delete_row", "sheet_name": "IP_Entries", "ref_id": sel_eid}, refresh_cache=True)
                        if res.get("ok"):
                            st.success("Deleted!")
                            st.rerun()

# ==============================================================================
# PAGE 3: DISCHARGE & RE-PRINT CENTER
# ==============================================================================
elif cur_page == "🧾 Discharge & Re-Print":
    render_back_bar("🧾 Final Discharge & Re-Print Slips / Summaries")

    mode_sub = st.radio("Select Action", ["🏁 New Patient Discharge", "🖨️ Re-Print Admission Slip / Discharge Summary"], horizontal=True)

    if mode_sub == "🏁 New Patient Discharge":
        if not admitted_pts:
            st.info("Discharge చేయడానికి Admitted పేషెంట్లు లేరు.")
        else:
            d_opts = [f"{p['ip_no']} — {p['patient_name']} (Room {p['unit_id']} | Admit: {p['admit_date']})" for p in admitted_pts]
            sel_d_lbl = st.selectbox("Select Patient to Discharge", d_opts, key="dis_pt")
            d_ip = sel_d_lbl.split("—")[0].strip()
            d_pt = next(p for p in admitted_pts if p["ip_no"] == d_ip)

            dis_dt = st.date_input("Discharge Date", value=now_ist().date(), format="DD-MM-YYYY", key="dis_dt_in")
            dis_dt_str = fmt_ddmmyyyy(dis_dt)
            auto_days = calc_stay_days(d_pt["admit_date"], dis_dt_str)
            daily_rt = num(d_pt.get("daily_rate_snapshot", 0))

            pt_tx = [x for x in entries if x.get("ip_no") == d_ip]
            extra_charges = sum(num(x.get("amount")) for x in pt_tx if x.get("entry_type") not in ("Reg Fee", "Advance"))
            already_paid = sum(num(x.get("cash")) + num(x.get("phonepe")) for x in pt_tx)

            c1, c2, c3, c4 = st.columns(4)
            stay_days = c1.number_input("Room Days (1 Day basis)", min_value=1, value=auto_days)
            room_total = stay_days * daily_rt
            c2.metric("Room Package Total", f"₹{int(room_total):,}", f"{stay_days} Day(s) × ₹{int(daily_rt):,}")
            c3.metric("OT / Hour / Extras", f"₹{int(extra_charges):,}")
            c4.metric("Already Paid", f"₹{int(already_paid):,}")

            gross_bill = num(d_pt.get("reg_fee", 0)) + room_total + extra_charges

            with st.form("discharge_form"):
                s1, s2, s3 = st.columns(3)
                discount = s1.number_input("Discount (₹)", min_value=0, value=None, step=100, placeholder="0")
                final_cash = s2.number_input("Final Settlement Cash (₹)", min_value=0, value=None, step=100, placeholder="0")
                final_phonepe = s3.number_input("Final Settlement PhonePe (₹)", min_value=0, value=None, step=100, placeholder="0")

                disc_v = zint(discount)
                fc_v = zint(final_cash)
                fp_v = zint(final_phonepe)
                net_payable = max(0.0, gross_bill - disc_v)
                paid_total = already_paid + fc_v + fp_v
                balance_due = net_payable - paid_total

                st.info(
                    f"**Gross Bill:** ₹{int(gross_bill):,} | **Net Payable:** ₹{int(net_payable):,} | "
                    f"**Total Paid:** ₹{int(paid_total):,} | **Balance Due:** ₹{int(balance_due):,}"
                )

                diag = st.text_input("Final Diagnosis", placeholder="Enter final diagnosis")
                summary_txt = st.text_area("Discharge Summary & Advice / Medications", height=120, placeholder="Treatment given, discharge medicines, advice...")
                fup_dt = st.date_input("Follow-up Date", value=now_ist().date() + timedelta(days=5), format="DD-MM-YYYY")

                if st.form_submit_button("🏁 Complete Discharge & Release Bed", use_container_width=True):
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
                        st.session_state["reprint_target_ip"] = d_ip
                        st.success(f"Discharged {d_ip}! Bed {d_pt['unit_id']} is now Vacant.")
                        st.rerun()
                    else:
                        st.error(res.get("error"))

    if patients:
        st.divider()
        st.subheader("🖨️ Re-Print Admission Slip / Discharge Summary")
        all_opts = [f"{p['ip_no']} — {p['patient_name']} ({p['status']} | Room {p['unit_id']})" for p in reversed(patients)]
        default_idx = 0
        if "reprint_target_ip" in st.session_state:
            for i, lbl in enumerate(all_opts):
                if lbl.startswith(st.session_state["reprint_target_ip"]):
                    default_idx = i
                    break
        rp_lbl = st.selectbox("Select Patient Record to Re-Print", all_opts, index=default_idx, key="rp_sel")
        rp_ip = rp_lbl.split("—")[0].strip()
        rp_pt = next(p for p in patients if p["ip_no"] == rp_ip)
        rp_tx = [x for x in entries if x.get("ip_no") == rp_ip]

        doc_choice = st.radio("Document Type", ["Discharge Summary & Final Bill", "Admission Slip"], horizontal=True)
        if doc_choice == "Admission Slip":
            body = f"""
            <div class="doc-badge">IN-PATIENT ADMISSION SLIP (RE-PRINT)</div>
            <table>
              <tr><th>IP Number</th><td><strong>{rp_pt['ip_no']}</strong></td><th>Admit Date</th><td><strong>{rp_pt['admit_date']}</strong></td></tr>
              <tr><th>Patient Name</th><td>{rp_pt['patient_name']}</td><th>Age / Sex</th><td>{rp_pt['age_sex']}</td></tr>
              <tr><th>Room / Bed</th><td><strong>{rp_pt['unit_id']} ({rp_pt['room_category']})</strong></td><th>Phone</th><td>{rp_pt['phone']}</td></tr>
              <tr><th>Doctor</th><td>{rp_pt['doctor_name']}</td><th>Reg Fee</th><td>₹{int(num(rp_pt['reg_fee'])):,}</td></tr>
              <tr><th>Advance Paid</th><td colspan="3"><strong>₹{int(num(rp_pt['advance_paid'])):,}</strong></td></tr>
            </table>
            """
            render_print_html(f"Admission Slip — {rp_ip}", body, logo_b64)
        else:
            dis_d = rp_pt.get("discharge_date") or today_ddmmyyyy()
            s_days = calc_stay_days(rp_pt.get("admit_date", ""), dis_d)
            d_rate = num(rp_pt.get("daily_rate_snapshot", 0))
            r_tot = s_days * d_rate
            extra_rows = "".join(
                f"<tr><td>{x['date']}</td><td>{x['entry_type']} — {x['description']} ({x.get('qty_val',1)} {x.get('unit_basis','')})</td><td class='r'>₹{int(num(x['amount'])):,}</td></tr>"
                for x in rp_tx
                if x["entry_type"] not in ("Reg Fee", "Advance")
            )
            g_bill = num(rp_pt.get("total_bill")) or (num(rp_pt.get("reg_fee")) + r_tot + sum(num(x["amount"]) for x in rp_tx if x["entry_type"] not in ("Reg Fee", "Advance")))
            disc_a = num(rp_pt.get("discount"))
            n_pay = num(rp_pt.get("net_payable")) or (g_bill - disc_a)
            p_tot = num(rp_pt.get("paid_total")) or sum(num(x["cash"]) + num(x["phonepe"]) for x in rp_tx)
            b_due = n_pay - p_tot

            body = f"""
            <div class="doc-badge">DISCHARGE SUMMARY & FINAL BILL (RE-PRINT)</div>
            <table>
              <tr><th>IP Number</th><td><strong>{rp_pt['ip_no']}</strong></td><th>Room / Bed</th><td><strong>{rp_pt['unit_id']} ({rp_pt['room_category']})</strong></td></tr>
              <tr><th>Patient Name</th><td>{rp_pt['patient_name']}</td><th>Age / Sex</th><td>{rp_pt['age_sex']}</td></tr>
              <tr><th>Admit Date</th><td><strong>{rp_pt['admit_date']}</strong></td><th>Discharge Date</th><td><strong>{dis_d}</strong></td></tr>
              <tr><th>Doctor</th><td>{rp_pt['doctor_name']}</td><th>Follow-Up Date</th><td><strong>{rp_pt.get('follow_up_date') or '-'}</strong></td></tr>
              <tr><th>Diagnosis</th><td colspan="3">{rp_pt.get('diagnosis') or '-'}</td></tr>
              <tr><th>Clinical Summary & Advice</th><td colspan="3" style="white-space:pre-line;">{rp_pt.get('discharge_summary') or '-'}</td></tr>
            </table>
            <table>
              <tr><th>Date</th><th>Particulars</th><th class="r">Amount (₹)</th></tr>
              <tr><td>{rp_pt['admit_date']}</td><td>IP Registration Fee</td><td class="r">₹{int(num(rp_pt['reg_fee'])):,}</td></tr>
              <tr><td>{dis_d}</td><td>Room Package ({s_days} Day(s) × ₹{int(d_rate):,})</td><td class="r">₹{int(r_tot):,}</td></tr>
              {extra_rows}
              <tr><th colspan="2" class="r">Gross Bill</th><th class="r">₹{int(g_bill):,}</th></tr>
              <tr><td colspan="2" class="r">Discount</td><td class="r">₹{int(disc_a):,}</td></tr>
              <tr><th colspan="2" class="r">Net Payable</th><th class="r">₹{int(n_pay):,}</th></tr>
              <tr><td colspan="2" class="r">Total Paid</td><td class="r">₹{int(p_tot):,}</td></tr>
              <tr><th colspan="2" class="r">Balance Due</th><th class="r">₹{int(b_due):,}</th></tr>
            </table>
            """
            render_print_html(f"Discharge Summary — {rp_ip}", body, logo_b64)

# ==============================================================================
# PAGE 4: EXPENDITURE & OWNER HANDOVER (WITH WHATSAPP SHARE)
# ==============================================================================
elif cur_page == "💸 Expenditure & Owner Handover":
    render_back_bar("💸 Expenditure & Owner Handover (WhatsApp)")
    ho_dt = st.date_input("Select Date (DD-MM-YYYY)", value=now_ist().date(), format="DD-MM-YYYY", key="ho_dt")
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
        with st.form("exp_form", clear_on_submit=True):
            ex_cat = st.selectbox("Expense Category", ["Oxygen Refill", "Housekeeping / Cleaning", "Lab / Outsource", "Staff Tea / Snacks", "Maintenance", "Other"])
            ex_desc = st.text_input("Details", placeholder="Enter expense details")
            ex_c, ex_p = st.columns(2)
            ex_cash = ex_c.number_input("Cash Paid (₹)", min_value=0, value=None, step=50, placeholder="0")
            ex_pp = ex_p.number_input("PhonePe Paid (₹)", min_value=0, value=None, step=50, placeholder="0")
            if st.form_submit_button("💾 Save Expenditure", use_container_width=True):
                res = api_call({
                    "action": "add_expense", "date": ho_dt_str, "category": ex_cat,
                    "description": ex_desc.strip(), "cash": zint(ex_cash), "phonepe": zint(ex_pp), "staff_name": active_staff,
                }, refresh_cache=True)
                if res.get("ok"):
                    st.success("Expenditure saved!")
                    st.rerun()

    with col_right:
        st.markdown("#### 🤝 Handover Cash to Owner (Dr K.V.Ram Kumar)")
        with st.form("ho_form", clear_on_submit=True):
            handed_amt = st.number_input("Cash Handed Over to Owner (₹)", min_value=0, value=None, step=100, placeholder=str(max(0, int(expected_cash))))
            ho_notes = st.text_input("Handover Notes", placeholder="e.g., Evening shift closing")
            if st.form_submit_button("✅ Save Owner Handover", use_container_width=True):
                h_val = zint(handed_amt)
                pending = expected_cash - h_val
                res = api_call({
                    "action": "add_handover", "date": ho_dt_str, "staff_name": active_staff,
                    "cash_collected": cash_in, "phonepe_collected": phonepe_in, "cash_expenses": cash_exp,
                    "expected_cash": expected_cash, "handed_over_owner": h_val, "pending_cash": pending, "notes": ho_notes.strip(),
                }, refresh_cache=True)
                if res.get("ok"):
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
    wa_text = (
        f"*Lakshmi Gayatri Hospital — IP & OT Handover*\n"
        f"Date: {ho_info['date']} | Staff: {ho_info['staff']}\n"
        f"-----------------------------\n"
        f"Cash Collected: ₹{ho_info['cash_in']:,}\n"
        f"PhonePe Collected: ₹{ho_info['phonepe_in']:,}\n"
        f"Cash Expenditure: ₹{ho_info['cash_exp']:,}\n"
        f"Net Cash Expected: ₹{ho_info['expected_cash']:,}\n"
        f"Handed Over to Owner: ₹{ho_info['handed']:,}\n"
        f"Pending Cash: ₹{ho_info['pending']:,}\n"
        f"Notes: {ho_info['notes'] or '-'}"
    )
    wa_url = f"https://wa.me/{OWNER_WHATSAPP}?text={quote(wa_text)}"
    st.markdown(f'<a class="wa-btn" href="{wa_url}" target="_blank">📲 Send Handover Report on WhatsApp</a>', unsafe_allow_html=True)

    if day_exps:
        st.markdown(f"#### Today's Expenditures ({ho_dt_str})")
        st.dataframe(pd.DataFrame(day_exps), use_container_width=True, hide_index=True)

# ==============================================================================
# PAGE 5: 1-MONTH HISTORY & EDIT / SAVE / CONFIRM DELETE
# ==============================================================================
elif cur_page == "📂 1-Month History & Edit/Delete":
    render_back_bar("📂 1-Month History & Edit / Save / Confirm Delete")

    h_tab1, h_tab2, h_tab3, h_tab4 = st.tabs([
        "🛏️ Patients (Last 30 Days)",
        "💳 Entries / Charges (Last 30 Days)",
        "💸 Expenses & Handovers (Last 30 Days)",
        "⚙️ Tariffs (Editable in Sheet)",
    ])

    with h_tab1:
        p_1m = [p for p in patients if is_within_1_month(p.get("admit_date", ""))]
        st.caption(f"Showing {len(p_1m)} patient records from the last 30 days")
        if p_1m:
            st.dataframe(pd.DataFrame(p_1m), use_container_width=True, hide_index=True)
            st.markdown("#### ✏️ Edit IP Number / Patient / Summary or 🗑️ Confirm Delete")
            p_opts = [f"{p['ip_no']} — {p['patient_name']} (Room {p['unit_id']} | {p['status']})" for p in reversed(p_1m)]
            sel_p = st.selectbox("Select Patient", p_opts, key="hist_p_sel")
            hip = sel_p.split("—")[0].strip()
            hobj = next(p for p in p_1m if p["ip_no"] == hip)

            c1, c2 = st.columns([2.3, 1])
            with c1:
                with st.form("edit_patient_form"):
                    ep0, ep1, ep2, ep3 = st.columns([1.2, 1.8, 1, 1.2])
                    n_ip = ep0.text_input("IP Number", value=hobj.get("ip_no", ""))
                    n_name = ep1.text_input("Patient Name", value=hobj.get("patient_name", ""))
                    n_age = ep2.text_input("Age / Sex", value=hobj.get("age_sex", ""))
                    n_ph = ep3.text_input("Phone", value=hobj.get("phone", ""))
                    ep4, ep5, ep6 = st.columns(3)
                    all_u = [r["unit_id"] for r in rooms]
                    u_i = all_u.index(hobj["unit_id"]) if hobj.get("unit_id") in all_u else 0
                    n_unit = ep4.selectbox("Room / Bed", all_u, index=u_i)
                    n_doc = ep5.text_input("Doctor", value=hobj.get("doctor_name", ""))
                    n_rt = ep6.number_input("Daily Rate (₹)", min_value=0, value=int(num(hobj.get("daily_rate_snapshot", 0))))
                    n_diag = st.text_input("Diagnosis", value=hobj.get("diagnosis", ""))
                    n_sum = st.text_area("Discharge Summary", value=hobj.get("discharge_summary", ""), height=75)
                    if st.form_submit_button("💾 Save Patient Changes", use_container_width=True):
                        res = api_call({
                            "action": "update_patient", "ip_no": hip, "new_ip_no": n_ip.strip(),
                            "patient_name": n_name.strip(), "age_sex": n_age.strip(), "phone": n_ph.strip(),
                            "unit_id": n_unit, "doctor_name": n_doc.strip(), "daily_rate_snapshot": n_rt,
                            "diagnosis": n_diag.strip(), "discharge_summary": n_sum.strip(), "staff_name": active_staff,
                        }, refresh_cache=True)
                        if res.get("ok"):
                            st.success("Patient details updated!")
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
            e_opts = [f"{x['entry_id']} | {x['ip_no']} | {x['entry_type']} (₹{x['amount']})" for x in reversed(e_1m)]
            sel_e = st.selectbox("Select Entry", e_opts, key="hist_e_sel")
            heid = sel_e.split("|")[0].strip()
            eobj = next(x for x in e_1m if x["entry_id"] == heid)
            unit_choices = ["Hour", "Day", "Visit", "Test", "Fixed"]
            with st.form("edit_hist_entry_form"):
                u1, u2, u3, u4 = st.columns(4)
                nb = u1.selectbox("Unit", unit_choices, index=unit_choices.index(eobj.get("unit_basis", "Day")) if eobj.get("unit_basis") in unit_choices else 1)
                nq = u2.number_input("Qty", min_value=0.5, value=max(0.5, num(eobj.get("qty_val", 1))), step=0.5)
                nr = u3.number_input("Rate (₹)", min_value=0, value=int(num(eobj.get("rate", 0))), step=50)
                nd = u4.text_input("Description", value=eobj.get("description", ""))
                u5, u6 = st.columns(2)
                nc = u5.number_input("Cash (₹)", min_value=0, value=int(num(eobj.get("cash", 0))))
                np = u6.number_input("PhonePe (₹)", min_value=0, value=int(num(eobj.get("phonepe", 0))))
                if st.form_submit_button("💾 Save Entry Changes", use_container_width=True):
                    res = api_call({
                        "action": "update_entry", "entry_id": heid, "entry_type": eobj.get("entry_type"),
                        "unit_basis": nb, "qty_val": nq, "rate": nr, "description": nd,
                        "cash": nc, "phonepe": np, "staff_name": active_staff,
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
            ex_ids = [f"{x['exp_id']} | {x['date']} | {x['category']} (₹{x['amount']})" for x in reversed(ex_1m)]
            sel_ex = st.selectbox("Select Expense to Delete", ex_ids, key="del_ex_sel")
            ex_id_val = sel_ex.split("|")[0].strip()
            chk_ex = st.checkbox(f"Confirm Delete {ex_id_val}", key="chk_del_ex")
            if st.button("🗑️ Delete Expense", disabled=not chk_ex):
                res = api_call({"action": "delete_row", "sheet_name": "IP_Expenses", "ref_id": ex_id_val}, refresh_cache=True)
                if res.get("ok"):
                    st.success("Expense deleted!")
                    st.rerun()

        st.markdown(f"**Owner Handovers (Last 30 Days — {len(ho_1m)})**")
        if ho_1m:
            st.dataframe(pd.DataFrame(ho_1m), use_container_width=True, hide_index=True)

    with h_tab4:
        st.info("Tariffs లేదా Room Numbers మార్చడానికి Google Sheet లోని `Rooms_Master` లేదా `Rates_Config` ఎడిట్ చేసి **🔄 Sync** నొక్కండి.")
        t1, t2 = st.columns(2)
        with t1:
            if rooms:
                st.dataframe(pd.DataFrame(rooms), use_container_width=True, hide_index=True)
        with t2:
            if rates:
                st.dataframe(pd.DataFrame(rates), use_container_width=True, hide_index=True)
