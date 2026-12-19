import base64
import os
from datetime import datetime, timedelta, timezone
import pandas as pd
import requests
import streamlit as st
import streamlit.components.v1 as components

IST = timezone(timedelta(hours=5, minutes=30))

HOSPITAL_NAME = "Lakshmi Gayatri Hospital"
HOSPITAL_ADDRESS = "D. NO. 45-47-36/2/2, Madeti Gardens, Akkayyapalem, Visakhapatnam-530016, Andhrapradesh"
HOSPITAL_CONTACT = "Contact : 9090324252"

STAFF_LIST = ["Sharon", "Venkatalakshmi", "Eswara Rao", "Dr K.V.Ram Kumar"]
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


def get_logo_b64() -> str:
    for fname in ["lg_logo.png", "transparent.png", "logo.png"]:
        if os.path.exists(fname):
            with open(fname, "rb") as f:
                return base64.b64encode(f.read()).decode("utf-8")
    return ""


def get_script_url() -> str:
    try:
        if "IP_APPS_SCRIPT_URL" in st.secrets:
            return str(st.secrets["IP_APPS_SCRIPT_URL"]).strip()
        if "APPS_SCRIPT_URL" in st.secrets:
            return str(st.secrets["APPS_SCRIPT_URL"]).strip()
    except Exception:
        pass
    return st.session_state.get("ip_script_url", "").strip()


def api_call(payload: dict):
    url = get_script_url()
    if not url:
        return {"ok": False, "error": "Apps Script Web App URL not configured."}
    try:
        r = requests.post(url, json=payload, timeout=25)
        return r.json()
    except Exception as e:
        return {"ok": False, "error": str(e)}


def load_data(force: bool = False):
    if force or "ip_data" not in st.session_state:
        res = api_call({"action": "get_all"})
        if res.get("ok"):
            st.session_state["ip_data"] = res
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


def calc_stay_days(admit_ddmmyyyy: str, dis_ddmmyyyy: str) -> int:
    try:
        d1 = datetime.strptime(admit_ddmmyyyy.strip(), "%d-%m-%Y").date()
        d2 = datetime.strptime(dis_ddmmyyyy.strip(), "%d-%m-%Y").date()
        diff = (d2 - d1).days
        return max(1, diff)
    except Exception:
        return 1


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
      body {{ font-family: Arial, sans-serif; color: #111827; margin: 0; padding: 10px; }}
      .no-print {{ display: flex; justify-content: space-between; align-items: center; margin-bottom: 10px; background: #eff6ff; padding: 8px 12px; border-radius: 6px; border: 1px solid #bfdbfe; }}
      .print-btn {{ background: #1d4ed8; color: #fff; border: none; padding: 7px 14px; border-radius: 5px; font-weight: 700; cursor: pointer; }}
      .sheet {{ border: 1.5px solid #1e3a8a; border-radius: 8px; padding: 14px 18px; max-width: 800px; margin: auto; }}
      .hdr {{ display: flex; align-items: center; justify-content: center; text-align: center; gap: 16px; border-bottom: 2px solid #1e3a8a; padding-bottom: 10px; margin-bottom: 12px; }}
      .hdr-title {{ font-size: 24px; font-weight: 800; color: #0b3d91; letter-spacing: 0.3px; }}
      .hdr-sub {{ font-size: 12.5px; color: #1f2937; margin-top: 3px; line-height: 1.4; }}
      .doc-badge {{ text-align: center; font-weight: 800; font-size: 14px; background: #e0e7ff; color: #1e3a8a; padding: 5px; border-radius: 4px; margin-bottom: 10px; letter-spacing: 0.5px; }}
      table {{ width: 100%; border-collapse: collapse; font-size: 12.5px; margin-top: 8px; }}
      th, td {{ border: 1px solid #cbd5e1; padding: 6px 8px; text-align: left; }}
      th {{ background: #f1f5f9; font-weight: 700; }}
      .r {{ text-align: right; }}
      .sig {{ display: flex; justify-content: space-between; margin-top: 28px; font-size: 12px; font-weight: 700; }}
      @media print {{
        .no-print {{ display: none !important; }}
        body {{ padding: 0; }}
      }}
    </style>
    </head>
    <body>
      <div class="no-print">
        <span style="font-size:12.5px;font-weight:600;color:#1e3a8a;">{title} — Ready to Print</span>
        <button class="print-btn" onclick="window.print()">🖨️ Print Slip / Summary</button>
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
        <div class="sig">
          <span>Reception / Cashier Sign</span>
          <span>Authorized Signatory / Doctor</span>
        </div>
      </div>
    </body>
    </html>
    """
    components.html(html, height=560, scrolling=True)


st.set_page_config(page_title="Lakshmi Gayatri Hospital — IP & OT", page_icon="🏥", layout="wide")

st.markdown(
    """
    <style>
      /* Hide Share, Star, Edit, GitHub icons in Streamlit top-right toolbar; keep only 3-dots menu */
      header[data-testid="stHeader"] {
        background: transparent !important;
      }
      div[data-testid="stToolbarActions"],
      button[data-testid="stHeaderActionButton"],
      a[data-testid="stHeaderActionButton"],
      .stAppDeployButton,
      [data-testid="stDecoration"] {
        display: none !important;
      }

      /* Prevent top clipping & center large banner */
      .block-container {
        padding-top: 2.2rem !important;
        padding-bottom: 1.5rem !important;
        max-width: 1280px;
      }
      .hosp-banner {
        display: flex;
        align-items: center;
        justify-content: center;
        text-align: center;
        gap: 20px;
        background: linear-gradient(90deg, #ffffff 0%, #eff6ff 50%, #ffffff 100%);
        border: 2px solid #1d4ed8;
        border-radius: 12px;
        padding: 18px 24px;
        margin: 4px auto 14px auto;
        box-shadow: 0 2px 8px rgba(11, 61, 145, 0.10);
      }
      .hosp-name {
        font-size: 32px;
        font-weight: 900;
        color: #0b3d91;
        margin: 0;
        line-height: 1.2;
        letter-spacing: 0.4px;
      }
      .hosp-addr {
        font-size: 14.5px;
        color: #1f2937;
        margin: 6px 0 0 0;
        line-height: 1.45;
      }
      .bed-card {
        border-radius: 8px; padding: 8px 10px; margin-bottom: 8px;
        border: 1.5px solid #cbd5e1; font-size: 12.5px; line-height: 1.35;
      }
      .bed-vacant { background: #f0fdf4; border-color: #22c55e; }
      .bed-occ { background: #fef2f2; border-color: #ef4444; }
      .bed-ot { background: #eff6ff; border-color: #3b82f6; }
    </style>
    """,
    unsafe_allow_html=True,
)

logo_b64 = get_logo_b64()
logo_html = (
    f'<img src="data:image/png;base64,{logo_b64}" style="width:82px;height:82px;object-fit:contain;flex-shrink:0;" />'
    if logo_b64
    else '<div style="width:76px;height:76px;border:2.5px solid #0b3d91;border-radius:50%;display:flex;align-items:center;justify-content:center;font-weight:900;color:#dc2626;font-size:24px;flex-shrink:0;">LG</div>'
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

# Top Bar: Staff, Date (DD-MM-YYYY), Script URL setup if needed, Sync
c1, c2, c3, c4 = st.columns([2, 2, 3, 1])
with c1:
    active_staff = st.selectbox("Reception Staff", STAFF_LIST, index=0)
with c2:
    st.text_input("Today Date (DD-MM-YYYY)", value=today_ddmmyyyy(), disabled=True)
with c3:
    if not get_script_url():
        u_in = st.text_input("Paste IP Apps Script Web App URL", placeholder="https://script.google.com/macros/s/.../exec")
        if u_in:
            st.session_state["ip_script_url"] = u_in.strip()
    else:
        st.caption(f"Logged in: **{active_staff}** • Date: **{today_ddmmyyyy()}** • System: **IP & OT Live**")
with c4:
    if st.button("🔄 Sync", use_container_width=True):
        load_data(force=True)
        st.rerun()

if not get_script_url():
    st.info("పైన Apps Script Web App URL పేస్ట్ చేసి Enter నొక్కండి (లేదా Streamlit Secrets లో `IP_APPS_SCRIPT_URL` పెట్టండి).")
    st.stop()

data = load_data()
rooms = data.get("rooms", [])
rates = data.get("rates", [])
patients = data.get("patients", [])
entries = data.get("entries", [])
expenses = data.get("expenses", [])
handovers = data.get("handovers", [])

rate_map = {r.get("rate_key"): num(r.get("amount")) for r in rates}
admitted_pts = [p for p in patients if str(p.get("status", "")).strip() == "Admitted"]

tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "🏥 1. Beds & New Admit",
    "💉 2. Daily Charges / OT / Advance",
    "🧾 3. Discharge & Summary Print",
    "💸 4. Expenditure & Owner Handover",
    "⚙️ 5. Tariffs & Records",
])

# ---------------- TAB 1: BEDS & ADMISSION ----------------
with tab1:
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
    st.subheader("➕ New IP Admission")
    vacant_rooms = [
        r for r in rooms
        if str(r.get("status", "")).strip() != "Occupied" or str(r.get("unit_id", "")).strip() == "OT"
    ]
    room_options = [
        f"{r.get('unit_id')} | {r.get('floor')} | {r.get('category')} (₹{int(num(r.get('daily_rate')))}/day)"
        for r in vacant_rooms
    ]

    with st.form("admit_form", clear_on_submit=True):
        a1, a2, a3, a4 = st.columns([2, 1, 1.5, 1.5])
        pt_name = a1.text_input("Patient Name *")
        age_sex = a2.text_input("Age / Sex *", placeholder="45 / M")
        phone = a3.text_input("Mobile Number")
        doc_name = a4.selectbox("Consulting Doctor", DOCTOR_LIST)

        b1, b2, b3 = st.columns([2.5, 1.2, 1.3])
        sel_room_lbl = b1.selectbox("Select Vacant Room / Bed *", room_options if room_options else ["No Vacant Rooms"])
        admit_dt = b2.date_input("Admit Date", value=now_ist().date(), format="DD-MM-YYYY")
        default_reg = int(rate_map.get("REG_FEE", 200))
        reg_mode = b3.selectbox("Reg Fee Mode", ["Cash", "PhonePe"])

        c1, c2, c3, c4 = st.columns(4)
        reg_amt = c1.number_input("Reg Fee (₹)", min_value=0, value=default_reg, step=50)
        adv_cash = c2.number_input("Advance Cash (₹)", min_value=0, value=0, step=500)
        adv_phonepe = c3.number_input("Advance PhonePe (₹)", min_value=0, value=0, step=500)
        override_rate = c4.number_input("Custom Room Rate/Day (0 = Default)", min_value=0, value=0, step=500)

        submitted_admit = st.form_submit_button("✅ Admit Patient & Generate IP Number", use_container_width=True)
        if submitted_admit:
            if not pt_name.strip() or not room_options:
                st.warning("Patient Name మరియు Vacant Room తప్పనిసరి.")
            else:
                unit_id = sel_room_lbl.split("|")[0].strip()
                res = api_call({
                    "action": "admit_patient",
                    "admit_date": fmt_ddmmyyyy(admit_dt),
                    "patient_name": pt_name.strip(),
                    "age_sex": age_sex.strip(),
                    "phone": phone.strip(),
                    "doctor_name": doc_name,
                    "unit_id": unit_id,
                    "daily_rate": override_rate,
                    "reg_cash": reg_amt if reg_mode == "Cash" else 0,
                    "reg_phonepe": reg_amt if reg_mode == "PhonePe" else 0,
                    "adv_cash": adv_cash,
                    "adv_phonepe": adv_phonepe,
                    "staff_name": active_staff,
                })
                if res.get("ok"):
                    st.session_state["last_admit_slip"] = {
                        "ip_no": res["ip_no"],
                        "admit_date": fmt_ddmmyyyy(admit_dt),
                        "patient_name": pt_name.strip(),
                        "age_sex": age_sex.strip(),
                        "phone": phone.strip(),
                        "doctor_name": doc_name,
                        "unit_id": unit_id,
                        "reg_fee": reg_amt,
                        "advance": adv_cash + adv_phonepe,
                    }
                    load_data(force=True)
                    st.success(f"Admitted! IP Number: **{res['ip_no']}** (Room {unit_id})")
                    st.rerun()
                else:
                    st.error(res.get("error"))

    if "last_admit_slip" in st.session_state:
        s = st.session_state["last_admit_slip"]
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

# ---------------- TAB 2: CHARGES / OT / ADVANCE ----------------
with tab2:
    st.subheader("Add Charges (OT / Oxygen / RBS / Referral Dr) or Extra Advance")
    if not admitted_pts:
        st.info("ప్రస్తుతం Admitted పేషెంట్లు ఎవరూ లేరు.")
    else:
        pt_opts = [f"{p['ip_no']} — {p['patient_name']} (Room {p['unit_id']})" for p in admitted_pts]
        sel_pt_lbl = st.selectbox("Select Admitted Patient", pt_opts, key="chg_pt")
        sel_ip = sel_pt_lbl.split("—")[0].strip()
        cur_pt = next(p for p in admitted_pts if p["ip_no"] == sel_ip)

        charge_types = {
            "Advance": 0,
            "OT Charge": int(rate_map.get("OT_CHARGE", 5000)),
            "Oxygen": int(rate_map.get("OXYGEN", 500)),
            "RBS": int(rate_map.get("RBS", 100)),
            "Referral Dr": int(rate_map.get("REFERRAL_DR", 1000)),
            "Lab / Scan": 0,
            "Other Charge": 0,
        }

        with st.form("entry_form", clear_on_submit=True):
            e1, e2, e3, e4 = st.columns([1.5, 1.2, 1, 1.3])
            e_type = e1.selectbox("Entry Type", list(charge_types.keys()))
            e_dt = e2.date_input("Date", value=now_ist().date(), format="DD-MM-YYYY")
            e_qty = e3.number_input("Qty / Days", min_value=1, value=1)
            e_rate = e4.number_input("Rate (₹)", min_value=0, value=charge_types[e_type], step=50)

            f1, f2, f3 = st.columns([2, 1, 1])
            e_desc = f1.text_input("Notes / Procedure / Doctor Name", placeholder="e.g., OT Appendectomy / Oxygen 4 hrs")
            e_cash = f2.number_input("Paid Cash Now (₹)", min_value=0, value=0, step=100)
            e_phonepe = f3.number_input("Paid PhonePe Now (₹)", min_value=0, value=0, step=100)

            if st.form_submit_button("💾 Save Entry", use_container_width=True):
                bill_amt = 0 if e_type == "Advance" else (e_qty * e_rate)
                res = api_call({
                    "action": "add_entry",
                    "date": fmt_ddmmyyyy(e_dt),
                    "ip_no": cur_pt["ip_no"],
                    "patient_name": cur_pt["patient_name"],
                    "unit_id": cur_pt["unit_id"],
                    "entry_type": e_type,
                    "description": e_desc.strip() or e_type,
                    "qty_days": e_qty,
                    "rate": e_rate,
                    "amount": bill_amt,
                    "cash": e_cash,
                    "phonepe": e_phonepe,
                    "staff_name": active_staff,
                })
                if res.get("ok"):
                    load_data(force=True)
                    st.success(f"Saved {e_type} for {cur_pt['ip_no']}!")
                    st.rerun()
                else:
                    st.error(res.get("error"))

        pt_entries = [x for x in entries if x.get("ip_no") == sel_ip]
        if pt_entries:
            st.markdown(f"**Ledger for {cur_pt['ip_no']} ({cur_pt['patient_name']})**")
            st.dataframe(
                pd.DataFrame(pt_entries)[["entry_id", "date", "entry_type", "description", "qty_days", "rate", "amount", "cash", "phonepe", "staff_name"]],
                use_container_width=True,
                hide_index=True,
            )

# ---------------- TAB 3: DISCHARGE & SUMMARY ----------------
with tab3:
    st.subheader("Final Bill Settlement & Discharge Summary Print")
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
        stay_days = c1.number_input("Room Days", min_value=1, value=auto_days)
        room_total = stay_days * daily_rt
        c2.metric("Room Package Total", f"₹{int(room_total):,}", f"{stay_days}d × ₹{int(daily_rt):,}")
        c3.metric("OT / Extras Total", f"₹{int(extra_charges):,}")
        c4.metric("Already Paid (Reg+Adv)", f"₹{int(already_paid):,}")

        gross_bill = num(d_pt.get("reg_fee", 0)) + room_total + extra_charges

        with st.form("discharge_form"):
            s1, s2, s3 = st.columns(3)
            discount = s1.number_input("Discount (₹)", min_value=0, value=0, step=100)
            final_cash = s2.number_input("Final Settlement Cash (₹)", min_value=0, value=0, step=100)
            final_phonepe = s3.number_input("Final Settlement PhonePe (₹)", min_value=0, value=0, step=100)

            net_payable = max(0.0, gross_bill - discount)
            paid_total = already_paid + final_cash + final_phonepe
            balance_due = net_payable - paid_total

            st.info(
                f"**Gross Bill:** ₹{int(gross_bill):,} | **Net Payable:** ₹{int(net_payable):,} | "
                f"**Total Paid:** ₹{int(paid_total):,} | **Balance Due:** ₹{int(balance_due):,}"
            )

            diag = st.text_input("Final Diagnosis", placeholder="e.g., Acute Gastroenteritis / Post-Op Recovery")
            summary_txt = st.text_area("Discharge Summary & Advice / Medications", height=120, placeholder="Course in hospital, treatment given, discharge medicines...")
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
                    "discount": discount,
                    "net_payable": net_payable,
                    "paid_total": paid_total,
                    "balance_due": balance_due,
                    "final_cash": final_cash,
                    "final_phonepe": final_phonepe,
                    "staff_name": active_staff,
                })
                if res.get("ok"):
                    st.session_state["last_discharge_print"] = {
                        "patient": d_pt,
                        "discharge_date": dis_dt_str,
                        "stay_days": stay_days,
                        "room_total": room_total,
                        "extra_charges": extra_charges,
                        "entries": pt_tx,
                        "gross_bill": gross_bill,
                        "discount": discount,
                        "net_payable": net_payable,
                        "paid_total": paid_total,
                        "balance_due": balance_due,
                        "diagnosis": diag.strip(),
                        "summary": summary_txt.strip(),
                        "follow_up": fmt_ddmmyyyy(fup_dt),
                    }
                    load_data(force=True)
                    st.success(f"Discharged {d_ip}! Room {d_pt['unit_id']} is now Vacant.")
                    st.rerun()
                else:
                    st.error(res.get("error"))

    if "last_discharge_print" in st.session_state:
        dp = st.session_state["last_discharge_print"]
        pt = dp["patient"]
        extra_rows = "".join(
            f"<tr><td>{x['date']}</td><td>{x['entry_type']} — {x['description']}</td><td class='r'>₹{int(num(x['amount'])):,}</td></tr>"
            for x in dp["entries"]
            if x["entry_type"] not in ("Reg Fee", "Advance")
        )
        body = f"""
        <div class="doc-badge">DISCHARGE SUMMARY & FINAL BILL</div>
        <table>
          <tr><th>IP Number</th><td><strong>{pt['ip_no']}</strong></td><th>Room / Bed</th><td><strong>{pt['unit_id']} ({pt['room_category']})</strong></td></tr>
          <tr><th>Patient Name</th><td>{pt['patient_name']}</td><th>Age / Sex</th><td>{pt['age_sex']}</td></tr>
          <tr><th>Admit Date</th><td><strong>{pt['admit_date']}</strong></td><th>Discharge Date</th><td><strong>{dp['discharge_date']}</strong></td></tr>
          <tr><th>Doctor</th><td>{pt['doctor_name']}</td><th>Follow-Up Date</th><td><strong>{dp['follow_up']}</strong></td></tr>
          <tr><th>Diagnosis</th><td colspan="3">{dp['diagnosis'] or '-'}</td></tr>
          <tr><th>Clinical Summary & Advice</th><td colspan="3" style="white-space:pre-line;">{dp['summary'] or '-'}</td></tr>
        </table>
        <table>
          <tr><th>Date</th><th>Particulars</th><th class="r">Amount (₹)</th></tr>
          <tr><td>{pt['admit_date']}</td><td>IP Registration Fee</td><td class="r">₹{int(num(pt['reg_fee'])):,}</td></tr>
          <tr><td>{dp['discharge_date']}</td><td>Room Package ({dp['stay_days']} Days × ₹{int(num(pt['daily_rate_snapshot'])):,})</td><td class="r">₹{int(dp['room_total']):,}</td></tr>
          {extra_rows}
          <tr><th colspan="2" class="r">Gross Bill</th><th class="r">₹{int(dp['gross_bill']):,}</th></tr>
          <tr><td colspan="2" class="r">Discount</td><td class="r">₹{int(dp['discount']):,}</td></tr>
          <tr><th colspan="2" class="r">Net Payable</th><th class="r">₹{int(dp['net_payable']):,}</th></tr>
          <tr><td colspan="2" class="r">Total Paid</td><td class="r">₹{int(dp['paid_total']):,}</td></tr>
          <tr><th colspan="2" class="r">Balance Due</th><th class="r">₹{int(dp['balance_due']):,}</th></tr>
        </table>
        """
        render_print_html(f"Discharge Summary — {pt['ip_no']}", body, logo_b64)

# ---------------- TAB 4: EXPENDITURE & OWNER HANDOVER ----------------
with tab4:
    st.subheader("Daily IP Expenditure & Reception → Owner Handover")
    ho_dt = st.date_input("Select Date (DD-MM-YYYY)", value=now_ist().date(), format="DD-MM-YYYY", key="ho_dt")
    ho_dt_str = fmt_ddmmyyyy(ho_dt)

    day_entries = [x for x in entries if str(x.get("date", "")).strip() == ho_dt_str]
    day_exps = [x for x in expenses if str(x.get("date", "")).strip() == ho_dt_str]

    cash_in = sum(num(x.get("cash")) for x in day_entries)
    phonepe_in = sum(num(x.get("phonepe")) for x in day_entries)
    cash_exp = sum(num(x.get("cash")) for x in day_exps)
    expected_cash = cash_in - cash_exp

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Cash Collected", f"₹{int(cash_in):,}")
    m2.metric("PhonePe Collected", f"₹{int(phonepe_in):,}")
    m3.metric("Cash Expenditure", f"₹{int(cash_exp):,}")
    m4.metric("Net Cash to Handover", f"₹{int(expected_cash):,}")

    col_left, col_right = st.columns(2)
    with col_left:
        st.markdown("**➕ Add IP / Ward Expenditure**")
        with st.form("exp_form", clear_on_submit=True):
            ex_cat = st.selectbox("Expense Category", ["Oxygen Refill", "Housekeeping / Cleaning", "Lab / Outsource", "Staff Tea / Snacks", "Maintenance", "Other"])
            ex_desc = st.text_input("Details")
            ex_c, ex_p = st.columns(2)
            ex_cash = ex_c.number_input("Cash Paid (₹)", min_value=0, value=0, step=50)
            ex_pp = ex_p.number_input("PhonePe Paid (₹)", min_value=0, value=0, step=50)
            if st.form_submit_button("💾 Save Expenditure", use_container_width=True):
                res = api_call({
                    "action": "add_expense",
                    "date": ho_dt_str,
                    "category": ex_cat,
                    "description": ex_desc.strip(),
                    "cash": ex_cash,
                    "phonepe": ex_pp,
                    "staff_name": active_staff,
                })
                if res.get("ok"):
                    load_data(force=True)
                    st.success("Expenditure saved!")
                    st.rerun()

    with col_right:
        st.markdown("**🤝 Handover Cash to Owner (Dr K.V.Ram Kumar)**")
        with st.form("ho_form", clear_on_submit=True):
            handed_amt = st.number_input("Cash Handed Over to Owner (₹)", min_value=0, value=max(0, int(expected_cash)), step=100)
            ho_notes = st.text_input("Handover Notes", placeholder="e.g., Evening shift closing handover")
            if st.form_submit_button("✅ Record Owner Handover", use_container_width=True):
                pending = expected_cash - handed_amt
                res = api_call({
                    "action": "add_handover",
                    "date": ho_dt_str,
                    "staff_name": active_staff,
                    "cash_collected": cash_in,
                    "phonepe_collected": phonepe_in,
                    "cash_expenses": cash_exp,
                    "expected_cash": expected_cash,
                    "handed_over_owner": handed_amt,
                    "pending_cash": pending,
                    "notes": ho_notes.strip(),
                })
                if res.get("ok"):
                    load_data(force=True)
                    st.success(f"Handover recorded! Pending Cash: ₹{int(pending):,}")
                    st.rerun()

    if handovers:
        st.markdown("**Recent Owner Handovers**")
        st.dataframe(pd.DataFrame(handovers), use_container_width=True, hide_index=True)

# ---------------- TAB 5: TARIFFS & RECORDS ----------------
with tab5:
    st.subheader("Editable Tariffs & All IP Records")
    st.info("Room numbers, daily tariffs, లేదా Reg Fee/Oxygen/RBS/OT రేట్లు మార్చాలంటే Google Sheet లోని `Rooms_Master` లేదా `Rates_Config` లో ఎడిట్ చేసి పైన **🔄 Sync** నొక్కండి.")
    t1, t2 = st.columns(2)
    with t1:
        st.markdown("**Rooms_Master**")
        if rooms:
            st.dataframe(pd.DataFrame(rooms), use_container_width=True, hide_index=True)
    with t2:
        st.markdown("**Rates_Config**")
        if rates:
            st.dataframe(pd.DataFrame(rates), use_container_width=True, hide_index=True)

    st.markdown("**All IP Patients**")
    if patients:
        st.dataframe(pd.DataFrame(patients), use_container_width=True, hide_index=True)
