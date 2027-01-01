import streamlit as st
import pandas as pd
import gspread
from google.oauth2.service_account import Credentials
from datetime import datetime, date, timedelta
import urllib.parse
import os
import io
import time

# ==============================================================================
# PAGE CONFIGURATION & STYLING
# ==============================================================================
st.set_page_config(
    page_title="Universe Veterinary Pharma | Field Force CRM",
    page_icon="🩺",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
<style>
    .main-header {
        font-size: 1.8rem;
        font-weight: 700;
        color: #0F4C81;
        margin-bottom: 0.2rem;
    }
    .sub-header {
        font-size: 0.95rem;
        color: #555555;
        margin-bottom: 1.2rem;
    }
    div[data-testid="stMetric"] {
        background-color: #F4F8FB;
        border-left: 4px solid #0F4C81;
        padding: 12px 16px;
        border-radius: 6px;
    }
    .whatsapp-box {
        background-color: #E8F8F5;
        border: 1px solid #1ABC9C;
        padding: 15px;
        border-radius: 8px;
        font-family: monospace;
        white-space: pre-wrap;
        font-size: 0.9rem;
    }
    .route-banner {
        background-color: #EBF5FB;
        border: 1px solid #2E86C1;
        padding: 10px 15px;
        border-radius: 6px;
        margin-bottom: 12px;
        font-weight: 600;
        color: #1B4F72;
    }
    .cart-box {
        background-color: #F9FBF9;
        border: 1px solid #27AE60;
        padding: 10px 14px;
        border-radius: 6px;
        margin-top: 6px;
        margin-bottom: 10px;
    }
</style>
""", unsafe_allow_html=True)

SHEET_NAME = "UVP_CRM_Database"
KEY_FILE = "google_key.json"
UPLOAD_DIR = "uploaded_bills"
os.makedirs(UPLOAD_DIR, exist_ok=True)

CEO_PASSWORD = "uvp5490"
CEO_WHATSAPP_NO = "919723117595"
SAMPLE_LIMIT_PCT = 0.08  # 8% of Monthly Sale
CLOSING_START_DAY = 25   # Sample Requisition opens from 25th to Month-End

# ==============================================================================
# GOOGLE SHEETS CLOUD DATABASE ENGINE (FULL AUTO-RETRY + BATCH-OPTIMIZED)
# ==============================================================================
SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive"
]

SCHEMA = {
    "mrs": ["id", "name", "hq", "pin", "monthly_target", "monthly_cost", "reports_to"],
    "products": ["id", "name", "pack_size", "pts_rate", "mrp"],
    "stockists": ["id", "firm_name", "city", "assigned_mr", "credit_days", "mobile"],
    "parties": ["id", "name", "party_type", "town", "mobile", "category", "assigned_mr"],
    "dcr_logs": ["id", "visit_date", "timestamp", "mr_name", "party_name", "party_type", "town", "products_detailed", "sample_product", "sample_qty", "pob_amount", "next_followup", "remarks", "pob_details", "pob_stockist", "route_name", "sample_amount"],
    "stockist_orders": ["id", "order_date", "mr_name", "stockist_name", "town", "order_details", "total_amount", "status", "remarks"],
    "stockist_payments": ["id", "entry_date", "mr_name", "stockist_name", "town", "opening_stock", "secondary_sale", "closing_stock", "collection_amount", "pending_due", "next_due_date", "remarks"],
    "doctor_mr_payments": ["id", "entry_date", "mr_name", "stockist_name", "doctor_name", "town", "amount_paid", "payment_mode", "reference_no", "stockist_settled", "remarks"],
    "sample_requisitions": ["id", "req_date", "for_month", "mr_name", "monthly_sale", "allowed_budget", "product_name", "qty", "pts_rate", "total_value", "status"],
    "special_deals": ["id", "deal_date", "mr_name", "doctor_or_chemist", "town", "product_name", "committed_qty", "additional_free_qty", "lifted_qty", "released_free_qty", "deadline_date", "status", "remarks", "bill_no", "bill_file_path"],
    "doctor_yearly_targets": ["id", "doctor_name", "doctor_mobile", "town", "assigned_mr", "linked_medical", "start_date", "end_date", "yearly_target_amount", "promised_article", "status"],
    "pob_bills": ["id", "upload_date", "mr_name", "doctor_name", "stockist_name", "chemist_name", "bill_no", "bill_date", "uvp_bill_amount", "bill_file_path", "verification_status"],
    "route_plans": ["id", "plan_date", "mr_name", "planned_route", "actual_route", "is_deviated", "deviation_reason", "status"]
}

def normalize_name(txt):
    if not txt:
        return ""
    s = str(txt).lower().strip()
    for prefix in ["dr.", "dr ", "doctor ", "shri ", "mr.", "mr "]:
        if s.startswith(prefix):
            s = s[len(prefix):].strip()
    return "".join(ch for ch in s if ch.isalnum())

@st.cache_resource
def get_gsheet_client():
    if os.path.exists(KEY_FILE):
        creds = Credentials.from_service_account_file(KEY_FILE, scopes=SCOPES)
    elif "gcp_service_account" in st.secrets:
        creds_dict = dict(st.secrets["gcp_service_account"])
        creds = Credentials.from_service_account_info(creds_dict, scopes=SCOPES)
    else:
        st.error("google_key.json not found! Please place google_key.json inside the application folder or configure Secrets.")
        st.stop()
    gc = gspread.authorize(creds)
    gc.set_timeout(30)
    return gc

@st.cache_resource
def get_spreadsheet():
    client = get_gsheet_client()
    for attempt in range(4):
        try:
            return client.open(SHEET_NAME)
        except Exception as e:
            if attempt < 3:
                time.sleep(3)
            else:
                raise e

@st.cache_resource
def init_cloud_tabs_once():
    sh = get_spreadsheet()
    for attempt in range(4):
        try:
            existing_titles = [ws.title for ws in sh.worksheets()]
            break
        except Exception as e:
            if attempt < 3:
                time.sleep(3)
            else:
                raise e

    for tab_name, headers in SCHEMA.items():
        if tab_name not in existing_titles:
            ws = sh.add_worksheet(title=tab_name, rows=1000, cols=len(headers) + 2)
            ws.append_row(headers)
        else:
            ws = sh.worksheet(tab_name)
            first_row = ws.row_values(1)
            if len(first_row) < len(headers):
                ws.update(range_name="A1", values=[headers])
    return True

@st.cache_data(ttl=60, show_spinner=False)
def load_all_tabs_batch():
    sh = get_spreadsheet()
    ranges = [f"'{tab}'!A1:Z2000" for tab in SCHEMA.keys()]
    for attempt in range(4):
        try:
            resp = sh.values_batch_get(ranges)
            break
        except Exception:
            if attempt < 3:
                time.sleep(4)
            else:
                st.error("Network connection to Google Cloud timed out. Please check internet and click 'Sync Latest Data'.")
                st.stop()

    value_ranges = resp.get("valueRanges", [])
    result = {}
    for idx, (tab_name, cols) in enumerate(SCHEMA.items()):
        vals = value_ranges[idx].get("values", []) if idx < len(value_ranges) else []
        if len(vals) <= 1:
            result[tab_name] = pd.DataFrame(columns=cols)
        else:
            raw_headers = vals[0]
            rows = vals[1:]
            max_len = max([len(raw_headers)] + [len(r) for r in rows] + [len(cols)])
            safe_headers = list(raw_headers)
            for i in range(len(safe_headers), max_len):
                safe_headers.append(cols[i] if i < len(cols) else f"extra_{i}")
            padded_rows = [r + [""] * (max_len - len(r)) for r in rows]
            df = pd.DataFrame(padded_rows, columns=safe_headers)
            for c in cols:
                if c not in df.columns:
                    df[c] = ""
            result[tab_name] = df[cols]
    return result

def read_tab(tab_name):
    all_data = load_all_tabs_batch()
    return all_data.get(tab_name, pd.DataFrame(columns=SCHEMA[tab_name])).copy()

def append_tab_row(tab_name, row_dict):
    for attempt in range(4):
        try:
            sh = get_spreadsheet()
            ws = sh.worksheet(tab_name)
            current_df = read_tab(tab_name)
            if current_df.empty:
                next_id = 1
            else:
                ids = pd.to_numeric(current_df["id"], errors="coerce").fillna(0)
                next_id = int(ids.max()) + 1
            row_dict["id"] = next_id
            headers = SCHEMA[tab_name]
            row_values = [str(row_dict.get(h, "")) for h in headers]
            ws.append_row(row_values)
            load_all_tabs_batch.clear()
            return next_id
        except Exception as e:
            if attempt < 3:
                time.sleep(3)
            else:
                raise e

def update_tab_cell(tab_name, row_id, updates_dict):
    for attempt in range(4):
        try:
            sh = get_spreadsheet()
            ws = sh.worksheet(tab_name)
            current_df = read_tab(tab_name)
            headers = SCHEMA[tab_name]
            for idx, r in current_df.iterrows():
                if str(r.get("id")).strip() == str(row_id).strip():
                    sheet_row = idx + 2
                    for col_name, new_val in updates_dict.items():
                        if col_name in headers:
                            col_idx = headers.index(col_name) + 1
                            ws.update_cell(sheet_row, col_idx, str(new_val))
                    break
            load_all_tabs_batch.clear()
            return True
        except Exception as e:
            if attempt < 3:
                time.sleep(3)
            else:
                raise e

def delete_tab_row_by_id(tab_name, row_id):
    for attempt in range(4):
        try:
            sh = get_spreadsheet()
            ws = sh.worksheet(tab_name)
            current_df = read_tab(tab_name)
            for idx, r in current_df.iterrows():
                if str(r.get("id")).strip() == str(row_id).strip():
                    ws.delete_rows(idx + 2)
                    break
            load_all_tabs_batch.clear()
            return True
        except Exception as e:
            if attempt < 3:
                time.sleep(3)
            else:
                raise e

def clear_transactions_keep_masters():
    sh = get_spreadsheet()
    tx_tabs = ["parties", "dcr_logs", "stockist_orders", "stockist_payments", "doctor_mr_payments", "sample_requisitions", "special_deals", "pob_bills", "route_plans"]
    for tab_name in tx_tabs:
        ws = sh.worksheet(tab_name)
        ws.clear()
        ws.append_row(SCHEMA[tab_name])
    load_all_tabs_batch.clear()

def clear_all_cloud_tabs():
    sh = get_spreadsheet()
    for tab_name, headers in SCHEMA.items():
        ws = sh.worksheet(tab_name)
        ws.clear()
        ws.append_row(headers)
    load_all_tabs_batch.clear()

init_cloud_tabs_once()

# ==============================================================================
# SESSION STATE FOR SHOPPING CARTS
# ==============================================================================
if "pob_cart" not in st.session_state:
    st.session_state.pob_cart = []
if "sample_cart" not in st.session_state:
    st.session_state.sample_cart = []
if "stockist_po_cart" not in st.session_state:
    st.session_state.stockist_po_cart = []

# ==============================================================================
# SIDEBAR NAVIGATION & AUTHENTICATION
# ==============================================================================
st.sidebar.markdown("## 🩺 Universe Veterinary Pharma")
st.sidebar.caption("Field Work & Business Support Portal")
if st.sidebar.button("🔄 Sync Latest Data", use_container_width=True):
    load_all_tabs_batch.clear()
    st.rerun()
st.sidebar.markdown("---")

role = st.sidebar.radio("Select Access Portal:", ["Field Team Portal (MR)", "Admin Control Center"])

mrs_df = read_tab("mrs")
products_df = read_tab("products")
stockists_df = read_tab("stockists")
parties_df = read_tab("parties")

pts_lookup = {}
if not products_df.empty:
    for _, pr in products_df.iterrows():
        p_nm = str(pr.get("name", "")).strip()
        try:
            pts_lookup[p_nm] = float(pr.get("pts_rate") or 0)
        except ValueError:
            pts_lookup[p_nm] = 0.0

# ==============================================================================
# PORTAL 1: FIELD TEAM PORTAL (SUPPORTIVE, FAST, SIMPLE & GPS-FREE)
# ==============================================================================
if role == "Field Team Portal (MR)":
    if mrs_df.empty:
        st.warning("No team members added yet. Please add team details from Admin Control Center first.")
        st.stop()

    logged_in_mr = st.sidebar.selectbox("Select Your Name:", mrs_df["name"].tolist())
    entered_pin = st.sidebar.text_input("Enter 4-Digit PIN:", type="password", max_chars=4)
    correct_pin = str(mrs_df[mrs_df["name"] == logged_in_mr]["pin"].values[0]).strip()

    if entered_pin != correct_pin:
        st.info("Select your name and enter your 4-digit PIN on the left sidebar to begin your day.")
        st.stop()

    # --- SENIOR / JUNIOR (THARAD -> DHANERA) HIERARCHY ---
    team_mrs = [logged_in_mr]
    if "reports_to" in mrs_df.columns:
        juniors = mrs_df[
            mrs_df["reports_to"].astype(str).str.strip().str.lower() == logged_in_mr.strip().lower()
        ]["name"].astype(str).str.strip().tolist()
        for j in juniors:
            if j and j not in team_mrs:
                team_mrs.append(j)

    if len(team_mrs) > 1:
        st.sidebar.markdown("---")
        selected_mr = st.sidebar.selectbox("👥 View Territory / MR:", team_mrs, index=0, key=f"team_sel_{logged_in_mr}")
        if selected_mr != logged_in_mr:
            st.sidebar.caption(f"Senior Mode: Viewing **{selected_mr}**")
    else:
        selected_mr = logged_in_mr

    st.markdown(f'<div class="main-header">Welcome, {selected_mr}</div>', unsafe_allow_html=True)
    st.markdown(f'<div class="sub-header">Date: {date.today().strftime("%A, %d %B %Y")} | Wishing you a productive day ahead!</div>', unsafe_allow_html=True)

    tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
        "1. Daily Call & Orders",
        "2. Weekly Plan",
        "3. Today's Follow-Ups",
        "4. Stockist Orders & Payments",
        "5. Targets, Schemes & Bills",
        "6. Sample Support & Weekly Summary"
    ])

    all_routes = read_tab("route_plans")
    today_str = str(date.today())
    sel_mr_norm = str(selected_mr).strip().lower()

    my_today_route_df = all_routes[
        (all_routes["mr_name"].astype(str).str.strip().str.lower() == sel_mr_norm)
        & (all_routes["plan_date"].astype(str).str.strip() == today_str)
    ] if not all_routes.empty else pd.DataFrame()

    mr_parties = parties_df[
        parties_df["assigned_mr"].astype(str).str.strip().str.lower() == sel_mr_norm
    ] if not parties_df.empty else pd.DataFrame()

    known_towns = sorted(list(set(mr_parties["town"].dropna().astype(str).str.strip().tolist()))) if not mr_parties.empty else []
    known_towns = [t for t in known_towns if t]
    prod_list = products_df["name"].tolist() if not products_df.empty else []

    mr_stockists = stockists_df[
        stockists_df["assigned_mr"].astype(str).str.strip().str.lower() == sel_mr_norm
    ] if not stockists_df.empty else pd.DataFrame()
    st_options = mr_stockists["firm_name"].tolist() if not mr_stockists.empty else (stockists_df["firm_name"].tolist() if not stockists_df.empty else [])

    # --------------------------------------------------------------------------
    # TAB 1: DAILY CALL ENTRY (1. DOCTOR FIRST -> 2. SAMPLE -> 3. ORDER -> 4. SAVE)
    # --------------------------------------------------------------------------
    with tab1:
        st.subheader("Quick Daily Call Entry")

        with st.expander("🏖️ On Leave / Meeting / Training Today?"):
            with st.form("mr_leave_form", clear_on_submit=True):
                lv1, lv2, lv3 = st.columns([1.2, 1.5, 2])
                lv_date = lv1.date_input("Date *", value=date.today())
                lv_type = lv2.selectbox("Day Type *", [
                    "Casual Leave (CL)", "Sick / Medical Leave", "Company Meeting / Training",
                    "Public Holiday / Week Off", "Admin / Transit Day"
                ])
                lv_reason = lv3.text_input("Short Note *", placeholder="e.g., Personal work / Meeting")
                if st.form_submit_button("Save Day Status", use_container_width=True):
                    if not lv_reason.strip():
                        st.error("Please add a short note.")
                    else:
                        append_tab_row("dcr_logs", {
                            "visit_date": str(lv_date), "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                            "mr_name": selected_mr, "party_name": f"STATUS: {lv_type}", "party_type": "Leave / Non-Field",
                            "town": "HQ / Leave", "products_detailed": "N/A", "sample_product": "", "sample_qty": 0,
                            "pob_amount": 0, "next_followup": "", "remarks": lv_reason.strip(),
                            "pob_details": "", "pob_stockist": "", "route_name": lv_type, "sample_amount": 0
                        })
                        st.success(f"Saved **{lv_type}** for **{lv_date}**.")
                        st.rerun()

        # --- WEEKLY PLAN AUTO-LOCK & AUTO-UPDATE ON ROUTE CHANGE ---
        active_route = ""
        today_route_row_id = None
        if not my_today_route_df.empty:
            r_rec = my_today_route_df.iloc[-1]
            today_route_row_id = r_rec["id"]
            active_route = str(r_rec["actual_route"] or r_rec["planned_route"]).strip()

        r_col1, r_col2 = st.columns([2.5, 1.5])
        with r_col1:
            route_choices = list(known_towns)
            if active_route and active_route not in route_choices:
                route_choices.insert(0, active_route)
            if not route_choices:
                route_choices = ["-- Show All Towns --"]
            else:
                route_choices.append("-- Show All Towns --")
            default_idx = route_choices.index(active_route) if active_route in route_choices else 0
            selected_route_filter = st.selectbox(
                "📍 Today's Area / Route:",
                route_choices,
                index=default_idx,
                key=f"route_sel_{selected_mr}"
            )

            if (
                today_route_row_id is not None
                and selected_route_filter != "-- Show All Towns --"
                and selected_route_filter != active_route
            ):
                if st.button(f"🔄 Confirm Route Change to '{selected_route_filter}'", use_container_width=True):
                    planned_rt = str(my_today_route_df.iloc[-1]["planned_route"]).strip()
                    is_dev = "Yes" if normalize_name(selected_route_filter) != normalize_name(planned_rt) else "No"
                    update_tab_cell("route_plans", today_route_row_id, {
                        "actual_route": selected_route_filter,
                        "is_deviated": is_dev
                    })
                    st.success(f"Aaj no route **{selected_route_filter}** tarike update thai gayo che!")
                    st.rerun()
        with r_col2:
            st.markdown("<br>", unsafe_allow_html=True)
            if selected_route_filter != "-- Show All Towns --":
                st.markdown(f'<div class="route-banner">Locked Area: {selected_route_filter}</div>', unsafe_allow_html=True)

        if selected_route_filter != "-- Show All Towns --" and not mr_parties.empty:
            norm_rt = normalize_name(selected_route_filter)
            filtered_parties = mr_parties[mr_parties["town"].apply(lambda x: norm_rt in normalize_name(x) or normalize_name(x) in norm_rt)]
        else:
            filtered_parties = mr_parties.copy()

        # STEP 1: DOCTOR / CUSTOMER SELECTION
        st.markdown("---")
        st.markdown("#### 1) 👨‍⚕️ Doctor / Medical Store")
        party_mode = st.radio("Select Option:", ["Choose from Area List", "Add New Doctor / Medical Store"], horizontal=True, key=f"dcr_pmode_{selected_mr}")

        if party_mode == "Choose from Area List" and not filtered_parties.empty:
            c1, c2, c3 = st.columns(3)
            display_labels = [f"{r['name']} — {r['town']}" for _, r in filtered_parties.iterrows()]
            label_to_idx = {lbl: idx for lbl, idx in zip(display_labels, filtered_parties.index)}
            chosen_lbl = c1.selectbox("Doctor / Medical Name *", display_labels, key=f"dcr_p_sel_{selected_mr}")
            p_row = filtered_parties.loc[label_to_idx[chosen_lbl]]
            p_name = p_row["name"]
            p_type = c2.text_input("Type", value=p_row["party_type"], disabled=True, key=f"dcr_pt_dis_{selected_mr}")
            p_town = c3.text_input("Village / Taluka", value=p_row["town"], disabled=True, key=f"dcr_tw_dis_{selected_mr}")
            p_mob_new = ""

            with st.expander(f"📱 Update Contact Details for {p_name}"):
                st.caption("Adding the mobile number helps us send monthly scheme & target updates directly to the doctor.")
                with st.form("mr_update_mob_form", clear_on_submit=True):
                    um1, um2 = st.columns(2)
                    cur_mob = str(p_row.get("mobile", "")).strip()
                    upd_mob = um1.text_input("Mobile Number (10 Digits)", value=cur_mob, max_chars=10)
                    upd_town = um2.text_input("Village / Taluka", value=str(p_row.get("town", "")))
                    if st.form_submit_button("💾 Save Contact Details"):
                        update_tab_cell("parties", p_row["id"], {
                            "mobile": "".join(filter(str.isdigit, upd_mob)),
                            "town": upd_town.strip()
                        })
                        st.success(f"Contact updated for **{p_name}**. Thank you!")
                        st.rerun()
        else:
            if party_mode == "Choose from Area List" and filtered_parties.empty:
                st.info("No doctors in this area yet. Add a new doctor below to save in your list.")
            c1, c2, c3, c4_m = st.columns([2, 1.2, 1.5, 1.3])
            p_name = c1.text_input("New Doctor / Medical Name *", key=f"dcr_new_name_{selected_mr}")
            p_type = c2.selectbox("Type *", ["Vet Doctor", "Paravet", "Medical Store"], key=f"dcr_new_type_{selected_mr}")
            default_town_val = "" if selected_route_filter == "-- Show All Towns --" else selected_route_filter
            p_town = c3.text_input("Village / Taluka *", value=default_town_val, placeholder="e.g., Dhrangadhra", key=f"dcr_new_town_{selected_mr}")
            p_mob_new = c4_m.text_input("Mobile No. (Optional)", max_chars=10, key=f"dcr_new_mob_{selected_mr}")

        # STEP 2: FREE SAMPLES
        st.markdown("#### 2) 🎁 Samples Given (Optional)")
        sc1, sc2, sc3 = st.columns([3, 1, 1.2])
        s_prod_pick = sc1.selectbox("Sample Product", ["Select Product..."] + prod_list, key="cart_s_prod")
        s_qty_pick = sc2.number_input("Qty", min_value=1, max_value=100, value=1, key="cart_s_qty")
        with sc3:
            st.markdown("<br>", unsafe_allow_html=True)
            if st.button("➕ Add Sample", use_container_width=True):
                if s_prod_pick != "Select Product...":
                    s_pts = pts_lookup.get(s_prod_pick, 0.0)
                    st.session_state.sample_cart.append({
                        "product": s_prod_pick, "qty": int(s_qty_pick),
                        "pts": s_pts, "total": round(s_pts * s_qty_pick, 2)
                    })
                    st.rerun()

        if st.session_state.sample_cart:
            s_lines = [f"• **{it['product']}** — {it['qty']} Nos (₹{it['total']:,.0f})" for it in st.session_state.sample_cart]
            s_grand = sum(it["total"] for it in st.session_state.sample_cart)
            sc_l, sc_r = st.columns([4, 1])
            sc_l.markdown(f'<div class="cart-box">' + "<br>".join(s_lines) + f'<br><b>Sample Value: ₹ {s_grand:,.0f}</b></div>', unsafe_allow_html=True)
            if sc_r.button("Clear", key="clr_samp_btn", use_container_width=True):
                st.session_state.sample_cart = []
                st.rerun()

        # STEP 3: ORDER / POB
        st.markdown("#### 3) 🛒 Order / POB Booked (Optional)")
        oc1, oc2, oc3 = st.columns([3, 1, 1.2])
        o_prod_pick = oc1.selectbox("Order Product", ["Select Product..."] + prod_list, key="cart_o_prod")
        o_qty_pick = oc2.number_input("Qty (Nos)", min_value=1, max_value=1000, value=1, key="cart_o_qty")
        with oc3:
            st.markdown("<br>", unsafe_allow_html=True)
            if st.button("➕ Add to Order", use_container_width=True):
                if o_prod_pick != "Select Product...":
                    o_pts = pts_lookup.get(o_prod_pick, 0.0)
                    st.session_state.pob_cart.append({
                        "product": o_prod_pick, "qty": int(o_qty_pick),
                        "pts": o_pts, "total": round(o_pts * o_qty_pick, 2)
                    })
                    st.rerun()

        if st.session_state.pob_cart:
            o_lines = [f"• **{it['product']}** — {it['qty']} Nos @ ₹{it['pts']:g} = ₹{it['total']:,.0f}" for it in st.session_state.pob_cart]
            o_grand = sum(it["total"] for it in st.session_state.pob_cart)
            oc_l, oc_r = st.columns([4, 1])
            oc_l.markdown(f'<div class="cart-box">' + "<br>".join(o_lines) + f'<br><b>Order Value (PTS): ₹ {o_grand:,.0f}</b></div>', unsafe_allow_html=True)
            if oc_r.button("Clear", key="clr_ord_btn", use_container_width=True):
                st.session_state.pob_cart = []
                st.rerun()

        # STEP 4: SAVE CALL
        st.markdown("---")
        with st.form("dcr_form", clear_on_submit=True):
            d1, d2, d3 = st.columns([2, 1.2, 1.2])
            detailed_prods = d1.multiselect("Products Discussed *", prod_list)
            pob_stockist = d2.selectbox("Supply Via Stockist", ["None"] + st_options)
            next_fup = d3.date_input("Next Follow-Up Date *", value=date.today() + timedelta(days=7))
            remarks = st.text_input("Short Notes (Optional)", placeholder="e.g., Doctor positive / Follow up next week")

            if st.form_submit_button("✅ Save Call", use_container_width=True):
                if not p_name or not detailed_prods or not p_town.strip():
                    st.error("Please enter Doctor/Store Name, Village/Taluka, and at least one Product Discussed.")
                else:
                    clean_town = p_town.strip()
                    dup_found_msg = ""

                    if party_mode == "Add New Doctor / Medical Store" and not parties_df.empty:
                        norm_new_name = normalize_name(p_name)
                        norm_new_town = normalize_name(clean_town)
                        clean_mob = "".join(filter(str.isdigit, str(p_mob_new)))
                        for _, existing_p in parties_df.iterrows():
                            ex_norm_name = normalize_name(existing_p["name"])
                            ex_norm_town = normalize_name(existing_p["town"])
                            ex_mob = "".join(filter(str.isdigit, str(existing_p["mobile"])))
                            if ((norm_new_name and norm_new_name == ex_norm_name) and (norm_new_town and norm_new_town == ex_norm_town)) or (len(clean_mob) >= 10 and clean_mob == ex_mob):
                                dup_found_msg = f"**{existing_p['name']}** ({existing_p['town']}) is already in your list — please select them from 'Choose from Area List'."
                                break

                    if dup_found_msg:
                        st.info(dup_found_msg)
                    else:
                        if party_mode == "Add New Doctor / Medical Store" or (party_mode == "Choose from Area List" and filtered_parties.empty):
                            append_tab_row("parties", {
                                "name": p_name.strip(), "party_type": p_type, "town": clean_town,
                                "mobile": "".join(filter(str.isdigit, str(p_mob_new))),
                                "category": "B-Class", "assigned_mr": selected_mr
                            })

                        final_sample_units = sum(it["qty"] for it in st.session_state.sample_cart)
                        final_sample_amt = round(sum(it["total"] for it in st.session_state.sample_cart), 2)
                        final_sample_str = ", ".join([f"{it['product']} ({it['qty']} Nos)" for it in st.session_state.sample_cart])

                        final_pob_amt = round(sum(it["total"] for it in st.session_state.pob_cart), 2)
                        final_pob_str = ", ".join([f"{it['product']} ({it['qty']} Nos @ ₹{it['pts']:g})" for it in st.session_state.pob_cart])

                        append_tab_row("dcr_logs", {
                            "visit_date": today_str, "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                            "mr_name": selected_mr, "party_name": p_name.strip(), "party_type": p_type,
                            "town": clean_town, "products_detailed": ", ".join(detailed_prods),
                            "sample_product": final_sample_str, "sample_qty": final_sample_units,
                            "pob_amount": final_pob_amt, "next_followup": str(next_fup),
                            "remarks": remarks.strip(), "pob_details": final_pob_str,
                            "pob_stockist": "" if pob_stockist == "None" else pob_stockist,
                            "route_name": selected_route_filter if selected_route_filter != "-- Show All Towns --" else clean_town,
                            "sample_amount": final_sample_amt
                        })

                        st.session_state.pob_cart = []
                        st.session_state.sample_cart = []
                        st.success(f"Call saved for **{p_name}**! Order: **₹ {final_pob_amt:,.0f}** | Samples: **{final_sample_units} Nos**")
                        st.rerun()

        st.markdown("#### Today's Calls")
        all_dcr = read_tab("dcr_logs")
        today_calls = all_dcr[
            (all_dcr["mr_name"].astype(str).str.strip().str.lower() == sel_mr_norm)
            & (all_dcr["visit_date"] == today_str)
        ] if not all_dcr.empty else pd.DataFrame()
        if not today_calls.empty:
            st.dataframe(today_calls[["timestamp", "party_name", "town", "products_detailed", "sample_product", "pob_amount", "pob_details"]], use_container_width=True, hide_index=True)
        else:
            st.info("No calls saved yet for today.")

    # --------------------------------------------------------------------------
    # TAB 2: WEEKLY ROUTE PLANNER
    # --------------------------------------------------------------------------
    with tab2:
        st.subheader("Weekly Area Plan (Mon to Sat)")
        days_ahead = (0 - date.today().weekday() + 7) % 7
        if days_ahead == 0 and date.today().weekday() != 0:
            days_ahead = 7
        next_monday = date.today() + timedelta(days=days_ahead) if date.today().weekday() >= 4 else date.today()
        week_start = st.date_input("Select Week Starting Date (Monday):", value=next_monday)

        with st.form("weekly_route_form"):
            day_entries = []
            for d_i in range(6):
                curr_d = week_start + timedelta(days=d_i)
                col_d1, col_d2, col_d3 = st.columns([1.2, 1.5, 1.5])
                col_d1.markdown(f"**{curr_d.strftime('%A')}**<br>{curr_d.strftime('%d-%b-%Y')}", unsafe_allow_html=True)
                sel_t = col_d2.selectbox("Existing Area", ["-- Select --"] + known_towns, key=f"rt_sel_{selected_mr}_{d_i}")
                new_t = col_d3.text_input("Or New Town / Taluka", key=f"rt_txt_{selected_mr}_{d_i}", placeholder="e.g., Dhrangadhra")
                day_entries.append((str(curr_d), sel_t, new_t))

            if st.form_submit_button("Save Weekly Plan", use_container_width=True):
                saved_cnt = 0
                for d_str, s_t, n_t in day_entries:
                    final_rt = n_t.strip() if n_t.strip() else (s_t if s_t != "-- Select --" else "")
                    if final_rt:
                        append_tab_row("route_plans", {
                            "plan_date": d_str, "mr_name": selected_mr, "planned_route": final_rt,
                            "actual_route": final_rt, "is_deviated": "No", "deviation_reason": "", "status": "Planned"
                        })
                        saved_cnt += 1
                if saved_cnt > 0:
                    st.success(f"Plan saved for **{saved_cnt} days**!")
                    st.rerun()

        my_routes = all_routes[all_routes["mr_name"].astype(str).str.strip().str.lower() == sel_mr_norm] if not all_routes.empty else pd.DataFrame()
        if not my_routes.empty:
            st.dataframe(my_routes.iloc[::-1][["plan_date", "planned_route", "actual_route"]], use_container_width=True, hide_index=True)

    # --------------------------------------------------------------------------
    # TAB 3: TODAY'S FOLLOW-UPS
    # --------------------------------------------------------------------------
    with tab3:
        st.subheader("Upcoming & Due Follow-Ups")
        all_dcr = read_tab("dcr_logs")
        my_dcr = all_dcr[
            (all_dcr["mr_name"].astype(str).str.strip().str.lower() == sel_mr_norm)
            & (all_dcr["party_type"] != "Leave / Non-Field")
        ] if not all_dcr.empty else pd.DataFrame()
        fup_df = my_dcr[(my_dcr["next_followup"] != "") & (my_dcr["next_followup"] <= today_str)] if not my_dcr.empty else pd.DataFrame()
        if not fup_df.empty:
            st.info(f"You have **{len(fup_df)}** follow-ups planned for today.")
            st.dataframe(fup_df[["next_followup", "party_name", "town", "products_detailed", "remarks"]], use_container_width=True, hide_index=True)
        else:
            st.success("All caught up! No pending follow-ups.")

    # --------------------------------------------------------------------------
    # TAB 4: STOCKIST PRIMARY ORDERS + PAYMENTS
    # --------------------------------------------------------------------------
    with tab4:
        st.subheader("1) 📦 Stockist Order for Dispatch")
        if not st_options:
            st.warning("No Stockists registered yet.")
        else:
            spo1, spo2, spo3 = st.columns([3, 1, 1.2])
            po_prod_pick = spo1.selectbox("Product", ["Select Product..."] + prod_list, key="spo_prod")
            po_qty_pick = spo2.number_input("Qty (Nos)", min_value=1, max_value=5000, value=10, key="spo_qty")
            with spo3:
                st.markdown("<br>", unsafe_allow_html=True)
                if st.button("➕ Add to Order", key="add_spo_btn", use_container_width=True):
                    if po_prod_pick != "Select Product...":
                        po_pts = pts_lookup.get(po_prod_pick, 0.0)
                        st.session_state.stockist_po_cart.append({
                            "product": po_prod_pick, "qty": int(po_qty_pick),
                            "pts": po_pts, "total": round(po_pts * po_qty_pick, 2)
                        })
                        st.rerun()

            if st.session_state.stockist_po_cart:
                po_lines = [f"• **{it['product']}** — {it['qty']} Nos @ ₹{it['pts']:g} = ₹{it['total']:,.0f}" for it in st.session_state.stockist_po_cart]
                po_grand = sum(it["total"] for it in st.session_state.stockist_po_cart)
                pl_l, pl_r = st.columns([4, 1])
                pl_l.markdown(f'<div class="cart-box">' + "<br>".join(po_lines) + f'<br><b>Total Order Value (PTS): ₹ {po_grand:,.0f}</b></div>', unsafe_allow_html=True)
                if pl_r.button("Clear", key="clr_spo_btn", use_container_width=True):
                    st.session_state.stockist_po_cart = []
                    st.rerun()

            with st.form("stockist_po_form", clear_on_submit=True):
                sp_c1, sp_c2 = st.columns(2)
                po_stockist_sel = sp_c1.selectbox("Select Stockist *", st_options, key="spo_st_sel")
                po_remarks = sp_c2.text_input("Transport / Dispatch Notes (Optional)", placeholder="e.g., Transport via Patel Travels")
                if st.form_submit_button("✅ Send Order for Dispatch", use_container_width=True):
                    if not st.session_state.stockist_po_cart:
                        st.error("Please add at least 1 product to the order.")
                    else:
                        po_city = stockists_df[stockists_df["firm_name"] == po_stockist_sel]["city"].values[0]
                        po_tot = round(sum(it["total"] for it in st.session_state.stockist_po_cart), 2)
                        po_str = ", ".join([f"{it['product']} ({it['qty']} Nos @ ₹{it['pts']:g})" for it in st.session_state.stockist_po_cart])
                        append_tab_row("stockist_orders", {
                            "order_date": today_str, "mr_name": selected_mr, "stockist_name": po_stockist_sel,
                            "town": po_city, "order_details": po_str, "total_amount": po_tot,
                            "status": "Pending Dispatch", "remarks": po_remarks.strip()
                        })
                        st.session_state.stockist_po_cart = []
                        st.success(f"Order sent for **{po_stockist_sel}** (₹ {po_tot:,.0f})!")
                        st.rerun()

        st.markdown("---")
        doc_names_list = sorted(list(set(mr_parties["name"].dropna().astype(str).str.strip().tolist()))) if not mr_parties.empty else []

        st.subheader("2) 💵 Doctor Direct Payment Entry (Against Stockist)")
        if st_options:
            with st.form("doc_mr_payment_form", clear_on_submit=True):
                dp1, dp2, dp3 = st.columns(3)
                dp_stockist = dp1.selectbox("Stockist Account *", st_options)
                dp_doc_choice = dp2.selectbox("Doctor / Medical Store *", ["-- Type New Below --"] + doc_names_list)
                dp_doc_custom = dp3.text_input("Or Type Name:")

                dp4, dp5, dp6 = st.columns(3)
                dp_town = dp4.text_input("Town / Village *")
                dp_amt = dp5.number_input("Amount Received (₹) *", min_value=100, step=500, value=1000)
                dp_mode = dp6.selectbox("Mode *", ["Cash", "UPI / GPay / PhonePe", "Cheque", "NEFT / RTGS"])

                dp7, dp8 = st.columns([1.2, 2])
                dp_ref = dp7.text_input("Ref / Cheque No.")
                dp_rem = dp8.text_input("Notes")

                if st.form_submit_button("Save Payment Entry", use_container_width=True):
                    final_dp_doc = dp_doc_custom.strip() if dp_doc_custom.strip() else (dp_doc_choice if dp_doc_choice != "-- Type New Below --" else "")
                    if not final_dp_doc or not dp_town.strip():
                        st.error("Doctor Name and Town are required.")
                    else:
                        append_tab_row("doctor_mr_payments", {
                            "entry_date": today_str, "mr_name": selected_mr, "stockist_name": dp_stockist,
                            "doctor_name": final_dp_doc, "town": dp_town.strip(), "amount_paid": dp_amt,
                            "payment_mode": dp_mode, "reference_no": dp_ref.strip(),
                            "stockist_settled": "Pending Settlement", "remarks": dp_rem.strip()
                        })
                        st.success(f"Saved **₹ {dp_amt:,.0f}** from **{final_dp_doc}**.")
                        st.rerun()

        st.markdown("---")
        st.subheader("3) Stockist Secondary Sale & Payment")
        if st_options:
            with st.form("payment_form", clear_on_submit=True):
                sc1, sc2 = st.columns(2)
                st_name = sc1.selectbox("Stockist *", st_options, key="st_main_sel")
                st_city_default = stockists_df[stockists_df["firm_name"] == st_name]["city"].values[0]
                sc2.text_input("City / HQ", value=st_city_default, disabled=True)

                sc3, sc4, sc5 = st.columns(3)
                op_stock = sc3.number_input("Opening Stock (₹)", min_value=0, step=1000)
                sec_sale = sc4.number_input("Secondary Sale (₹)", min_value=0, step=1000)
                cl_stock = sc5.number_input("Closing Stock (₹)", min_value=0, step=1000)

                sc6, sc7, sc8 = st.columns(3)
                coll_amt = sc6.number_input("Payment Collected (₹)", min_value=0, step=500)
                pend_due = sc7.number_input("Balance Due (₹)", min_value=0, step=500)
                due_dt = sc8.date_input("Next Payment Date", value=date.today() + timedelta(days=7))

                pay_rem = st.text_input("Reference (Cheque / UTR)")
                if st.form_submit_button("Save Stockist Entry", use_container_width=True):
                    append_tab_row("stockist_payments", {
                        "entry_date": today_str, "mr_name": selected_mr, "stockist_name": st_name,
                        "town": st_city_default, "opening_stock": op_stock, "secondary_sale": sec_sale,
                        "closing_stock": cl_stock, "collection_amount": coll_amt, "pending_due": pend_due,
                        "next_due_date": str(due_dt), "remarks": pay_rem
                    })
                    st.success(f"Saved for **{st_name}**.")
                    st.rerun()

    # --------------------------------------------------------------------------
    # TAB 5: YEARLY TARGETS, EXTRA SCHEMES & PENDING BILLS
    # --------------------------------------------------------------------------
    with tab5:
        st.subheader("1) 🧾 Doctor Target Order / Bill")
        st.caption("Order aaje nakhi shako cho ane pakku bill photo male tyare niche upload kari dejo.")

        all_targets = read_tab("doctor_yearly_targets")
        yearly_docs = all_targets[(all_targets["assigned_mr"].astype(str).str.strip().str.lower() == sel_mr_norm) & (all_targets["status"] == "Active")] if not all_targets.empty else pd.DataFrame()
        doc_options = yearly_docs["doctor_name"].tolist() if not yearly_docs.empty else (all_targets["doctor_name"].tolist() if not all_targets.empty else [])
        medical_stores_df = parties_df[parties_df["party_type"] == "Medical Store"] if not parties_df.empty else pd.DataFrame()
        known_medicals = sorted(list(set(medical_stores_df["name"].dropna().astype(str).str.strip().tolist()))) if not medical_stores_df.empty else []

        if doc_options and st_options:
            with st.form("pob_bill_form", clear_on_submit=True):
                b1, b2, b3, b4 = st.columns([1.3, 1.3, 1.3, 1.3])
                sel_doc = b1.selectbox("Doctor *", doc_options)
                sel_stockist = b2.selectbox("Stockist *", st_options)
                sel_chem_drop = b3.selectbox("Medical Store *", ["-- Type New Below --"] + known_medicals)
                chem_name_txt = b4.text_input("Or Type Medical Store:")

                b5, b6, b7 = st.columns(3)
                bill_no = b5.text_input("Bill No. (Optional today)").strip().upper()
                bill_dt = b6.date_input("Order / Bill Date *", value=date.today())
                uvp_amt = b7.number_input("UVP Net Amount (₹) *", min_value=100.0, step=500.0)
                bill_file = st.file_uploader("Bill Photo (Optional today)", type=["jpg", "jpeg", "png", "pdf"])

                if st.form_submit_button("Save Target Entry", use_container_width=True):
                    final_chem_name = chem_name_txt.strip() if chem_name_txt.strip() else (sel_chem_drop if sel_chem_drop != "-- Type New Below --" else "")
                    if not final_chem_name:
                        st.error("Medical Store Name is required.")
                    else:
                        file_path = ""
                        if bill_file is not None:
                            safe_filename = f"{datetime.now().strftime('%Y%m%d%H%M%S')}_{sel_stockist.replace(' ', '_')}_{bill_file.name}"
                            file_path = os.path.join(UPLOAD_DIR, safe_filename)
                            with open(file_path, "wb") as f:
                                f.write(bill_file.getbuffer())
                        init_status = "Pending" if (bill_no and file_path) else "Pending Bill"
                        append_tab_row("pob_bills", {
                            "upload_date": today_str, "mr_name": selected_mr, "doctor_name": sel_doc,
                            "stockist_name": sel_stockist, "chemist_name": final_chem_name,
                            "bill_no": bill_no if bill_no else "AWAITING_BILL",
                            "bill_date": str(bill_dt), "uvp_bill_amount": uvp_amt,
                            "bill_file_path": file_path, "verification_status": init_status
                        })
                        st.success(f"Saved for **{sel_doc}**!")
                        st.rerun()

        all_bills = read_tab("pob_bills")
        my_pending_bills = all_bills[(all_bills["mr_name"].astype(str).str.strip().str.lower() == sel_mr_norm) & (all_bills["verification_status"] == "Pending Bill")] if not all_bills.empty else pd.DataFrame()
        if not my_pending_bills.empty:
            st.info(f"📸 **{len(my_pending_bills)}** orders are waiting for bill photos when available:")
            with st.form("upload_later_bill_form", clear_on_submit=True):
                pb_labels = [f"ID #{r['id']} — {r['doctor_name']} via {r['chemist_name']} (₹{r['uvp_bill_amount']})" for _, r in my_pending_bills.iterrows()]
                pb_map = {lbl: r["id"] for lbl, (_, r) in zip(pb_labels, my_pending_bills.iterrows())}
                up1, up2, up3 = st.columns([2, 1, 1.5])
                chosen_pb = up1.selectbox("Select Order *", pb_labels)
                later_bill_no = up2.text_input("Stockist Bill No. *").strip().upper()
                later_file = up3.file_uploader("Upload Bill Photo *", type=["jpg", "jpeg", "png", "pdf"])
                if st.form_submit_button("Upload Bill Photo", use_container_width=True):
                    if not later_bill_no or later_file is None:
                        st.error("Bill No. and Photo both required.")
                    else:
                        t_id = pb_map[chosen_pb]
                        fname = f"LATER_{datetime.now().strftime('%Y%m%d%H%M%S')}_{later_bill_no}_{later_file.name}"
                        fpath = os.path.join(UPLOAD_DIR, fname)
                        with open(fpath, "wb") as f:
                            f.write(later_file.getbuffer())
                        update_tab_cell("pob_bills", t_id, {
                            "bill_no": later_bill_no, "bill_file_path": fpath, "verification_status": "Pending"
                        })
                        st.success("Bill uploaded! Thank you.")
                        st.rerun()

        st.markdown("---")
        st.subheader("2) 🎯 Special Scheme Request")
        with st.form("special_deal_form", clear_on_submit=True):
            sd1, sd2, sd3 = st.columns(3)
            sd_party = sd1.text_input("Doctor / Medical Store Name *")
            sd_town = sd2.text_input("Town / Taluka *")
            sd_prod = sd3.selectbox("Product Name *", prod_list)

            sd4, sd5, sd6 = st.columns(3)
            sd_commit = sd4.number_input("Paid Order Qty (Nos) *", min_value=1, value=50)
            sd_free = sd5.number_input("Requested Free Qty (Nos) *", min_value=1, value=5)
            sd_deadline = sd6.date_input("Expected Date *", value=date.today() + timedelta(days=30))
            sd_rem = st.text_input("Notes / Reason")

            if st.form_submit_button("Send Scheme Request", use_container_width=True):
                if sd_party and sd_town:
                    append_tab_row("special_deals", {
                        "deal_date": today_str, "mr_name": selected_mr, "doctor_or_chemist": sd_party.strip(),
                        "town": sd_town.strip(), "product_name": sd_prod, "committed_qty": sd_commit,
                        "additional_free_qty": sd_free, "lifted_qty": 0, "released_free_qty": 0,
                        "deadline_date": str(sd_deadline), "status": "Pending Approval",
                        "remarks": sd_rem.strip(), "bill_no": "", "bill_file_path": ""
                    })
                    st.success("Scheme request submitted!")
                    st.rerun()

        all_deals = read_tab("special_deals")
        my_deals = all_deals[all_deals["mr_name"].astype(str).str.strip().str.lower() == sel_mr_norm] if not all_deals.empty else pd.DataFrame()
        if not my_deals.empty:
            st.markdown("#### Your Scheme Requests")
            st.dataframe(my_deals.iloc[::-1][["id", "deal_date", "doctor_or_chemist", "product_name", "committed_qty", "additional_free_qty", "status", "bill_no"]], use_container_width=True, hide_index=True)

            approved_deals = my_deals[my_deals["status"].astype(str).str.contains("Approved", case=False, na=False)]
            if not approved_deals.empty:
                with st.form("scheme_bill_proof_form", clear_on_submit=True):
                    sp1, sp2, sp3 = st.columns([1.5, 1.2, 1.5])
                    deal_labels = [f"ID #{r['id']} — {r['doctor_or_chemist']} ({r['product_name']}: {r['committed_qty']}+{r['additional_free_qty']})" for _, r in approved_deals.iterrows()]
                    deal_map = {lbl: r["id"] for lbl, (_, r) in zip(deal_labels, approved_deals.iterrows())}
                    chosen_deal_lbl = sp1.selectbox("Approved Scheme *", deal_labels)
                    scheme_bill_no = sp2.text_input("Stockist Bill No. *").strip().upper()
                    scheme_bill_file = sp3.file_uploader("Upload Bill Photo *", type=["jpg", "jpeg", "png", "pdf"])
                    if st.form_submit_button("📸 Attach Bill", use_container_width=True):
                        if scheme_bill_no and scheme_bill_file is not None:
                            t_id = deal_map[chosen_deal_lbl]
                            s_fname = f"SCHEME_{datetime.now().strftime('%Y%m%d%H%M%S')}_{scheme_bill_no}_{scheme_bill_file.name}"
                            s_fpath = os.path.join(UPLOAD_DIR, s_fname)
                            with open(s_fpath, "wb") as f:
                                f.write(scheme_bill_file.getbuffer())
                            update_tab_cell("special_deals", t_id, {"bill_no": scheme_bill_no, "bill_file_path": s_fpath})
                            st.success("Bill attached!")
                            st.rerun()

    # --------------------------------------------------------------------------
    # TAB 6: SAMPLE SUPPORT + 1-CLICK WEEKLY SUMMARY ON WHATSAPP
    # --------------------------------------------------------------------------
    with tab6:
        st.subheader("1) 📲 Weekly Work Summary (Share on WhatsApp)")
        week_start = date.today() - timedelta(days=date.today().weekday())
        all_dcr = read_tab("dcr_logs")
        all_pay = read_tab("stockist_payments")
        all_doc_pay = read_tab("doctor_mr_payments")
        all_bills = read_tab("pob_bills")

        w_dcr = all_dcr[(all_dcr["mr_name"].astype(str).str.strip().str.lower() == sel_mr_norm) & (all_dcr["visit_date"] >= str(week_start)) & (all_dcr["party_type"] != "Leave / Non-Field")] if not all_dcr.empty else pd.DataFrame()
        w_lv = all_dcr[(all_dcr["mr_name"].astype(str).str.strip().str.lower() == sel_mr_norm) & (all_dcr["visit_date"] >= str(week_start)) & (all_dcr["party_type"] == "Leave / Non-Field")] if not all_dcr.empty else pd.DataFrame()
        w_pay = all_pay[(all_pay["mr_name"].astype(str).str.strip().str.lower() == sel_mr_norm) & (all_pay["entry_date"] >= str(week_start))] if not all_pay.empty else pd.DataFrame()
        w_dpay = all_doc_pay[(all_doc_pay["mr_name"].astype(str).str.strip().str.lower() == sel_mr_norm) & (all_doc_pay["entry_date"] >= str(week_start))] if not all_doc_pay.empty else pd.DataFrame()
        pend_bills_cnt = len(all_bills[(all_bills["mr_name"].astype(str).str.strip().str.lower() == sel_mr_norm) & (all_bills["verification_status"] == "Pending Bill")]) if not all_bills.empty else 0

        w_calls = len(w_dcr)
        w_pob_num = pd.to_numeric(w_dcr["pob_amount"], errors="coerce").fillna(0) if not w_dcr.empty else pd.Series(dtype=float)
        w_prod_calls = int((w_pob_num > 0).sum()) if not w_dcr.empty else 0
        w_strike = round((w_prod_calls / w_calls) * 100, 1) if w_calls > 0 else 0.0
        w_pob_total = float(w_pob_num.sum()) if not w_dcr.empty else 0.0
        w_samp_cost = float(pd.to_numeric(w_dcr["sample_amount"], errors="coerce").sum()) if not w_dcr.empty else 0.0
        w_coll_total = float(pd.to_numeric(w_pay["collection_amount"], errors="coerce").sum()) if not w_pay.empty else 0.0
        w_dr_coll = float(pd.to_numeric(w_dpay["amount_paid"], errors="coerce").sum()) if not w_dpay.empty else 0.0

        weekly_msg = (
            f"*UVP Pharma — Weekly Summary*\n"
            f"Name: *{selected_mr}* | Week: {week_start.strftime('%d-%b')} to {date.today().strftime('%d-%b-%Y')}\n\n"
            f"• Total Visits: *{w_calls}* (Leave: {len(w_lv)})\n"
            f"• Order Calls: *{w_prod_calls}* ({w_strike}%)\n"
            f"• Total POB: *₹ {w_pob_total:,.0f}*\n"
            f"• Samples Shared: *₹ {w_samp_cost:,.0f}*\n"
            f"• Collection: *₹ {w_coll_total + w_dr_coll:,.0f}*\n"
            f"• Bills to Upload Later: *{pend_bills_cnt}*\n"
        )
        st.markdown(f'<div class="whatsapp-box">{weekly_msg}</div>', unsafe_allow_html=True)
        wa_ceo_url = f"https://wa.me/{CEO_WHATSAPP_NO}?text={urllib.parse.quote(weekly_msg)}"
        st.markdown(f"[📲 Send Weekly Summary on WhatsApp]({wa_ceo_url})")

        st.markdown("---")
        st.subheader("2) Monthly Sample Support Request (8% of Monthly Sale)")
        today = date.today()
        month_start = str(today.replace(day=1))
        next_month_str = (today.replace(day=1) + timedelta(days=32)).strftime("%B-%Y")
        curr_dcr = all_dcr[(all_dcr["mr_name"].astype(str).str.strip().str.lower() == sel_mr_norm) & (all_dcr["visit_date"] >= month_start)] if not all_dcr.empty else pd.DataFrame()
        curr_pay = all_pay[(all_pay["mr_name"].astype(str).str.strip().str.lower() == sel_mr_norm) & (all_pay["entry_date"] >= month_start)] if not all_pay.empty else pd.DataFrame()
        pob_total = pd.to_numeric(curr_dcr["pob_amount"], errors="coerce").sum() if not curr_dcr.empty else 0.0
        sec_total = pd.to_numeric(curr_pay["secondary_sale"], errors="coerce").sum() if not curr_pay.empty else 0.0
        effective_sale = max(pob_total, sec_total)
        allowed_budget = round(effective_sale * SAMPLE_LIMIT_PCT, 2)

        all_reqs = read_tab("sample_requisitions")
        req_df = all_reqs[(all_reqs["mr_name"].astype(str).str.strip().str.lower() == sel_mr_norm) & (all_reqs["for_month"] == next_month_str)] if not all_reqs.empty else pd.DataFrame()
        used_budget = pd.to_numeric(req_df[req_df["status"] != "Rejected"]["total_value"], errors="coerce").sum() if not req_df.empty else 0.0
        remaining_budget = round(allowed_budget - used_budget, 2)

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Monthly Sale", f"₹ {effective_sale:,.0f}")
        m2.metric("8% Sample Support", f"₹ {allowed_budget:,.0f}")
        m3.metric("Requested", f"₹ {used_budget:,.0f}")
        m4.metric("Available Balance", f"₹ {max(0.0, remaining_budget):,.0f}")

        if today.day < CLOSING_START_DAY:
            st.info(f"Sample requests open from **{CLOSING_START_DAY}th to Month-End**.")
        elif remaining_budget > 0:
            with st.form("sample_req_form", clear_on_submit=True):
                sr1, sr2 = st.columns(2)
                sel_s_prod = sr1.selectbox("Product:", prod_list)
                sel_s_qty = sr2.number_input("Qty:", min_value=1, max_value=50, value=1)
                pts_val = pts_lookup.get(sel_s_prod, 0.0)
                req_value = round(pts_val * sel_s_qty, 2)
                if st.form_submit_button("Request Samples", use_container_width=True):
                    if req_value > remaining_budget:
                        st.error("Requested value is higher than available balance.")
                    else:
                        append_tab_row("sample_requisitions", {
                            "req_date": str(today), "for_month": next_month_str, "mr_name": selected_mr,
                            "monthly_sale": effective_sale, "allowed_budget": allowed_budget,
                            "product_name": sel_s_prod, "qty": sel_s_qty, "pts_rate": pts_val,
                            "total_value": req_value, "status": "Pending"
                        })
                        st.success("Sample request submitted!")
                        st.rerun()

# ==============================================================================
# PORTAL 2: ADMIN / CEO CONTROL CENTER (PRIVATE TO MANAGEMENT)
# ==============================================================================
else:
    admin_pass = st.sidebar.text_input("Enter Admin Password:", type="password")
    if admin_pass != CEO_PASSWORD:
        st.info("Enter Admin Password on the left sidebar to open the Admin Control Center.")
        st.stop()

    st.markdown('<div class="main-header">Universe Veterinary Pharma — Admin Control Center</div>', unsafe_allow_html=True)
    st.markdown('<div class="sub-header">Team Performance • 360° Sale Analysis • Live Cloud Database</div>', unsafe_allow_html=True)

    ceo_tabs = st.tabs([
        "1. Live KPIs, ROI & Follow-Up Insights",
        "2. Route Plans & Leave Log",
        "3. Targets, 360° Dr/Medical Analysis & WhatsApp",
        "4. Yearly Target Bill Verification",
        "5. Stockist POs, Extra Schemes & Samples",
        "6. Master Setup, Universal Editor & Backup"
    ])

    all_dcr = read_tab("dcr_logs")
    all_st_orders = read_tab("stockist_orders")
    all_pay = read_tab("stockist_payments")
    all_doc_pay = read_tab("doctor_mr_payments")
    all_reqs = read_tab("sample_requisitions")
    all_deals = read_tab("special_deals")
    all_targets = read_tab("doctor_yearly_targets")
    all_bills = read_tab("pob_bills")
    all_routes = read_tab("route_plans")

    # --------------------------------------------------------------------------
    # CEO TAB 1: ROI MIRROR, DAILY CALL DETAILS, DEAD DOCTOR ALERT
    # --------------------------------------------------------------------------
    with ceo_tabs[0]:
        col_f1, col_f2, col_f3, col_f4 = st.columns(4)
        curr_mon = date.today().replace(day=1)
        start_dt = col_f1.date_input("From Date:", value=curr_mon)
        end_dt = col_f2.date_input("To Date:", value=date.today())
        sale_inc_pct = col_f3.number_input("Sales Incentive % (Private):", min_value=0.0, max_value=20.0, value=2.0, step=0.5)
        coll_inc_pct = col_f4.number_input("Collection Bonus % (Private):", min_value=0.0, max_value=10.0, value=1.0, step=0.5)

        filt_all = all_dcr[(all_dcr["visit_date"] >= str(start_dt)) & (all_dcr["visit_date"] <= str(end_dt))] if not all_dcr.empty else all_dcr
        filt_dcr = filt_all[filt_all["party_type"] != "Leave / Non-Field"] if not filt_all.empty else filt_all
        filt_leaves = filt_all[filt_all["party_type"] == "Leave / Non-Field"] if not filt_all.empty else pd.DataFrame()
        filt_pay = all_pay[(all_pay["entry_date"] >= str(start_dt)) & (all_pay["entry_date"] <= str(end_dt))] if not all_pay.empty else all_pay
        filt_doc_pay = all_doc_pay[(all_doc_pay["entry_date"] >= str(start_dt)) & (all_doc_pay["entry_date"] <= str(end_dt))] if not all_doc_pay.empty else all_doc_pay

        total_calls = len(filt_dcr)
        total_pob = pd.to_numeric(filt_dcr["pob_amount"], errors="coerce").sum() if not filt_dcr.empty else 0
        total_coll = pd.to_numeric(filt_pay["collection_amount"], errors="coerce").sum() if not filt_pay.empty else 0
        total_dr_mr_coll = pd.to_numeric(filt_doc_pay["amount_paid"], errors="coerce").sum() if not filt_doc_pay.empty else 0
        total_sample_cost = pd.to_numeric(filt_dcr["sample_amount"], errors="coerce").sum() if not filt_dcr.empty else 0

        k1, k2, k3, k4, k5 = st.columns(5)
        k1.metric("Field Calls", f"{total_calls}")
        k2.metric("POB Booked", f"₹ {total_pob:,.0f}")
        k3.metric("Stockist Coll.", f"₹ {total_coll:,.0f}")
        k4.metric("Dr -> MR Coll.", f"₹ {total_dr_mr_coll:,.0f}")
        k5.metric("Sample Cost (PTS)", f"₹ {total_sample_cost:,.0f}")

        st.markdown("---")
        st.subheader("🪞 Team Performance & ROI Overview")
        if not mrs_df.empty:
            summary_rows = []
            for _, mr_row in mrs_df.iterrows():
                m_name = mr_row["name"]
                m_cost = float(mr_row.get("monthly_cost") or 30000)
                m_dcr = filt_dcr[filt_dcr["mr_name"] == m_name] if not filt_dcr.empty else pd.DataFrame()
                m_lv = filt_leaves[filt_leaves["mr_name"] == m_name] if not filt_leaves.empty else pd.DataFrame()
                m_pay = filt_pay[filt_pay["mr_name"] == m_name] if not filt_pay.empty else pd.DataFrame()
                m_dpay = filt_doc_pay[filt_doc_pay["mr_name"] == m_name] if not filt_doc_pay.empty else pd.DataFrame()

                calls_cnt = len(m_dcr)
                pob_series = pd.to_numeric(m_dcr["pob_amount"], errors="coerce").fillna(0) if not m_dcr.empty else pd.Series(dtype=float)
                prod_calls = int((pob_series > 0).sum()) if not m_dcr.empty else 0
                strike_rate = round((prod_calls / calls_cnt) * 100, 1) if calls_cnt > 0 else 0.0

                pob_sum = float(pob_series.sum()) if not m_dcr.empty else 0.0
                samp_cost_sum = float(pd.to_numeric(m_dcr["sample_amount"], errors="coerce").sum()) if not m_dcr.empty else 0.0
                sec_sum = float(pd.to_numeric(m_pay["secondary_sale"], errors="coerce").sum()) if not m_pay.empty else 0.0
                coll_sum = float(pd.to_numeric(m_pay["collection_amount"], errors="coerce").sum()) if not m_pay.empty else 0.0
                dr_coll_sum = float(pd.to_numeric(m_dpay["amount_paid"], errors="coerce").sum()) if not m_dpay.empty else 0.0
                eff_sale = max(pob_sum, sec_sum)

                total_company_spend = m_cost + samp_cost_sum
                roi_mult = round(eff_sale / total_company_spend, 1) if total_company_spend > 0 else 0.0
                roi_tag = f"{roi_mult}x (✅ Star)" if roi_mult >= 8 else (f"{roi_mult}x (🟡 Avg)" if roi_mult >= 5 else f"{roi_mult}x (🔴 Low Return!)")

                summary_rows.append({
                    "MR Name": m_name, "Calls": calls_cnt, "Productive %": f"{strike_rate}%",
                    "Leaves": len(m_lv), "Company Cost (₹)": total_company_spend,
                    "Sale Brought (₹)": eff_sale, "Return Ratio": roi_tag,
                    "Total Recovery (₹)": coll_sum + dr_coll_sum
                })
            st.dataframe(pd.DataFrame(summary_rows), use_container_width=True, hide_index=True)

        # --- DAILY CALL DETAILS (KONE MALYA, SAMPLE & ORDER) ---
        st.markdown("---")
        st.subheader("📋 Daily Call Details (Kone Malya, Sample & Order)")
        dc_col1, dc_col2 = st.columns([1.5, 2.5])
        mr_filter_list = ["All MRs"] + (mrs_df["name"].tolist() if not mrs_df.empty else [])
        sel_log_mr = dc_col1.selectbox("Filter by MR:", mr_filter_list, key="ceo_dcr_log_mr")

        dcr_view = filt_dcr.copy() if not filt_dcr.empty else pd.DataFrame()
        if sel_log_mr != "All MRs" and not dcr_view.empty:
            dcr_view = dcr_view[dcr_view["mr_name"] == sel_log_mr]

        if dcr_view.empty:
            st.info("Selected date / MR mate koi field calls nathi.")
        else:
            dv_pob = pd.to_numeric(dcr_view["pob_amount"], errors="coerce").fillna(0).sum()
            dv_samp = pd.to_numeric(dcr_view["sample_amount"], errors="coerce").fillna(0).sum()
            dc_col2.markdown(
                f"<br>**Total Calls:** {len(dcr_view)} &nbsp;|&nbsp; **Samples:** ₹ {dv_samp:,.0f} &nbsp;|&nbsp; **Order (POB):** ₹ {dv_pob:,.0f}",
                unsafe_allow_html=True
            )
            show_cols = [
                "visit_date", "mr_name", "town", "party_name", "party_type",
                "sample_product", "sample_amount", "pob_amount", "pob_details", "remarks"
            ]
            avail_cols = [c for c in show_cols if c in dcr_view.columns]
            st.dataframe(
                dcr_view[avail_cols].sort_values("visit_date", ascending=False),
                use_container_width=True,
                hide_index=True
            )

        st.markdown("---")
        st.subheader("🚨 Zero-Order Doctor Alert (3+ Visits, ₹0 Order)")
        if not filt_dcr.empty:
            roi_df = filt_dcr.copy()
            roi_df["pob_num"] = pd.to_numeric(roi_df["pob_amount"], errors="coerce").fillna(0)
            roi_df["samp_num"] = pd.to_numeric(roi_df["sample_amount"], errors="coerce").fillna(0)
            doc_roi = roi_df.groupby(["party_name", "town", "mr_name"], as_index=False).agg(
                Visits=("id", "count"), Sample_Expense=("samp_num", "sum"), POB_Business=("pob_num", "sum")
            )
            dead_docs = doc_roi[(doc_roi["Visits"] >= 3) & (doc_roi["POB_Business"] == 0)]
            if not dead_docs.empty:
                st.warning(f"Found {len(dead_docs)} doctors visited 3+ times with ₹0 order — good opportunity for Joint Field Work.")
                st.dataframe(dead_docs, use_container_width=True, hide_index=True)
            else:
                st.success("No dead doctors flagged in the selected period.")

        st.markdown("---")
        st.subheader("💵 Stockist Recovery Ledger (Dr -> MR Payments)")
        if not all_doc_pay.empty:
            st.dataframe(all_doc_pay.iloc[::-1], use_container_width=True, hide_index=True)
            pend_settle = all_doc_pay[all_doc_pay["stockist_settled"] == "Pending Settlement"]
            if not pend_settle.empty:
                sp1, sp2 = st.columns([2, 1])
                settle_id = sp1.selectbox("Mark Settled with Stockist (ID):", pend_settle["id"].tolist())
                if sp2.button("✅ Mark Settled", use_container_width=True):
                    update_tab_cell("doctor_mr_payments", settle_id, {"stockist_settled": "Settled with Stockist"})
                    st.rerun()

    # --------------------------------------------------------------------------
    # CEO TAB 2: PRIVATE ROUTE COVERAGE TRACKER + ROUTES & LEAVES
    # --------------------------------------------------------------------------
    with ceo_tabs[1]:
        st.subheader("🕵️ Route Coverage Tracker (Ketla Dr Malya vs. Baki)")
        rc1, rc2, rc3 = st.columns([1.2, 1.5, 1.5])
        cov_date = rc1.date_input("Select Date:", value=date.today(), key="ceo_cov_date")
        cov_mr_list = mrs_df["name"].tolist() if not mrs_df.empty else []
        if not cov_mr_list:
            st.info("No MRs found.")
        else:
            cov_mr = rc2.selectbox("Select MR:", cov_mr_list, key="ceo_cov_mr")
            cov_mr_norm = str(cov_mr).strip().lower()
            cov_date_str = str(cov_date)

            cov_parties = parties_df[
                parties_df["assigned_mr"].astype(str).str.strip().str.lower() == cov_mr_norm
            ].copy() if not parties_df.empty else pd.DataFrame()
            cov_towns = sorted(list(set(cov_parties["town"].dropna().astype(str).str.strip().tolist()))) if not cov_parties.empty else []
            cov_towns = [t for t in cov_towns if t]

            mr_day_rt = all_routes[
                (all_routes["mr_name"].astype(str).str.strip().str.lower() == cov_mr_norm)
                & (all_routes["plan_date"].astype(str).str.strip() == cov_date_str)
            ] if not all_routes.empty else pd.DataFrame()

            auto_rt = ""
            if not mr_day_rt.empty:
                auto_rt = str(mr_day_rt.iloc[-1]["actual_route"] or mr_day_rt.iloc[-1]["planned_route"]).strip()

            rt_options = list(cov_towns)
            if auto_rt and auto_rt not in rt_options:
                rt_options.insert(0, auto_rt)
            if not rt_options:
                rt_options = ["No Route Found"]

            def_rt_idx = rt_options.index(auto_rt) if auto_rt in rt_options else 0
            cov_route = rc3.selectbox("Route / Town:", rt_options, index=def_rt_idx, key=f"ceo_cov_rt_{cov_mr}_{cov_date_str}")

            if cov_route != "No Route Found" and not cov_parties.empty:
                norm_cov_rt = normalize_name(cov_route)
                route_drs = cov_parties[
                    cov_parties["town"].apply(lambda x: norm_cov_rt in normalize_name(x) or normalize_name(x) in norm_cov_rt)
                ].copy()

                day_calls = all_dcr[
                    (all_dcr["mr_name"].astype(str).str.strip().str.lower() == cov_mr_norm)
                    & (all_dcr["visit_date"].astype(str).str.strip() == cov_date_str)
                    & (all_dcr["party_type"] != "Leave / Non-Field")
                ].copy() if not all_dcr.empty else pd.DataFrame()

                visited_norms = set(day_calls["party_name"].apply(normalize_name).tolist()) if not day_calls.empty else set()
                route_drs["is_visited"] = route_drs["name"].apply(lambda n: normalize_name(n) in visited_norms)

                visited_drs = route_drs[route_drs["is_visited"] == True]
                pending_drs = route_drs[route_drs["is_visited"] == False]

                tot_cnt = len(route_drs)
                vis_cnt = len(visited_drs)
                pen_cnt = len(pending_drs)
                cov_pct = round((vis_cnt / tot_cnt) * 100, 1) if tot_cnt > 0 else 0.0

                cm1, cm2, cm3, cm4 = st.columns(4)
                cm1.metric("Route na Total Dr", f"{tot_cnt}")
                cm2.metric("✅ Malya (Visited)", f"{vis_cnt}")
                cm3.metric("❌ Baki (Missed)", f"{pen_cnt}")
                cm4.metric("Coverage %", f"{cov_pct}%")

                vc1, vc2 = st.columns(2)
                with vc1:
                    st.markdown("##### ✅ Visited Today (Malya)")
                    if not day_calls.empty:
                        v_cols = [c for c in ["party_name", "town", "sample_product", "pob_amount", "remarks"] if c in day_calls.columns]
                        st.dataframe(day_calls[v_cols], use_container_width=True, hide_index=True)
                    else:
                        st.info("Aaje koi call entry nathi.")
                with vc2:
                    st.markdown("##### ❌ Not Visited / Baki Doctors")
                    if not pending_drs.empty:
                        p_cols = [c for c in ["name", "party_type", "town", "mobile", "category"] if c in pending_drs.columns]
                        st.dataframe(pending_drs[p_cols], use_container_width=True, hide_index=True)
                    else:
                        st.success("Aa route na badha j doctors ne mali lidhu che!")
            else:
                st.info("Aa MR / Route mate koi Doctor list nathi mali.")

        st.markdown("---")
        st.subheader("Team Leave Log")
        all_leaves = all_dcr[all_dcr["party_type"] == "Leave / Non-Field"] if not all_dcr.empty else pd.DataFrame()
        st.dataframe(all_leaves.iloc[::-1] if not all_leaves.empty else pd.DataFrame(), use_container_width=True, hide_index=True)
        st.subheader("Weekly Area Plans")
        st.dataframe(all_routes.iloc[::-1] if not all_routes.empty else pd.DataFrame(), use_container_width=True, hide_index=True)

    # --------------------------------------------------------------------------
    # CEO TAB 3: YEARLY TARGETS, 360° DR/MEDICAL ANALYSIS & WHATSAPP
    # --------------------------------------------------------------------------
    with ceo_tabs[2]:
        st.subheader("Doctor Yearly Target Ledger & Monthly WhatsApp Statement")
        if all_targets.empty:
            st.info("No Doctor Yearly Targets added yet.")
        else:
            sel_month_date = st.date_input("Select Month:", value=date.today())
            curr_month_prefix = sel_month_date.strftime("%Y-%m")
            ledger_rows = []
            for _, t_row in all_targets.iterrows():
                d_name = t_row["doctor_name"]
                y_target = float(t_row["yearly_target_amount"] or 0)
                doc_ver = all_bills[(all_bills["doctor_name"] == d_name) & (all_bills["verification_status"] == "Verified")] if not all_bills.empty else pd.DataFrame()
                doc_mo = doc_ver[doc_ver["bill_date"].astype(str).str.startswith(curr_month_prefix)] if not doc_ver.empty else pd.DataFrame()
                mo_sum = pd.to_numeric(doc_mo["uvp_bill_amount"], errors="coerce").sum() if not doc_mo.empty else 0.0
                ver_sum = pd.to_numeric(doc_ver["uvp_bill_amount"], errors="coerce").sum() if not doc_ver.empty else 0.0
                ledger_rows.append({
                    "Doctor": d_name, "Linked Medical": t_row.get("linked_medical", ""),
                    "MR": t_row["assigned_mr"], "Yearly Target (₹)": y_target,
                    f"{sel_month_date.strftime('%b')} Bill (₹)": mo_sum,
                    "Total Verified (₹)": ver_sum, "Balance (₹)": max(0.0, y_target - ver_sum),
                    "Done %": f"{round((ver_sum / y_target) * 100, 1) if y_target > 0 else 0}%"
                })
            st.dataframe(pd.DataFrame(ledger_rows), use_container_width=True, hide_index=True)

            if not all_bills.empty:
                ver_b = all_bills[all_bills["verification_status"] == "Verified"].copy()
                if not ver_b.empty:
                    st.subheader("🏥 Medical Store-wise Multi-Doctor Split")
                    ver_b["amt_num"] = pd.to_numeric(ver_b["uvp_bill_amount"], errors="coerce").fillna(0)
                    st.dataframe(ver_b.groupby(["chemist_name", "doctor_name"], as_index=False)["amt_num"].sum(), use_container_width=True, hide_index=True)

            sel_doc_msg = st.selectbox("Select Doctor for WhatsApp Statement:", all_targets["doctor_name"].tolist())
            d_info = all_targets[all_targets["doctor_name"] == sel_doc_msg].iloc[0]
            d_ver = all_bills[(all_bills["doctor_name"] == sel_doc_msg) & (all_bills["verification_status"] == "Verified")] if not all_bills.empty else pd.DataFrame()
            this_mo = d_ver[d_ver["bill_date"].astype(str).str.startswith(curr_month_prefix)] if not d_ver.empty else pd.DataFrame()
            mo_amt = pd.to_numeric(this_mo["uvp_bill_amount"], errors="coerce").sum() if not this_mo.empty else 0.0
            tot_amt = pd.to_numeric(d_ver["uvp_bill_amount"], errors="coerce").sum() if not d_ver.empty else 0.0
            y_val = float(d_info["yearly_target_amount"] or 0)

            wa_message = (
                f"Dear *{sel_doc_msg}*,\n\n*Universe Veterinary Pharma* — Monthly Ledger ({sel_month_date.strftime('%B %Y')}):\n"
                f"• Annual Target: ₹ {y_val:,.0f}\n"
                f"• This Month Billing: ₹ {mo_amt:,.0f}\n"
                f"• Total Achieved: ₹ {tot_amt:,.0f}\n"
                f"• Balance Remaining: ₹ {max(0.0, y_val - tot_amt):,.0f}\n"
                f"• Scheme: {d_info['promised_article']}"
            )
            st.markdown(f'<div class="whatsapp-box">{wa_message}</div>', unsafe_allow_html=True)
            clean_ph = "".join(filter(str.isdigit, str(d_info["doctor_mobile"])))
            if len(clean_ph) == 10:
                clean_ph = "91" + clean_ph
            st.markdown(f"[📲 Send Monthly Ledger on WhatsApp](https://wa.me/{clean_ph}?text={urllib.parse.quote(wa_message)})")

        # 360° DOCTOR / MEDICAL SALE ANALYSIS
        st.markdown("---")
        st.subheader("🔍 Doctor / Medical Store 360° Sale Analysis")
        all_party_names = set()
        if not parties_df.empty:
            all_party_names.update(parties_df["name"].dropna().astype(str).str.strip().tolist())
        if not all_dcr.empty:
            all_party_names.update(all_dcr[all_dcr["party_type"] != "Leave / Non-Field"]["party_name"].dropna().astype(str).str.strip().tolist())
        if not all_bills.empty:
            all_party_names.update(all_bills["doctor_name"].dropna().astype(str).str.strip().tolist())
            all_party_names.update(all_bills["chemist_name"].dropna().astype(str).str.strip().tolist())
        all_party_names = sorted([n for n in all_party_names if n])

        if not all_party_names:
            st.info("Analysis mate haju koi Doctor ke Medical Store no data nathi.")
        else:
            sel_an_party = st.selectbox("Select Doctor or Medical Store for Full Analysis:", all_party_names, key="ceo_360_party")

            p_dcr = all_dcr[all_dcr["party_name"].astype(str).str.strip() == sel_an_party] if not all_dcr.empty else pd.DataFrame()
            p_bills = all_bills[
                (all_bills["doctor_name"].astype(str).str.strip() == sel_an_party) |
                (all_bills["chemist_name"].astype(str).str.strip() == sel_an_party)
            ] if not all_bills.empty else pd.DataFrame()
            p_dpay = all_doc_pay[all_doc_pay["doctor_name"].astype(str).str.strip() == sel_an_party] if not all_doc_pay.empty else pd.DataFrame()

            tot_visits = len(p_dcr)
            tot_pob = pd.to_numeric(p_dcr["pob_amount"], errors="coerce").sum() if not p_dcr.empty else 0.0
            tot_samp = pd.to_numeric(p_dcr["sample_amount"], errors="coerce").sum() if not p_dcr.empty else 0.0
            ver_bills = p_bills[p_bills["verification_status"] == "Verified"] if not p_bills.empty else pd.DataFrame()
            tot_billed = pd.to_numeric(ver_bills["uvp_bill_amount"], errors="coerce").sum() if not ver_bills.empty else 0.0
            tot_paid = pd.to_numeric(p_dpay["amount_paid"], errors="coerce").sum() if not p_dpay.empty else 0.0
            roi_val = round(max(tot_pob, tot_billed) / tot_samp, 1) if tot_samp > 0 else 0.0

            a1, a2, a3, a4, a5 = st.columns(5)
            a1.metric("Total Visits", f"{tot_visits}")
            a2.metric("POB Booked", f"₹ {tot_pob:,.0f}")
            a3.metric("Verified Bills", f"₹ {tot_billed:,.0f}")
            a4.metric("Sample Given", f"₹ {tot_samp:,.0f}")
            a5.metric("Sample ROI", f"{roi_val}x" if tot_samp > 0 else "N/A")

            st.caption(f"💵 Direct Payment Collected (Dr → MR): **₹ {tot_paid:,.0f}**")

            if not p_dcr.empty:
                st.markdown("**📅 Complete Visit & Order History:**")
                st.dataframe(p_dcr.iloc[::-1][["visit_date", "mr_name", "town", "products_detailed", "sample_product", "pob_amount", "pob_details", "remarks"]], use_container_width=True, hide_index=True)
            if not p_bills.empty:
                st.markdown("**🧾 Linked Target / Stockist Bills:**")
                st.dataframe(p_bills.iloc[::-1][["bill_date", "bill_no", "doctor_name", "chemist_name", "stockist_name", "uvp_bill_amount", "verification_status"]], use_container_width=True, hide_index=True)

    # --------------------------------------------------------------------------
    # CEO TAB 4: BILL VERIFICATION
    # --------------------------------------------------------------------------
    with ceo_tabs[3]:
        st.subheader("Yearly Target Bills (Verify Uploaded Photos & Track Pending Bills)")
        st.dataframe(all_bills.iloc[::-1][["id", "upload_date", "mr_name", "doctor_name", "chemist_name", "bill_no", "uvp_bill_amount", "verification_status"]] if not all_bills.empty else pd.DataFrame(), use_container_width=True, hide_index=True)
        pend_b = all_bills[all_bills["verification_status"] == "Pending"] if not all_bills.empty else pd.DataFrame()
        if not pend_b.empty:
            sel_bid = st.selectbox("Select Bill ID to Verify:", pend_b["id"].tolist())
            b_rec = pend_b[pend_b["id"] == sel_bid].iloc[0]
            c1, c2 = st.columns(2)
            with c1:
                if st.button("✅ Verify & Credit Doctor Target", use_container_width=True):
                    update_tab_cell("pob_bills", sel_bid, {"verification_status": "Verified"})
                    st.rerun()
                if st.button("❌ Reject Bill", use_container_width=True):
                    update_tab_cell("pob_bills", sel_bid, {"verification_status": "Rejected"})
                    st.rerun()
            with c2:
                fp = str(b_rec["bill_file_path"])
                if fp and os.path.exists(fp) and fp.lower().endswith((".jpg", ".jpeg", ".png")):
                    st.image(fp, caption=f"Bill {b_rec['bill_no']}", use_container_width=True)

    # --------------------------------------------------------------------------
    # CEO TAB 5: STOCKIST PRIMARY ORDERS, EXTRA SCHEMES & SAMPLES
    # --------------------------------------------------------------------------
    with ceo_tabs[4]:
        st.subheader("1. 📦 Stockist Primary Orders (Pending Dispatch / Dispatched)")
        if all_st_orders.empty:
            st.info("No Stockist Primary Orders logged yet.")
        else:
            st.dataframe(all_st_orders.iloc[::-1], use_container_width=True, hide_index=True)
            pend_spo = all_st_orders[all_st_orders["status"] == "Pending Dispatch"]
            if not pend_spo.empty:
                spo_c1, spo_c2 = st.columns([2, 1])
                sel_spo_id = spo_c1.selectbox("Mark Order Dispatched (ID):", pend_spo["id"].tolist())
                if spo_c2.button("🚚 Mark Dispatched", use_container_width=True):
                    update_tab_cell("stockist_orders", sel_spo_id, {"status": "Dispatched"})
                    st.success(f"Order #{sel_spo_id} marked as Dispatched!")
                    st.rerun()

        st.markdown("---")
        st.subheader("2. Extra Scheme Margin Guard (Approve / Reduce / Reject)")
        if not all_deals.empty:
            deals_v = all_deals.copy()
            c_qty = pd.to_numeric(deals_v["committed_qty"], errors="coerce").fillna(0)
            f_qty = pd.to_numeric(deals_v["additional_free_qty"], errors="coerce").fillna(0)
            pts_vals = deals_v["product_name"].apply(lambda x: pts_lookup.get(str(x).strip(), 0.0))
            deals_v["Free %"] = ((f_qty / c_qty.replace(0, 1)) * 100).round(1).apply(lambda x: f"{x}% ⚠️" if x > 15 else f"{x}% ✅")
            deals_v["Net Rate/Unit (₹)"] = ((c_qty * pts_vals) / (c_qty + f_qty).replace(0, 1)).round(2)
            deals_v["Free Cost (₹)"] = (f_qty * pts_vals).round(0)
            st.dataframe(deals_v[["id", "mr_name", "doctor_or_chemist", "product_name", "committed_qty", "additional_free_qty", "Free %", "Net Rate/Unit (₹)", "Free Cost (₹)", "status", "bill_no"]], use_container_width=True, hide_index=True)

            d_id = st.selectbox("Select Deal ID:", all_deals["id"].tolist())
            d_r = all_deals[all_deals["id"] == d_id].iloc[0]
            dc1, dc2 = st.columns(2)
            with dc1:
                adj_free = st.number_input("Approved Free Qty (Reduce if needed):", min_value=0, value=int(d_r["additional_free_qty"] or 0))
                b1, b2, b3 = st.columns(3)
                if b1.button("✅ Approve", use_container_width=True):
                    update_tab_cell("special_deals", d_id, {"additional_free_qty": adj_free, "status": "Approved / Active"})
                    st.rerun()
                if b2.button("✏️ Reduce & Approve", use_container_width=True):
                    update_tab_cell("special_deals", d_id, {"additional_free_qty": adj_free, "status": "Approved / Active"})
                    st.rerun()
                if b3.button("❌ Reject", use_container_width=True):
                    update_tab_cell("special_deals", d_id, {"status": "Rejected"})
                    st.rerun()
            with dc2:
                sb_path = str(d_r.get("bill_file_path", "")).strip()
                if sb_path and os.path.exists(sb_path) and sb_path.lower().endswith((".jpg", ".jpeg", ".png")):
                    st.image(sb_path, caption=f"Bill Proof: {d_r.get('bill_no','')}", use_container_width=True)
                else:
                    st.info("No bill photo attached yet.")

        st.markdown("---")
        st.subheader("3. Month-End Sample Requisitions (8% Limit)")
        if not all_reqs.empty:
            st.dataframe(all_reqs, use_container_width=True, hide_index=True)
            pend_r = all_reqs[all_reqs["status"] == "Pending"]
            if not pend_r.empty:
                rid = st.selectbox("Select Req ID:", pend_r["id"].tolist())
                ra1, ra2 = st.columns(2)
                if ra1.button("Approve Sample", use_container_width=True):
                    update_tab_cell("sample_requisitions", rid, {"status": "Approved"})
                    st.rerun()
                if ra2.button("Reject Sample", use_container_width=True):
                    update_tab_cell("sample_requisitions", rid, {"status": "Rejected"})
                    st.rerun()

    # --------------------------------------------------------------------------
    # CEO TAB 6: MASTER SETUP, UNIVERSAL EDITOR (ALL 13 TABS), BACKUP & RESET
    # --------------------------------------------------------------------------
    with ceo_tabs[5]:
        st.subheader("Master Setup (Add New)")
        m1, m2, m3 = st.columns(3)
        with m1:
            with st.form("add_mr_form", clear_on_submit=True):
                st.markdown("**1. Add MR (with Monthly Cost for ROI)**")
                nm_name = st.text_input("MR Name")
                nm_hq = st.text_input("HQ")
                nm_pin = st.text_input("4-Digit PIN", max_chars=4)
                nm_tgt = st.number_input("Monthly Target (₹)", value=150000, step=10000)
                nm_cost = st.number_input("Monthly Salary + TA/DA Cost (₹)", value=30000, step=2000)
                nm_reports_to = st.selectbox("Reports To (Senior MR - Optional)", [""] + (mrs_df["name"].tolist() if not mrs_df.empty else []))
                if st.form_submit_button("Save MR") and nm_name and nm_pin:
                    append_tab_row("mrs", {"name": nm_name.strip(), "hq": nm_hq.strip(), "pin": nm_pin.strip(), "monthly_target": nm_tgt, "monthly_cost": nm_cost, "reports_to": nm_reports_to})
                    st.rerun()

            with st.form("add_stockist_form", clear_on_submit=True):
                st.markdown("**2. Add Stockist**")
                st_firm = st.text_input("Stockist Name")
                st_city = st.text_input("City")
                st_mr = st.selectbox("MR", mrs_df["name"].tolist() if not mrs_df.empty else ["Unassigned"], key="st_mr")
                st_mob = st.text_input("Mobile")
                if st.form_submit_button("Save Stockist") and st_firm:
                    append_tab_row("stockists", {"firm_name": st_firm.strip(), "city": st_city.strip(), "assigned_mr": st_mr, "credit_days": 60, "mobile": st_mob.strip()})
                    st.rerun()

        with m2:
            with st.form("add_prod_form", clear_on_submit=True):
                st.markdown("**3. Add Product**")
                np_name = st.text_input("Product Name")
                np_pack = st.text_input("Pack Size")
                np_pts = st.number_input("PTS Rate (₹)", min_value=0.0)
                np_mrp = st.number_input("MRP (₹)", min_value=0.0)
                if st.form_submit_button("Save Product") and np_name:
                    append_tab_row("products", {"name": np_name.strip(), "pack_size": np_pack.strip(), "pts_rate": np_pts, "mrp": np_mrp})
                    st.rerun()

            with st.form("add_party_form", clear_on_submit=True):
                st.markdown("**4. Add Doctor / Medical Store**")
                pt_name = st.text_input("Doctor / Store Name")
                pt_type = st.selectbox("Type", ["Vet Doctor", "Paravet", "Medical Store"])
                pt_town = st.text_input("Village / Taluka (Route)")
                pt_mob = st.text_input("Mobile (Optional)")
                pt_mr = st.selectbox("MR", mrs_df["name"].tolist() if not mrs_df.empty else ["Unassigned"], key="pt_mr")
                if st.form_submit_button("Save Customer") and pt_name and pt_town.strip():
                    append_tab_row("parties", {"name": pt_name.strip(), "party_type": pt_type, "town": pt_town.strip(), "mobile": "".join(filter(str.isdigit, pt_mob)), "category": "B-Class", "assigned_mr": pt_mr})
                    st.rerun()

        with m3:
            with st.form("add_ytarget_form", clear_on_submit=True):
                st.markdown("**5. Add Doctor Yearly Target**")
                yt_doc = st.text_input("Doctor Name")
                yt_mob = st.text_input("WhatsApp (with 91)")
                yt_med = st.text_input("Linked Medical Store")
                yt_town = st.text_input("Town / Taluka")
                yt_mr = st.selectbox("MR", mrs_df["name"].tolist() if not mrs_df.empty else ["Unassigned"], key="yt_mr")
                yt_amt = st.number_input("Annual Target (₹)", min_value=10000, value=150000, step=10000)
                yt_art = st.text_input("Promised Scheme/Article")
                if st.form_submit_button("Activate Target") and yt_doc:
                    append_tab_row("doctor_yearly_targets", {
                        "doctor_name": yt_doc.strip(), "doctor_mobile": yt_mob.strip(), "town": yt_town.strip(),
                        "assigned_mr": yt_mr, "linked_medical": yt_med.strip(), "start_date": str(date.today()),
                        "end_date": str(date.today() + timedelta(days=365)), "yearly_target_amount": yt_amt,
                        "promised_article": yt_art.strip(), "status": "Active"
                    })
                    st.rerun()

        # UNIVERSAL OLD vs. NEW EDITOR (ALL 13 TABS)
        st.markdown("---")
        st.subheader("✏️ Universal Editor — Edit / Delete ANY Data in ANY Tab (Old vs. New)")
        st.caption("Fakt Doctor ke Product j nahi — tamari Google Sheet na koi pan tab no koi pan record ahiya Junu vs. Navu joi ne badli ke delete kari shako cho.")

        tab_list_all = list(SCHEMA.keys())
        sel_edit_tab = st.selectbox("1) Select Sheet / Table to Edit:", tab_list_all, key="univ_edit_tab")
        edit_df = read_tab(sel_edit_tab)

        if edit_df.empty:
            st.info(f"'{sel_edit_tab}' ma haju koi data nathi.")
        else:
            row_labels = []
            row_ids = []
            for _, r in edit_df.iterrows():
                rid = str(r.get("id", "")).strip()
                preview_vals = [str(r.get(c, "")) for c in SCHEMA[sel_edit_tab][1:4] if str(r.get(c, "")).strip()]
                lbl = f"ID #{rid} — " + " | ".join(preview_vals[:3])
                row_labels.append(lbl)
                row_ids.append(rid)

            sel_row_lbl = st.selectbox("2) Select Record (Row) to Edit / Delete:", row_labels, key="univ_edit_row")
            sel_row_id = row_ids[row_labels.index(sel_row_lbl)]
            target_row = edit_df[edit_df["id"].astype(str).str.strip() == sel_row_id].iloc[0]

            with st.form("universal_old_new_form"):
                h1, h2 = st.columns(2)
                h1.markdown("### 🔴 Junu (Current Data)")
                h2.markdown("### 🟢 Navu (New Data)")

                updates_payload = {}
                for col_name in SCHEMA[sel_edit_tab]:
                    if col_name == "id":
                        continue
                    old_val = str(target_row.get(col_name, ""))
                    c_old, c_new = st.columns(2)
                    c_old.text_input(f"Old {col_name}", value=old_val, disabled=True, key=f"u_old_{sel_edit_tab}_{sel_row_id}_{col_name}")
                    new_val = c_new.text_input(f"New {col_name}", value=old_val, key=f"u_new_{sel_edit_tab}_{sel_row_id}_{col_name}")
                    if new_val != old_val:
                        updates_payload[col_name] = new_val

                b_col1, b_col2 = st.columns([3, 1])
                save_clicked = b_col1.form_submit_button("💾 Save All New Changes", use_container_width=True)
                del_clicked = b_col2.form_submit_button("🗑️ Delete This Row", use_container_width=True)

                if save_clicked:
                    if not updates_payload:
                        st.info("Tame koi pan value badli nathi.")
                    else:
                        update_tab_cell(sel_edit_tab, sel_row_id, updates_payload)
                        st.success(f"ID #{sel_row_id} in **{sel_edit_tab}** successfully updated!")
                        st.rerun()

                if del_clicked:
                    delete_tab_row_by_id(sel_edit_tab, sel_row_id)
                    st.warning(f"ID #{sel_row_id} deleted from **{sel_edit_tab}**.")
                    st.rerun()

        st.markdown("---")
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            all_dcr.to_excel(writer, sheet_name="Daily_Calls", index=False)
            all_st_orders.to_excel(writer, sheet_name="Stockist_Orders", index=False)
            all_routes.to_excel(writer, sheet_name="Route_Plans", index=False)
            all_doc_pay.to_excel(writer, sheet_name="Dr_Payments_to_MR", index=False)
            all_pay.to_excel(writer, sheet_name="Stockist_Payments", index=False)
            all_bills.to_excel(writer, sheet_name="Yearly_Bills", index=False)
            all_targets.to_excel(writer, sheet_name="Yearly_Targets", index=False)
            all_deals.to_excel(writer, sheet_name="Extra_Schemes", index=False)
            all_reqs.to_excel(writer, sheet_name="Sample_Reqs", index=False)
        st.download_button(
            label="📥 Download Complete Cloud Backup (.xlsx)",
            data=output.getvalue(),
            file_name=f"UVP_CRM_Backup_{date.today()}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )

        st.markdown("---")
        st.subheader("🧹 Clear Testing Data (Only Admin Password Protected)")
        st.warning("Dhyan rakho: Niche na button dabavta j Google Sheet mathi data kayam mate delete thai jashe!")
        confirm_rst = st.checkbox("હા, હું ખાતરી કરું છું કે મારે Testing Data ડિલીટ કરવો છે.")
        c_rst1, c_rst2 = st.columns(2)
        with c_rst1:
            if st.button("🧹 Clear Only Testing Calls/Orders (Keep MR, Products & Stockists)", use_container_width=True, disabled=not confirm_rst):
                clear_transactions_keep_masters()
                st.success("Badho testing data saaf thai gayo che! Tamara MR, Products ane Stockists safe che.")
                st.rerun()
        with c_rst2:
            if st.button("🚨 FULL RESET: Delete Everything (All Tabs)", use_container_width=True, disabled=not confirm_rst):
                clear_all_cloud_tabs()
                st.success("Aakhu database navu (blank) thai gayu che!")
                st.rerun()
