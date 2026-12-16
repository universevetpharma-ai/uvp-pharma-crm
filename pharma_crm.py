import streamlit as st
import pandas as pd
import gspread
from google.oauth2.service_account import Credentials
from datetime import datetime, date, timedelta
import urllib.parse
import os
import io
import time
import streamlit.components.v1 as components

# ==============================================================================
# PAGE CONFIGURATION & STYLING
# ==============================================================================
st.set_page_config(
    page_title="Universe Veterinary Pharma | Enterprise Cloud CRM",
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
</style>
""", unsafe_allow_html=True)

SHEET_NAME = "UVP_CRM_Database"
KEY_FILE = "google_key.json"
UPLOAD_DIR = "uploaded_bills"
os.makedirs(UPLOAD_DIR, exist_ok=True)

CEO_PASSWORD = "uvp5490"
SAMPLE_LIMIT_PCT = 0.08  # 8% of Monthly Sale
CLOSING_START_DAY = 25   # Sample Requisition opens from 25th to Month-End

# ==============================================================================
# GOOGLE SHEETS CLOUD DATABASE ENGINE (AUTO-RETRY + BATCH-OPTIMIZED)
# ==============================================================================
SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive"
]

SCHEMA = {
    "mrs": ["id", "name", "hq", "pin", "monthly_target"],
    "products": ["id", "name", "pack_size", "pts_rate", "mrp"],
    "stockists": ["id", "firm_name", "city", "assigned_mr", "credit_days", "mobile"],
    "parties": ["id", "name", "party_type", "town", "mobile", "category", "assigned_mr"],
    "dcr_logs": ["id", "visit_date", "timestamp", "mr_name", "party_name", "party_type", "town", "products_detailed", "sample_product", "sample_qty", "pob_amount", "next_followup", "gps_location", "remarks", "pob_details", "pob_stockist", "route_name", "sample_amount"],
    "stockist_payments": ["id", "entry_date", "mr_name", "stockist_name", "town", "opening_stock", "secondary_sale", "closing_stock", "collection_amount", "pending_due", "next_due_date", "remarks"],
    "doctor_mr_payments": ["id", "entry_date", "mr_name", "stockist_name", "doctor_name", "town", "amount_paid", "payment_mode", "reference_no", "stockist_settled", "remarks"],
    "sample_requisitions": ["id", "req_date", "for_month", "mr_name", "monthly_sale", "allowed_budget", "product_name", "qty", "pts_rate", "total_value", "status"],
    "special_deals": ["id", "deal_date", "mr_name", "doctor_or_chemist", "town", "product_name", "committed_qty", "additional_free_qty", "lifted_qty", "released_free_qty", "deadline_date", "status", "remarks", "bill_no", "bill_file_path"],
    "doctor_yearly_targets": ["id", "doctor_name", "doctor_mobile", "town", "assigned_mr", "linked_medical", "start_date", "end_date", "yearly_target_amount", "promised_article", "status"],
    "pob_bills": ["id", "upload_date", "mr_name", "doctor_name", "stockist_name", "chemist_name", "bill_no", "bill_date", "uvp_bill_amount", "bill_file_path", "verification_status"],
    "route_plans": ["id", "plan_date", "mr_name", "planned_route", "actual_route", "is_deviated", "deviation_reason", "status"]
}

def normalize_name(txt):
    """Normalizes names/towns to catch exact duplicates while allowing same-name stores in different locations."""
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
    for attempt in range(3):
        try:
            return client.open(SHEET_NAME)
        except Exception as e:
            if attempt < 2:
                time.sleep(3)
            else:
                raise e

@st.cache_resource
def init_cloud_tabs_once():
    """Runs once per server boot to ensure all tabs and headers exist."""
    sh = get_spreadsheet()
    for attempt in range(3):
        try:
            existing_titles = [ws.title for ws in sh.worksheets()]
            break
        except Exception as e:
            if attempt < 2:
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
    """Reads ALL tabs in ONE SINGLE API call with auto-retry on slow mobile networks."""
    sh = get_spreadsheet()
    ranges = [f"'{tab}'!A1:Z2000" for tab in SCHEMA.keys()]
    for attempt in range(3):
        try:
            resp = sh.values_batch_get(ranges)
            break
        except Exception:
            if attempt < 2:
                time.sleep(5)
            else:
                st.error("Network connection to Google Cloud timed out. Please check internet and click 'Sync Latest Cloud Data'.")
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
    for attempt in range(3):
        try:
            ws.append_row(row_values)
            break
        except Exception as e:
            if attempt < 2:
                time.sleep(3)
            else:
                raise e
    load_all_tabs_batch.clear()

def update_tab_cell(tab_name, row_id, updates_dict):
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

def delete_tab_row_by_id(tab_name, row_id):
    sh = get_spreadsheet()
    ws = sh.worksheet(tab_name)
    current_df = read_tab(tab_name)
    for idx, r in current_df.iterrows():
        if str(r.get("id")).strip() == str(row_id).strip():
            ws.delete_rows(idx + 2)
            break
    load_all_tabs_batch.clear()

def clear_transactions_keep_masters():
    """Clears all daily logs & trial entries while keeping Products, MRs, Stockists, and Yearly Targets safe."""
    sh = get_spreadsheet()
    tx_tabs = ["parties", "dcr_logs", "stockist_payments", "doctor_mr_payments", "sample_requisitions", "special_deals", "pob_bills", "route_plans"]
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
# SIDEBAR NAVIGATION & AUTHENTICATION
# ==============================================================================
st.sidebar.markdown("## 🩺 Universe Veterinary Pharma")
st.sidebar.caption("Cloud-Secured Field Force CRM")
if st.sidebar.button("🔄 Sync Latest Cloud Data", use_container_width=True):
    load_all_tabs_batch.clear()
    st.rerun()
st.sidebar.markdown("---")

role = st.sidebar.radio("Select Access Portal:", ["MR Field Portal", "CEO / Admin Control Center"])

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
# PORTAL 1: MR FIELD REPORTING INTERFACE
# ==============================================================================
if role == "MR Field Portal":
    if mrs_df.empty:
        st.warning("No MRs added yet! Please open 'CEO / Admin Control Center' -> '6. Master Setup & Excel MIS' to add MRs first.")
        st.stop()

    selected_mr = st.sidebar.selectbox("Select Your Name:", mrs_df["name"].tolist())
    entered_pin = st.sidebar.text_input("Enter 4-Digit PIN:", type="password", max_chars=4)

    correct_pin = str(mrs_df[mrs_df["name"] == selected_mr]["pin"].values[0]).strip()

    if entered_pin != correct_pin:
        st.warning("Please select your name and enter your valid 4-digit PIN on the left sidebar.")
        st.stop()

    st.markdown(f'<div class="main-header">Welcome, {selected_mr}</div>', unsafe_allow_html=True)
    st.markdown(f'<div class="sub-header">Date: {date.today().strftime("%A, %d %B %Y")} | Universe Veterinary Pharma</div>', unsafe_allow_html=True)

    tab1, tab2, tab3, tab4, tab5, tab6, tab7 = st.tabs([
        "1. Daily Call & Leave Entry",
        "2. Weekly Route Plan",
        "3. Today's Follow-Ups",
        "4. Stockist & Dr Payments",
        "5. Yearly Target Bill Upload",
        "6. Extra Scheme & Bill Proof",
        "7. Month-End Sample Req"
    ])

    all_routes = read_tab("route_plans")
    today_str = str(date.today())
    my_today_route_df = all_routes[(all_routes["mr_name"] == selected_mr) & (all_routes["plan_date"] == today_str)] if not all_routes.empty else pd.DataFrame()

    # --------------------------------------------------------------------------
    # TAB 1: DAILY CALL ENTRY, ROUTE DEVIATION, AUTO SAMPLE & POB VALUE, & LEAVE
    # --------------------------------------------------------------------------
    with tab1:
        st.subheader("Daily Field Activity & Leave Reporting")

        with st.expander("🏖️ On Leave / Non-Field Activity Today? (Click Here to Log Leave)"):
            with st.form("mr_leave_form", clear_on_submit=True):
                lv1, lv2, lv3 = st.columns([1.2, 1.5, 2])
                lv_date = lv1.date_input("Leave / Activity Date *", value=date.today())
                lv_type = lv2.selectbox("Activity Status *", [
                    "Casual Leave (CL)",
                    "Sick / Medical Leave",
                    "Company Meeting / Training",
                    "Public Holiday / Week Off",
                    "Admin / Transit Day"
                ])
                lv_reason = lv3.text_input("Reason / Remarks *", placeholder="e.g., Personal work / Fever / Head Office meeting")
                if st.form_submit_button("Submit Leave / Non-Field Status", use_container_width=True):
                    if not lv_reason.strip():
                        st.error("Please enter a brief reason or remark.")
                    else:
                        append_tab_row("dcr_logs", {
                            "visit_date": str(lv_date),
                            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                            "mr_name": selected_mr,
                            "party_name": f"STATUS: {lv_type}",
                            "party_type": "Leave / Non-Field",
                            "town": "HQ / Leave",
                            "products_detailed": "N/A",
                            "sample_product": "",
                            "sample_qty": 0,
                            "pob_amount": 0,
                            "next_followup": "",
                            "gps_location": "",
                            "remarks": lv_reason.strip(),
                            "pob_details": "",
                            "pob_stockist": "",
                            "route_name": lv_type,
                            "sample_amount": 0
                        })
                        st.success(f"Logged **{lv_type}** for **{lv_date}**.")
                        st.rerun()

        st.markdown("---")
        mr_parties = parties_df[parties_df["assigned_mr"] == selected_mr] if not parties_df.empty else pd.DataFrame()
        known_towns = sorted(list(set(mr_parties["town"].dropna().astype(str).str.strip().tolist()))) if not mr_parties.empty else []
        known_towns = [t for t in known_towns if t]

        active_route = ""
        if not my_today_route_df.empty:
            r_rec = my_today_route_df.iloc[-1]
            active_route = str(r_rec["actual_route"] or r_rec["planned_route"]).strip()
            dev_tag = f" (Changed from: {r_rec['planned_route']} | Reason: {r_rec['deviation_reason']})" if str(r_rec["is_deviated"]) == "Yes" else ""
            st.markdown(f'<div class="route-banner">📍 Today\'s Active Route: {active_route}{dev_tag}</div>', unsafe_allow_html=True)
        else:
            st.info("No Weekly Route Plan found for today. You can set or change today's route below.")

        with st.expander("🔄 Change / Set Today's Route (Same-Day Route Deviation)"):
            with st.form("route_change_form", clear_on_submit=True):
                rc1, rc2 = st.columns(2)
                new_rt_choice = rc1.selectbox("Select Existing Route / Town Today:", ["-- Type New Town Below --"] + known_towns)
                new_rt_custom = rc2.text_input("Or Type New Town / District Name:")
                dev_reason = st.text_input("Reason / Narration for Route Change (Mandatory) *", placeholder="e.g., Dr. Patel urgent order call / Heavy rain on planned route")
                if st.form_submit_button("Update Today's Route", use_container_width=True):
                    chosen_rt = new_rt_custom.strip() if new_rt_custom.strip() else (new_rt_choice if new_rt_choice != "-- Type New Town Below --" else "")
                    if not chosen_rt or not dev_reason.strip():
                        st.error("Please select/enter the Route name AND write the Reason/Narration.")
                    else:
                        if not my_today_route_df.empty:
                            r_id = my_today_route_df.iloc[-1]["id"]
                            update_tab_cell("route_plans", r_id, {
                                "actual_route": chosen_rt,
                                "is_deviated": "Yes",
                                "deviation_reason": dev_reason.strip(),
                                "status": "Deviated"
                            })
                        else:
                            append_tab_row("route_plans", {
                                "plan_date": today_str,
                                "mr_name": selected_mr,
                                "planned_route": "Unplanned",
                                "actual_route": chosen_rt,
                                "is_deviated": "Yes",
                                "deviation_reason": dev_reason.strip(),
                                "status": "Deviated"
                            })
                        st.success(f"Today's route updated to **{chosen_rt}**!")
                        st.rerun()

        filtered_parties = mr_parties.copy()
        if active_route and not mr_parties.empty:
            route_matches = mr_parties[mr_parties["town"].astype(str).str.lower().str.strip() == active_route.lower()]
            if not route_matches.empty:
                show_all_override = st.checkbox(f"🔍 Search across ALL towns ({len(mr_parties)} total customers) instead of only {active_route} ({len(route_matches)})", value=False)
                if not show_all_override:
                    filtered_parties = route_matches

        prod_list = products_df["name"].tolist() if not products_df.empty else []
        mr_stockists = stockists_df[stockists_df["assigned_mr"] == selected_mr] if not stockists_df.empty else pd.DataFrame()
        st_options = mr_stockists["firm_name"].tolist() if not mr_stockists.empty else (stockists_df["firm_name"].tolist() if not stockists_df.empty else [])

        st.markdown("**📍 Clinic / Medical Location Tagging (For Route Mapping):**")
        components.html("""
        <div style="font-family: sans-serif; margin-bottom: 5px;">
            <button type="button" onclick="getLoc()" style="background-color:#0F4C81; color:white; border:none; padding:8px 14px; border-radius:6px; cursor:pointer; font-size:14px;">
                📍 Tap to Auto-Detect GPS Coordinates
            </button>
            <span id="gps_out" style="margin-left:10px; font-size:13px; color:#1B4F72; font-weight:bold;"></span>
        </div>
        <script>
        function getLoc() {
            var out = document.getElementById("gps_out");
            if (!navigator.geolocation) {
                out.innerHTML = "GPS not supported on this browser.";
                return;
            }
            out.innerHTML = "Detecting...";
            navigator.geolocation.getCurrentPosition(
                function(pos) {
                    var coords = pos.coords.latitude.toFixed(5) + ", " + pos.coords.longitude.toFixed(5);
                    out.innerHTML = "✅ " + coords + " (Copied! Paste below if needed)";
                    navigator.clipboard.writeText("https://maps.google.com/?q=" + pos.coords.latitude.toFixed(5) + "," + pos.coords.longitude.toFixed(5));
                },
                function(err) {
                    out.innerHTML = "Please allow Location permission in your browser.";
                },
                {enableHighAccuracy: true, timeout: 8000}
            );
        }
        </script>
        """, height=45)

        party_mode = st.radio("Customer Selection:", ["Select from Route / Master List", "Add New Customer"], horizontal=True)

        with st.form("dcr_form", clear_on_submit=True):
            if party_mode == "Select from Route / Master List" and not filtered_parties.empty:
                c1, c2, c3 = st.columns(3)
                display_labels = [f"{r['name']} — {r['town']}" for _, r in filtered_parties.iterrows()]
                label_to_idx = {lbl: idx for lbl, idx in zip(display_labels, filtered_parties.index)}
                chosen_lbl = c1.selectbox("Doctor / Medical Name (Type to Search) *", display_labels)
                p_row = filtered_parties.loc[label_to_idx[chosen_lbl]]
                p_name = p_row["name"]
                p_type = c2.text_input("Customer Type", value=p_row["party_type"], disabled=True)
                p_town = c3.text_input("Town / Village & District", value=p_row["town"], disabled=True)
                p_mob_new = ""
            else:
                c1, c2, c3, c4_m = st.columns([2, 1.2, 1.5, 1.3])
                p_name = c1.text_input("New Doctor / Medical Name *")
                p_type = c2.selectbox("Customer Type *", ["Vet Doctor", "Paravet", "Medical Store"])
                p_town = c3.text_input("Town / Village & District *", value=active_route, placeholder="e.g., Sayla, Surendranagar")
                p_mob_new = c4_m.text_input("Mobile No. (Optional)", max_chars=10)

            c4, c5 = st.columns(2)
            detailed_prods = c4.multiselect("Products Detailed *", prod_list)
            gps_loc = c5.text_input("GPS Link / Clinic Landmark *", placeholder="Paste GPS link or enter landmark")

            st.markdown("---")
            st.markdown("**1) Free Samples Given (Select product & quantity — sample cost auto-calculates at PTS):**")
            sample_items_selected = []
            total_sample_units = 0
            auto_calc_sample_total = 0.0
            for s_idx in range(1, 4):
                sc1, sc2 = st.columns([3, 1])
                sp_prod = sc1.selectbox(f"Sample Product #{s_idx}", ["None"] + prod_list, key=f"samp_p_{s_idx}")
                sp_qty = sc2.number_input(f"Sample Qty #{s_idx}", min_value=0, max_value=50, value=0, key=f"samp_q_{s_idx}")
                if sp_prod != "None" and sp_qty > 0:
                    s_pts = pts_lookup.get(sp_prod, 0.0)
                    s_line_amt = round(s_pts * sp_qty, 2)
                    auto_calc_sample_total += s_line_amt
                    total_sample_units += sp_qty
                    if s_pts > 0:
                        sample_items_selected.append(f"{sp_prod} ({sp_qty} Nos @ ₹{s_pts:g} = ₹{s_line_amt:g})")
                    else:
                        sample_items_selected.append(f"{sp_prod} ({sp_qty} Nos)")

            next_fup = st.date_input("Next Follow-Up Date *", value=date.today() + timedelta(days=7))

            st.markdown("---")
            st.markdown("**2) Personal Order Booking (POB) — Select product & quantity (Amount auto-calculates at PTS):**")
            pob_items_selected = []
            auto_calc_pob_total = 0.0
            for i in range(1, 6):
                oc1, oc2 = st.columns([3, 1])
                op_prod = oc1.selectbox(f"Order Product #{i}", ["None"] + prod_list, key=f"pob_p_{i}")
                op_qty = oc2.number_input(f"Order Qty (Nos) #{i}", min_value=0, max_value=500, value=0, key=f"pob_q_{i}")
                if op_prod != "None" and op_qty > 0:
                    unit_pts = pts_lookup.get(op_prod, 0.0)
                    line_amt = round(unit_pts * op_qty, 2)
                    auto_calc_pob_total += line_amt
                    if unit_pts > 0:
                        pob_items_selected.append(f"{op_prod} ({op_qty} Nos @ ₹{unit_pts:g} = ₹{line_amt:g})")
                    else:
                        pob_items_selected.append(f"{op_prod} ({op_qty} Nos)")

            p1, p2, p3 = st.columns([1.2, 1.2, 1])
            pob_stockist = p1.selectbox("Supply Via Stockist", ["None"] + st_options)
            pob_extra_note = p2.text_input("Extra Order Note (Optional)", placeholder="e.g., Urgent dispatch / Extra scheme")
            manual_override_amt = p3.number_input("Manual POB Override (Only if needed ₹)", min_value=0, step=500, value=0)

            remarks = st.text_area("Visit Remarks / Clinical Feedback", placeholder="Enter doctor feedback, competitor info, or chemist stock status...")

            if st.form_submit_button("Submit Daily Call Report", use_container_width=True):
                if not p_name or not detailed_prods or not p_town.strip():
                    st.error("Customer Name, Town/District, and at least one Detailed Product are mandatory.")
                else:
                    clean_town = p_town.strip()
                    dup_found_msg = ""

                    if party_mode == "Add New Customer" and not parties_df.empty:
                        norm_new_name = normalize_name(p_name)
                        norm_new_town = normalize_name(clean_town)
                        clean_mob = "".join(filter(str.isdigit, str(p_mob_new)))
                        for _, existing_p in parties_df.iterrows():
                            ex_norm_name = normalize_name(existing_p["name"])
                            ex_norm_town = normalize_name(existing_p["town"])
                            ex_mob = "".join(filter(str.isdigit, str(existing_p["mobile"])))

                            same_name_and_village = (norm_new_name and norm_new_name == ex_norm_name) and (norm_new_town and norm_new_town == ex_norm_town)
                            same_mobile = (len(clean_mob) >= 10 and clean_mob == ex_mob)

                            if same_name_and_village or same_mobile:
                                dup_found_msg = f"DUPLICATE BLOCKED: **{existing_p['name']}** ({existing_p['town']}) already exists in the master list! Please select it from 'Select from Route / Master List'."
                                break

                    if dup_found_msg:
                        st.error(dup_found_msg)
                    else:
                        if party_mode == "Add New Customer":
                            append_tab_row("parties", {
                                "name": p_name.strip(), "party_type": p_type, "town": clean_town,
                                "mobile": "".join(filter(str.isdigit, str(p_mob_new))),
                                "category": "B-Class", "assigned_mr": selected_mr
                            })

                        final_pob_amount = manual_override_amt if manual_override_amt > 0 else round(auto_calc_pob_total, 2)
                        final_sample_amount = round(auto_calc_sample_total, 2)
                        final_sample_str = ", ".join(sample_items_selected)
                        p_st_val = "" if pob_stockist == "None" else pob_stockist
                        final_pob_str = ", ".join(pob_items_selected)
                        if pob_extra_note.strip():
                            final_pob_str = f"{final_pob_str} | Note: {pob_extra_note.strip()}" if final_pob_str else pob_extra_note.strip()

                        append_tab_row("dcr_logs", {
                            "visit_date": today_str,
                            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                            "mr_name": selected_mr,
                            "party_name": p_name.strip(),
                            "party_type": p_type,
                            "town": clean_town,
                            "products_detailed": ", ".join(detailed_prods),
                            "sample_product": final_sample_str,
                            "sample_qty": total_sample_units,
                            "pob_amount": final_pob_amount,
                            "next_followup": str(next_fup),
                            "gps_location": gps_loc.strip(),
                            "remarks": remarks.strip(),
                            "pob_details": final_pob_str,
                            "pob_stockist": p_st_val,
                            "route_name": active_route if active_route else clean_town,
                            "sample_amount": final_sample_amount
                        })
                        if final_pob_amount > 0:
                            st.success(f"Visit & POB Order (**₹ {final_pob_amount:,.0f}**) logged securely for **{p_name}** ({clean_town})!")
                        else:
                            st.success(f"Visit logged securely for **{p_name}** ({clean_town}).")
                        st.rerun()

        st.markdown("#### Today's Submitted Calls & Activity")
        all_dcr = read_tab("dcr_logs")
        today_calls = all_dcr[(all_dcr["mr_name"] == selected_mr) & (all_dcr["visit_date"] == today_str)] if not all_dcr.empty else pd.DataFrame()
        if not today_calls.empty:
            st.dataframe(today_calls[["timestamp", "party_name", "town", "products_detailed", "sample_product", "sample_amount", "pob_amount", "pob_details", "next_followup"]], use_container_width=True, hide_index=True)
        else:
            st.info("No calls or leave entries logged yet for today.")

    # --------------------------------------------------------------------------
    # TAB 2: WEEKLY ROUTE PLANNER (SATURDAY / SUNDAY SUBMISSION)
    # --------------------------------------------------------------------------
    with tab2:
        st.subheader("Weekly Tour / Route Planner (Mon to Sat)")
        st.caption("Submit your 6-day route plan every Saturday or Sunday so your customer list automatically filters by town each day.")

        mr_parties = parties_df[parties_df["assigned_mr"] == selected_mr] if not parties_df.empty else pd.DataFrame()
        known_towns = sorted(list(set(mr_parties["town"].dropna().astype(str).str.strip().tolist()))) if not mr_parties.empty else []
        known_towns = [t for t in known_towns if t]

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
                sel_t = col_d2.selectbox("Existing Town/Route", ["-- Select --"] + known_towns, key=f"rt_sel_{d_i}")
                new_t = col_d3.text_input("Or New Town / District", key=f"rt_txt_{d_i}", placeholder="e.g., Sayla, Surendranagar")
                day_entries.append((str(curr_d), sel_t, new_t))

            if st.form_submit_button("Save Weekly Route Plan", use_container_width=True):
                saved_cnt = 0
                for d_str, s_t, n_t in day_entries:
                    final_rt = n_t.strip() if n_t.strip() else (s_t if s_t != "-- Select --" else "")
                    if final_rt:
                        append_tab_row("route_plans", {
                            "plan_date": d_str,
                            "mr_name": selected_mr,
                            "planned_route": final_rt,
                            "actual_route": final_rt,
                            "is_deviated": "No",
                            "deviation_reason": "",
                            "status": "Planned"
                        })
                        saved_cnt += 1
                if saved_cnt > 0:
                    st.success(f"Weekly Route Plan saved for **{saved_cnt} days**!")
                    st.rerun()
                else:
                    st.warning("Please enter at least one day's route before saving.")

        st.markdown("#### Your Upcoming & Recent Route Schedule")
        my_routes = all_routes[all_routes["mr_name"] == selected_mr] if not all_routes.empty else pd.DataFrame()
        if not my_routes.empty:
            st.dataframe(my_routes.iloc[::-1][["plan_date", "planned_route", "actual_route", "is_deviated", "deviation_reason"]], use_container_width=True, hide_index=True)

    # --------------------------------------------------------------------------
    # TAB 3: TODAY'S FOLLOW-UPS
    # --------------------------------------------------------------------------
    with tab3:
        st.subheader("Due & Overdue Customer Follow-Ups")
        all_dcr = read_tab("dcr_logs")
        my_dcr = all_dcr[(all_dcr["mr_name"] == selected_mr) & (all_dcr["party_type"] != "Leave / Non-Field")] if not all_dcr.empty else pd.DataFrame()
        fup_df = my_dcr[(my_dcr["next_followup"] != "") & (my_dcr["next_followup"] <= today_str)] if not my_dcr.empty else pd.DataFrame()
        if not fup_df.empty:
            st.warning(f"Action Required: You have **{len(fup_df)}** follow-ups due today or overdue.")
            st.dataframe(fup_df[["next_followup", "party_name", "party_type", "town", "products_detailed", "remarks"]], use_container_width=True, hide_index=True)
        else:
            st.success("All caught up! No pending follow-ups for today.")

    # --------------------------------------------------------------------------
    # TAB 4: STOCKIST & DOCTOR DIRECT PAYMENT COLLECTION (FOR STOCKIST RECOVERY)
    # --------------------------------------------------------------------------
    with tab4:
        mr_stockists = stockists_df[stockists_df["assigned_mr"] == selected_mr] if not stockists_df.empty else pd.DataFrame()
        st_options = mr_stockists["firm_name"].tolist() if not mr_stockists.empty else (stockists_df["firm_name"].tolist() if not stockists_df.empty else [])
        mr_parties = parties_df[parties_df["assigned_mr"] == selected_mr] if not parties_df.empty else pd.DataFrame()
        doc_names_list = sorted(list(set(mr_parties["name"].dropna().astype(str).str.strip().tolist()))) if not mr_parties.empty else []

        st.subheader("1) 💵 Doctor / Party Payment Collected by MR (For Stockist Account)")
        st.info("Log payments given directly by a Doctor/Medical Store to you (MR) against a Stockist's account. This helps the company track stockist recoveries accurately.")

        if not st_options:
            st.warning("No Stockists registered in Master yet. Ask Admin to add Stockists in Tab 6.")
        else:
            with st.form("doc_mr_payment_form", clear_on_submit=True):
                dp1, dp2, dp3 = st.columns(3)
                dp_stockist = dp1.selectbox("Against Stockist Account *", st_options)
                dp_doc_choice = dp2.selectbox("Doctor / Medical Store Name *", ["-- Type New Name Below --"] + doc_names_list)
                dp_doc_custom = dp3.text_input("Or Type Doctor / Store Name:")

                dp4, dp5, dp6 = st.columns(3)
                dp_town = dp4.text_input("Town / Village *", placeholder="e.g., Sayla")
                dp_amt = dp5.number_input("Amount Collected by MR (₹) *", min_value=100, step=500, value=1000)
                dp_mode = dp6.selectbox("Payment Mode *", ["Cash", "UPI / GPay / PhonePe", "Cheque", "NEFT / RTGS"])

                dp7, dp8 = st.columns([1.2, 2])
                dp_ref = dp7.text_input("Cheque / UPI Ref / Receipt No.")
                dp_rem = dp8.text_input("Remarks / Narration", placeholder="e.g., Doctor paid cash to deposit with Stockist")

                if st.form_submit_button("Save Doctor Payment Received by MR", use_container_width=True):
                    final_dp_doc = dp_doc_custom.strip() if dp_doc_custom.strip() else (dp_doc_choice if dp_doc_choice != "-- Type New Name Below --" else "")
                    if not final_dp_doc or not dp_town.strip():
                        st.error("Doctor/Store Name and Town are mandatory.")
                    else:
                        append_tab_row("doctor_mr_payments", {
                            "entry_date": today_str,
                            "mr_name": selected_mr,
                            "stockist_name": dp_stockist,
                            "doctor_name": final_dp_doc,
                            "town": dp_town.strip(),
                            "amount_paid": dp_amt,
                            "payment_mode": dp_mode,
                            "reference_no": dp_ref.strip(),
                            "stockist_settled": "Pending Settlement",
                            "remarks": dp_rem.strip()
                        })
                        st.success(f"Recorded **₹ {dp_amt:,.0f}** collected from **{final_dp_doc}** under **{dp_stockist}** account!")
                        st.rerun()

        all_doc_pay = read_tab("doctor_mr_payments")
        my_doc_pay = all_doc_pay[all_doc_pay["mr_name"] == selected_mr] if not all_doc_pay.empty else pd.DataFrame()
        if not my_doc_pay.empty:
            st.markdown("#### Your Logged Doctor Payments (Against Stockist Accounts)")
            st.dataframe(my_doc_pay.iloc[::-1][["entry_date", "stockist_name", "doctor_name", "town", "amount_paid", "payment_mode", "reference_no", "stockist_settled"]], use_container_width=True, hide_index=True)

        st.markdown("---")
        st.subheader("2) Stockist Secondary Movement & Direct Stockist Payment")
        if st_options:
            with st.form("payment_form", clear_on_submit=True):
                sc1, sc2 = st.columns(2)
                st_name = sc1.selectbox("Select Authorized Stockist *", st_options, key="st_main_sel")
                st_city_default = stockists_df[stockists_df["firm_name"] == st_name]["city"].values[0]
                st_town = sc2.text_input("City / HQ", value=st_city_default, disabled=True)

                sc3, sc4, sc5 = st.columns(3)
                op_stock = sc3.number_input("Opening Stock (₹)", min_value=0, step=1000)
                sec_sale = sc4.number_input("Secondary Sale (₹)", min_value=0, step=1000)
                cl_stock = sc5.number_input("Closing Stock (₹)", min_value=0, step=1000)

                sc6, sc7, sc8 = st.columns(3)
                coll_amt = sc6.number_input("Direct Stockist Payment to Company (₹)", min_value=0, step=500)
                pend_due = sc7.number_input("Total Pending Due (₹)", min_value=0, step=500)
                due_dt = sc8.date_input("Next Payment Commitment Date", value=date.today() + timedelta(days=7))

                pay_rem = st.text_input("Payment Reference (Cheque No. / RTGS / UTR)")
                if st.form_submit_button("Save Stockist & Payment Entry", use_container_width=True):
                    append_tab_row("stockist_payments", {
                        "entry_date": today_str, "mr_name": selected_mr, "stockist_name": st_name,
                        "town": st_city_default, "opening_stock": op_stock, "secondary_sale": sec_sale,
                        "closing_stock": cl_stock, "collection_amount": coll_amt, "pending_due": pend_due,
                        "next_due_date": str(due_dt), "remarks": pay_rem
                    })
                    st.success(f"Stock & payment entry recorded for **{st_name}**.")
                    st.rerun()

        all_pay = read_tab("stockist_payments")
        my_pay = all_pay[all_pay["mr_name"] == selected_mr] if not all_pay.empty else pd.DataFrame()
        if not my_pay.empty:
            st.markdown("#### Recent Stockist & Direct Collection Entries")
            st.dataframe(my_pay.iloc[::-1][["entry_date", "stockist_name", "town", "closing_stock", "collection_amount", "pending_due", "next_due_date"]], use_container_width=True, hide_index=True)

    # --------------------------------------------------------------------------
    # TAB 5: YEARLY TARGET BILL UPLOAD (MULTI-DOCTOR PER MEDICAL STORE MAPPING)
    # --------------------------------------------------------------------------
    with tab5:
        st.subheader("Upload Stockist Bill (For Doctor Yearly Target & Medical Store Breakdown)")
        st.caption("If 4-5 target doctors work under 1 Medical Store, select both the Medical Store and the specific Doctor so each doctor's yearly ledger stays 100% accurate.")

        all_targets = read_tab("doctor_yearly_targets")
        yearly_docs = all_targets[(all_targets["assigned_mr"] == selected_mr) & (all_targets["status"] == "Active")] if not all_targets.empty else pd.DataFrame()
        doc_options = yearly_docs["doctor_name"].tolist() if not yearly_docs.empty else (all_targets["doctor_name"].tolist() if not all_targets.empty else [])

        mr_stockists = stockists_df[stockists_df["assigned_mr"] == selected_mr] if not stockists_df.empty else pd.DataFrame()
        stockist_opts = mr_stockists["firm_name"].tolist() if not mr_stockists.empty else (stockists_df["firm_name"].tolist() if not stockists_df.empty else [])

        medical_stores_df = parties_df[parties_df["party_type"] == "Medical Store"] if not parties_df.empty else pd.DataFrame()
        known_medicals = sorted(list(set(medical_stores_df["name"].dropna().astype(str).str.strip().tolist()))) if not medical_stores_df.empty else []

        if not doc_options or not stockist_opts:
            st.warning("Ensure both Stockist Master and Doctor Yearly Target Contracts are added in Admin Master Setup.")
        else:
            with st.form("pob_bill_form", clear_on_submit=True):
                b1, b2, b3, b4 = st.columns([1.3, 1.3, 1.3, 1.3])
                sel_doc = b1.selectbox("Credit to Doctor Name *", doc_options)
                sel_stockist = b2.selectbox("Authorized Stockist Name *", stockist_opts)
                sel_chem_drop = b3.selectbox("Supplied Medical Store *", ["-- Type New Store Below --"] + known_medicals)
                chem_name_txt = b4.text_input("Or Type Medical Store Name:")

                b5, b6, b7 = st.columns(3)
                bill_no = b5.text_input("Stockist Invoice / Bill No. *").strip().upper()
                bill_dt = b6.date_input("Invoice Date *", value=date.today())
                uvp_amt = b7.number_input("Universe Vet Pharma Net Amount (₹) *", min_value=100.0, step=500.0)

                bill_file = st.file_uploader("Upload Stockist Invoice Photo / PDF *", type=["jpg", "jpeg", "png", "pdf"])

                if st.form_submit_button("Upload Bill for Yearly Target Credit", use_container_width=True):
                    final_chem_name = chem_name_txt.strip() if chem_name_txt.strip() else (sel_chem_drop if sel_chem_drop != "-- Type New Store Below --" else "")
                    if not bill_no or not final_chem_name or bill_file is None:
                        st.error("All fields including Stockist Bill Number, Medical Store Name, and Invoice Photo/PDF are required.")
                    else:
                        existing_bills = read_tab("pob_bills")
                        dup_check = existing_bills[(existing_bills["stockist_name"] == sel_stockist) & (existing_bills["bill_no"].astype(str).str.upper() == bill_no) & (existing_bills["doctor_name"] == sel_doc)] if not existing_bills.empty else pd.DataFrame()
                        if not dup_check.empty:
                            st.error(f"DUPLICATE BLOCKED: Invoice No. **{bill_no}** for **{sel_doc}** has already been submitted!")
                        else:
                            safe_filename = f"{datetime.now().strftime('%Y%m%d%H%M%S')}_{sel_stockist.replace(' ', '_')}_{bill_no}_{bill_file.name}"
                            file_path = os.path.join(UPLOAD_DIR, safe_filename)
                            with open(file_path, "wb") as f:
                                f.write(bill_file.getbuffer())

                            append_tab_row("pob_bills", {
                                "upload_date": today_str, "mr_name": selected_mr, "doctor_name": sel_doc,
                                "stockist_name": sel_stockist, "chemist_name": final_chem_name, "bill_no": bill_no,
                                "bill_date": str(bill_dt), "uvp_bill_amount": uvp_amt, "bill_file_path": file_path,
                                "verification_status": "Pending"
                            })
                            st.success(f"Invoice **{bill_no}** (₹{uvp_amt:,.0f}) via **{final_chem_name}** uploaded for **{sel_doc}**.")
                            st.rerun()

        all_bills = read_tab("pob_bills")
        my_bills = all_bills[all_bills["mr_name"] == selected_mr] if not all_bills.empty else pd.DataFrame()
        if not my_bills.empty:
            st.markdown("#### Uploaded Yearly Target Bills Status")
            st.dataframe(my_bills.iloc[::-1][["upload_date", "doctor_name", "chemist_name", "stockist_name", "bill_no", "bill_date", "uvp_bill_amount", "verification_status"]], use_container_width=True, hide_index=True)

    # --------------------------------------------------------------------------
    # TAB 6: EXTRA SCHEME / SPECIAL SETTING + MANDATORY BILL PHOTO PROOF AFTER APPROVAL
    # --------------------------------------------------------------------------
    with tab6:
        st.subheader("1) Request Extra Scheme / Special Deal (Subject to CEO Approval)")
        st.info("Submit special free-goods scheme proposals here. Once CEO approves, upload the Stockist Bill Photo below for 100% transparency.")
        prod_list = products_df["name"].tolist() if not products_df.empty else []
        with st.form("special_deal_form", clear_on_submit=True):
            sd1, sd2, sd3 = st.columns(3)
            sd_party = sd1.text_input("Doctor / Medical Store Name *")
            sd_town = sd2.text_input("Town / Village & District *")
            sd_prod = sd3.selectbox("Product Name *", prod_list)

            sd4, sd5, sd6 = st.columns(3)
            sd_commit = sd4.number_input("Committed Order Qty (Units) *", min_value=1, value=50)
            sd_free = sd5.number_input("Requested Free Qty (Units) *", min_value=1, value=5)
            sd_deadline = sd6.date_input("Expected Completion Date *", value=date.today() + timedelta(days=30))

            sd_rem = st.text_input("Justification / Competitor Scheme Details")

            if st.form_submit_button("Submit Extra Scheme Proposal for CEO Approval", use_container_width=True):
                if sd_party and sd_town:
                    append_tab_row("special_deals", {
                        "deal_date": today_str, "mr_name": selected_mr, "doctor_or_chemist": sd_party.strip(),
                        "town": sd_town.strip(), "product_name": sd_prod, "committed_qty": sd_commit,
                        "additional_free_qty": sd_free, "lifted_qty": 0, "released_free_qty": 0,
                        "deadline_date": str(sd_deadline), "status": "Pending CEO Approval",
                        "remarks": sd_rem.strip(), "bill_no": "", "bill_file_path": ""
                    })
                    st.success(f"Proposal submitted for **{sd_party}**! Awaiting CEO approval.")
                    st.rerun()

        all_deals = read_tab("special_deals")
        my_deals = all_deals[all_deals["mr_name"] == selected_mr] if not all_deals.empty else pd.DataFrame()
        if not my_deals.empty:
            st.markdown("#### Your Extra Scheme Proposals & Live CEO Approval Status")
            st.dataframe(my_deals.iloc[::-1][["id", "deal_date", "doctor_or_chemist", "town", "product_name", "committed_qty", "additional_free_qty", "status", "bill_no"]], use_container_width=True, hide_index=True)

            approved_deals = my_deals[my_deals["status"].astype(str).str.contains("Approved", case=False, na=False)]
            if not approved_deals.empty:
                st.markdown("---")
                st.subheader("2) 📸 Upload Stockist Bill Photo Proof for Approved Extra Scheme")
                with st.form("scheme_bill_proof_form", clear_on_submit=True):
                    sp1, sp2, sp3 = st.columns([1.5, 1.2, 1.5])
                    deal_labels = [f"ID #{r['id']} — {r['doctor_or_chemist']} ({r['product_name']}: {r['committed_qty']}+{r['additional_free_qty']})" for _, r in approved_deals.iterrows()]
                    deal_map = {lbl: r["id"] for lbl, (_, r) in zip(deal_labels, approved_deals.iterrows())}
                    chosen_deal_lbl = sp1.selectbox("Select Approved Extra Scheme *", deal_labels)
                    scheme_bill_no = sp2.text_input("Stockist Invoice / Bill No. *").strip().upper()
                    scheme_bill_file = sp3.file_uploader("Upload Bill Photo / PDF *", type=["jpg", "jpeg", "png", "pdf"])

                    if st.form_submit_button("Attach Bill Photo Proof to Approved Scheme", use_container_width=True):
                        if not scheme_bill_no or scheme_bill_file is None:
                            st.error("Please enter Invoice Number and attach the Bill Photo.")
                        else:
                            target_deal_id = deal_map[chosen_deal_lbl]
                            s_fname = f"SCHEME_{datetime.now().strftime('%Y%m%d%H%M%S')}_{scheme_bill_no}_{scheme_bill_file.name}"
                            s_fpath = os.path.join(UPLOAD_DIR, s_fname)
                            with open(s_fpath, "wb") as f:
                                f.write(scheme_bill_file.getbuffer())

                            update_tab_cell("special_deals", target_deal_id, {
                                "bill_no": scheme_bill_no,
                                "bill_file_path": s_fpath
                            })
                            st.success(f"Bill Photo (**{scheme_bill_no}**) attached to Deal ID #{target_deal_id}!")
                            st.rerun()

    # --------------------------------------------------------------------------
    # TAB 7: MONTH-END SAMPLE REQUISITION
    # --------------------------------------------------------------------------
    with tab7:
        st.subheader("Month-End Sample Requisition (Strict 8% Sale Limit)")
        today = date.today()
        month_start = str(today.replace(day=1))
        next_month_str = (today.replace(day=1) + timedelta(days=32)).strftime("%B-%Y")

        all_dcr = read_tab("dcr_logs")
        all_pay = read_tab("stockist_payments")
        curr_dcr = all_dcr[(all_dcr["mr_name"] == selected_mr) & (all_dcr["visit_date"] >= month_start)] if not all_dcr.empty else pd.DataFrame()
        curr_pay = all_pay[(all_pay["mr_name"] == selected_mr) & (all_pay["entry_date"] >= month_start)] if not all_pay.empty else pd.DataFrame()

        pob_total = pd.to_numeric(curr_dcr["pob_amount"], errors="coerce").sum() if not curr_dcr.empty else 0.0
        sec_total = pd.to_numeric(curr_pay["secondary_sale"], errors="coerce").sum() if not curr_pay.empty else 0.0
        effective_sale = max(pob_total, sec_total)
        allowed_budget = round(effective_sale * SAMPLE_LIMIT_PCT, 2)

        all_reqs = read_tab("sample_requisitions")
        req_df = all_reqs[(all_reqs["mr_name"] == selected_mr) & (all_reqs["for_month"] == next_month_str)] if not all_reqs.empty else pd.DataFrame()
        used_budget = pd.to_numeric(req_df[req_df["status"] != "Rejected"]["total_value"], errors="coerce").sum() if not req_df.empty else 0.0
        remaining_budget = round(allowed_budget - used_budget, 2)

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Current Month Eligible Sale", f"₹ {effective_sale:,.0f}")
        m2.metric("8% Max Sample Budget", f"₹ {allowed_budget:,.0f}")
        m3.metric("Requested So Far", f"₹ {used_budget:,.0f}")
        m4.metric("Available Balance", f"₹ {max(0.0, remaining_budget):,.0f}")

        st.markdown("---")
        if today.day < CLOSING_START_DAY:
            st.info(f"LOCKED: Sample Requisition window opens only during month-end closing (**{CLOSING_START_DAY}th to End of Month**).")
        else:
            if remaining_budget <= 0:
                st.error("Sample budget exhausted or zero.")
            else:
                st.success(f"CLOSING WINDOW OPEN: Available sample budget: **₹ {remaining_budget:,.2f}**.")
                with st.form("sample_req_form", clear_on_submit=True):
                    sr1, sr2 = st.columns(2)
                    sel_s_prod = sr1.selectbox("Select Product for Sample:", products_df["name"].tolist())
                    sel_s_qty = sr2.number_input("Quantity Required (Units):", min_value=1, max_value=50, value=1)

                    pts_val = float(products_df[products_df["name"] == sel_s_prod]["pts_rate"].values[0])
                    req_value = round(pts_val * sel_s_qty, 2)

                    if st.form_submit_button("Submit Sample Requisition", use_container_width=True):
                        if req_value > remaining_budget:
                            st.error(f"LIMIT EXCEEDED: Request value (₹{req_value:.2f}) exceeds remaining 8% budget (₹{remaining_budget:.2f}).")
                        else:
                            append_tab_row("sample_requisitions", {
                                "req_date": str(today), "for_month": next_month_str, "mr_name": selected_mr,
                                "monthly_sale": effective_sale, "allowed_budget": allowed_budget,
                                "product_name": sel_s_prod, "qty": sel_s_qty, "pts_rate": pts_val,
                                "total_value": req_value, "status": "Pending"
                            })
                            st.success(f"Added **{sel_s_prod} ({sel_s_qty} units)**.")
                            st.rerun()

# ==============================================================================
# PORTAL 2: CEO / ADMIN CONTROL CENTER (PRIVATE MANAGEMENT VIEW)
# ==============================================================================
else:
    admin_pass = st.sidebar.text_input("Enter CEO Admin Password:", type="password")
    if admin_pass != CEO_PASSWORD:
        st.info("Enter Admin Password on the left sidebar to open the CEO Control Center.")
        st.stop()

    st.markdown('<div class="main-header">Universe Veterinary Pharma — CEO Control Center</div>', unsafe_allow_html=True)
    st.markdown('<div class="sub-header">Connected Live to Private Cloud Database: UVP_CRM_Database</div>', unsafe_allow_html=True)

    ceo_tabs = st.tabs([
        "1. Live KPIs & Stockist Pressure",
        "2. Route Plans & Leave Log",
        "3. Doctor Targets, Medicals & WhatsApp",
        "4. Yearly Target Bill Verification",
        "5. Extra Schemes (Bill Proof) & Samples",
        "6. Master Setup & Excel MIS"
    ])

    all_dcr = read_tab("dcr_logs")
    all_pay = read_tab("stockist_payments")
    all_doc_pay = read_tab("doctor_mr_payments")
    all_reqs = read_tab("sample_requisitions")
    all_deals = read_tab("special_deals")
    all_targets = read_tab("doctor_yearly_targets")
    all_bills = read_tab("pob_bills")
    all_routes = read_tab("route_plans")

    # --------------------------------------------------------------------------
    # CEO TAB 1: LIVE KPIs, STOCKIST RECOVERY PRESSURE, ROI & INCENTIVE
    # --------------------------------------------------------------------------
    with ceo_tabs[0]:
        col_f1, col_f2, col_f3, col_f4 = st.columns(4)
        curr_mon = date.today() - timedelta(days=date.today().weekday())
        start_dt = col_f1.date_input("From Date:", value=curr_mon)
        end_dt = col_f2.date_input("To Date:", value=date.today())
        sale_inc_pct = col_f3.number_input("Private Sales Incentive % (CEO Only):", min_value=0.0, max_value=20.0, value=2.0, step=0.5)
        coll_inc_pct = col_f4.number_input("Private Collection Bonus % (CEO Only):", min_value=0.0, max_value=10.0, value=1.0, step=0.5)

        filt_all = all_dcr[(all_dcr["visit_date"] >= str(start_dt)) & (all_dcr["visit_date"] <= str(end_dt))] if not all_dcr.empty else all_dcr
        filt_dcr = filt_all[filt_all["party_type"] != "Leave / Non-Field"] if not filt_all.empty else filt_all
        filt_leaves = filt_all[filt_all["party_type"] == "Leave / Non-Field"] if not filt_all.empty else pd.DataFrame()
        filt_pay = all_pay[(all_pay["entry_date"] >= str(start_dt)) & (all_pay["entry_date"] <= str(end_dt))] if not all_pay.empty else all_pay
        filt_doc_pay = all_doc_pay[(all_doc_pay["entry_date"] >= str(start_dt)) & (all_doc_pay["entry_date"] <= str(end_dt))] if not all_doc_pay.empty else all_doc_pay

        k1, k2, k3, k4, k5 = st.columns(5)
        total_calls = len(filt_dcr)
        total_pob = pd.to_numeric(filt_dcr["pob_amount"], errors="coerce").sum() if not filt_dcr.empty else 0
        total_coll = pd.to_numeric(filt_pay["collection_amount"], errors="coerce").sum() if not filt_pay.empty else 0
        total_dr_mr_coll = pd.to_numeric(filt_doc_pay["amount_paid"], errors="coerce").sum() if not filt_doc_pay.empty else 0
        total_sample_cost = pd.to_numeric(filt_dcr["sample_amount"], errors="coerce").sum() if not filt_dcr.empty else 0

        k1.metric("Field Calls", f"{total_calls}")
        k2.metric("POB Booked", f"₹ {total_pob:,.0f}")
        k3.metric("Direct Stockist Coll.", f"₹ {total_coll:,.0f}")
        k4.metric("Dr Paid to MR (Stockist A/c)", f"₹ {total_dr_mr_coll:,.0f}")
        k5.metric("Sample Cost (PTS)", f"₹ {total_sample_cost:,.0f}")

        st.markdown("---")
        st.subheader("💵 Stockist Recovery Pressure Ledger (Doctor Payments Collected by MR)")
        st.caption("Use this verified proof when demanding overdue payments from Stockists.")
        if all_doc_pay.empty:
            st.info("No Doctor-to-MR payments logged yet.")
        else:
            st.dataframe(all_doc_pay.iloc[::-1], use_container_width=True, hide_index=True)
            pend_settle = all_doc_pay[all_doc_pay["stockist_settled"] == "Pending Settlement"]
            if not pend_settle.empty:
                sp_col1, sp_col2 = st.columns([2, 1])
                settle_id = sp_col1.selectbox("Mark Entry as Settled / Adjusted with Stockist (Select ID):", pend_settle["id"].tolist())
                if sp_col2.button("✅ Mark Settled with Stockist", use_container_width=True):
                    update_tab_cell("doctor_mr_payments", settle_id, {"stockist_settled": "Settled with Stockist"})
                    st.success("Marked as Settled!")
                    st.rerun()

        st.markdown("---")
        st.subheader("MR Scorecard & Private Weekly Incentive Calculation (CEO Eyes Only)")
        if not mrs_df.empty:
            summary_rows = []
            for _, mr_row in mrs_df.iterrows():
                m_name = mr_row["name"]
                m_dcr = filt_dcr[filt_dcr["mr_name"] == m_name] if not filt_dcr.empty else pd.DataFrame()
                m_lv = filt_leaves[filt_leaves["mr_name"] == m_name] if not filt_leaves.empty else pd.DataFrame()
                m_pay = filt_pay[filt_pay["mr_name"] == m_name] if not filt_pay.empty else pd.DataFrame()
                m_dpay = filt_doc_pay[filt_doc_pay["mr_name"] == m_name] if not filt_doc_pay.empty else pd.DataFrame()

                calls_cnt = len(m_dcr)
                leaves_cnt = len(m_lv)
                pob_sum = pd.to_numeric(m_dcr["pob_amount"], errors="coerce").sum() if not m_dcr.empty else 0
                samp_cost_sum = pd.to_numeric(m_dcr["sample_amount"], errors="coerce").sum() if not m_dcr.empty else 0
                sec_sum = pd.to_numeric(m_pay["secondary_sale"], errors="coerce").sum() if not m_pay.empty else 0
                coll_sum = pd.to_numeric(m_pay["collection_amount"], errors="coerce").sum() if not m_pay.empty else 0
                dr_coll_sum = pd.to_numeric(m_dpay["amount_paid"], errors="coerce").sum() if not m_dpay.empty else 0
                eff_sale = max(pob_sum, sec_sum)
                tot_recovery = coll_sum + dr_coll_sum

                calc_sale_inc = round(eff_sale * (sale_inc_pct / 100.0), 0)
                calc_coll_inc = round(tot_recovery * (coll_inc_pct / 100.0), 0)
                total_inc_payout = calc_sale_inc + calc_coll_inc

                summary_rows.append({
                    "MR Name": m_name,
                    "HQ": mr_row["hq"],
                    "Visits": calls_cnt,
                    "Leave Days": leaves_cnt,
                    "Sample Cost (₹)": samp_cost_sum,
                    "POB (₹)": pob_sum,
                    "Secondary Sale (₹)": sec_sum,
                    "Stockist Coll (₹)": coll_sum,
                    "Dr->MR Coll (₹)": dr_coll_sum,
                    f"Sale Inc ({sale_inc_pct}%)": calc_sale_inc,
                    f"Coll Bonus ({coll_inc_pct}%)": calc_coll_inc,
                    "Total Incentive (₹)": total_inc_payout
                })
            st.dataframe(pd.DataFrame(summary_rows), use_container_width=True, hide_index=True)

        st.markdown("---")
        st.subheader("Doctor / Customer ROI: Sample Expense (₹) vs. POB Business (₹)")
        if not filt_dcr.empty:
            roi_df = filt_dcr.copy()
            roi_df["pob_num"] = pd.to_numeric(roi_df["pob_amount"], errors="coerce").fillna(0)
            roi_df["samp_num"] = pd.to_numeric(roi_df["sample_amount"], errors="coerce").fillna(0)
            roi_df["samp_units"] = pd.to_numeric(roi_df["sample_qty"], errors="coerce").fillna(0)

            doc_roi = roi_df.groupby(["party_name", "town", "mr_name"], as_index=False).agg(
                Visits=("id", "count"),
                Sample_Units=("samp_units", "sum"),
                Sample_Expense_INR=("samp_num", "sum"),
                POB_Business_INR=("pob_num", "sum")
            )
            doc_roi["Net_Business_After_Sample_INR"] = doc_roi["POB_Business_INR"] - doc_roi["Sample_Expense_INR"]
            doc_roi = doc_roi.sort_values(by="POB_Business_INR", ascending=False)
            st.dataframe(doc_roi, use_container_width=True, hide_index=True)

        st.markdown("#### Live Daily Call & Leave Feed")
        if not filt_all.empty:
            st.dataframe(filt_all.iloc[::-1], use_container_width=True, hide_index=True)
            with st.expander("🗑️ Delete Any Single Wrong Call / Leave Entry (By ID)"):
                del_id = st.selectbox("Select Entry ID to Delete:", filt_all["id"].tolist())
                if st.button("Delete Selected Entry", type="secondary"):
                    delete_tab_row_by_id("dcr_logs", del_id)
                    st.warning(f"Entry ID {del_id} deleted.")
                    st.rerun()

    # --------------------------------------------------------------------------
    # CEO TAB 2: ROUTE PLANS & LEAVE LOG
    # --------------------------------------------------------------------------
    with ceo_tabs[1]:
        st.subheader("1. MR Leave & Non-Field Activity Log")
        all_leaves = all_dcr[all_dcr["party_type"] == "Leave / Non-Field"] if not all_dcr.empty else pd.DataFrame()
        if all_leaves.empty:
            st.info("No MR leave or non-field entries recorded.")
        else:
            st.dataframe(all_leaves.iloc[::-1][["visit_date", "mr_name", "route_name", "remarks", "timestamp"]], use_container_width=True, hide_index=True)

        st.markdown("---")
        st.subheader("2. MR Weekly Route Plans & Same-Day Deviation Audit")
        if all_routes.empty:
            st.info("No Weekly Route Plans submitted by MRs yet.")
        else:
            st.dataframe(all_routes.iloc[::-1], use_container_width=True, hide_index=True)

    # --------------------------------------------------------------------------
    # CEO TAB 3: DOCTOR YEARLY TARGET LEDGER, MULTI-DOCTOR MEDICAL BREAKDOWN & WHATSAPP
    # --------------------------------------------------------------------------
    with ceo_tabs[2]:
        st.subheader("1) Doctor-Wise Yearly Target Ledger (Live Monthly & Annual Progress)")
        if all_targets.empty:
            st.info("No Doctor Yearly Targets registered yet. Add them in Tab 6 (Master Setup).")
        else:
            sel_month_date = st.date_input("Select Month to Inspect Monthly Ledger:", value=date.today())
            curr_month_prefix = sel_month_date.strftime("%Y-%m")

            ledger_rows = []
            for _, t_row in all_targets.iterrows():
                d_name = t_row["doctor_name"]
                y_target = float(t_row["yearly_target_amount"] or 0)

                doc_verified_bills = all_bills[(all_bills["doctor_name"] == d_name) & (all_bills["verification_status"] == "Verified")] if not all_bills.empty else pd.DataFrame()
                doc_month_bills = doc_verified_bills[doc_verified_bills["bill_date"].astype(str).str.startswith(curr_month_prefix)] if not doc_verified_bills.empty else pd.DataFrame()
                doc_pending_bills = all_bills[(all_bills["doctor_name"] == d_name) & (all_bills["verification_status"] == "Pending")] if not all_bills.empty else pd.DataFrame()

                month_sum = pd.to_numeric(doc_month_bills["uvp_bill_amount"], errors="coerce").sum() if not doc_month_bills.empty else 0.0
                verified_sum = pd.to_numeric(doc_verified_bills["uvp_bill_amount"], errors="coerce").sum() if not doc_verified_bills.empty else 0.0
                pending_sum = pd.to_numeric(doc_pending_bills["uvp_bill_amount"], errors="coerce").sum() if not doc_pending_bills.empty else 0.0
                balance_amt = max(0.0, y_target - verified_sum)
                pct_done = round((verified_sum / y_target) * 100, 1) if y_target > 0 else 0.0

                ledger_rows.append({
                    "Doctor Name": d_name,
                    "Linked Medical Store": t_row.get("linked_medical", ""),
                    "Town": t_row["town"],
                    "Assigned MR": t_row["assigned_mr"],
                    "Yearly Target (₹)": y_target,
                    f"{sel_month_date.strftime('%b-%Y')} Billing (₹)": month_sum,
                    "Total Verified (₹)": verified_sum,
                    "Pending Audit (₹)": pending_sum,
                    "Balance Target (₹)": balance_amt,
                    "Completion %": f"{pct_done}%",
                    "Promised Scheme": t_row["promised_article"]
                })
            st.dataframe(pd.DataFrame(ledger_rows), use_container_width=True, hide_index=True)

            st.markdown("---")
            st.subheader("2) 🏥 Medical Store-Wise Multi-Doctor Account Breakdown")
            st.caption("See total business routed through each Medical Store and the exact split across multiple Target Doctors inside that store.")
            if not all_bills.empty:
                ver_bills_all = all_bills[all_bills["verification_status"] == "Verified"].copy()
                if not ver_bills_all.empty:
                    ver_bills_all["amt_num"] = pd.to_numeric(ver_bills_all["uvp_bill_amount"], errors="coerce").fillna(0)
                    med_doc_summary = ver_bills_all.groupby(["chemist_name", "doctor_name", "stockist_name"], as_index=False).agg(
                        Total_Bills=("id", "count"),
                        Verified_Business_INR=("amt_num", "sum")
                    ).sort_values(by=["chemist_name", "Verified_Business_INR"], ascending=[True, False])
                    st.dataframe(med_doc_summary, use_container_width=True, hide_index=True)
                else:
                    st.info("No verified bills yet to display Medical Store breakdown.")

            st.markdown("---")
            st.subheader("3) 📲 Generate & Send Monthly WhatsApp Ledger to Doctor")
            sel_doc_msg = st.selectbox("Select Doctor to Generate Statement:", all_targets["doctor_name"].tolist())
            d_info = all_targets[all_targets["doctor_name"] == sel_doc_msg].iloc[0]

            d_ver_bills = all_bills[(all_bills["doctor_name"] == sel_doc_msg) & (all_bills["verification_status"] == "Verified")] if not all_bills.empty else pd.DataFrame()
            this_month_bills = d_ver_bills[d_ver_bills["bill_date"].astype(str).str.startswith(curr_month_prefix)] if not d_ver_bills.empty else pd.DataFrame()

            month_billing_amt = pd.to_numeric(this_month_bills["uvp_bill_amount"], errors="coerce").sum() if not this_month_bills.empty else 0.0
            bill_nos_str = ", ".join(this_month_bills["bill_no"].astype(str).tolist()) if not this_month_bills.empty else "Nil"

            total_ver_amt = pd.to_numeric(d_ver_bills["uvp_bill_amount"], errors="coerce").sum() if not d_ver_bills.empty else 0.0
            y_tgt_val = float(d_info["yearly_target_amount"] or 0)
            bal_tgt_val = max(0.0, y_tgt_val - total_ver_amt)
            comp_pct = round((total_ver_amt / y_tgt_val) * 100, 1) if y_tgt_val > 0 else 0.0

            wa_message = (
                f"Dear *{sel_doc_msg}*,\n\n"
                f"Greetings from *Universe Veterinary Pharma*! Here is your Monthly Ledger & Yearly Target Statement for *{sel_month_date.strftime('%B %Y')}*:\n\n"
                f"• *Annual Target:* ₹ {y_tgt_val:,.0f}\n"
                f"• *{sel_month_date.strftime('%B')} Verified Billing:* ₹ {month_billing_amt:,.0f} (Inv: {bill_nos_str})\n"
                f"• *Total Achieved Till Date:* ₹ {total_ver_amt:,.0f} ({comp_pct}%)\n"
                f"• *Balance Target Remaining:* ₹ {bal_tgt_val:,.0f}\n"
                f"• *Committed Scheme/Article:* {d_info['promised_article']}\n\n"
                f"Thank you for your continued trust and partnership!\n"
                f"*Universe Veterinary Pharma*"
            )
            st.markdown(f'<div class="whatsapp-box">{wa_message}</div>', unsafe_allow_html=True)

            clean_phone = "".join(filter(str.isdigit, str(d_info["doctor_mobile"])))
            if len(clean_phone) == 10:
                clean_phone = "91" + clean_phone
            wa_url = f"https://wa.me/{clean_phone}?text={urllib.parse.quote(wa_message)}"
            st.markdown(f"[📲 Click Here to Open WhatsApp & Send Directly to {sel_doc_msg}]({wa_url})")

    # --------------------------------------------------------------------------
    # CEO TAB 4: YEARLY TARGET BILL VERIFICATION
    # --------------------------------------------------------------------------
    with ceo_tabs[3]:
        st.subheader("Yearly Target Stockist Bill Verification Queue")
        if all_bills.empty:
            st.info("No Yearly Target bills uploaded yet.")
        else:
            st.dataframe(all_bills[["id", "upload_date", "mr_name", "doctor_name", "chemist_name", "stockist_name", "bill_no", "bill_date", "uvp_bill_amount", "verification_status"]], use_container_width=True, hide_index=True)

            pending_bills = all_bills[all_bills["verification_status"] == "Pending"]
            if not pending_bills.empty:
                st.markdown("---")
                sel_bill_id = st.selectbox("Select Bill ID to Inspect:", pending_bills["id"].tolist())
                b_record = pending_bills[pending_bills["id"] == sel_bill_id].iloc[0]

                col_b1, col_b2 = st.columns([1, 1])
                with col_b1:
                    st.write(f"**Doctor:** {b_record['doctor_name']}")
                    st.write(f"**Medical Store:** {b_record['chemist_name']} | **Stockist:** {b_record['stockist_name']}")
                    st.write(f"**Invoice No:** {b_record['bill_no']} | **Date:** {b_record['bill_date']}")
                    st.write(f"**Claimed UVP Amount:** ₹ {float(b_record['uvp_bill_amount']):,.2f}")

                    btn_v1, btn_v2 = st.columns(2)
                    if btn_v1.button("Verify & Credit Doctor Target", use_container_width=True):
                        update_tab_cell("pob_bills", sel_bill_id, {"verification_status": "Verified"})
                        st.success("Bill Verified & Credited to Doctor's Yearly Ledger!")
                        st.rerun()
                    if btn_v2.button("Reject Bill", use_container_width=True):
                        update_tab_cell("pob_bills", sel_bill_id, {"verification_status": "Rejected"})
                        st.warning("Bill Rejected.")
                        st.rerun()

                with col_b2:
                    f_path = str(b_record["bill_file_path"])
                    if f_path and os.path.exists(f_path):
                        if f_path.lower().endswith((".jpg", ".jpeg", ".png")):
                            st.image(f_path, caption=f"Invoice {b_record['bill_no']}", use_container_width=True)
                    else:
                        st.info("Invoice image stored locally on upload session.")

    # --------------------------------------------------------------------------
    # CEO TAB 5: EXTRA SCHEMES APPROVAL + BILL PHOTO VIEWER & 8% SAMPLES
    # --------------------------------------------------------------------------
    with ceo_tabs[4]:
        st.subheader("1. Extra Scheme / Special Product Settings (CEO Approval & Bill Proof Audit)")
        if not all_deals.empty:
            deals_view = all_deals.copy()
            c_qty = pd.to_numeric(deals_view["committed_qty"], errors="coerce").fillna(0)
            f_qty = pd.to_numeric(deals_view["additional_free_qty"], errors="coerce").fillna(0)
            pct_series = ((f_qty / c_qty.replace(0, 1)) * 100).round(1)
            deals_view["Free Scheme %"] = pct_series.apply(lambda x: f"{x}% (⚠️ High Risk)" if x > 15 else f"{x}% (✅ Safe)")
            st.dataframe(deals_view[["id", "deal_date", "mr_name", "doctor_or_chemist", "town", "product_name", "committed_qty", "additional_free_qty", "Free Scheme %", "status", "bill_no"]], use_container_width=True, hide_index=True)

            deal_id = st.selectbox("Select Deal ID to Approve / Inspect Bill Proof:", all_deals["id"].tolist())
            d_row = all_deals[all_deals["id"] == deal_id].iloc[0]

            d_col1, d_col2 = st.columns([1.3, 1])
            with d_col1:
                u1, u2 = st.columns(2)
                new_free_approved = u1.number_input("Approved Free Qty (You can reduce):", min_value=0, value=int(d_row["additional_free_qty"] or 0))
                status_opts = ["Approved / Active", "Pending CEO Approval", "Completed", "Rejected"]
                curr_st = d_row["status"] if d_row["status"] in status_opts else "Pending CEO Approval"
                new_status = u2.selectbox("Deal Status:", status_opts, index=status_opts.index(curr_st))

                u3, u4 = st.columns(2)
                new_lifted = u3.number_input("Total Qty Lifted So Far:", min_value=0, value=int(d_row["lifted_qty"] or 0))
                new_released = u4.number_input("Phase-Wise Free Qty Released:", min_value=0, value=int(d_row["released_free_qty"] or 0))

                if st.button("Save Deal Approval & Progress", use_container_width=True):
                    update_tab_cell("special_deals", deal_id, {
                        "additional_free_qty": new_free_approved,
                        "lifted_qty": new_lifted,
                        "released_free_qty": new_released,
                        "status": new_status
                    })
                    st.success("Special deal updated! MR will immediately see the updated approval status.")
                    st.rerun()

            with d_col2:
                st.markdown("**📸 Attached Bill Photo Proof:**")
                sb_no = str(d_row.get("bill_no", "")).strip()
                sb_path = str(d_row.get("bill_file_path", "")).strip()
                if sb_no:
                    st.write(f"**Invoice No:** {sb_no}")
                    if sb_path and os.path.exists(sb_path) and sb_path.lower().endswith((".jpg", ".jpeg", ".png")):
                        st.image(sb_path, caption=f"Scheme Proof Bill: {sb_no}", use_container_width=True)
                    else:
                        st.info("Bill number recorded; photo stored in upload session.")
                else:
                    st.warning("No Bill Photo uploaded yet by MR for this scheme.")
        else:
            st.info("No Special Scheme Proposals submitted yet.")

        st.markdown("---")
        st.subheader("2. Month-End Sample Requisitions (8% Sale Limit Audit)")
        if not all_reqs.empty:
            st.dataframe(all_reqs, use_container_width=True, hide_index=True)
            pend_reqs = all_reqs[all_reqs["status"] == "Pending"]
            if not pend_reqs.empty:
                req_id = st.selectbox("Select Requisition ID:", pend_reqs["id"].tolist())
                ra1, ra2 = st.columns(2)
                if ra1.button("Approve Sample Requisition", use_container_width=True):
                    update_tab_cell("sample_requisitions", req_id, {"status": "Approved"})
                    st.rerun()
                if ra2.button("Reject Sample Requisition", use_container_width=True):
                    update_tab_cell("sample_requisitions", req_id, {"status": "Rejected"})
                    st.rerun()

    # --------------------------------------------------------------------------
    # CEO TAB 6: MASTER SETUP & EXCEL MIS BACKUP
    # --------------------------------------------------------------------------
    with ceo_tabs[5]:
        st.subheader("Master Setup (Saved Directly in Cloud Database: UVP_CRM_Database)")

        m1, m2, m3 = st.columns(3)
        with m1:
            st.markdown("#### 1. Add New MR")
            with st.form("add_mr_form", clear_on_submit=True):
                nm_name = st.text_input("MR Full Name")
                nm_hq = st.text_input("Headquarter (HQ)")
                nm_pin = st.text_input("4-Digit Login PIN", max_chars=4)
                nm_tgt = st.number_input("Monthly Sales Target (₹)", value=150000, step=10000)
                if st.form_submit_button("Save MR") and nm_name and nm_pin:
                    append_tab_row("mrs", {"name": nm_name.strip(), "hq": nm_hq.strip(), "pin": nm_pin.strip(), "monthly_target": nm_tgt})
                    st.success("MR Added to Cloud Database!")
                    st.rerun()

            st.markdown("#### 2. Add Authorized Stockist")
            with st.form("add_stockist_form", clear_on_submit=True):
                st_firm = st.text_input("Stockist Firm Name (As per Tally)")
                st_city = st.text_input("City / HQ")
                st_mr = st.selectbox("Assigned MR", mrs_df["name"].tolist() if not mrs_df.empty else ["Unassigned"], key="st_mr")
                st_days = st.number_input("Credit Period (Days)", min_value=7, max_value=120, value=60)
                st_mob = st.text_input("Stockist Mobile")
                if st.form_submit_button("Save Stockist") and st_firm:
                    append_tab_row("stockists", {"firm_name": st_firm.strip(), "city": st_city.strip(), "assigned_mr": st_mr, "credit_days": st_days, "mobile": st_mob.strip()})
                    st.success("Stockist Added to Cloud Database!")
                    st.rerun()

        with m2:
            st.markdown("#### 3. Add New Product")
            with st.form("add_prod_form", clear_on_submit=True):
                np_name = st.text_input("Product Name")
                np_pack = st.text_input("Pack Size (e.g., 300 ml)")
                np_pts = st.number_input("PTS Rate (₹)", min_value=0.0)
                np_mrp = st.number_input("MRP (₹)", min_value=0.0)
                if st.form_submit_button("Save Product") and np_name:
                    append_tab_row("products", {"name": np_name.strip(), "pack_size": np_pack.strip(), "pts_rate": np_pts, "mrp": np_mrp})
                    st.success("Product Added to Cloud Database!")
                    st.rerun()

            st.markdown("#### 4. Add Doctor / Medical Store")
            with st.form("add_party_form", clear_on_submit=True):
                pt_name = st.text_input("Doctor / Medical Name")
                pt_type = st.selectbox("Type", ["Vet Doctor", "Paravet", "Medical Store"])
                pt_town = st.text_input("Town / Village & District (e.g., Sayla, Surendranagar)")
                pt_mob = st.text_input("Mobile Number")
                pt_cat = st.selectbox("Category", ["A-Class", "B-Class"])
                pt_mr = st.selectbox("Assigned MR", mrs_df["name"].tolist() if not mrs_df.empty else ["Unassigned"], key="pt_mr")
                if st.form_submit_button("Save Customer") and pt_name and pt_town.strip():
                    norm_new_name = normalize_name(pt_name)
                    norm_new_town = normalize_name(pt_town)
                    is_dup = False
                    if not parties_df.empty:
                        for _, ep in parties_df.iterrows():
                            if (norm_new_name and norm_new_name == normalize_name(ep["name"])) and (norm_new_town and norm_new_town == normalize_name(ep["town"])):
                                st.error(f"Duplicate Blocked: {ep['name']} ({ep['town']}) already exists!")
                                is_dup = True
                                break
                    if not is_dup:
                        append_tab_row("parties", {"name": pt_name.strip(), "party_type": pt_type, "town": pt_town.strip(), "mobile": "".join(filter(str.isdigit, pt_mob)), "category": pt_cat, "assigned_mr": pt_mr})
                        st.success("Customer Added to Cloud Database!")
                        st.rerun()

        with m3:
            st.markdown("#### 5. Register Doctor Yearly Target")
            with st.form("add_ytarget_form", clear_on_submit=True):
                yt_doc = st.text_input("Doctor Name")
                yt_mob = st.text_input("WhatsApp Number (with 91, e.g. 919876543210)")
                yt_med = st.text_input("Primary Linked Medical Store (Optional)", placeholder="e.g., Jay Bajrang Medical")
                yt_town = st.text_input("Town / District")
                yt_mr = st.selectbox("Assigned MR", mrs_df["name"].tolist() if not mrs_df.empty else ["Unassigned"], key="yt_mr")
                yt_amt = st.number_input("Annual POB Target (₹)", min_value=10000, value=150000, step=10000)
                yt_art = st.text_input("Committed Article / Scheme")
                if st.form_submit_button("Activate Yearly Target") and yt_doc:
                    append_tab_row("doctor_yearly_targets", {
                        "doctor_name": yt_doc.strip(), "doctor_mobile": yt_mob.strip(), "town": yt_town.strip(),
                        "assigned_mr": yt_mr, "linked_medical": yt_med.strip(), "start_date": str(date.today()),
                        "end_date": str(date.today() + timedelta(days=365)), "yearly_target_amount": yt_amt,
                        "promised_article": yt_art.strip(), "status": "Active"
                    })
                    st.success("Doctor Yearly Target Activated!")
                    st.rerun()

        st.markdown("---")
        st.subheader("Live Master Data Preview")
        st.write("**Authorized Stockists Master:**", stockists_df)
        st.write("**MR Master:**", mrs_df)
        st.write("**Products Master:**", products_df)
        st.write("**Doctors & Chemists Master:**", parties_df)

        st.markdown("---")
        st.subheader("Backup & Safe Trial Reset Controls")
        col_ex1, col_ex2, col_ex3 = st.columns([1.5, 1.5, 1])
        with col_ex1:
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                all_dcr.to_excel(writer, sheet_name="Daily_Call_Reports", index=False)
                all_routes.to_excel(writer, sheet_name="Weekly_Route_Plans", index=False)
                all_doc_pay.to_excel(writer, sheet_name="Dr_Payments_to_MR", index=False)
                all_pay.to_excel(writer, sheet_name="Stockist_Payments", index=False)
                all_bills.to_excel(writer, sheet_name="Yearly_Target_Bills", index=False)
                all_targets.to_excel(writer, sheet_name="Doctor_Yearly_Targets", index=False)
                all_deals.to_excel(writer, sheet_name="Extra_Schemes_Setting", index=False)
                all_reqs.to_excel(writer, sheet_name="Sample_Requisitions_8Pct", index=False)
                stockists_df.to_excel(writer, sheet_name="Stockist_Master", index=False)
                parties_df.to_excel(writer, sheet_name="Doctor_Chemist_Master", index=False)
                products_df.to_excel(writer, sheet_name="Product_Master", index=False)

            st.download_button(
                label="📥 Download Complete Cloud Backup (.xlsx)",
                data=output.getvalue(),
                file_name=f"UVP_Cloud_CRM_Backup_{date.today()}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

        with col_ex2:
            if st.button("🧹 Clear Trial Entries Only (Keep Products & MRs)", type="primary", use_container_width=True):
                clear_transactions_keep_masters()
                st.success("Trial entries cleared! Your Products, MRs, and Stockists are 100% safe.")
                st.rerun()

        with col_ex3:
            if st.button("⚠️ Full Reset (Clear Everything)", type="secondary", use_container_width=True):
                clear_all_cloud_tabs()
                st.warning("All Cloud Database tabs cleared!")
                st.rerun()