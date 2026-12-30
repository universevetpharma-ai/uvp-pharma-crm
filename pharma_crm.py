import io
import time
import uuid
from datetime import datetime, date

import gspread
import pandas as pd
import streamlit as st
from google.oauth2.service_account import Credentials

# ==============================================================================
# CONFIGURATION
# ==============================================================================
st.set_page_config(
    page_title="UVP Pharma CRM",
    page_icon="💊",
    layout="wide",
    initial_sidebar_state="expanded",
)

CEO_PASSWORD = "uvp5490"
SPREADSHEET_NAME = "UVP_CRM_Database"

SCHEMA = {
    "mrs": ["id", "name", "pin", "hq", "role", "reports_to", "active"],
    "products": ["id", "name", "category", "pack", "pts", "mrp", "active"],
    "parties": ["id", "name", "type", "town", "mobile", "assigned_mr", "category", "notes"],
    "stockists": ["id", "name", "town", "mobile", "assigned_mr", "notes"],
    "route_plans": [
        "id", "date", "mr_name", "planned_route", "actual_route", "is_deviated", "remarks"
    ],
    "dcr_calls": [
        "id", "date", "timestamp", "mr_name", "route", "party_id", "party_name",
        "party_type", "order_summary", "sample_summary", "order_value", "remarks", "next_followup"
    ],
    "orders": [
        "id", "call_id", "date", "mr_name", "party_id", "party_name",
        "product_name", "qty", "rate", "amount", "status"
    ],
    "samples": [
        "id", "call_id", "date", "mr_name", "party_id", "party_name",
        "product_name", "qty", "remarks"
    ],
    "stockist_orders": [
        "id", "date", "mr_name", "stockist_name", "town",
        "product_name", "qty", "rate", "amount", "status", "remarks"
    ],
    "expenses": ["id", "date", "mr_name", "hq", "travel_km", "ta_amount", "da_amount", "misc", "remarks"],
    "followups": ["id", "date", "mr_name", "party_name", "followup_date", "note", "status"],
    "competitors": ["id", "date", "mr_name", "town", "brand", "company", "feedback"],
    "settings": ["key", "value"],
}

st.markdown("""
<style>
.route-banner {
    background: #eef6ff;
    border: 1px solid #b6d4fe;
    color: #084298;
    padding: 8px 14px;
    border-radius: 8px;
    font-weight: 600;
    text-align: center;
}
</style>
""", unsafe_allow_html=True)


# ==============================================================================
# HELPERS
# ==============================================================================
def gen_id(prefix="ID"):
    return f"{prefix}-{uuid.uuid4().hex[:8].upper()}"


def normalize_name(val):
    return "".join(ch.lower() for ch in str(val or "").strip() if ch.isalnum())


def today_str():
    return date.today().strftime("%Y-%m-%d")


def now_str():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def safe_float(val, default=0.0):
    try:
        return float(str(val).strip())
    except Exception:
        return default


# ==============================================================================
# GOOGLE SHEETS CONNECTION
# ==============================================================================
@st.cache_resource(show_spinner=False)
def get_gspread_client():
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds_info = dict(st.secrets["gcp_service_account"])
    creds = Credentials.from_service_account_info(creds_info, scopes=scopes)
    return gspread.authorize(creds)


@st.cache_resource(show_spinner=False)
def get_spreadsheet():
    client = get_gspread_client()
    return client.open(SPREADSHEET_NAME)


def init_cloud_tabs_once():
    sh = get_spreadsheet()
    existing_titles = {ws.title: ws for ws in sh.worksheets()}
    for tab, headers in SCHEMA.items():
        if tab not in existing_titles:
            ws = sh.add_worksheet(title=tab, rows=1000, cols=max(len(headers) + 2, 15))
            ws.append_row(headers, value_input_option="USER_ENTERED")
        else:
            ws = existing_titles[tab]
            first_row = ws.row_values(1)
            if not first_row:
                ws.append_row(headers, value_input_option="USER_ENTERED")
            else:
                missing_cols = [h for h in headers if h not in first_row]
                if missing_cols:
                    ws.update("A1", [first_row + missing_cols])


@st.cache_data(ttl=60, show_spinner=False)
def load_all_tabs_batch():
    sh = get_spreadsheet()
    ranges = [f"'{tab}'!A1:Z2000" for tab in SCHEMA.keys()]
    last_err = None
    resp = None
    for attempt in range(4):
        try:
            resp = sh.values_batch_get(ranges)
            break
        except Exception as e:
            last_err = e
            if attempt < 3:
                time.sleep(2.5)
            else:
                raise RuntimeError(f"Google Cloud Error: {last_err}")

    value_ranges = resp.get("valueRanges", []) if resp else []
    data = {}
    for idx, (tab, expected_cols) in enumerate(SCHEMA.items()):
        vals = value_ranges[idx].get("values", []) if idx < len(value_ranges) else []
        if not vals:
            data[tab] = pd.DataFrame(columns=expected_cols)
            continue
        raw_headers = vals[0]
        rows = vals[1:]
        norm_rows = []
        for r in rows:
            padded = r + [""] * max(0, len(raw_headers) - len(r))
            norm_rows.append(padded[:len(raw_headers)])
        df = pd.DataFrame(norm_rows, columns=raw_headers)
        for col in expected_cols:
            if col not in df.columns:
                df[col] = ""
        data[tab] = df[expected_cols].copy()
    return data


def clear_cache():
    load_all_tabs_batch.clear()


def append_row_to_tab(tab_name, row_dict):
    sh = get_spreadsheet()
    ws = sh.worksheet(tab_name)
    headers = ws.row_values(1) or SCHEMA[tab_name]
    row = [str(row_dict.get(h, "")) for h in headers]
    ws.append_row(row, value_input_option="USER_ENTERED")
    clear_cache()


def update_tab_cell(tab_name, record_id, updates_dict):
    sh = get_spreadsheet()
    ws = sh.worksheet(tab_name)
    all_vals = ws.get_all_values()
    if not all_vals:
        return False
    headers = all_vals[0]
    if "id" not in headers:
        return False
    id_col = headers.index("id")
    target_row_idx = None
    for i, r in enumerate(all_vals[1:], start=2):
        if len(r) > id_col and str(r[id_col]).strip() == str(record_id).strip():
            target_row_idx = i
            break
    if target_row_idx is None:
        return False
    cell_updates = []
    for k, v in updates_dict.items():
        if k in headers:
            c_idx = headers.index(k) + 1
            col_letter = gspread.utils.rowcol_to_a1(target_row_idx, c_idx)
            cell_updates.append({"range": col_letter, "values": [[str(v)]]})
    if cell_updates:
        ws.batch_update(cell_updates, value_input_option="USER_ENTERED")
    clear_cache()
    return True


def export_excel_backup(data_dict):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for tab, df in data_dict.items():
            df.to_excel(writer, sheet_name=tab[:31], index=False)
    output.seek(0)
    return output


# ==============================================================================
# INITIALIZE & LOAD DATA
# ==============================================================================
if "tabs_initialized" not in st.session_state:
    try:
        init_cloud_tabs_once()
        st.session_state["tabs_initialized"] = True
    except Exception as e:
        st.error(f"Google Sheet initialization error: {e}")
        st.stop()

if st.sidebar.button("🔄 Sync Latest Data", use_container_width=True):
    clear_cache()
    st.rerun()

try:
    db = load_all_tabs_batch()
except Exception as e:
    st.error(f"{e}\n\nPlease check internet and click 'Sync Latest Data'.")
    st.stop()

mrs_df = db["mrs"]
products_df = db["products"]
parties_df = db["parties"]
stockists_df = db["stockists"]
route_plans_df = db["route_plans"]
dcr_calls_df = db["dcr_calls"]
orders_df = db["orders"]
samples_df = db["samples"]
stockist_orders_df = db["stockist_orders"]


# ==============================================================================
# SIDEBAR LOGIN
# ==============================================================================
st.sidebar.title("💊 Universe Veterinary Pharma")
st.sidebar.caption("Field Force & CEO Control Portal")

role_mode = st.sidebar.radio("Login As:", ["MR Field Portal", "Admin Control Center"])

if role_mode == "MR Field Portal":
    active_mrs_df = mrs_df[mrs_df["active"].astype(str).str.lower() != "no"] if not mrs_df.empty else mrs_df
    mr_names = sorted(active_mrs_df["name"].dropna().astype(str).str.strip().unique().tolist()) if not active_mrs_df.empty else []

    if not mr_names:
        st.warning("Abhi koi MR add nathi karyo. Kripya Admin Control Center mathi MR add karo.")
        st.stop()

    selected_mr = st.sidebar.selectbox("Select Your Name:", mr_names)
    entered_pin = st.sidebar.text_input("Enter 4-Digit PIN:", type="password", max_chars=4)

    mr_row = active_mrs_df[active_mrs_df["name"].astype(str).str.strip() == selected_mr]
    actual_pin = str(mr_row.iloc[0]["pin"]).strip() if not mr_row.empty else ""

    if not entered_pin:
        st.info("Dabi baju tamaru naam pasand kari ne tamaro 4-digit PIN nakho.")
        st.stop()

    if entered_pin.strip() != actual_pin:
        st.sidebar.error("PIN khoto che. Fari try karo.")
        st.stop()

    st.sidebar.success(f"Welcome, {selected_mr}!")

    # --- SENIOR / JUNIOR (THARAD -> DHANERA) HIERARCHY ---
    team_mrs = [selected_mr]
    if "reports_to" in mrs_df.columns:
        juniors = mrs_df[
            (mrs_df["reports_to"].astype(str).str.strip().str.lower() == selected_mr.strip().lower())
            & (mrs_df["active"].astype(str).str.lower() != "no")
        ]["name"].astype(str).str.strip().tolist()
        for j in juniors:
            if j and j not in team_mrs:
                team_mrs.append(j)

    if len(team_mrs) > 1:
        st.sidebar.markdown("---")
        active_mr = st.sidebar.selectbox("👥 View Territory / MR:", team_mrs, index=0)
        if active_mr != selected_mr:
            st.sidebar.caption(f"Senior Mode: Viewing **{active_mr}**")
    else:
        active_mr = selected_mr

    # Strict MR Isolation: Only this MR's parties & routes
    mr_parties = parties_df[parties_df["assigned_mr"].astype(str).str.strip() == active_mr.strip()].copy()
    mr_routes_df = route_plans_df[route_plans_df["mr_name"].astype(str).str.strip() == active_mr.strip()].copy()
    my_today_route_df = mr_routes_df[mr_routes_df["date"].astype(str).str.strip() == today_str()].copy()

    known_towns = sorted(set(
        [str(x).strip() for x in mr_parties["town"].dropna().tolist() if str(x).strip()]
        + [str(x).strip() for x in mr_routes_df["planned_route"].dropna().tolist() if str(x).strip()]
        + [str(x).strip() for x in mr_routes_df["actual_route"].dropna().tolist() if str(x).strip()]
    ))

    st.title(f"MR Portal — {active_mr}")
    tab1, tab2, tab3, tab4, tab5 = st.tabs([
        "1. Daily Call", "2. Weekly Plan", "3. Add Doctor / Update Contact",
        "4. Stockist Order", "5. My Calls History"
    ])

    # --------------------------------------------------------------------------
    # TAB 1: DAILY CALL (WITH WEEKLY ROUTE AUTO-LOCK & AUTO-UPDATE)
    # --------------------------------------------------------------------------
    with tab1:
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
                route_choices = ["-- Show All My Towns --"]
            else:
                route_choices.append("-- Show All My Towns --")

            default_idx = route_choices.index(active_route) if active_route in route_choices else 0
            selected_route_filter = st.selectbox("📍 Today's Area / Route:", route_choices, index=default_idx)

            if (
                today_route_row_id is not None
                and selected_route_filter != "-- Show All My Towns --"
                and selected_route_filter != active_route
            ):
                if st.button(f"🔄 Confirm Route Change to '{selected_route_filter}'", use_container_width=True):
                    planned_rt = str(my_today_route_df.iloc[-1]["planned_route"]).strip()
                    is_dev = "Yes" if normalize_name(selected_route_filter) != normalize_name(planned_rt) else "No"
                    update_tab_cell("route_plans", today_route_row_id, {
                        "actual_route": selected_route_filter,
                        "is_deviated": is_dev,
                    })
                    st.success(f"Aaj no route **{selected_route_filter}** tarike update thai gayo che!")
                    st.rerun()

        with r_col2:
            st.markdown("<br>", unsafe_allow_html=True)
            if selected_route_filter != "-- Show All My Towns --":
                st.markdown(f'<div class="route-banner">Locked Area: {selected_route_filter}</div>', unsafe_allow_html=True)
            else:
                st.markdown('<div class="route-banner">Showing All My Areas</div>', unsafe_allow_html=True)

        if selected_route_filter != "-- Show All My Towns --" and not mr_parties.empty:
            norm_rt = normalize_name(selected_route_filter)
            filtered_parties = mr_parties[
                mr_parties["town"].apply(lambda x: norm_rt in normalize_name(x) or normalize_name(x) in norm_rt)
            ]
        else:
            filtered_parties = mr_parties.copy()

        st.divider()
        if filtered_parties.empty:
            st.info("Aa route ma haju koi Doctor / Medical add nathi. '3. Add Doctor / Update Contact' tab mathi add kari dyo.")
        else:
            party_options = {
                f"{row['name']} ({row['type']} - {row['town']})": row
                for _, row in filtered_parties.iterrows()
            }
            sel_party_label = st.selectbox("Doctor / Medical Store pasand karo:", list(party_options.keys()))
            party_rec = party_options[sel_party_label]

            if "call_cart_orders" not in st.session_state:
                st.session_state["call_cart_orders"] = []
            if "call_cart_samples" not in st.session_state:
                st.session_state["call_cart_samples"] = []

            prod_list = sorted(products_df[products_df["active"].astype(str).str.lower() != "no"]["name"].dropna().astype(str).unique().tolist()) if not products_df.empty else []

            c_ord, c_smp = st.columns(2)
            with c_ord:
                st.subheader("🛒 Order Add Karo")
                if prod_list:
                    o_prod = st.selectbox("Product (Order):", prod_list, key="o_prod")
                    o_qty = st.number_input("Qty:", min_value=1, value=1, step=1, key="o_qty")
                    p_match = products_df[products_df["name"] == o_prod]
                    def_rate = safe_float(p_match.iloc[0]["pts"]) if not p_match.empty else 0.0
                    o_rate = st.number_input("Rate (₹):", min_value=0.0, value=def_rate, key="o_rate")
                    if st.button("➕ Add Order Item"):
                        st.session_state["call_cart_orders"].append({
                            "product_name": o_prod, "qty": o_qty, "rate": o_rate, "amount": round(o_qty * o_rate, 2)
                        })
                else:
                    st.caption("Admin pase products add karavo.")

            with c_smp:
                st.subheader("🎁 Sample Add Karo")
                if prod_list:
                    s_prod = st.selectbox("Product (Sample):", prod_list, key="s_prod")
                    s_qty = st.number_input("Sample Qty:", min_value=1, value=1, step=1, key="s_qty")
                    if st.button("➕ Add Sample Item"):
                        st.session_state["call_cart_samples"].append({
                            "product_name": s_prod, "qty": s_qty
                        })

            if st.session_state["call_cart_orders"] or st.session_state["call_cart_samples"]:
                st.markdown("**Current Call Cart:**")
                if st.session_state["call_cart_orders"]:
                    st.dataframe(pd.DataFrame(st.session_state["call_cart_orders"]), use_container_width=True, hide_index=True)
                if st.session_state["call_cart_samples"]:
                    st.dataframe(pd.DataFrame(st.session_state["call_cart_samples"]), use_container_width=True, hide_index=True)
                if st.button("Clear Cart"):
                    st.session_state["call_cart_orders"] = []
                    st.session_state["call_cart_samples"] = []
                    st.rerun()

            remarks = st.text_area("Call Remarks / Note:")
            next_fu = st.date_input("Next Follow-up Date (Optional):", value=None)

            if st.button("✅ Save Call", type="primary", use_container_width=True):
                call_id = gen_id("CALL")
                ord_sum = ", ".join([f"{x['product_name']} x {x['qty']}" for x in st.session_state["call_cart_orders"]])
                smp_sum = ", ".join([f"{x['product_name']} x {x['qty']}" for x in st.session_state["call_cart_samples"]])
                ord_val = sum(x["amount"] for x in st.session_state["call_cart_orders"])

                append_row_to_tab("dcr_calls", {
                    "id": call_id,
                    "date": today_str(),
                    "timestamp": now_str(),
                    "mr_name": active_mr,
                    "route": selected_route_filter if selected_route_filter != "-- Show All My Towns --" else party_rec["town"],
                    "party_id": party_rec["id"],
                    "party_name": party_rec["name"],
                    "party_type": party_rec["type"],
                    "order_summary": ord_sum,
                    "sample_summary": smp_sum,
                    "order_value": round(ord_val, 2),
                    "remarks": remarks,
                    "next_followup": next_fu.strftime("%Y-%m-%d") if next_fu else "",
                })

                for o in st.session_state["call_cart_orders"]:
                    append_row_to_tab("orders", {
                        "id": gen_id("ORD"), "call_id": call_id, "date": today_str(),
                        "mr_name": active_mr, "party_id": party_rec["id"], "party_name": party_rec["name"],
                        "product_name": o["product_name"], "qty": o["qty"], "rate": o["rate"],
                        "amount": o["amount"], "status": "Pending"
                    })

                for s in st.session_state["call_cart_samples"]:
                    append_row_to_tab("samples", {
                        "id": gen_id("SMP"), "call_id": call_id, "date": today_str(),
                        "mr_name": active_mr, "party_id": party_rec["id"], "party_name": party_rec["name"],
                        "product_name": s["product_name"], "qty": s["qty"], "remarks": remarks
                    })

                st.session_state["call_cart_orders"] = []
                st.session_state["call_cart_samples"] = []
                st.success(f"Call saved for **{party_rec['name']}**!")
                st.rerun()

    # --------------------------------------------------------------------------
    # TAB 2: WEEKLY PLAN
    # --------------------------------------------------------------------------
    with tab2:
        st.subheader("Weekly Route Plan")
        with st.form("weekly_plan_form"):
            p_date = st.date_input("Date:", value=date.today())
            rt_choice = st.selectbox("Select Existing Route:", ["-- Add New Route --"] + known_towns)
            new_rt = st.text_input("Or Enter New Route / Town Name:")
            p_rem = st.text_input("Plan Remarks (Optional):")
            if st.form_submit_button("Save Route Plan", type="primary"):
                final_rt = new_rt.strip() if new_rt.strip() else (rt_choice if rt_choice != "-- Add New Route --" else "")
                if not final_rt:
                    st.warning("Route nu naam nakho.")
                else:
                    append_row_to_tab("route_plans", {
                        "id": gen_id("RT"),
                        "date": p_date.strftime("%Y-%m-%d"),
                        "mr_name": active_mr,
                        "planned_route": final_rt,
                        "actual_route": final_rt,
                        "is_deviated": "No",
                        "remarks": p_rem,
                    })
                    st.success(f"{p_date.strftime('%Y-%m-%d')} mate route **{final_rt}** save thai gayo!")
                    st.rerun()

        if not mr_routes_df.empty:
            st.dataframe(mr_routes_df.sort_values("date", ascending=False), use_container_width=True, hide_index=True)

    # --------------------------------------------------------------------------
    # TAB 3: ADD DOCTOR / UPDATE CONTACT
    # --------------------------------------------------------------------------
    with tab3:
        st.subheader("Navo Doctor / Medical Store Add Karo")
        with st.form("add_party_form"):
            p_name = st.text_input("Doctor / Medical Name *:")
            p_type = st.selectbox("Type:", ["Doctor", "Medical Store", "Dairy Farm", "Goshala"])
            t_sel = st.selectbox("Town / Route:", ["-- Type New Town --"] + known_towns)
            t_new = st.text_input("New Town / Route (if not in list):")
            p_mob = st.text_input("Mobile Number:")
            p_cat = st.selectbox("Category:", ["A", "B", "C"])
            if st.form_submit_button("Add Party", type="primary"):
                final_town = t_new.strip() if t_new.strip() else (t_sel if t_sel != "-- Type New Town --" else "")
                if not p_name.strip() or not final_town:
                    st.warning("Naam ane Town/Route farjiyat che.")
                else:
                    append_row_to_tab("parties", {
                        "id": gen_id("PTY"),
                        "name": p_name.strip(),
                        "type": p_type,
                        "town": final_town,
                        "mobile": p_mob.strip(),
                        "assigned_mr": active_mr,
                        "category": p_cat,
                        "notes": "",
                    })
                    st.success(f"**{p_name}** ({final_town}) add thai gayo che!")
                    st.rerun()

        if not mr_parties.empty:
            st.divider()
            st.subheader("Update Existing Doctor Mobile / Notes")
            p_map = {f"{r['name']} ({r['town']})": r for _, r in mr_parties.iterrows()}
            sel_up = st.selectbox("Doctor pasand karo:", list(p_map.keys()), key="up_party_sel")
            up_rec = p_map[sel_up]
            with st.form("update_party_contact_form"):
                new_mob = st.text_input("Mobile Number:", value=str(up_rec.get("mobile", "")))
                new_note = st.text_input("Notes:", value=str(up_rec.get("notes", "")))
                if st.form_submit_button("Update Contact"):
                    update_tab_cell("parties", up_rec["id"], {"mobile": new_mob.strip(), "notes": new_note.strip()})
                    st.success("Contact detail update thai gai che!")
                    st.rerun()

    # --------------------------------------------------------------------------
    # TAB 4: STOCKIST PRIMARY ORDER
    # --------------------------------------------------------------------------
    with tab4:
        st.subheader("Stockist Primary Order")
        my_stockists = stockists_df[stockists_df["assigned_mr"].astype(str).str.strip() == active_mr.strip()] if not stockists_df.empty else stockists_df
        sk_list = sorted(my_stockists["name"].dropna().astype(str).unique().tolist()) if not my_stockists.empty else []
        prod_list = sorted(products_df["name"].dropna().astype(str).unique().tolist()) if not products_df.empty else []

        with st.form("stockist_order_form"):
            sk_name = st.text_input("Stockist Name:") if not sk_list else st.selectbox("Stockist:", sk_list)
            sk_town = st.text_input("Town:")
            sk_prod = st.selectbox("Product:", prod_list) if prod_list else st.text_input("Product:")
            sk_qty = st.number_input("Qty:", min_value=1, value=1)
            sk_rate = st.number_input("Rate (₹):", min_value=0.0, value=0.0)
            sk_rem = st.text_input("Remarks:")
            if st.form_submit_button("Submit Stockist Order", type="primary"):
                append_row_to_tab("stockist_orders", {
                    "id": gen_id("SKO"), "date": today_str(), "mr_name": active_mr,
                    "stockist_name": sk_name, "town": sk_town, "product_name": sk_prod,
                    "qty": sk_qty, "rate": sk_rate, "amount": round(sk_qty * sk_rate, 2),
                    "status": "Pending", "remarks": sk_rem
                })
                st.success("Stockist order saved!")
                st.rerun()

    # --------------------------------------------------------------------------
    # TAB 5: MY CALLS HISTORY
    # --------------------------------------------------------------------------
    with tab5:
        st.subheader(f"Call History — {active_mr}")
        my_calls = dcr_calls_df[dcr_calls_df["mr_name"].astype(str).str.strip() == active_mr.strip()] if not dcr_calls_df.empty else dcr_calls_df
        if my_calls.empty:
            st.info("Haju koi calls save nathi thaya.")
        else:
            st.dataframe(my_calls.sort_values("date", ascending=False), use_container_width=True, hide_index=True)

# ==============================================================================
# ADMIN / CEO CONTROL CENTER
# ==============================================================================
else:
    pwd = st.sidebar.text_input("Admin Password:", type="password")
    if not pwd:
        st.info("Dabi baju Admin Password nakho.")
        st.stop()
    if pwd != CEO_PASSWORD:
        st.sidebar.error("Khoto Admin Password!")
        st.stop()

    st.title("👑 CEO / Admin Control Center — UVP")

    atab1, atab2, atab3, atab4 = st.tabs([
        "1. All MR Calls & Details",
        "2. 360° Doctor Sale Analysis",
        "3. MR & Route Plan Monitor",
        "4. Master Setup, Universal Editor & Backup",
    ])

    with atab1:
        st.subheader("📋 Darek Call ni Sampurna Detail (Kone Malya, Order & Sample)")
        c1, c2 = st.columns(2)
        with c1:
            f_mr = st.selectbox("Filter MR:", ["All"] + sorted(dcr_calls_df["mr_name"].dropna().astype(str).unique().tolist()))
        with c2:
            f_date = st.date_input("Filter Date (Optional):", value=None)

        view_calls = dcr_calls_df.copy()
        if f_mr != "All":
            view_calls = view_calls[view_calls["mr_name"] == f_mr]
        if f_date:
            view_calls = view_calls[view_calls["date"] == f_date.strftime("%Y-%m-%d")]

        if view_calls.empty:
            st.info("Koi call data nathi malyo.")
        else:
            m1, m2, m3 = st.columns(3)
            m1.metric("Total Calls", len(view_calls))
            m2.metric("Total Order Value (₹)", f"{pd.to_numeric(view_calls['order_value'], errors='coerce').fillna(0).sum():,.2f}")
            m3.metric("Unique Parties", view_calls["party_name"].nunique())
            st.dataframe(
                view_calls[["date", "mr_name", "route", "party_name", "party_type", "order_summary", "sample_summary", "order_value", "remarks"]].sort_values("date", ascending=False),
                use_container_width=True,
                hide_index=True,
            )

    with atab2:
        st.subheader("360° Doctor / Party Sale Analysis")
        if not dcr_calls_df.empty:
            grp = dcr_calls_df.copy()
            grp["order_value_num"] = pd.to_numeric(grp["order_value"], errors="coerce").fillna(0)
            summary = grp.groupby(["party_name", "party_type", "mr_name"], as_index=False).agg(
                total_visits=("id", "count"),
                total_order_value=("order_value_num", "sum"),
                last_visit=("date", "max"),
            ).sort_values("total_order_value", ascending=False)
            st.dataframe(summary, use_container_width=True, hide_index=True)
        else:
            st.info("Haju koi call history nathi.")

    with atab3:
        st.subheader("Weekly Route Plan & Deviation Monitor")
        if not route_plans_df.empty:
            st.dataframe(route_plans_df.sort_values("date", ascending=False), use_container_width=True, hide_index=True)
        else:
            st.info("Haju koi route plan nathi.")

    with atab4:
        st.subheader("Master Setup (MR, Product, Stockist), Universal Editor & Backup")
        m_tab1, m_tab2, m_tab3, m_tab4, m_tab5 = st.tabs([
            "👨‍💼 Add / Edit MR",
            "📦 Add / Edit Product",
            "🏪 Add / Edit Stockist",
            "✏️ Universal Editor",
            "📥 Excel Backup"
        ])

        # --- 1. ADD / EDIT MR (with reports_to for Tharad -> Dhanera) ---
        with m_tab1:
            st.markdown("#### Navo MR Add Karo")
            all_mr_names = sorted(mrs_df["name"].dropna().astype(str).unique().tolist()) if not mrs_df.empty else []
            with st.form("add_mr_form"):
                c1, c2 = st.columns(2)
                with c1:
                    nm_name = st.text_input("MR Name *:")
                    nm_pin = st.text_input("4-Digit PIN *:", max_chars=4)
                    nm_hq = st.text_input("HQ / District:")
                with c2:
                    nm_role = st.selectbox("Role:", ["MR", "Senior MR", "ASM"])
                    nm_rep = st.selectbox("Reports To (Senior MR - Optional):", [""] + all_mr_names)
                    nm_act = st.selectbox("Active:", ["Yes", "No"])
                if st.form_submit_button("➕ Add MR", type="primary"):
                    if not nm_name.strip() or len(nm_pin.strip()) != 4:
                        st.warning("MR nu naam ane 4-digit PIN farjiyat che.")
                    else:
                        append_row_to_tab("mrs", {
                            "id": gen_id("MR"), "name": nm_name.strip(), "pin": nm_pin.strip(),
                            "hq": nm_hq.strip(), "role": nm_role, "reports_to": nm_rep, "active": nm_act
                        })
                        st.success(f"MR **{nm_name}** add thai gayo!")
                        st.rerun()

            if not mrs_df.empty:
                st.markdown("#### Existing MRs")
                st.dataframe(mrs_df, use_container_width=True, hide_index=True)

        # --- 2. ADD / EDIT PRODUCT ---
        with m_tab2:
            st.markdown("#### Navo Product Add Karo")
            with st.form("add_prod_form"):
                c1, c2 = st.columns(2)
                with c1:
                    np_name = st.text_input("Product Name *:")
                    np_cat = st.text_input("Category (e.g., Liquid, Bolus, Powder):")
                    np_pack = st.text_input("Pack Size (e.g., 500 ml, 1 Ltr):")
                with c2:
                    np_pts = st.number_input("PTS Rate (₹):", min_value=0.0, value=0.0)
                    np_mrp = st.number_input("MRP (₹):", min_value=0.0, value=0.0)
                    np_act = st.selectbox("Active:", ["Yes", "No"], key="p_act")
                if st.form_submit_button("➕ Add Product", type="primary"):
                    if not np_name.strip():
                        st.warning("Product nu naam farjiyat che.")
                    else:
                        append_row_to_tab("products", {
                            "id": gen_id("PRD"), "name": np_name.strip(), "category": np_cat.strip(),
                            "pack": np_pack.strip(), "pts": np_pts, "mrp": np_mrp, "active": np_act
                        })
                        st.success(f"Product **{np_name}** add thai gayo!")
                        st.rerun()

            if not products_df.empty:
                st.markdown("#### Existing Products")
                st.dataframe(products_df, use_container_width=True, hide_index=True)

        # --- 3. ADD / EDIT STOCKIST ---
        with m_tab3:
            st.markdown("#### Navo Stockist Add Karo")
            mr_opts = sorted(mrs_df["name"].dropna().astype(str).unique().tolist()) if not mrs_df.empty else []
            with st.form("add_sk_form"):
                c1, c2 = st.columns(2)
                with c1:
                    ns_name = st.text_input("Stockist Name *:")
                    ns_town = st.text_input("Town / City:")
                with c2:
                    ns_mob = st.text_input("Mobile:")
                    ns_mr = st.selectbox("Assigned MR:", [""] + mr_opts)
                ns_note = st.text_input("Notes:")
                if st.form_submit_button("➕ Add Stockist", type="primary"):
                    if not ns_name.strip():
                        st.warning("Stockist nu naam farjiyat che.")
                    else:
                        append_row_to_tab("stockists", {
                            "id": gen_id("STK"), "name": ns_name.strip(), "town": ns_town.strip(),
                            "mobile": ns_mob.strip(), "assigned_mr": ns_mr, "notes": ns_note.strip()
                        })
                        st.success(f"Stockist **{ns_name}** add thai gayo!")
                        st.rerun()

            if not stockists_df.empty:
                st.markdown("#### Existing Stockists")
                st.dataframe(stockists_df, use_container_width=True, hide_index=True)

        # --- 4. UNIVERSAL EDITOR (Safe Edit Mode Only) ---
        with m_tab4:
            st.markdown("#### ✏️ Universal Editor (Koi pan MR / Product / Doctor Edit Karo — Delete Nathi)")
            edit_tab = st.selectbox("1) Select Sheet:", list(SCHEMA.keys()))
            edf = db[edit_tab]
            if edf.empty or "id" not in edf.columns:
                st.info("Aa sheet ma haju koi record nathi.")
            else:
                label_col = "name" if "name" in edf.columns else ("party_name" if "party_name" in edf.columns else edf.columns[0])
                rec_map = {f"{r['id']} — {r[label_col]}": r for _, r in edf.iterrows()}
                sel_rec_key = st.selectbox("2) Select Record:", list(rec_map.keys()))
                rec_obj = rec_map[sel_rec_key]

                with st.form("universal_edit_form"):
                    updates = {}
                    for col in SCHEMA[edit_tab]:
                        if col == "id":
                            continue
                        old_v = str(rec_obj.get(col, ""))
                        updates[col] = st.text_input(f"{col} (Old: {old_v})", value=old_v, key=f"ed_{edit_tab}_{rec_obj['id']}_{col}")
                    if st.form_submit_button("💾 Save All New Changes", type="primary"):
                        update_tab_cell(edit_tab, rec_obj["id"], updates)
                        st.success("Record safaltapurvak update thai gayo che!")
                        st.rerun()

        # --- 5. EXCEL BACKUP ---
        with m_tab5:
            excel_data = export_excel_backup(db)
            st.download_button(
                label="📥 Download Full Excel Backup (.xlsx)",
                data=excel_data,
                file_name=f"UVP_CRM_Backup_{today_str()}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
