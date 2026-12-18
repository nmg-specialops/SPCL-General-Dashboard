import streamlit.components.v1 as components
import hmac
import hashlib
import html
import time
from datetime import datetime, timedelta
import extra_streamlit_components as stx

from dashboard_utils import (
    load_workbook_from_dropbox,
    load_social_workbook_from_dropbox,
    load_financial_workbook_from_dropbox,
    get_sheet,
)

from excel_parser import (
    agriculture_structure,
    get_column,
    get_metric,
    social_employee_data,
    social_fair_trade_data,
    social_program_sheet_data,
    financial_dashboard_data,
)

import streamlit as st
import pandas as pd
import altair as alt
import requests
from io import BytesIO

# ======================================================
# CONFIGURATION
# ======================================================

st.set_page_config(
    page_title="SPCL General Dashboard",
    page_icon="🌍",
    layout="wide"
)

FINANCIAL_AUTH_COOKIE = "spcl_financial_tab_auth"
FINANCIAL_AUTH_DAYS = 30
financial_cookie_manager = stx.CookieManager(
    key="spcl_financial_cookie_manager"
)

DROPBOX_URL = (
    "https://www.dropbox.com/scl/fi/"
    "pm80k4kjyzqz8yez7sffu/"
    "SPCL_DataCollection-MasterSheet_forDASHBOARD.xlsx"
    "?rlkey=3zehft3tkllkl789hdptna4f3"
    "&st=phue6k1f"
    "&dl=1"
)

# ======================================================
# LOAD WORKBOOK
# ======================================================

# ======================================================
# LOAD DATA
# ======================================================

try:

    wb = load_workbook_from_dropbox()
    social_wb = load_social_workbook_from_dropbox()

    workbook_loaded = True

except Exception as e:

    workbook_loaded = False

    workbook_error = str(e)

# ======================================================
# FORMAT HELPERS
# ======================================================

def format_value(value):

    if value is None:
        return "—"

    if isinstance(value, (int, float)):

        if value == int(value):
            return f"{int(value):,}"

        return f"{value:,.2f}"

    return str(value)


def format_financial_value(value, currency=None, decimals=0):
    if value is None:
        return "—"
    if not isinstance(value, (int, float)):
        return str(value)
    prefix = f"{currency} " if currency else ""
    return f"{prefix}{value:,.{decimals}f}"


def format_percentage(value):
    if value is None or not isinstance(value, (int, float)):
        return "—"
    return f"{value:.1%}"


def render_financial_total(label, value, delta=None):
    """Render a compact financial KPI without truncating the full value."""
    safe_label = html.escape(str(label))
    safe_value = html.escape(str(value))
    delta_html = ""

    if delta:
        safe_delta = html.escape(str(delta))
        delta_html = f'<div class="financial-total-delta">{safe_delta}</div>'

    st.markdown(
        f"""
        <div class="financial-total-card">
            <div class="financial-total-label">{safe_label}</div>
            <div class="financial-total-value">{safe_value}</div>
            {delta_html}
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_grant_summary_box(grant):
    """Render one grant, its purpose, and both funding contributions."""
    grant_name = html.escape(str(grant.get("Grant") or "Grant"))
    funder = html.escape(str(grant.get("Funder") or "Not specified"))
    purpose = html.escape(str(grant.get("Purpose") or "Purpose not specified"))
    grant_currency = html.escape(str(grant.get("Currency") or "EUR"))
    year = grant.get("Year")
    year_text = f" · {html.escape(str(year))}" if year not in [None, ""] else ""

    funder_amount = format_financial_value(
        grant.get("Funder Contribution"), grant_currency
    )
    serendipalm_amount = format_financial_value(
        grant.get("Serendipalm Contribution"), grant_currency
    )
    total_amount = format_financial_value(
        grant.get("Total Project Value"), grant_currency
    )

    st.markdown(
        f"""
        <div class="grant-summary-card">
            <div class="grant-summary-title">{grant_name}</div>
            <div class="grant-summary-funder">Funder: {funder}{year_text}</div>
            <div class="grant-purpose-label">Purpose</div>
            <div class="grant-purpose-text">{purpose}</div>
            <div class="grant-amount-grid">
                <div>
                    <span>Funder contribution</span>
                    <strong>{html.escape(funder_amount)}</strong>
                </div>
                <div>
                    <span>Matching Funds by Serendipalm</span>
                    <strong>{html.escape(serendipalm_amount)}</strong>
                </div>
                <div>
                    <span>Combined project value</span>
                    <strong>{html.escape(total_amount)}</strong>
                </div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_summary_card(label, value="—", note="", accent="#4C78A8", placeholder=False):
    """Render a compact executive-summary card."""
    card_class = "summary-card summary-placeholder" if placeholder else "summary-card"
    st.markdown(
        f"""
        <div class="{card_class}" style="--summary-accent: {accent};">
            <div class="summary-card-label">{html.escape(str(label))}</div>
            <div class="summary-card-value">{html.escape(str(value))}</div>
            <div class="summary-card-note">{html.escape(str(note))}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def percentage_change(current, previous):
    if not isinstance(current, (int, float)):
        return None
    if not isinstance(previous, (int, float)) or previous == 0:
        return None
    return (current / previous) - 1


def create_financial_auth_token(password, cookie_secret):
    """Create a signed token that expires after 30 days."""
    expires_at = int(time.time()) + (FINANCIAL_AUTH_DAYS * 24 * 60 * 60)
    password_version = hashlib.sha256(password.encode("utf-8")).hexdigest()[:16]
    payload = f"{expires_at}:{password_version}"
    signature = hmac.new(
        cookie_secret.encode("utf-8"),
        payload.encode("utf-8"),
        hashlib.sha256,
    ).hexdigest()
    return f"{payload}:{signature}"


def valid_financial_auth_token(token, password, cookie_secret):
    """Verify expiry, current password version, and HMAC signature."""
    if not token or not isinstance(token, str):
        return False

    try:
        expires_text, password_version, supplied_signature = token.split(":", 2)
        expires_at = int(expires_text)
    except (TypeError, ValueError):
        return False

    if expires_at <= int(time.time()):
        return False

    current_password_version = hashlib.sha256(
        password.encode("utf-8")
    ).hexdigest()[:16]

    if not hmac.compare_digest(password_version, current_password_version):
        return False

    payload = f"{expires_at}:{password_version}"
    expected_signature = hmac.new(
        cookie_secret.encode("utf-8"),
        payload.encode("utf-8"),
        hashlib.sha256,
    ).hexdigest()

    return hmac.compare_digest(supplied_signature, expected_signature)


def unlock_financial_tab():
    """Return True after password or a valid 30-day browser token."""
    try:
        expected_password = str(st.secrets["FINANCIAL_TAB_PASSWORD"])
        cookie_secret = str(st.secrets["FINANCIAL_COOKIE_SECRET"])
    except (KeyError, FileNotFoundError):
        st.error(
            "Financial access is not configured. Add FINANCIAL_TAB_PASSWORD "
            "and FINANCIAL_COOKIE_SECRET to the app's Streamlit secrets."
        )
        return False

    if len(cookie_secret) < 32:
        st.error(
            "FINANCIAL_COOKIE_SECRET must contain at least 32 characters."
        )
        return False

    if st.session_state.pop("financial_cookie_delete_pending", False):
        if financial_cookie_manager.get(FINANCIAL_AUTH_COOKIE):
            financial_cookie_manager.delete(
                FINANCIAL_AUTH_COOKIE,
                key="delete_financial_auth_cookie"
            )

    saved_token = financial_cookie_manager.get(FINANCIAL_AUTH_COOKIE)

    if not st.session_state.get("financial_tab_force_locked", False) and valid_financial_auth_token(
        saved_token,
        expected_password,
        cookie_secret
    ):
        st.session_state["financial_tab_unlocked"] = True

    if st.session_state.get("financial_tab_unlocked", False):
        return True

    st.info("Enter the Financial tab password to view this section.")

    entered_password = st.text_input(
        "Financial tab password",
        type="password",
        key="financial_tab_password"
    )

    if st.button("Unlock Financial Tab", key="unlock_financial_tab"):
        if hmac.compare_digest(entered_password, expected_password):
            st.session_state["financial_tab_force_locked"] = False
            token = create_financial_auth_token(
                expected_password,
                cookie_secret
            )
            financial_cookie_manager.set(
                FINANCIAL_AUTH_COOKIE,
                token,
                key="set_financial_auth_cookie",
                expires_at=datetime.now() + timedelta(days=FINANCIAL_AUTH_DAYS),
                max_age=FINANCIAL_AUTH_DAYS * 24 * 60 * 60,
                secure=True,
                same_site="strict",
            )
            st.session_state["financial_tab_unlocked"] = True
            return True
        else:
            st.error("Incorrect password.")

    return False


def lock_financial_tab():
    """Lock the Financial tab and remove its saved browser authorization."""
    st.session_state["financial_tab_unlocked"] = False
    st.session_state["financial_tab_force_locked"] = True
    st.session_state["financial_cookie_delete_pending"] = True
    st.session_state.pop("financial_tab_password", None)


def render_financial_lock_control():
    """Place the Financial tab lock control below all dashboard content."""
    st.divider()
    st.button(
        "Lock Financial Tab",
        key="lock_financial_tab",
        on_click=lock_financial_tab,
    )


def render_social_program(workbook, sheet_name):
    """Render the summary and entered records for one Social workbook sheet."""
    program = social_program_sheet_data(
        get_sheet(workbook, sheet_name)
    )

    st.subheader(program["title"])

    if program["summary"]:
        st.info(program["summary"])
    else:
        st.info("Program summary has not been entered yet.")

    if program["responsible"]:
        st.caption(
            f"Responsible for data: {program['responsible']}"
        )

    if program["records"]:
        st.dataframe(
            pd.DataFrame(program["records"]),
            use_container_width=True,
            hide_index=True
        )
    else:
        st.caption("No activity records have been entered yet.")

# ======================================================
# TITLE
# ======================================================

st.title("🌍 SPCL General Dashboard")

st.caption("Live data from Dropbox Excel Workbook")

col1, col2 = st.columns([1,1])

with col1:

    if st.button("🔄 Refresh Dashboard"):

        st.cache_data.clear()

        st.rerun()

with col2:

    if workbook_loaded:

        st.success("Workbook Connected")

    else:

        st.error("Workbook Not Connected")

st.divider()

# ======================================================
# TABS
# ======================================================

summary_tab, agri_tab, production_tab, social_tab, financial_tab, plastics_tab = st.tabs(
    [
        "📊 Summary",
        "🌱 Agriculture",
        "🏭 Production",
        "👥 Social",
        "💰 Financial",
        "♻️ Plastics"
    ]
)

# ======================================================
# SUMMARY
# ======================================================

with summary_tab:

    st.header("Executive Summary")

    st.caption(
        "A cross-functional view of SPCL performance. Available indicators are "
        "shown from the connected workbooks; remaining cards are placeholders."
    )

    st.markdown(
        """
        <style>
        .summary-card {
            min-height: 138px;
            margin-bottom: 0.8rem;
            padding: 0.9rem 1rem;
            border: 1px solid rgba(49, 51, 63, 0.14);
            border-top: 4px solid var(--summary-accent);
            border-radius: 0.65rem;
            background: rgba(255, 255, 255, 0.03);
        }
        .summary-card-label {
            min-height: 2.3em;
            color: rgba(49, 51, 63, 0.72);
            font-size: 0.82rem;
            font-weight: 600;
            line-height: 1.2;
        }
        .summary-card-value {
            margin-top: 0.35rem;
            color: rgb(49, 51, 63);
            font-size: clamp(1.15rem, 1.7vw, 1.65rem);
            font-weight: 700;
            line-height: 1.2;
            overflow-wrap: anywhere;
        }
        .summary-card-note {
            margin-top: 0.45rem;
            color: rgba(49, 51, 63, 0.66);
            font-size: 0.75rem;
            line-height: 1.25;
        }
        .summary-placeholder {
            border-style: dashed;
            background: rgba(49, 51, 63, 0.025);
        }
        .summary-placeholder .summary-card-value {
            color: rgba(49, 51, 63, 0.62);
            font-size: 1.05rem;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

    summary_values = {
        "agriculture_year": None,
        "total_land": None,
        "certified": None,
        "in_conversion": None,
        "palm": None,
        "conservation": None,
        "roc": None,
        "employee_year": None,
        "employees": None,
        "male": None,
        "female": None,
        "fair_trade_year": None,
        "fair_trade_spending": None,
    }

    if workbook_loaded:
        try:
            summary_agri_sheet = get_sheet(wb, "Agriculture")
            summary_agri_structure = agriculture_structure(summary_agri_sheet)
            summary_project = summary_agri_structure["projects"].get(
                "All Projects", {}
            )

            if not summary_project.get("column"):
                summary_project = summary_agri_structure["projects"].get(
                    "Serendipalm", {}
                )

            summary_base_column = summary_project.get("column")
            summary_years = sorted(
                {
                    int(year)
                    for year in summary_project.get("years", [])
                    if isinstance(year, (int, float))
                },
                reverse=True,
            )

            for summary_year in summary_years:
                if summary_base_column is None:
                    break
                summary_column = get_column(summary_base_column, summary_year)
                if summary_column is None:
                    continue

                candidate_values = {
                    "total_land": get_metric(
                        summary_agri_sheet,
                        "Total Land Surface (Ha)",
                        summary_column,
                    ),
                    "certified": get_metric(
                        summary_agri_sheet,
                        "Certified Organic (Ha)",
                        summary_column,
                    ),
                    "in_conversion": get_metric(
                        summary_agri_sheet,
                        "In Conversion (Ha)",
                        summary_column,
                    ),
                    "palm": get_metric(
                        summary_agri_sheet,
                        "Palm Area (Ha)",
                        summary_column,
                    ),
                    "conservation": get_metric(
                        summary_agri_sheet,
                        "Conservation Area (Ha)",
                        summary_column,
                    ),
                    "roc": get_metric(
                        summary_agri_sheet,
                        "ROC (Ha)",
                        summary_column,
                    ),
                }

                if any(value not in [None, ""] for value in candidate_values.values()):
                    summary_values.update(candidate_values)
                    summary_values["agriculture_year"] = summary_year
                    break

            summary_employee_data = social_employee_data(
                get_sheet(social_wb, "Employees")
            )
            if summary_employee_data:
                employee_year = max(summary_employee_data.keys())
                employee_total = next(
                    (
                        item for item in summary_employee_data[employee_year]
                        if item["Type"] == "Total"
                    ),
                    {"Male": 0, "Female": 0},
                )
                summary_values["employee_year"] = employee_year
                summary_values["male"] = employee_total["Male"]
                summary_values["female"] = employee_total["Female"]
                summary_values["employees"] = (
                    employee_total["Male"] + employee_total["Female"]
                )

            summary_fair_trade_data = social_fair_trade_data(
                get_sheet(social_wb, "FTP")
            )
            if summary_fair_trade_data:
                fair_trade_year = max(summary_fair_trade_data.keys())
                fair_trade_total = next(
                    (
                        item["Amount"]
                        for item in summary_fair_trade_data[fair_trade_year]
                        if item["Category"] == "Total"
                    ),
                    None,
                )
                summary_values["fair_trade_year"] = fair_trade_year
                summary_values["fair_trade_spending"] = fair_trade_total
        except Exception as summary_error:
            st.warning(
                "Some summary indicators could not be loaded. Detailed tabs "
                f"remain available. ({summary_error})"
            )

    st.subheader("At a Glance")
    glance1, glance2, glance3, glance4 = st.columns(4)
    with glance1:
        render_summary_card(
            "Total Land Surface",
            format_value(summary_values["total_land"]),
            f"Ha · Agriculture {summary_values['agriculture_year'] or 'year pending'}",
            "#5B8E3E",
        )
    with glance2:
        render_summary_card(
            "Certified Organic",
            format_value(summary_values["certified"]),
            f"Ha · Agriculture {summary_values['agriculture_year'] or 'year pending'}",
            "#76A85B",
        )
    with glance3:
        render_summary_card(
            "Total Employees",
            format_value(summary_values["employees"]),
            f"Social {summary_values['employee_year'] or 'year pending'}",
            "#4C78A8",
        )
    with glance4:
        render_summary_card(
            "Fair Trade Premium Spending",
            format_value(summary_values["fair_trade_spending"]),
            f"Reported amount · {summary_values['fair_trade_year'] or 'year pending'}",
            "#D39B2A",
        )

    st.subheader("Agriculture Highlights")
    agri1, agri2, agri3, agri4 = st.columns(4)
    agriculture_note = (
        f"Ha · {summary_values['agriculture_year']}"
        if summary_values["agriculture_year"]
        else "Data connection pending"
    )
    with agri1:
        render_summary_card(
            "In Conversion",
            format_value(summary_values["in_conversion"]),
            agriculture_note,
            "#B3A64A",
        )
    with agri2:
        render_summary_card(
            "Palm Area",
            format_value(summary_values["palm"]),
            agriculture_note,
            "#5B8E3E",
        )
    with agri3:
        render_summary_card(
            "Conservation Area",
            format_value(summary_values["conservation"]),
            agriculture_note,
            "#3B8C73",
        )
    with agri4:
        render_summary_card(
            "ROC Area",
            format_value(summary_values["roc"]),
            agriculture_note,
            "#6E9E58",
        )

    st.subheader("Social Highlights")
    social1, social2, social3, social4 = st.columns(4)
    employee_note = f"Employees · {summary_values['employee_year'] or 'year pending'}"
    with social1:
        render_summary_card(
            "Male Employees",
            format_value(summary_values["male"]),
            employee_note,
            "#4C78A8",
        )
    with social2:
        render_summary_card(
            "Female Employees",
            format_value(summary_values["female"]),
            employee_note,
            "#B279A2",
        )
    with social3:
        render_summary_card(
            "Wages & Benefits",
            "Placeholder",
            "Summary KPI to be defined",
            "#72B7B2",
            placeholder=True,
        )
    with social4:
        render_summary_card(
            "Program Outcomes",
            "Placeholder",
            "Cross-program KPI to be defined",
            "#72B7B2",
            placeholder=True,
        )

    st.subheader("Production & Quality")
    production1, production2, production3 = st.columns(3)
    with production1:
        render_summary_card(
            "Average FFA",
            "Placeholder",
            "Available in the Production tab; summary feed pending",
            "#E45756",
            placeholder=True,
        )
    with production2:
        render_summary_card(
            "Weekly FFB Supply",
            "Placeholder",
            "Available in the Production tab; summary feed pending",
            "#4C78A8",
            placeholder=True,
        )
    with production3:
        render_summary_card(
            "Moisture",
            "Placeholder",
            "Available in the Production tab; summary feed pending",
            "#F58518",
            placeholder=True,
        )

    st.subheader("Additional Areas")
    future1, future2 = st.columns(2)
    with future1:
        render_summary_card(
            "Financial Performance",
            "Protected",
            "Open the password-protected Financial tab to view",
            "#7A6FA8",
            placeholder=True,
        )
    with future2:
        render_summary_card(
            "Plastics",
            "Placeholder",
            "Data source and summary indicators to be added",
            "#5AAE8A",
            placeholder=True,
        )

# ======================================================
# AGRICULTURE
# ======================================================

with agri_tab:

    st.header("🌱 Agriculture")

    # -----------------------------
    # Load worksheet
    # -----------------------------
    ws = get_sheet(wb, "Agriculture")
    structure = agriculture_structure(ws)

    # -----------------------------
    # Project selector
    # -----------------------------
    projects = list(structure["projects"].keys())

    project = st.selectbox(
        "Project",
        projects,
        key="agri_project"
    )

    # -----------------------------
    # Serendipalm
    # -----------------------------
    if project == "Serendipalm":

        locations = list(
            structure["projects"]["Serendipalm"]["locations"].keys()
        )

        location = st.selectbox(
            "Location",
            locations,
            key="agri_location"
        )

        years = structure["projects"]["Serendipalm"]["locations"][location]["years"]

        year = st.selectbox(
            "Year",
            years,
            key="agri_year"
        )

        base_column = structure["projects"]["Serendipalm"]["locations"][location]["column"]

    # -----------------------------
    # Smallholders / Tanoobia
    # -----------------------------
    else:

        location = None

        years = structure["projects"][project]["years"]

        year = st.selectbox(
            "Year",
            years,
            key="agri_year"
        )

        base_column = structure["projects"][project]["column"]

    column = get_column(base_column, year)

    st.divider()

    # =================================================
    # LAND OVERVIEW
    # =================================================

    st.subheader("🌿 Land Overview")

    col1, col2, col3 = st.columns(3)

    total_land = get_metric(
        ws,
        "Total Land Surface (Ha)",
        column
    )

    certified = get_metric(
        ws,
        "Certified Organic (Ha)",
        column
    )

    conversion = get_metric(
        ws,
        "In Conversion (Ha)",
        column
    )

    with col1:
        st.metric(
            "Total Land Surface",
            format_value(total_land)
    )

    with col2:
        st.metric(
            "Certified Organic",
            format_value(certified)
    )

    with col3:
        st.metric(
            "In Conversion",
            format_value(conversion)
    )

    st.divider()

    # =================================================
    # PLANTATION
    # =================================================

    st.subheader("🌴 Plantation")

    col1, col2, col3 = st.columns(3)

    palm = get_metric(
        ws,
        "Palm Area (Ha)",
        column
    )

    conservation = get_metric(
        ws,
        "Conservation Area (Ha)",
        column
    )

    roc = get_metric(
        ws,
        "ROC (Ha)",
        column
    )

    with col1:
        st.metric(
            "Palm Area",
            format_value(palm)
        )

    with col2:
        st.metric(
            "Conservation Area",
            format_value(conservation)
        )

    with col3:
        st.metric(
            "ROC",
            format_value(roc)
        )

# ======================================================
# PRODUCTION
# ======================================================

with production_tab:

    st.header("🏭 Production")

    st.caption(
        "Live Production Dashboard maintained by the Quality Team."
    )

    components.iframe(
        "https://charts.serendipalm.com/?embed=true",
        height=2800,
        scrolling=True
    )

# ======================================================
# SOCIAL
# ======================================================

with social_tab:

    st.header("👥 Social")

    st.caption(
        "Social impact data from the SPCL Social Data Input workbook."
    )

    employee_data = social_employee_data(
        get_sheet(social_wb, "Employees")
    )
    fair_trade_data = social_fair_trade_data(
        get_sheet(social_wb, "FTP")
    )

    employees_view, wellbeing_view, community_view, farmer_finances_view, montessori_view, fair_trade_view = st.tabs(
        [
            "Employees, Wages & Benefits",
            "Health & Wellbeing",
            "Child & Livelihoods",
            "Farmer Finances",
            "Montessori",
            "Fair Trade",
        ]
    )

    with employees_view:
        employee_year = st.selectbox(
            "Employee Year",
            sorted(employee_data.keys(), reverse=True),
            key="employee_year"
        )

        st.subheader("👷 Serendipalm Employees")

        selected_employee_data = employee_data.get(employee_year, [])
        total_male = 0
        total_female = 0

        for item in selected_employee_data:
            if item["Type"] == "Total":
                total_male = item["Male"]
                total_female = item["Female"]

        total_employees = total_male + total_female
        col1, col2, col3 = st.columns(3)

        with col1:
            st.metric("Total Employees", format_value(total_employees))
        with col2:
            st.metric("Male", format_value(total_male))
        with col3:
            st.metric("Female", format_value(total_female))

        employee_rows = []

        for item in selected_employee_data:
            if item["Type"] != "Total":
                employee_rows.append({
                    "Employee Type": item["Type"],
                    "Male": item["Male"],
                    "Female": item["Female"],
                    "Total": item["Male"] + item["Female"],
                })

        if employee_rows:
            employee_df = pd.DataFrame(employee_rows)
            st.dataframe(
                employee_df,
                use_container_width=True,
                hide_index=True
            )
            st.subheader("Gender Distribution by Employee Type")
            st.bar_chart(
                employee_df.set_index("Employee Type")[["Male", "Female"]],
                use_container_width=True
            )

        st.divider()
        render_social_program(social_wb, "Wages")
        st.divider()
        render_social_program(social_wb, "Employee Benefits")

    with wellbeing_view:
        render_social_program(social_wb, "Sex Ed")
        st.divider()
        render_social_program(social_wb, "Menopause")
        st.divider()
        render_social_program(social_wb, "Cups")

    with community_view:
        render_social_program(social_wb, "Child Labor Prev.")
        st.divider()
        render_social_program(social_wb, "Income Div.")

    with farmer_finances_view:
        render_social_program(social_wb, "Farmer Finances")

    with montessori_view:
        render_social_program(social_wb, "Montessori")

    with fair_trade_view:
        fair_trade_year = st.selectbox(
            "Fair Trade Year",
            sorted(fair_trade_data.keys(), reverse=True),
            key="fair_trade_year"
        )

        st.subheader("🤝 Fair Trade Premium Spending")

        selected_fair_trade = fair_trade_data.get(fair_trade_year, [])
        total_spending = 0

        for item in selected_fair_trade:
            if item["Category"] == "Total":
                total_spending = item["Amount"]

        st.metric(
            "Total Fair Trade Premium Spending",
            format_value(total_spending)
        )

        spending_rows = [
            {
                "Category": item["Category"],
                "Amount": item["Amount"],
            }
            for item in selected_fair_trade
            if item["Category"] != "Total"
        ]

        if spending_rows:
            spending_df = pd.DataFrame(spending_rows)
            st.dataframe(
                spending_df,
                use_container_width=True,
                hide_index=True
            )
            st.subheader("Fair Trade Premium Spending by Category")
            st.bar_chart(
                spending_df.set_index("Category")[["Amount"]],
                use_container_width=True
            )

        st.divider()
        st.subheader("📈 Fair Trade Premium Spending Over Time")

        historical_rows = []

        for year in sorted(fair_trade_data.keys()):
            year_total = 0
            for item in fair_trade_data[year]:
                if item["Category"] == "Total":
                    year_total = item["Amount"]
            historical_rows.append({
                "Year": year,
                "Total Spending": year_total,
            })

        if historical_rows:
            historical_df = pd.DataFrame(historical_rows).set_index("Year")
            historical_df.index = historical_df.index.astype(str)
            st.line_chart(
                historical_df[["Total Spending"]],
                use_container_width=True
            )

# ======================================================
# FINANCIAL
# ======================================================

with financial_tab:

    st.header("💰 Financial")

    st.markdown(
        """
        <style>
        .financial-total-card {
            min-height: 112px;
            padding: 0.75rem 0.85rem;
            border: 1px solid rgba(49, 51, 63, 0.16);
            border-radius: 0.55rem;
            background: rgba(255, 255, 255, 0.02);
            display: flex;
            flex-direction: column;
            justify-content: center;
            overflow: hidden;
        }
        .financial-total-label {
            min-height: 2.3em;
            color: rgba(49, 51, 63, 0.78);
            font-size: 0.82rem;
            line-height: 1.15;
        }
        .financial-total-value {
            margin-top: 0.2rem;
            color: rgb(49, 51, 63);
            font-size: clamp(0.82rem, 1.35vw, 1.35rem);
            font-weight: 600;
            line-height: 1.25;
            white-space: nowrap;
            font-variant-numeric: tabular-nums;
        }
        .financial-total-delta {
            margin-top: 0.25rem;
            color: rgb(9, 131, 90);
            font-size: 0.78rem;
            line-height: 1.15;
        }
        .grant-summary-card {
            min-height: 260px;
            margin-bottom: 1rem;
            padding: 1rem 1.1rem;
            border: 1px solid rgba(49, 51, 63, 0.16);
            border-left: 5px solid #4C78A8;
            border-radius: 0.65rem;
            background: rgba(76, 120, 168, 0.05);
        }
        .grant-summary-title {
            color: rgb(49, 51, 63);
            font-size: 1.08rem;
            font-weight: 700;
            line-height: 1.25;
        }
        .grant-summary-funder {
            margin-top: 0.2rem;
            color: rgba(49, 51, 63, 0.72);
            font-size: 0.82rem;
        }
        .grant-purpose-label {
            margin-top: 0.85rem;
            color: #4C78A8;
            font-size: 0.76rem;
            font-weight: 700;
            letter-spacing: 0.04em;
            text-transform: uppercase;
        }
        .grant-purpose-text {
            min-height: 4.2em;
            margin-top: 0.2rem;
            color: rgb(49, 51, 63);
            font-size: 0.9rem;
            line-height: 1.4;
        }
        .grant-amount-grid {
            display: grid;
            grid-template-columns: repeat(3, minmax(0, 1fr));
            gap: 0.55rem;
            margin-top: 0.9rem;
        }
        .grant-amount-grid div {
            padding-top: 0.55rem;
            border-top: 1px solid rgba(49, 51, 63, 0.12);
        }
        .grant-amount-grid span,
        .grant-amount-grid strong {
            display: block;
        }
        .grant-amount-grid span {
            min-height: 2.4em;
            color: rgba(49, 51, 63, 0.7);
            font-size: 0.7rem;
            line-height: 1.2;
        }
        .grant-amount-grid strong {
            margin-top: 0.25rem;
            color: rgb(49, 51, 63);
            font-size: 0.86rem;
            line-height: 1.2;
            overflow-wrap: anywhere;
        }
        @media (max-width: 900px) {
            .financial-total-card {
                min-height: 100px;
            }
            .financial-total-value {
                font-size: 1rem;
            }
            .grant-amount-grid {
                grid-template-columns: 1fr;
            }
            .grant-purpose-text,
            .grant-amount-grid span {
                min-height: 0;
            }
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

    if unlock_financial_tab():
        try:
            financial_wb = load_financial_workbook_from_dropbox()
            financial_data = financial_dashboard_data(
                get_sheet(financial_wb, "Financials & Shipments"),
                get_sheet(financial_wb, "Grants"),
            )
        except Exception as e:
            st.error(f"Financial workbook could not be loaded: {e}")
        else:
            currency = st.radio(
                "Currency",
                ["GHS", "USD"],
                horizontal=True,
                key="financial_currency"
            )

            st.caption(
                "Financial statements use the selected currency. Grant values "
                "are reported in EUR. Shipment prices remain in the units reported."
            )

            overview_view, profitability_view, shipments_view, grants_view = st.tabs(
                ["Overview", "Profitability", "Shipments", "Grants"]
            )

            years = financial_data["years"]
            latest_year = max(years)
            previous_year = sorted(years)[-2] if len(years) > 1 else None

            def metric_value(year, metric):
                return financial_data["financials"].get(
                    year, {}
                ).get(currency, {}).get(metric)

            with overview_view:
                latest = financial_data["financials"][latest_year][currency]
                previous = (
                    financial_data["financials"].get(previous_year, {}).get(currency, {})
                    if previous_year is not None
                    else {}
                )

                revenue_change = percentage_change(
                    latest.get("Total Revenue"),
                    previous.get("Total Revenue")
                )
                gross_margin_change = (
                    latest.get("Gross Margin") - previous.get("Gross Margin")
                    if isinstance(latest.get("Gross Margin"), (int, float))
                    and isinstance(previous.get("Gross Margin"), (int, float))
                    else None
                )
                net_margin_change = (
                    latest.get("Net Percentage") - previous.get("Net Percentage")
                    if isinstance(latest.get("Net Percentage"), (int, float))
                    and isinstance(previous.get("Net Percentage"), (int, float))
                    else None
                )

                kpi1, kpi2, kpi3, kpi4, kpi5 = st.columns(5)

                with kpi1:
                    render_financial_total(
                        f"Total Revenue ({latest_year})",
                        format_financial_value(latest.get("Total Revenue"), currency),
                        f"{revenue_change:.1%} vs {previous_year}"
                        if revenue_change is not None else None
                    )
                with kpi2:
                    render_financial_total(
                        f"Gross Profit ({latest_year})",
                        format_financial_value(latest.get("Gross Profit"), currency)
                    )
                with kpi3:
                    render_financial_total(
                        f"Net Profit ({latest_year})",
                        format_financial_value(latest.get("Net Profit"), currency)
                    )
                with kpi4:
                    render_financial_total(
                        "Gross Margin",
                        format_percentage(latest.get("Gross Margin")),
                        f"{gross_margin_change * 100:.1f} pts vs {previous_year}"
                        if gross_margin_change is not None else None
                    )
                with kpi5:
                    render_financial_total(
                        "Net Margin",
                        format_percentage(latest.get("Net Percentage")),
                        f"{net_margin_change * 100:.1f} pts vs {previous_year}"
                        if net_margin_change is not None else None
                    )

                trend_rows = []
                for year in years:
                    values = financial_data["financials"][year][currency]
                    trend_rows.append({
                        "Year": str(year),
                        "Total Revenue": values.get("Total Revenue"),
                        "Gross Profit": values.get("Gross Profit"),
                        "Net Profit": values.get("Net Profit"),
                        "Gross Margin (%)": (
                            values.get("Gross Margin") * 100
                            if isinstance(values.get("Gross Margin"), (int, float))
                            else None
                        ),
                        "Net Margin (%)": (
                            values.get("Net Percentage") * 100
                            if isinstance(values.get("Net Percentage"), (int, float))
                            else None
                        ),
                    })

                trend_df = pd.DataFrame(trend_rows).set_index("Year")
                chart_left, chart_right = st.columns(2)

                with chart_left:
                    st.subheader(f"Profit Trend ({currency})")
                    profit_series_order = [
                        "Total Revenue",
                        "Gross Profit",
                        "Net Profit",
                    ]
                    profit_chart_df = (
                        trend_df[profit_series_order]
                        .reset_index()
                        .melt(
                            id_vars="Year",
                            var_name="Metric",
                            value_name="Amount",
                        )
                    )
                    profit_chart = (
                        alt.Chart(profit_chart_df)
                        .mark_line(point=True)
                        .encode(
                            x=alt.X("Year:O", title="Year", sort=[str(y) for y in years]),
                            y=alt.Y("Amount:Q", title=currency),
                            color=alt.Color(
                                "Metric:N",
                                title=None,
                                sort=profit_series_order,
                                scale=alt.Scale(
                                    domain=profit_series_order,
                                    range=["#4C78A8", "#54A24B", "#E45756"],
                                ),
                            ),
                            tooltip=[
                                alt.Tooltip("Year:O", title="Year"),
                                alt.Tooltip("Metric:N", title="Metric"),
                                alt.Tooltip("Amount:Q", title=currency, format=",.0f"),
                            ],
                        )
                        .properties(height=350)
                    )
                    st.altair_chart(
                        profit_chart,
                        use_container_width=True,
                    )

                with chart_right:
                    st.subheader("Margin Trend (%)")
                    st.line_chart(
                        trend_df[["Gross Margin (%)", "Net Margin (%)"]],
                        use_container_width=True
                    )

                with st.expander("Exchange rates used"):
                    rate_rows = [
                        {
                            "Year": year,
                            "GHS per USD": financial_data["exchange_rates"].get(year),
                        }
                        for year in years
                    ]
                    st.dataframe(
                        pd.DataFrame(rate_rows),
                        use_container_width=True,
                        hide_index=True
                    )

            with profitability_view:
                profitability_rows = []

                for year in years:
                    values = financial_data["financials"][year][currency]
                    profitability_rows.append({
                        "Year": str(year),
                        "Total Revenue": values.get("Total Revenue"),
                        "Cost of Goods Sold": values.get("Cost of Goods Sold"),
                        "Gross Profit": values.get("Gross Profit"),
                        "Net Profit": values.get("Net Profit"),
                        "Gross Margin (%)": (
                            values.get("Gross Margin") * 100
                            if isinstance(values.get("Gross Margin"), (int, float))
                            else None
                        ),
                        "Net Margin (%)": (
                            values.get("Net Percentage") * 100
                            if isinstance(values.get("Net Percentage"), (int, float))
                            else None
                        ),
                    })

                profitability_df = pd.DataFrame(profitability_rows).set_index("Year")

                st.subheader(f"Revenue and Profitability ({currency})")
                profitability_series_order = [
                    "Total Revenue",
                    "Cost of Goods Sold",
                    "Gross Profit",
                    "Net Profit",
                ]
                profitability_chart_df = (
                    profitability_df[profitability_series_order]
                    .reset_index()
                    .melt(
                        id_vars="Year",
                        var_name="Metric",
                        value_name="Amount",
                    )
                )
                profitability_chart = (
                    alt.Chart(profitability_chart_df)
                    .mark_bar()
                    .encode(
                        x=alt.X("Year:O", title="Year", sort=[str(y) for y in years]),
                        y=alt.Y("Amount:Q", title=currency),
                        color=alt.Color(
                            "Metric:N",
                            title=None,
                            sort=profitability_series_order,
                            scale=alt.Scale(
                                domain=profitability_series_order,
                                range=[
                                    "#4C78A8",
                                    "#F58518",
                                    "#54A24B",
                                    "#E45756",
                                ],
                            ),
                        ),
                        xOffset=alt.XOffset(
                            "Metric:N",
                            sort=profitability_series_order,
                        ),
                        tooltip=[
                            alt.Tooltip("Year:O", title="Year"),
                            alt.Tooltip("Metric:N", title="Metric"),
                            alt.Tooltip("Amount:Q", title=currency, format=",.0f"),
                        ],
                    )
                    .properties(height=400)
                )
                st.altair_chart(
                    profitability_chart,
                    use_container_width=True,
                )

                st.subheader("Annual Financial Summary")
                st.dataframe(
                    profitability_df.reset_index(),
                    use_container_width=True,
                    hide_index=True,
                    column_config={
                        "Total Revenue": st.column_config.NumberColumn(format="%,.0f"),
                        "Cost of Goods Sold": st.column_config.NumberColumn(format="%,.0f"),
                        "Gross Profit": st.column_config.NumberColumn(format="%,.0f"),
                        "Net Profit": st.column_config.NumberColumn(format="%,.0f"),
                        "Gross Margin (%)": st.column_config.NumberColumn(format="%.1f%%"),
                        "Net Margin (%)": st.column_config.NumberColumn(format="%.1f%%"),
                    }
                )

            with shipments_view:
                shipment_selection = st.selectbox(
                    "Shipment Year",
                    ["All Years"]
                    + sorted(financial_data["shipments"].keys(), reverse=True),
                    key="financial_shipment_year"
                )

                def shipment_summary(frame):
                    total_kg = frame["Total KG"].dropna().sum()
                    containers = frame["Containers Shipped"].dropna().sum()

                    def weighted_average(value_column):
                        weighted_rows = frame[
                            [value_column, "Total KG"]
                        ].dropna()
                        weighted_kg = weighted_rows["Total KG"].sum()
                        if not weighted_kg:
                            return None
                        return (
                            weighted_rows[value_column]
                            * weighted_rows["Total KG"]
                        ).sum() / weighted_kg

                    weighted_price = weighted_average("Cost per KG")
                    weighted_ftp = weighted_average("Fair Trade Premium")
                    return total_kg, containers, weighted_price, weighted_ftp

                if shipment_selection == "All Years":
                    annual_shipment_rows = []
                    all_shipment_frames = []

                    for year in sorted(financial_data["shipments"].keys()):
                        year_df = pd.DataFrame(
                            financial_data["shipments"].get(year, [])
                        )
                        if year_df.empty:
                            continue

                        year_df["Year"] = str(year)
                        all_shipment_frames.append(year_df)

                        year_kg, year_containers, year_price, year_ftp = (
                            shipment_summary(year_df)
                        )
                        annual_shipment_rows.append({
                            "Year": str(year),
                            "Total KG": year_kg,
                            "Containers Shipped": year_containers,
                            "Weighted Avg. Price per KG": year_price,
                            "Weighted Avg. FTP per KG": year_ftp,
                        })

                    if not annual_shipment_rows:
                        st.info("No shipment data is available.")
                    else:
                        annual_shipments_df = pd.DataFrame(annual_shipment_rows)
                        all_shipments_df = pd.concat(
                            all_shipment_frames,
                            ignore_index=True,
                        )
                        total_kg, containers, weighted_price, weighted_ftp = (
                            shipment_summary(all_shipments_df)
                        )

                        ship1, ship2, ship3, ship4 = st.columns(4)
                        with ship1:
                            render_financial_total(
                                "Total KG — All Years",
                                format_financial_value(total_kg)
                            )
                        with ship2:
                            render_financial_total(
                                "Containers — All Years",
                                format_financial_value(containers)
                            )
                        with ship3:
                            render_financial_total(
                                "Weighted Avg. Price per KG",
                                format_financial_value(weighted_price, decimals=2)
                            )
                        with ship4:
                            render_financial_total(
                                "Weighted Avg. FTP per KG",
                                format_financial_value(weighted_ftp, decimals=2)
                            )

                        trend_left, trend_right = st.columns(2)
                        with trend_left:
                            st.subheader("Total KG Trend")
                            st.line_chart(
                                annual_shipments_df.set_index("Year")[["Total KG"]],
                                use_container_width=True,
                            )
                        with trend_right:
                            st.subheader("Containers Shipped Trend")
                            st.line_chart(
                                annual_shipments_df.set_index("Year")[
                                    ["Containers Shipped"]
                                ],
                                use_container_width=True,
                            )

                        st.subheader("Price and Fair Trade Premium Trend")
                        pricing_order = [
                            "Weighted Avg. Price per KG",
                            "Weighted Avg. FTP per KG",
                        ]
                        pricing_chart_df = annual_shipments_df[
                            ["Year"] + pricing_order
                        ].melt(
                            id_vars="Year",
                            var_name="Measure",
                            value_name="Amount per KG",
                        )
                        pricing_chart = (
                            alt.Chart(pricing_chart_df)
                            .mark_line(point=True)
                            .encode(
                                x=alt.X("Year:O", title="Year"),
                                y=alt.Y("Amount per KG:Q", title="Amount per KG"),
                                color=alt.Color(
                                    "Measure:N",
                                    title=None,
                                    sort=pricing_order,
                                    scale=alt.Scale(
                                        domain=pricing_order,
                                        range=["#4C78A8", "#F2CF5B"],
                                    ),
                                ),
                                tooltip=[
                                    alt.Tooltip("Year:O", title="Year"),
                                    alt.Tooltip("Measure:N", title="Measure"),
                                    alt.Tooltip(
                                        "Amount per KG:Q",
                                        title="Amount per KG",
                                        format=",.2f",
                                    ),
                                ],
                            )
                            .properties(height=350)
                        )
                        st.altair_chart(
                            pricing_chart,
                            use_container_width=True,
                        )

                        customer_trend_df = (
                            all_shipments_df.groupby(
                                ["Year", "Customer"],
                                as_index=False,
                            )["Total KG"]
                            .sum()
                        )
                        st.subheader("Total KG by Customer and Year")
                        customer_chart = (
                            alt.Chart(customer_trend_df)
                            .mark_bar()
                            .encode(
                                x=alt.X("Year:O", title="Year"),
                                y=alt.Y("Total KG:Q", title="Total KG"),
                                color=alt.Color("Customer:N", title="Customer"),
                                xOffset=alt.XOffset("Customer:N"),
                                tooltip=[
                                    alt.Tooltip("Year:O", title="Year"),
                                    alt.Tooltip("Customer:N", title="Customer"),
                                    alt.Tooltip(
                                        "Total KG:Q",
                                        title="Total KG",
                                        format=",.0f",
                                    ),
                                ],
                            )
                            .properties(height=400)
                        )
                        st.altair_chart(
                            customer_chart,
                            use_container_width=True,
                        )

                        st.subheader("Annual Shipment Summary")
                        st.dataframe(
                            annual_shipments_df,
                            use_container_width=True,
                            hide_index=True,
                            column_config={
                                "Total KG": st.column_config.NumberColumn(
                                    format="%,.0f"
                                ),
                                "Containers Shipped": st.column_config.NumberColumn(
                                    format="%,.0f"
                                ),
                                "Weighted Avg. Price per KG": (
                                    st.column_config.NumberColumn(format="%.2f")
                                ),
                                "Weighted Avg. FTP per KG": (
                                    st.column_config.NumberColumn(format="%.2f")
                                ),
                            },
                        )

                else:
                    shipment_year = shipment_selection
                    shipment_df = pd.DataFrame(
                        financial_data["shipments"].get(shipment_year, [])
                    )

                    if shipment_df.empty:
                        st.info("No shipment data is available for this year.")
                    else:
                        total_kg, containers, weighted_price, weighted_ftp = (
                            shipment_summary(shipment_df)
                        )

                        ship1, ship2, ship3, ship4 = st.columns(4)
                        with ship1:
                            render_financial_total(
                                "Total KG", format_financial_value(total_kg)
                            )
                        with ship2:
                            render_financial_total(
                                "Containers Shipped",
                                format_financial_value(containers)
                            )
                        with ship3:
                            render_financial_total(
                                "Weighted Avg. Price per KG",
                                format_financial_value(weighted_price, decimals=2)
                            )
                        with ship4:
                            render_financial_total(
                                "Weighted Avg. FTP per KG",
                                format_financial_value(weighted_ftp, decimals=2)
                            )

                        shipment_chart_df = shipment_df.set_index("Customer")
                        shipment_left, shipment_right = st.columns(2)

                        with shipment_left:
                            st.subheader("Total KG by Customer")
                            st.bar_chart(
                                shipment_chart_df[["Total KG"]],
                                use_container_width=True
                            )

                        with shipment_right:
                            st.subheader("Containers Shipped by Customer")
                            st.bar_chart(
                                shipment_chart_df[["Containers Shipped"]],
                                use_container_width=True
                            )

                        st.subheader("Shipment Detail")
                        st.dataframe(
                            shipment_df,
                            use_container_width=True,
                            hide_index=True,
                            column_config={
                                "Cost per KG": st.column_config.NumberColumn(
                                    format="%.2f"
                                ),
                                "Fair Trade Premium": st.column_config.NumberColumn(
                                    format="%.2f"
                                ),
                                "Containers Shipped": st.column_config.NumberColumn(
                                    format="%.0f"
                                ),
                                "Containers on Order": st.column_config.NumberColumn(
                                    format="%.0f"
                                ),
                                "Total KG": st.column_config.NumberColumn(
                                    format="%,.0f"
                                ),
                            }
                        )

                        shipment_notes = financial_data["shipment_notes"].get(
                            shipment_year, []
                        )
                        if shipment_notes:
                            st.caption(" ".join(shipment_notes))

            with grants_view:
                all_grants = financial_data["grants"]

                if not all_grants:
                    st.info(
                        "No grant records were found in the Grants worksheet. "
                        "Check that the sheet includes headers for Purpose, funder "
                        "contribution, and Serendipalm contribution."
                    )
                else:
                    grant_names = list(dict.fromkeys(
                        grant["Grant"] for grant in all_grants
                    ))
                    grant_selection = st.selectbox(
                        "Grant View",
                        ["All Grants"] + grant_names,
                        key="financial_grant_view",
                    )

                    selected_grants = (
                        all_grants
                        if grant_selection == "All Grants"
                        else [
                            grant for grant in all_grants
                            if grant["Grant"] == grant_selection
                        ]
                    )

                    available_grant_currencies = sorted({
                        grant.get("Currency") or "EUR"
                        for grant in selected_grants
                    })
                    if len(available_grant_currencies) > 1:
                        grant_currency = st.selectbox(
                            "Grant Currency",
                            available_grant_currencies,
                            key="financial_grant_currency",
                        )
                        selected_grants = [
                            grant for grant in selected_grants
                            if (grant.get("Currency") or "EUR") == grant_currency
                        ]
                    else:
                        grant_currency = available_grant_currencies[0]

                    grant_rows = []
                    for grant in selected_grants:
                        grant_rows.append({
                            "Grant": grant["Grant"],
                            "Funder": grant["Funder"],
                            "Purpose": grant["Purpose"],
                            "Year": grant.get("Year"),
                            "Grant Funding from Funder": grant.get(
                                "Funder Contribution"
                            ),
                            "Matching Funds by Serendipalm": grant.get(
                                "Serendipalm Contribution"
                            ),
                            "Total Project Value": grant.get(
                                "Total Project Value"
                            ),
                            "Currency": grant.get("Currency") or "EUR",
                        })

                    grants_df = pd.DataFrame(grant_rows)
                    total_funder = grants_df["Grant Funding from Funder"].sum()
                    total_serendipalm = grants_df[
                        "Matching Funds by Serendipalm"
                    ].sum()
                    total_project_value = grants_df["Total Project Value"].sum()

                    grant1, grant2, grant3 = st.columns(3)
                    with grant1:
                        render_financial_total(
                            "Total Grant Funding from Funders",
                            format_financial_value(total_funder, grant_currency)
                        )
                    with grant2:
                        render_financial_total(
                            "Total Matching Funds by Serendipalm",
                            format_financial_value(
                                total_serendipalm, grant_currency
                            )
                        )
                    with grant3:
                        render_financial_total(
                            "Total Project Value",
                            format_financial_value(
                                total_project_value, grant_currency
                            )
                        )

                    contribution_order = [
                        "Grant Funding from Funder",
                        "Matching Funds by Serendipalm",
                    ]
                    annual_contributions_df = (
                        grants_df.groupby(
                            ["Funder", "Year"],
                            as_index=False,
                            dropna=False,
                        )[
                            contribution_order + ["Total Project Value"]
                        ]
                        .sum()
                        .sort_values(
                            ["Funder", "Year"],
                            na_position="last",
                        )
                    )

                    st.subheader("Annual Contributions by Funder")
                    st.dataframe(
                        annual_contributions_df,
                        use_container_width=True,
                        hide_index=True,
                        column_config={
                            "Grant Funding from Funder": (
                                st.column_config.NumberColumn(format="%,.0f")
                            ),
                            "Matching Funds by Serendipalm": (
                                st.column_config.NumberColumn(format="%,.0f")
                            ),
                            "Total Project Value": st.column_config.NumberColumn(
                                format="%,.0f"
                            ),
                        },
                    )

                    contribution_chart_df = (
                        annual_contributions_df.sort_values(
                            ["Year", "Funder"],
                            na_position="last",
                        )[
                            ["Funder", "Year"] + contribution_order
                        ]
                        .melt(
                            id_vars=["Funder", "Year"],
                            var_name="Contribution",
                            value_name="Amount",
                        )
                    )
                    contribution_chart_df["Year and Funder"] = (
                        contribution_chart_df["Year"].fillna("Year not specified")
                        .astype(str)
                        + " · "
                        + contribution_chart_df["Funder"]
                    )
                    year_funder_order = list(dict.fromkeys(
                        contribution_chart_df["Year and Funder"].tolist()
                    ))
                    st.subheader(
                        f"Annual Grant and Matching Funds ({grant_currency})"
                    )
                    contribution_chart = (
                        alt.Chart(contribution_chart_df)
                        .mark_bar()
                        .encode(
                            x=alt.X(
                                "Year and Funder:N",
                                title="Year · Funder",
                                sort=year_funder_order,
                                axis=alt.Axis(labelAngle=-35),
                            ),
                            y=alt.Y("Amount:Q", title=grant_currency),
                            color=alt.Color(
                                "Contribution:N",
                                title=None,
                                sort=contribution_order,
                                scale=alt.Scale(
                                    domain=contribution_order,
                                    range=["#4C78A8", "#54A24B"],
                                ),
                            ),
                            xOffset=alt.XOffset(
                                "Contribution:N",
                                sort=contribution_order,
                            ),
                            tooltip=[
                                alt.Tooltip("Funder:N", title="Funder"),
                                alt.Tooltip("Year:O", title="Year"),
                                alt.Tooltip(
                                    "Contribution:N", title="Contribution"
                                ),
                                alt.Tooltip(
                                    "Amount:Q",
                                    title=grant_currency,
                                    format=",.0f",
                                ),
                            ],
                        )
                        .properties(height=420)
                    )
                    st.altair_chart(
                        contribution_chart,
                        use_container_width=True,
                    )

                    st.subheader("Grant Summaries")
                    summary_columns = st.columns(2)
                    for index, grant in enumerate(selected_grants):
                        with summary_columns[index % 2]:
                            render_grant_summary_box(grant)

                    st.caption(
                        "Grant data is pulled from the Grants worksheet. "
                        "Amounts are shown in the source currency entered there."
                    )

            render_financial_lock_control()

# ======================================================
# PLASTICS
# ======================================================

with plastics_tab:

    st.header("♻️ Plastics")

    st.info("Plastic recycling data will appear here.")
