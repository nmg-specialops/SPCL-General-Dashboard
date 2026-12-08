import requests
import dropbox
from io import BytesIO
from openpyxl import load_workbook
import streamlit as st


# =====================================================
# DROPBOX WORKBOOKS
# =====================================================

MASTER_DROPBOX_URL = (
    "https://www.dropbox.com/scl/fi/"
    "pm80k4kjyzqz8yez7sffu/"
    "SPCL_DataCollection-MasterSheet_forDASHBOARD.xlsx"
    "?rlkey=3zehft3tkllkl789hdptna4f3"
    "&st=phue6k1f"
    "&dl=1"
)

SOCIAL_DROPBOX_URL = (
    "https://www.dropbox.com/scl/fi/"
    "a2myfdhttdaxwlbvtm469/"
    "SPCL_SocialData_Input.xlsx"
    "?rlkey=v94zr4qcm4f93lg9coc6r9kbp"
    "&st=w3y8l7wf"
    "&dl=1"
)

def _load_workbook_from_url(url):
    response = requests.get(url, timeout=60)
    response.raise_for_status()

    return load_workbook(
        BytesIO(response.content),
        data_only=True
    )


@st.cache_data(show_spinner=False)
def load_workbook_from_dropbox():
    """Load the main workbook used by the Agriculture tab."""
    return _load_workbook_from_url(MASTER_DROPBOX_URL)


@st.cache_data(show_spinner=False)
def load_social_workbook_from_dropbox():
    """Load the separate workbook used by the Social tab."""
    return _load_workbook_from_url(SOCIAL_DROPBOX_URL)


@st.cache_data(show_spinner=False)
def load_financial_workbook_from_dropbox():
    """Load the Financial workbook through authenticated Dropbox API access."""
    try:
        config = st.secrets["dropbox"]
        app_key = str(config["app_key"])
        app_secret = str(config["app_secret"])
        refresh_token = str(config["refresh_token"])
        financial_path = str(config["financial_path"])
    except (KeyError, FileNotFoundError) as exc:
        raise RuntimeError(
            "Dropbox authentication is not fully configured in Streamlit secrets."
        ) from exc

    if not all([app_key, app_secret, refresh_token, financial_path]):
        raise RuntimeError(
            "Dropbox authentication contains an empty value in Streamlit secrets."
        )

    if not financial_path.startswith("/"):
        financial_path = f"/{financial_path}"

    client = dropbox.Dropbox(
        oauth2_refresh_token=refresh_token,
        app_key=app_key,
        app_secret=app_secret,
        timeout=60,
    )

    _, response = client.files_download(financial_path)

    try:
        workbook_bytes = response.content
    finally:
        response.close()

    return load_workbook(
        BytesIO(workbook_bytes),
        data_only=True
    )


# =====================================================
# SHEET
# =====================================================

def get_sheet(workbook, sheet_name):
    return workbook[sheet_name]
