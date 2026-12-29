"""Data Tracker - Account Finder (Python / Streamlit version).

Install:  pip install streamlit pandas python-calamine msoffcrypto-tool
Run:      streamlit run app.py --server.address localhost --browser.gatherUsageStats false --theme.base light --theme.primaryColor "#00B464" --theme.backgroundColor "#F5F8F6" --theme.secondaryBackgroundColor "#FFFFFF" --theme.textColor "#0B1F16"
"""
import subprocess
import sys
from pathlib import Path

# "py app.py" restarts itself through Streamlit, using the .venv folder
if __name__ == "__main__" and "streamlit" not in sys.modules:
    venv = Path(__file__).resolve().with_name(".venv") / "Scripts" / "python.exe"
    sys.exit(subprocess.call([
        str(venv) if venv.exists() else sys.executable, "-m", "streamlit", "run", __file__,
        "--server.address", "localhost", "--browser.gatherUsageStats", "false",
        "--client.toolbarMode", "minimal", "--theme.base", "light",
        "--theme.primaryColor", "#00B464", "--theme.backgroundColor", "#F5F8F6",
        "--theme.secondaryBackgroundColor", "#FFFFFF", "--theme.textColor", "#0B1F16",
    ]))

import io
import re
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import msoffcrypto
import pandas as pd
import streamlit as st

MAX_RESULTS = 50

# field -> accepted header names, tried in order
COLUMNS = {
    "acct": ["ACCOUNT NUMBER", "ACCOUNTNUMBER", "ACCT", "ACCOUNT_NO", "ACCOUNTNO"],
    "name": ["NAME", "FULLNAME", "FULL_NAME", "CLIENT_NAME", "CLIENTNAME"],
    "mobile": ["MOBILE PROPER", "MOBILE", "MOBILE_NUMBER", "CONTACT_NUMBER", "PHONE"],
    "email": ["EMAIL_ADDRESS", "EMAIL"],
    "birthdate": ["BIRTH_DATE", "DATE_OF_BIRTH", "DOB"],
    "present": ["PRESENT_ADDRESS", "CURRENT_ADDRESS"],
    "permanent": ["PERMANENT_ADDRESS"],
    "nature": ["NATURE_OF_WORK", "WORK_NATURE"],
    "employer": ["EMPLOYMENT_DETAILS", "EMPLOYER", "EMPLOYMENT"],
    "ref_first": ["CONTACT_REFERENCE_FIRST_NAME", "REFERENCE_FIRST_NAME", "REF_FIRSTNAME"],
    "ref_last": ["CONTACT_REFERENCE_LAST_NAME", "REFERENCE_LAST_NAME", "REF_LASTNAME"],
    "ref_rel": ["CONTACT_REFERENCE_RELATIONSHIP", "REFERENCE_RELATIONSHIP", "REF_RELATIONSHIP"],
    "ref_mobile": ["CONTACT_REFERENCE_MOBILE_NUMBER", "REFERENCE_MOBILE", "REF_MOBILE", "REF MOBILE NUMBER"],
    "dpd": ["DPD_", "DPD", "DAYS_PAST_DUE"],
    "endo_date": ["RECEIVED DATE", "ENDO_DATE"],
    "placement": ["PLACEMENT"],
    "account_id": ["ACCOUNT_ID", "ACC_ID"],
    "approve_date": ["APPROVED_DATE", "APPROVE_DATE"],
    "total_due": ["OB adjustments", "TOTAL_AMOUNT_DUE", "OB_ADJ"],
    "principal": ["PRIN", "PRINCIPAL", "PRINCIPAL_BALANCE"],
    "fees": ["FEES DUES", "FEES_DUE", "TOTAL_FEES"],
}
DATE_FIELDS = {"birthdate", "endo_date", "approve_date"}
MONEY_FIELDS = {"total_due", "principal", "fees"}


def norm(text):
    return re.sub(r"[\s_\-]+", "", str(text).lower())


def find_column(headers, field):
    aliases = [norm(a) for a in COLUMNS[field]]
    normalized = [(h, norm(h)) for h in headers]
    for alias in aliases:
        for header, n in normalized:
            if n == alias:
                return header
    # Partial match on the first alias. The reverse direction (header inside
    # alias) is allowed only for the two required columns.
    first = aliases[0]
    for header, n in normalized:
        if n and (first in n or (field in ("acct", "name") and n in first)):
            return header
    return None


def to_text(value):
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip()


def format_date(value):
    if isinstance(value, (int, float)):
        try:
            value = datetime(1899, 12, 30) + timedelta(days=float(value))
        except (OverflowError, ValueError):
            return to_text(value)
    if isinstance(value, (datetime, date)):
        return value.strftime("%d/%m/%Y")
    text = str(value).strip()
    if m := re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{4})", text):
        return f"{m[1].zfill(2)}/{m[2].zfill(2)}/{m[3]}"
    if m := re.fullmatch(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", text):
        return f"{m[3].zfill(2)}/{m[2].zfill(2)}/{m[1]}"
    return text


def parse_number(value):
    if isinstance(value, (int, float)):
        return float(value)
    cleaned = re.sub(r"[^0-9.\-]", "", str(value))
    m = re.match(r"-?(\d+(\.\d*)?|\.\d+)", cleaned)
    return float(m[0]) if m else None


def round2(number):
    return float(Decimal(str(number)).quantize(Decimal("0.01"), ROUND_HALF_UP))


def money(number):
    return f"{round2(number):,.2f}"


def is_locked(file):
    file.seek(0)
    return msoffcrypto.OfficeFile(file).is_encrypted()


def unlock(file, password):
    """Decrypt in memory; nothing unprotected is written to disk."""
    file.seek(0)
    office = msoffcrypto.OfficeFile(file)
    if type(office).__name__ == "OOXMLFile":  # .xlsx
        office.load_key(password=password, verify_password=True)
    else:  # .xls
        office.load_key(password=password)
    output = io.BytesIO()
    office.decrypt(output)
    output.seek(0)
    return output


def load_records(file, name, progress):
    """Return (records, error_message) from the ACTIVE sheet."""
    progress(20, "Opening workbook…")
    book = pd.ExcelFile(file, engine="calamine")  # fast reader
    sheet = next((s for s in book.sheet_names if s.strip().upper() == "ACTIVE"), None)
    if sheet is None:
        return [], f'No "ACTIVE" sheet found in "{name}".'
    progress(35, "Reading the ACTIVE sheet…")
    frame = book.parse(sheet, dtype=object, na_filter=False)
    if frame.empty:
        return [], 'The "ACTIVE" sheet appears to be empty.'

    cols = {field: find_column(frame.columns, field) for field in COLUMNS}
    missing = [f'"{COLUMNS[f][0]}"' for f in ("acct", "name") if cols[f] is None]
    if missing:
        return [], f"Missing column(s): {', '.join(missing)}"

    records = []
    rows = frame.to_dict("records")
    for number, row in enumerate(rows):
        if number % 500 == 0:
            progress(60 + 40 * number // len(rows), f"Processing row {number + 1:,} of {len(rows):,}…")
        rec = {}
        for field, col in cols.items():
            raw = row[col] if col is not None else ""
            if field in DATE_FIELDS:
                rec[field] = format_date(raw)
            elif field in MONEY_FIELDS:
                number = parse_number(raw)
                rec[field] = money(number) if number is not None else to_text(raw)
                rec[f"raw_{field}"] = number
            else:
                rec[field] = to_text(raw)
        if rec["acct"]:
            rec["ref_name"] = " ".join(filter(None, [rec["ref_first"], rec["ref_last"]]))
            records.append(rec)

    error = None if records else "No valid account records found in the ACTIVE sheet."
    return records, error


def matched_fields(r, query):
    """Labels of the boxes that match the search text."""
    q = query.strip().upper()
    if not q:
        return []
    hits = [label for key, label in (("name", "Name"), ("acct", "Account Number"),
                                     ("email", "Email")) if q in r[key].upper()]
    digits = re.sub(r"\D", "", q)
    if q in r["mobile"].upper() or (
        len(digits) >= 3 and digits in re.sub(r"\D", "", r["mobile"])
    ):
        hits.append("Mobile")
    return hits


def search(records, query):
    matches = []
    for r in records:
        if matched_fields(r, query):
            matches.append(r)
    return matches


ICONS = {"Name": "👤", "Account Number": "🔢", "Mobile": "📱", "Email": "✉️"}


def box(label, value):
    """One labelled value with a copy icon."""
    prefix = "box-" if value else "empty-"
    key = prefix + re.sub(r"\W+", "-", label.lower()).strip("-")
    with st.container(key=key):
        st.caption(f"{ICONS.get(label, '')} {label}".strip())
        st.code(value or "—", language=None, wrap_lines=True)


def row(items, widths=None):
    for column, item in zip(st.columns(widths or len(items)), items):
        with column:
            box(*item)


def section(title):
    st.html(f'<div class="title">{title}</div>')


def clean_discount():
    """Accept whole numbers 1-100 only; undo anything else."""
    text = st.session_state.discount
    if text and not re.fullmatch(r"100|[1-9][0-9]?", text):
        st.session_state.discount = st.session_state.get("saved_discount", "")
    else:
        st.session_state.saved_discount = text


def show_record(r, query):
    selectors = ",".join(
        f".st-key-box-{label.lower().replace(' ', '-')} pre" for label in matched_fields(r, query)
    )
    if selectors:
        st.html(f"<style>{selectors}{{border:2px solid #00b464!important}}</style>")
    row([("Name", r["name"]), ("Account Number", r["acct"]),
         ("Mobile", r["mobile"]), ("Email", r["email"])], [3, 2, 2, 3])
    row([("DPD", r["dpd"]), ("Birth Date", r["birthdate"]), ("Account ID", r["account_id"]),
         ("Placement", r["placement"]), ("Approve Date", r["approve_date"]),
         ("Endo Date", r["endo_date"])])

    section("Amounts")
    # Keeps the percentage when switching between records
    if "discount" not in st.session_state:
        st.session_state.discount = st.session_state.get("saved_discount", "")
    columns = st.columns(6)
    with columns[3]:
        text = st.text_input("Less Fees (%)", key="discount", placeholder="1-100",
                             max_chars=3, on_change=clean_discount,
                             live=True)  # calculates while typing
        pct = int(text or 0)
    fees, total = r["raw_fees"], r["raw_total_due"]
    adjusted = balance = ""
    if fees is not None and total is not None:
        less = round2(fees * pct / 100)
        adjusted, balance = money(less), money(total - less)
    amounts = {0: ("Total Amount Due", r["total_due"]), 1: ("Principal", r["principal"]),
               2: ("Fees Dues", r["fees"]), 4: ("Adjusted Fees", adjusted),
               5: ("Discounted Balance", balance)}
    for index, item in amounts.items():
        with columns[index]:
            box(*item)

    section("Address &amp; Work")
    row([("Permanent Address", r["permanent"]), ("Current Address", r["present"])])
    row([("Employer", r["employer"]), ("Nature of Work", r["nature"])])

    section("Reference")
    who = r["ref_name"] + (f" ({r['ref_rel']})" if r["ref_rel"] else "")
    row([("Reference Name", who), ("Reference Mobile", r["ref_mobile"])])


# Put your own logo.png next to app.py to use it as the icon
LOGO = Path(__file__).with_name("logo.png")
st.set_page_config(page_title="Data Tracker", layout="wide",
                   page_icon=str(LOGO) if LOGO.exists() else "🔍")
if LOGO.exists():
    st.logo(str(LOGO), size="large")
st.html("""<style>
@import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');
.stApp,.stApp p,.stApp h1,.stApp input,.stApp button,.stApp label,.stApp code,.stApp pre,div[role="dialog"],div[role="dialog"] :is(p,input,button,label,h2){font-family:'Plus Jakarta Sans',system-ui,sans-serif!important}
.block-container{padding:2.8rem 1rem .5rem;max-width:100%}
[data-testid="stMain"] [data-testid="stVerticalBlock"]{gap:.3rem}
[data-testid="stMain"] [data-testid="stHorizontalBlock"]{gap:.5rem}
[data-testid="stMain"] [data-testid="stCaptionContainer"]{font-size:.72rem;text-transform:uppercase;margin:0}
[data-testid="stMain"] [class*="st-key-box-"],[data-testid="stMain"] [class*="st-key-empty-"]{gap:0!important}
[class*="st-key-box-"] [data-testid="stCaptionContainer"] p,[class*="st-key-empty-"] [data-testid="stCaptionContainer"] p{margin:0;line-height:1.2}
[data-testid="stCode"],[data-testid="stCode"] pre{margin:0!important}
[class*="st-key-empty-"] button{display:none!important}
[data-testid="stCode"] pre{padding:.35rem 2rem .35rem .6rem;background:#fff;border:1px solid #dce8e1;border-radius:6px}
[data-testid="stCode"] code{font-size:clamp(.85rem,1.1vw,1.05rem);font-weight:600;color:#0b1f16}
.title{font-size:.75rem;font-weight:700;text-transform:uppercase;color:#007a47;border-bottom:1px solid #dce8e1;margin-top:.3rem}
.stApp{background:linear-gradient(180deg,#e3f9ed 0,#f5f8f6 220px)}
[data-testid="stHeader"]{background:transparent}
[data-testid="stSidebar"]{background:#fff;border-right:1px solid #dce8e1}
[data-testid="stCode"] pre{border-radius:12px!important;box-shadow:0 1px 3px rgba(11,31,22,.06)}
[data-testid="stTextInputRootElement"]{border-radius:999px;background:#fff}
[data-testid="stSidebar"] h1{color:#007a47}
button[kind="primaryFormSubmit"]{background:#00d97a!important;border:0!important;color:#0b1f16!important;border-radius:999px}
@media (max-width:640px){
[data-testid="stMain"] [data-testid="stHorizontalBlock"]{flex-flow:row wrap!important}
[data-testid="stMain"] [data-testid="stColumn"]{flex:1 1 calc(50% - .5rem)!important;width:calc(50% - .5rem)!important;min-width:calc(50% - .5rem)!important}
}
</style>""")

with st.sidebar:
    st.title("Data Tracker")
    st.caption("ACCOUNT FINDER")
    upload = st.file_uploader("Excel file (reads the ACTIVE sheet)", type=["xlsx", "xls"])

if upload is None:
    st.session_state.pop("data", None)
    st.info("Upload an .xlsx or .xls file in the sidebar to begin.")
    st.stop()

def load_with_progress(upload, password=None):
    """Unlock (if needed), read the file and show a progress bar."""
    bar = st.progress(0, "Starting…")

    def progress(percent, text):
        bar.progress(percent, f"{text} {percent}%")

    source = upload
    if password:
        progress(5, "Unlocking file…")
        try:
            source = unlock(upload, password)
        except Exception as exc:
            print(f"Unlock error: {exc!r}")
            bar.empty()
            st.error("Could not unlock the file. Check the password and try again.")
            return
    try:
        source.seek(0)
        result = load_records(source, upload.name, progress)
    except Exception as exc:
        print(f"Excel parse error: {exc!r}")
        bar.empty()
        st.error("Could not read the Excel file. It may be corrupted.")
        return
    progress(100, "Done")
    st.session_state.data = (upload.file_id, *result)
    st.rerun()  # closes the pop-up and shows the app


@st.dialog("Password required")
def password_popup(upload):
    with st.form("unlock", border=False):
        password = st.text_input("File password", type="password", key=f"pw-{upload.file_id}")
        submitted = st.form_submit_button("Unlock", type="primary")
    if submitted and password:
        load_with_progress(upload, password)


# Load once per upload, held only in this browser session
if st.session_state.get("data", (None,))[0] != upload.file_id:
    try:
        locked = is_locked(upload)
    except Exception as exc:
        print(f"Excel open error: {exc!r}")
        st.error("Could not open the file. It may be corrupted.")
        st.stop()
    if locked:
        st.info("This file is password protected.")
        st.button("Enter password")  # reopens the pop-up if it was closed
        password_popup(upload)
    else:
        load_with_progress(upload)
    st.stop()

_, records, error = st.session_state.data
if error:
    st.error(error)
    st.stop()

selected = None
with st.sidebar:
    query = st.text_input(
        "Find Account", placeholder="Account no., name, email, or mobile",
        key=f"query-{upload.file_id}", live=True,  # searches while typing
    ).strip()
    matches = search(records, query) if query else []
    total = len(matches)
    matches = matches[:MAX_RESULTS]
    if total == 1:
        st.markdown("**1 match**")
        selected = matches[0]
    elif matches:
        choice = st.radio(
            f"{total:,} matches",
            range(len(matches)),
            index=None,
            format_func=lambda i: re.sub(
                r"([\\`*_\[\]<>$~:#])", r"\\\1",
                f"{matches[i]['name']} · {matches[i]['acct']}",
            ),
            key=f"pick-{upload.file_id}-{query}",
        )
        if choice is not None:
            selected = matches[choice]

if selected:
    show_record(selected, query)
elif query and not matches:
    st.error("No record found. Try an account number, full name, or email.")
    st.text(f"Searched for: {query}")
else:
    st.info("Search for an account to view its full details here.")
