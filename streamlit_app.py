from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import streamlit as st
from openpyxl import load_workbook

EXCEL_FILE = Path(__file__).resolve().parent / "Hospital_Data.xlsx"
SHEET_NAME = "Emergency"
RELATIONS = ["Father", "Mother", "Brother", "Sister", "Husband", "Wife",
             "Son", "Daughter", "Friend", "Other"]

st.set_page_config(page_title="Hospital Emergency System", page_icon="🏥",
                   layout="wide")
st.title("Hospital Emergency Management System")
st.caption("Classroom demo. Enter made-up data only.")

now = datetime.now(ZoneInfo("Asia/Kolkata"))  # hosting servers use UTC

with st.form("register", clear_on_submit=False):
    left, right = st.columns(2)
    patient = left.text_input("Patient name")
    helper = right.text_input("Helper name")
    helper_contact = left.text_input("Helper contact", max_chars=10)
    patient_contact = right.text_input("Patient contact", max_chars=10)
    relation = left.selectbox("Helper relation", RELATIONS, index=None)
    date = right.text_input("Admission date (DD-MM-YYYY)",
                            value=now.strftime("%d-%m-%Y"))
    time = left.text_input("Admission time (HH:MM)",
                           value=now.strftime("%H:%M"))
    submitted = st.form_submit_button("Register patient", type="primary")


def check(values):
    if not all(values):
        return "Please fill in every field."
    for number in (helper_contact, patient_contact):
        if not (number.isdigit() and len(number) == 10):
            return "Contact numbers must contain 10 digits."
    if patient.startswith("=") or helper.startswith("="):
        return "Names cannot start with '='."
    try:
        datetime.strptime(date, "%d-%m-%Y")
        datetime.strptime(time, "%H:%M")
    except ValueError:
        return "Use DD-MM-YYYY for the date and HH:MM for the time."
    return None


workbook = load_workbook(EXCEL_FILE)
sheet = workbook[SHEET_NAME]

if submitted:
    row = [patient.strip(), helper.strip(), helper_contact, patient_contact,
           relation, date, time]
    error = check(row)
    if error:
        st.error(error)
    else:
        serials = [r[0] for r in sheet.iter_rows(min_row=2, values_only=True)
                   if isinstance(r[0], int)]
        serial = max(serials, default=0) + 1
        sheet.append([serial, *row])
        workbook.save(EXCEL_FILE)
        st.success(f"Patient registered. Serial number: {serial}")

st.subheader("Registered patients")
try:
    admin_password = st.secrets["admin_password"]
except (KeyError, FileNotFoundError):
    admin_password = None

entered = st.text_input("Staff password", type="password")
if admin_password and entered == admin_password:
    headers = [c.value for c in sheet[1]]
    records = [dict(zip(headers, ["" if v is None else str(v) for v in r]))
               for r in sheet.iter_rows(min_row=2, values_only=True) if any(r)]
    search = st.text_input("Search records").casefold()
    records = [r for r in records
               if search in " ".join(r.values()).casefold()]
    if records:
        st.dataframe(records, hide_index=True)
    else:
        st.info("No records found.")
else:
    st.info("Enter the staff password to view records.")
