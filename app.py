"""Test Equity OS - Order Processing Specialist (E-Commerce Specialist) report updater - Streamlit app.

Daily use: upload the latest master report + each person's EOD -> download the updated master.
"""
import datetime as dt
import hashlib

import pandas as pd
import streamlit as st

import config
import op_updater as O

st.set_page_config(page_title="Order Processing Specialist report", page_icon="🛒", layout="wide")


def password_ok() -> bool:
    """Optional password: add APP_PASSWORD to the app's Secrets to switch it on."""
    try:
        secret = st.secrets.get("APP_PASSWORD")
    except Exception:  # noqa: BLE001  (no secrets file locally)
        secret = None
    if not secret or st.session_state.get("authed"):
        return True
    pw = st.text_input("Password", type="password")
    if pw and pw == secret:
        st.session_state["authed"] = True
        st.rerun()
    elif pw:
        st.error("Wrong password.")
    return False


@st.cache_data(show_spinner="Checking the master report...")
def master_facts(master: bytes):
    O.check_master(master)
    return O.master_report_date(master)


@st.cache_data(show_spinner="Checking the master report for this date...")
def master_rows_on(master: bytes, serial: int) -> int:
    return O.rows_already_present(master, O.serial_to_date(serial))


@st.cache_data(show_spinner=False)
def parse(data: bytes, name: str):
    return O.parse_eod(data, name)


st.title("🛒 Test Equity OS - Order Processing Specialist report")
st.caption("Upload the latest master report and each person's EOD. The app adds the rows to the master and gives you "
           "the updated workbook - charts, formulas and formatting untouched.")
if not password_ok():
    st.stop()

st.subheader("1. Master report")
master_file = st.file_uploader("Latest 'Test Equity - OS - Order Processing Specialist (E-Commerce Specialist)' workbook (.xlsx)",
                               type=["xlsx"], key="master")
st.subheader("2. EOD files")
eod_files = st.file_uploader("EOD workbooks - one per person (the PDF-orders EOD and the standard EOD are both fine)",
                             type=["xlsx"], accept_multiple_files=True, key="eods")
if not master_file or not eod_files:
    st.info("Upload the master report and at least one EOD file to continue.")
    st.stop()

try:
    last_date = master_facts(master_file.getvalue())
except ValueError as e:
    st.error(str(e))
    st.stop()

parsed = [parse(f.getvalue(), f.name) for f in eod_files]
for e in [p for p in parsed if p.errors]:
    st.error(f"**{e.filename}**: " + " ".join(e.errors))
parsed = [p for p in parsed if not p.errors]
if not parsed:
    st.stop()

people = []
for i, p in enumerate(parsed):
    idx = config.AGENTS.index(p.agent) if p.agent in config.AGENTS else None
    people.append(st.selectbox(f"Who sent **{p.filename}**?", config.AGENTS, index=idx, key=f"who{i}",
                               placeholder="Choose the person"))
if any(w is None for w in people):
    st.info("Choose the person for every file to continue.")
    st.stop()
if len(set(people)) < len(people):
    st.warning("Two files are assigned to the same person - check you did not upload the same EOD twice.")

st.subheader("3. Report date")
default = O.next_working_day(last_date) if last_date else dt.date.today()
report_date = st.date_input("Date to report", value=default, format="MM/DD/YYYY")
st.caption("The EOD files have no date, so every row gets this date. "
           + (f"The master you uploaded is currently set to **{last_date:%d-%b-%Y}**. " if last_date else "")
           + f"Week label: **{O.week_label(report_date)}**.")
serial = O.to_serial(report_date)
already = master_rows_on(master_file.getvalue(), serial)

st.dataframe(pd.DataFrame([{"Person": w, "File": p.filename, "Layout": p.layout, "Rows to add": len(p.rows)}
                           for p, w in zip(parsed, people)]), hide_index=True, use_container_width=True)
for p in parsed:
    for w_ in p.warnings:
        st.warning(f"**{p.filename}**: {w_}")

allow = True
if already:
    st.error(f"The master already has **{already} rows** dated {report_date:%d-%b-%Y}. "
             "Adding the EODs again would double-count them.")
    allow = st.checkbox("I understand - add them anyway")

rows = []
for p, w in zip(parsed, people):
    rows += [{**r, "Agent": w} for r in p.rows]

st.subheader("4. Preview of rows to add")
df = pd.DataFrame([{"Person": r["Agent"], "Task": r["Task"], "Contacts": r["Contacts"], "Confirmation / PO": r["Confirmation"],
                    "Order": r["Order"], "PO terms": r["Terms"], "Note": r["Note"]} for r in rows]).astype(str).replace("None", "")
st.dataframe(df.pivot_table(index="Task", columns="Person", values="Order", aggfunc="count", fill_value=0,
                            margins=True, margins_name="Total"), use_container_width=True)
with st.expander(f"Show all {len(df)} rows"):
    st.dataframe(df, hide_index=True, use_container_width=True)

st.subheader("5. Update the report")
key = hashlib.md5(master_file.getvalue()[:4096] + b"".join(f.getvalue()[:20000] for f in eod_files)
                  + str(report_date).encode() + "|".join(people).encode()).hexdigest()
if st.button("Update report", type="primary", disabled=not allow):
    with st.spinner("Updating the workbook - the Data sheet is very large, this takes up to a minute..."):
        try:
            out = O.append_rows(master_file.getvalue(), rows, report_date)
            st.session_state["result"] = (key, out, O.output_filename(master_file.name, report_date))
        except ValueError as e:
            st.session_state.pop("result", None)
            st.error(str(e))

res = st.session_state.get("result")
if res and res[0] == key:
    _, out, fname = res
    st.success(f"Added {out.rows_added} rows (sheet rows {out.first_row}-{out.last_row}) and set the report date "
               f"on '{out.month_sheet}' to {out.report_date:%d-%b-%Y}.")
    st.download_button("⬇️ Download updated report", data=out.data, file_name=fname,
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.caption("Open it in Excel: formulas recalculate automatically on opening. Viewers that do not recalculate "
               "(some previewers) may show yesterday's totals. For PDF orders, the 'Transferred / Follow-up' "
               "columns (O-Q) are not in the EOD and stay empty.")
