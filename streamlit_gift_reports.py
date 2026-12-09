"""Streamlit version of the CLAS gift-report workflow."""

import csv
import re
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, timedelta
from email.message import EmailMessage
from email.policy import SMTP
from html import unescape
from io import BytesIO, StringIO
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

import streamlit as st
import xlrd
from openpyxl import Workbook
from openpyxl.styles import PatternFill
from openpyxl.utils.exceptions import IllegalCharacterError

# Edit these defaults and mappings here, then replace this file in GitHub.
DEFAULT_DAYS_BACK = 30
DEFAULT_CC = "Brittany.Martin@asufoundation.org"
CONTACT_LIST = Path(__file__).with_name(
    "FY27 - Update for Unit -Dept - Center - Contact List.xls"
)
OUTLOOK_IMPORT_SCRIPT = Path(__file__).with_name("import_gift_report_drafts.py")
EXPORT_NAME = re.compile(
    r"The_College_Review_Report_\(CLAS\)_(\d{4}-\d{2}-\d{2})_\d{4}\.csv"
)
EMAIL_ADDRESS = re.compile(
    r"[A-Za-z0-9.!#$%&'*+/=?^_\x60{|}~-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}"
)

SEPARATE_DESIGNATIONS = {
    "Project Humanities Giving": "PH",
}

DEPARTMENT_ABBREVIATIONS = {
    "American Indian Studies Program": "AIS",
    "Arizona Center for Medieval and Renaissance Studies": "ACMRS",
    "ASUF Scholarship Administration": "ASUF",
    "Center Biology & Society": "CBS",
    "Center for American Institute": "CAI",
    "Center for Evolution, Medicine & Public Health": "CFEMPH",
    "Center for the Study of Religion and Conflict": "CSRC",
    "College of Liberal Arts and Sciences": "CLAS",
    "Department of Aerospace Studies": "AERO",
    "Department of English": "ENG",
    "Department of Military Science": "MILSCI",
    "Department of Psychology": "PSY",
    "Institute of Human Origins": "IHO",
    "Jewish Studies": "JS",
    "Lincoln Center for Applied Ethics": "LCAE",
    "Melikian Center": "MC",
    "Naval Science": "NAVSCI",
    "Ofc Research/Sponsored Project": "ORSP",
    "Physics": "PHY",
    "Politics and Global Studies": "SPGS",
    "Sanford School Social and Family Dynamics": "SSSAFD",
    "Sch of Civic & Econ Thought": "SCETL",
    "School of Earth and Space Exploration": "SESE",
    "School of Geographical Sciences and Urban Planning": "SGSUP",
    "School of Historical, Philosophical, and Religious Studies": "SHPRS",
    "School of Human Evolution and Social Change": "SHESC",
    "School of International Letters and Cultures": "SILC",
    "School of Life Sciences": "SOLS",
    "School of Mathematical and Statistical Sciences": "SoMSS",
    "School of Molecular Sciences": "SMS",
    "School of Transborder Studies": "STS",
    "Social Transformation": "SST",
    "The Beyond Center": "BEYOND",
    "Virginia G. Piper Center for Creative Writing": "PIPER",
}

CONTACT_UNIT_NAMES = {
    "American Indian Studies Program": "American Indian Studies",
    "Center Biology & Society": "School of Life Sciences - Center for Biology and Society",
    "Center for American Institute": "Center for American Institutions",
    "Center for Evolution, Medicine & Public Health": "School of Life Sciences - Center for Evolution and Medicine",
    "Center for Meteorite Studies": "Buseck Center for Meteorite Studies",
    "Melikian Center": "The Melikian Center",
    "Naval Science": "Department of Naval Science",
    "Physics": "Department of Physics",
    "Politics and Global Studies": "School of Politics and Global Studies",
    "Project Humanities Giving": "Project Humanities",
    "Sanford School Social and Family Dynamics": "T. Denny Sanford School of Social and Family Dynamics",
    "Sch of Civic & Econ Thought": "School of Civic and Economic Thought and Leadership",
    "Social Transformation": "School of Social Transformation",
    "The Beyond Center": "Beyond Center",
}

ENGAGEMENT_COLUMNS = [
    "Engagement Number",
    "Engagement.Gift/Pledge Date",
    "Gift/Pledge.Record type",
    "Engagement.Unit Mailing Greeting",
    "Engagement.Unit Mailing Label",
    "Primary Contact.Email",
    "First Time Donor",
]
TRANSACTION_COLUMNS = [
    "Engagement Transaction.Department",
    "Engagement Transaction.Designation Name",
    "Engagement Transaction.Designation Goal",
    "Transaction.Designation Account",
    "Engagement Transaction.Transaction Amount",
    "Engagement Transaction.Method",
]


@dataclass(frozen=True)
class ReportBatch:
    export_date: date
    date_range: str
    cc: str
    workbooks: dict[str, bytes]
    drafts: dict[str, bytes]
    unmatched_units: list[str]


def designation_account(value):
    label = unescape(re.sub(r"</?a\b[^>]*>", "", value, flags=re.IGNORECASE)).strip()
    codes = re.match(r"(G\d+)\s+(FD\d+)\b", label, flags=re.IGNORECASE)
    return " ".join(codes.groups()) if codes else label


def read_report_rows(csv_data):
    try:
        source = StringIO(csv_data.decode("utf-8-sig"), newline="")
    except UnicodeDecodeError as error:
        raise ValueError(
            "Export the Apsona report as a UTF-8 CSV and try again."
        ) from error
    rows = csv.reader(source)
    headers = next(rows, [])
    if "Engagement.Engagement Number" in headers:
        headers[headers.index("Engagement.Engagement Number")] = "Engagement Number"
    required_headers = ["Engagement.Type", *ENGAGEMENT_COLUMNS, *TRANSACTION_COLUMNS]
    if any(header not in headers for header in required_headers):
        raise ValueError(
            "This CSV is missing required columns. Export The College Review Report (CLAS) from Apsona."
        )

    receipt_type = headers.index("Engagement.Type")
    engagement = tuple(headers.index(name) for name in ENGAGEMENT_COLUMNS)
    # Apsona repeats the transaction columns for split gifts.
    transaction_columns = [
        [i for i, header in enumerate(headers) if header == name]
        for name in TRANSACTION_COLUMNS
    ]
    if len({len(columns) for columns in transaction_columns}) != 1:
        raise ValueError(
            "The CSV has incomplete transaction columns. Re-export the report from Apsona."
        )
    transactions = list(zip(*transaction_columns, strict=True))
    last_column = max(
        receipt_type, *engagement, *(max(columns) for columns in transactions)
    )
    account_column = (ENGAGEMENT_COLUMNS + TRANSACTION_COLUMNS).index(
        "Transaction.Designation Account"
    )

    reports = defaultdict(list)
    for row in rows:
        if not any(row):
            continue
        if len(row) <= last_column:
            raise ValueError(
                f"The CSV has an incomplete record on line {rows.line_num}. Re-export it from Apsona."
            )
        if row[receipt_type].strip() == "Year-End Receipt":
            continue
        for columns in transactions:
            department, designation = (row[i].strip() for i in columns[:2])
            if not department:
                continue
            separate = designation in SEPARATE_DESIGNATIONS
            name = designation if separate else department
            values = [row[i] for i in engagement + columns]
            values[account_column] = designation_account(values[account_column])
            reports[separate, name].append(values)
    return reports


def workbook_bytes(rows):
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(ENGAGEMENT_COLUMNS + TRANSACTION_COLUMNS)
    yellow = PatternFill("solid", fgColor="FFFFFF00")
    for cell in sheet[1]:
        cell.fill = yellow
        sheet.column_dimensions[cell.column_letter].width = len(cell.value) + 5

    for row_number, row in enumerate(rows, start=2):
        for column, value in enumerate(row, start=1):
            if value:
                sheet.cell(row_number, column, value).data_type = "s"
    with BytesIO() as output:
        workbook.save(output)
        return output.getvalue()


def contact_unit_name(name):
    return re.sub(r"^TCLAS\s+", "", name.strip(), flags=re.IGNORECASE)


def contact_unit_key(name):
    return " ".join(re.sub(r"[^\w\s]", "", contact_unit_name(name).casefold()).split())


def read_contacts():
    try:
        workbook = xlrd.open_workbook(file_contents=CONTACT_LIST.read_bytes())
        sheet = workbook.sheet_by_name("TCLAS Sup-Org Contacts")
        headers = [str(value).strip() for value in sheet.row_values(0)]
        unit_column = headers.index("TCLAS Dept/Center (Sup Org Name begins with)")
        email_column = headers.index("Emails")
    except FileNotFoundError as error:
        raise ValueError(
            f"Add {CONTACT_LIST.name} next to the app file in GitHub."
        ) from error
    except (OSError, ValueError, IndexError, xlrd.XLRDError) as error:
        raise ValueError(
            "The FY27 contact list could not be read. Use the original XLS workbook and headings."
        ) from error

    contacts = {}
    for row in range(1, sheet.nrows):
        unit = contact_unit_name(str(sheet.cell_value(row, unit_column)))
        email_cell = str(sheet.cell_value(row, email_column))
        addresses = [
            value.strip() for value in re.split(r"[;,\n]+", email_cell) if value.strip()
        ]
        if (
            not unit
            or not addresses
            or any(not EMAIL_ADDRESS.fullmatch(address) for address in addresses)
        ):
            continue
        key = contact_unit_key(unit)
        if key in contacts:
            raise ValueError(
                f"Multiple contact rows match {unit}. Check the FY27 contact list."
            )
        contacts[key] = (
            unit,
            tuple({address.casefold(): address for address in addresses}.values()),
        )
    return contacts


def draft_bytes(subject, addresses, cc, body, attachments):
    message = EmailMessage(policy=SMTP)
    message["X-Unsent"] = "1"
    message["To"] = ", ".join(addresses)
    if cc:
        message["Cc"] = cc
    message["Subject"] = subject
    message.set_content(body)
    for name, data in attachments.items():
        message.add_attachment(
            data,
            maintype="application",
            subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=name,
        )
    return message.as_bytes()


def build_report_batch(filename, csv_data, days_back, cc):
    export = EXPORT_NAME.fullmatch(filename)
    if not export:
        raise ValueError(
            "Keep the original Apsona filename, such as The_College_Review_Report_(CLAS)_2026-12-07_1600.csv."
        )
    try:
        export_date = date.fromisoformat(export[1])
    except ValueError as error:
        raise ValueError(
            "The CSV filename contains an invalid export date. Use the original Apsona filename."
        ) from error
    if type(days_back) is not int or not 0 <= days_back < export_date.toordinal():
        raise ValueError(
            "Days back must be a non-negative whole number within the calendar range."
        )
    cc = cc.strip()
    if cc and not EMAIL_ADDRESS.fullmatch(cc):
        raise ValueError("Enter one valid Cc email address or leave Cc blank.")

    start = export_date - timedelta(days=days_back)
    date_range = (
        f"{start:%B} {start.day}, {start.year} to "
        f"{export_date:%B} {export_date.day}, {export_date.year}"
    )
    unit_body = (
        "Attached is your unit’s report for gifts and pledges recorded in Salesforce "
        f"during the {date_range} reporting window. The gift or pledge dates shown may be earlier.\n\n"
        "If you have any questions please feel free to let me know! This is a new "
        "system for getting these reports so I want to make sure you have the "
        "information you need in these reports moving forward."
    )
    rows_by_report = read_report_rows(csv_data)
    if not rows_by_report:
        return ReportBatch(export_date, date_range, cc, {}, {}, [])
    contacts = read_contacts()
    workbooks = {}
    drafts = {}
    unmatched_units = []
    unmatched_workbooks = {}
    used_filenames = set()
    used_subjects = set()
    for (separate, name), rows in sorted(
        rows_by_report.items(), key=lambda item: item[0][1].casefold()
    ):
        abbreviations = SEPARATE_DESIGNATIONS if separate else DEPARTMENT_ABBREVIATIONS
        initials = "".join(
            word[0] for word in re.findall(r"[A-Za-z0-9]+", name)
        ).upper()
        abbreviation = abbreviations.get(name, initials)
        stem = f"Gift Report_{abbreviation}_{export_date:%m-%d-%y}"
        if stem.casefold() in used_filenames:
            raise ValueError(
                "Two reports use the same abbreviation. Update the department abbreviations in the app file."
            )
        used_filenames.add(stem.casefold())
        attachment_name = f"{stem}.xlsx"
        workbooks[attachment_name] = workbook_bytes(rows)

        contact_name = CONTACT_UNIT_NAMES.get(name, name)
        contact = contacts.get(contact_unit_key(contact_name))
        if contact is None:
            unmatched_units.append(name)
            unmatched_workbooks[attachment_name] = workbooks[attachment_name]
            continue
        unit, addresses = contact
        subject = f"{unit} Gift Report for {date_range}"
        if subject.casefold() in used_subjects:
            raise ValueError(
                f"Multiple reports map to {unit}. Check the department-to-contact mappings in the app file."
            )
        used_subjects.add(subject.casefold())
        drafts[f"{stem}.eml"] = draft_bytes(
            subject,
            addresses,
            cc,
            unit_body,
            {attachment_name: workbooks[attachment_name]},
        )

    if unmatched_workbooks:
        if not cc:
            raise ValueError(
                "Enter a Cc email address to receive the combined draft for unmatched reports."
            )
        drafts[f"Unmatched Gift Reports_{export_date:%m-%d-%y}.eml"] = draft_bytes(
            f"Unmatched Gift Reports for {date_range}",
            (cc,),
            "",
            "The attached gift reports had no matching email addresses in the FY27 contact list. "
            "Please let me know if any of these reports should go to a specific person or team.",
            unmatched_workbooks,
        )

    return ReportBatch(export_date, date_range, cc, workbooks, drafts, unmatched_units)


def zip_files(files):
    with BytesIO() as output:
        with ZipFile(output, mode="w", compression=ZIP_DEFLATED) as archive:
            for filename, data in files.items():
                archive.writestr(filename, data)
        return output.getvalue()


def main():
    st.set_page_config(page_title="CLAS gift reports")
    st.title("CLAS gift reports")
    st.write("Turn an Apsona CSV into unit spreadsheets and Outlook draft files.")

    st.header("Export from Salesforce")
    st.markdown(
        "1. In Salesforce, open **Apsona**.\n"
        "2. Go to **Reporting Tools → Multi-step reports → Global Folders → The College (CLAS)**.\n"
        "3. Open **The College Review Report (CLAS)**. Set **Engagement Created Date** "
        "to **N days ago through Today**, using the same number in the form below, and run the report.\n"
        "4. Choose **Export → CSV** and keep the original filename."
    )

    st.header("Generate reports")
    with st.form("gift_report_inputs"):
        upload = st.file_uploader("Upload the Apsona CSV", type=["csv"])
        days_back = st.number_input(
            "Days back (DAYS_BACK)",
            min_value=0,
            value=DEFAULT_DAYS_BACK,
            step=1,
            help="Match the number of days in the Apsona filter. The range ends on the date in the CSV filename.",
        )
        cc = st.text_input(
            "Cc email address",
            value=DEFAULT_CC,
            help="This address is copied on unit drafts and receives the combined draft for unmatched reports.",
        )
        st.caption("Recipients come from the FY27 contact list included with the app.")
        submitted = st.form_submit_button("Generate reports and drafts", type="primary")

    if submitted:
        st.session_state.pop("gift_report_batch", None)
        if upload is None:
            st.error("Upload the Apsona CSV to generate reports.")
        else:
            try:
                with st.spinner("Generating the Excel reports and email drafts…"):
                    st.session_state["gift_report_batch"] = build_report_batch(
                        upload.name, upload.getvalue(), days_back, cc
                    )
            except (csv.Error, IllegalCharacterError):
                st.error(
                    "A CSV value could not be read. Re-export the report from Apsona and try again."
                )
            except ValueError as error:
                st.error(str(error))

    batch = st.session_state.get("gift_report_batch")
    if batch is None:
        return
    if not batch.workbooks:
        st.info("The CSV has no qualifying gift transactions with a department.")
        return

    st.header("Download and review")
    st.success(
        f"{len(batch.workbooks)} Excel reports and {len(batch.drafts)} email drafts are ready."
    )
    st.caption(f"Reporting window {batch.date_range} · Cc {batch.cc or 'None'}")
    if batch.unmatched_units:
        st.info(
            f"The {len(batch.unmatched_units)} reports without matching contacts are attached "
            f"to one draft addressed to {batch.cc}."
        )
        st.markdown("\n".join(f"- {unit}" for unit in batch.unmatched_units))

    st.download_button(
        "Download Excel reports (.zip)",
        data=zip_files(batch.workbooks),
        file_name=f"CLAS_Gift_Reports_{batch.export_date}.zip",
        mime="application/zip",
        on_click="ignore",
    )
    if batch.drafts:
        draft_zip = f"CLAS_Outlook_Drafts_{batch.export_date}.zip"
        st.download_button(
            "Download Outlook drafts (.zip)",
            data=zip_files(batch.drafts),
            file_name=draft_zip,
            mime="application/zip",
            on_click="ignore",
        )
        with st.expander("Import drafts in new Outlook for Windows", expanded=True):
            st.markdown(
                "1. Extract the draft ZIP anywhere on your PC, and open the extracted folder.\n"
                "2. Right click the first file and click open with -> outlook classic. \n"
                "3. Review the email and send. Repeat this process for each email."
            )
        with st.expander("Open and save drafts individually"):
            st.markdown(
                "- **New Outlook for Windows.** Drag an **.eml** file from File Explorer onto Outlook’s reading pane. "
                "If it opens in compose mode, choose **Options → Save draft**.\n"
                "- **Classic Outlook for Windows.** Right-click an **.eml** file in File Explorer and choose "
                "**Open with → Outlook (classic)**. When the message opens in compose mode, press **Ctrl+S**."
            )
        if OUTLOOK_IMPORT_SCRIPT.is_file():
            with st.expander("Optional Windows import script"):
                st.download_button(
                    "Download Outlook import script",
                    data=OUTLOOK_IMPORT_SCRIPT.read_bytes(),
                    file_name=OUTLOOK_IMPORT_SCRIPT.name,
                    mime="text/x-python",
                    on_click="ignore",
                )
                st.write(
                    "Put the script and ZIP in the same folder on your Windows PC. Open classic Outlook "
                    "with your work mailbox, then open a terminal in that folder and run this command."
                )
                st.code(
                    f'python {OUTLOOK_IMPORT_SCRIPT.name} "{draft_zip}"',
                    language="powershell",
                )
                st.caption(
                    "If needed, install pywin32 first with python -m pip install pywin32."
                )
                st.write("Open Outlook Drafts to review and send the saved messages.")


if __name__ == "__main__":
    main()
