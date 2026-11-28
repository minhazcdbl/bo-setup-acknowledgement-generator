import io
import re
import zipfile
from datetime import date, datetime
from pathlib import Path

import pandas as pd
import streamlit as st
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak, KeepTogether
)

st.set_page_config(
    page_title="BO Setup Acknowledgement Generator",
    page_icon="📄",
    layout="wide",
)

st.title("BO Setup Acknowledgement Generator")
st.write(
    "Upload the Excel workbook. The application reads the **active worksheet** and creates "
    "BO Setup Acknowledgement PDF for every BOID."
)

# ---------- Helpers ----------
def clean(value):
    """Return a printable value; missing Excel values become an empty string."""
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass

    if isinstance(value, (pd.Timestamp, datetime, date)):
        return value.strftime("%d-%b-%Y")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def get(row, column):
    return clean(row.get(column, ""))


def safe_filename(value):
    value = clean(value) or "UNKNOWN_BOID"
    return re.sub(r"[^A-Za-z0-9._-]+", "_", value)


def formatted_address(row):
    address = get(row, "Address").strip().rstrip(" ,")
    city = get(row, "City").strip()
    # Remove a city already included at the end of the address, ignoring punctuation.
    if city and address.rstrip(" .,:").lower().endswith(city.lower()):
        clean_end = address.rstrip(" .,:")
        address = clean_end[:-len(city)].rstrip(" ,")
    if city:
        return f"{address},\n{city.upper()}."
    return address


def para(value, style):
    # Paragraph safely escapes XML-special characters in source values.
    from xml.sax.saxutils import escape
    return Paragraph(escape(clean(value)).replace("\n", "<br/>") or " ", style)


def page_footer(canvas, doc):
    canvas.saveState()
    width, _ = A4
    y = 13 * mm
    canvas.setLineWidth(0.8)
    canvas.line(25 * mm, y + 3 * mm, width - 25 * mm, y + 3 * mm)
    canvas.setFont("Helvetica-Bold", 8)
    canvas.drawRightString(width - 25 * mm, y - 1 * mm, f"Page {doc.page} of 2")
    canvas.restoreState()


def make_pdf(row):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        rightMargin=25 * mm,
        leftMargin=25 * mm,
        topMargin=10 * mm,
        bottomMargin=16 * mm,
        title=f"BO Setup Acknowledgement - {get(row, 'BO Account Number')}",
        author=get(row, "DP Name"),
    )

    styles = getSampleStyleSheet()
    body = ParagraphStyle(
        "BodyCustom", parent=styles["Normal"], fontName="Helvetica",
        fontSize=10, leading=12, spaceAfter=0,
    )
    body_bold = ParagraphStyle(
        "BodyBoldCustom", parent=body, fontName="Helvetica-Bold",
    )
    centered_bold = ParagraphStyle(
        "CenteredBold", parent=body_bold, alignment=TA_CENTER,
        fontSize=11, leading=13,
    )
    dp_title_style = ParagraphStyle(
        "DPTitle", parent=body_bold, alignment=TA_CENTER,
        fontSize=11, leading=13,
    )
    dp_address_style = ParagraphStyle(
        "DPAddress", parent=body, alignment=TA_CENTER,
        fontSize=10, leading=11,
    )
    section_style = ParagraphStyle(
        "Section", parent=body_bold, alignment=TA_CENTER, fontSize=9,
        leading=10,
    )
    label_style = ParagraphStyle(
        "Label", parent=body_bold, fontSize=8, leading=10.2,
    )
    value_style = ParagraphStyle(
        "Value", parent=body, fontSize=8, leading=10.2,
    )

    story = []

    # ---------------- PAGE 1: Acknowledgement letter ----------------
    dp_name = get(row, "DP Name")
    dp_address = get(row, "DP address")
    dp_lines = [x.strip() for x in re.split(r"[,\\n]", dp_address) if x.strip()]
    # Keep the DP address as supplied; line wrapping is handled by Paragraph.
    story.append(para(dp_name, dp_title_style))
    story.append(para(dp_address, dp_address_style))
    story.append(Spacer(1, 10 * mm))

    rule = Table([[""]], colWidths=[160 * mm], rowHeights=[0.5 * mm])
    rule.setStyle(TableStyle([("LINEBELOW", (0, 0), (-1, -1), 0.6, colors.black)]))
    story.append(rule)
    story.append(Spacer(1, 2 * mm))

    setup_date = get(row, "Setup Date")
    story.append(para(setup_date, body_bold))
    story.append(Spacer(1, 7 * mm))

    recipient_name = get(row, "Full Name")
    address_text = formatted_address(row)
    story.append(para(recipient_name, body))
    story.append(para(address_text, body))
    story.append(Spacer(1, 13 * mm))

    story.append(para("Subject: BO Setup Acknowledgement", body_bold))
    story.append(Spacer(1, 9 * mm))
    story.append(para("Dear Sir/ Madam", body))
    story.append(Spacer(1, 9 * mm))
    story.append(para(
        "We are pleased to inform you that your request for opening a new BO account has been setup.",
        body,
    ))
    story.append(Spacer(1, 8 * mm))

    account_rows = [
        [para("BO Account Number", body_bold), para(":", body), para(get(row, "BO Account Number"), body)],
        [para("DP Internal Reference Number", body_bold), para(":", body), para(get(row, "DP Internal Reference Number"), body)],
    ]
    account_table = Table(account_rows, colWidths=[72 * mm, 5 * mm, 65 * mm], hAlign="LEFT")
    account_table.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 2),
        ("TOPPADDING", (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 1),
    ]))
    story.append(account_table)
    story.append(Spacer(1, 8 * mm))
    story.append(para("Please verify BO Account Details specified in Annexure.", body))
    story.append(Spacer(1, 8 * mm))
    story.append(para(
        "All further communication in this connection should be addressed quoting Beneficiary "
        "Identification Number (BO ID) to us as stated above.",
        body,
    ))
    story.append(Spacer(1, 8 * mm))
    story.append(para("Assuring you of our best services always.", body))
    story.append(Spacer(1, 8 * mm))
    story.append(para("Thanking You,", body))
    story.append(para("Yours faithfully", body))
    story.append(Spacer(1, 15 * mm))
    story.append(para("Authorised Signatory", body))
    story.append(Spacer(1, 8 * mm))
    story.append(para("Attached: Annexure", body_bold))

    story.append(PageBreak())

    # ---------------- PAGE 2: Annexure ----------------
    story.append(para("Annexure", ParagraphStyle(
        "AnnexureTitle", parent=centered_bold, fontSize=11, leading=13
    )))
    story.append(Spacer(1, 2 * mm))
    annex_rule = Table([[""]], colWidths=[160 * mm], rowHeights=[0.5 * mm])
    annex_rule.setStyle(TableStyle([
        ("LINEBELOW", (0, 0), (-1, -1), 0.6, colors.black)
    ]))
    story.append(annex_rule)
    story.append(Spacer(1, 1.5 * mm))

    # Label in PDF : corresponding Sheet2 column.
    sections = [
        ("PERSONAL DETAILS", [
            ("DP Internal Reference Number", "DP Internal Reference Number"),
            ("BO ID", "BO Account Number"),
            ("BO Type", "BO Type"),
            ("BO Category", "BO Category"),
            ("Name of the First Holder / Company", "Full Name"),
            ("Second Joint Holder", "Second Holder"),
            ("Third Joint Holder", "Third Holder"),
            ("Contact Person", None),
            ("Sex Code", "Gender"),
            ("Date of Birth / Registration", "Date of Birth"),
            ("Registration Number", None),
            ("Father / Husbands Name", "BO Father/Husband"),
            ("Mothers Name", "BO Mother"),
            ("Occupation", "Occupation"),
            ("Residency Flag", "Residency"),
            ("Citizen Of", "Country"),
            ("Address", "__FORMATTED_ADDRESS__"),
            ("City", "City"),
            ("State/Division", "State"),
            ("Country", "Country"),
            ("Postal Code", "Purpose Code"),
            ("Mobile", "Mobile"),
            ("Email", "Email"),
            ("Fax", "Fax"),
            ("Statement Cycle Code", "Statement Cycle Code"),
            ("First Holder National ID", "First Holder National ID"),
            ("Second Holder National ID", "Second Holder National ID"),
            ("Third Holder National ID", "Third Holder National ID"),
        ]),
        ("SHORT NAME", [
            ("First Holder", "First Holder"),
            ("Second Holder", "Second Holder"),
            ("Third Holder", "Third Holder"),
        ]),
        ("PASSPORT DETAILS", [
            ("Passport No.", "Passport No."),
            ("Passport Issue Date", "Passport Issue Date"),
            ("Passport Expiry Date", "Passport Expiry Date"),
            ("Passport Issue Place", "Passport Issue Place"),
        ]),
        ("BANK DETAILS", [
            ("Routing Number", "Bank Routine Number"),
            ("Bank Name", "Bank Name"),
            ("Branch Name", "Branch Name"),
            ("Bank A/C No.", "Account Number"),
            ("Bank Identifier Code (BIC)", "Bank Identifier Code (BIC)"),
            ("TInternational Bank A/C No. (IBAN)", "TInternational Bank A/C No. (IBAN)"),
            ("SWIFT CODE", "SWIFT CODE"),
            ("Electronic Dividend", "Electronic Dividend"),
            ("BPID", "BPID"),
            ("Account Type", "Account Type"),
        ]),
        ("TAX DETAILS", [
            ("Tax Exemption", "Tax Exemption"),
            ("Tax Identification No", "Tax Identification No"),
        ]),
        ("EXCHANGE DETAILS", [
            ("Exchange Name", "Exchange Name"),
            ("Trading ID", "Trading ID"),
        ]),
    ]

    table_data = []
    row_kinds = []
    for heading, fields in sections:
        table_data.append([para(heading, section_style), "", ""])
        row_kinds.append("section")
        for label, col in fields:
            value = formatted_address(row) if col == "__FORMATTED_ADDRESS__" else (get(row, col) if col else "")
            # Passport dates and other Excel dates are formatted by clean().
            table_data.append([
                para(label, label_style),
                para(":", value_style),
                para(value, value_style),
            ])
            row_kinds.append("field")

    annex = Table(
        table_data,
        colWidths=[60 * mm, 5 * mm, 95 * mm],
        repeatRows=0,
        hAlign="CENTER",
    )
    commands = [
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 1),
        ("RIGHTPADDING", (0, 0), (-1, -1), 1),
        ("TOPPADDING", (0, 0), (-1, -1), 0.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 0.5),
        ("SPAN", (0, 0), (2, 0)),
    ]
    for idx, kind in enumerate(row_kinds):
        if kind == "section":
            commands.extend([
                ("BACKGROUND", (0, idx), (-1, idx), colors.lightgrey),
                ("SPAN", (0, idx), (2, idx)),
                ("ALIGN", (0, idx), (-1, idx), "CENTER"),
                ("TOPPADDING", (0, idx), (-1, idx), 1.2),
                ("BOTTOMPADDING", (0, idx), (-1, idx), 1.2),
            ])
    annex.setStyle(TableStyle(commands))
    story.append(annex)

    doc.build(story, onFirstPage=page_footer, onLaterPages=page_footer)
    buffer.seek(0)
    return buffer.getvalue()


# ---------- User interface ----------
uploaded = st.file_uploader("Upload Excel workbook (.xlsx)", type=["xlsx"])

if uploaded:
    try:
        from openpyxl import load_workbook

        # Read the workbook's currently active tab and use that sheet.
        excel_bytes = uploaded.getvalue()
        active_workbook = load_workbook(
            io.BytesIO(excel_bytes), read_only=True, data_only=True
        )
        active_sheet = active_workbook.active.title
        active_workbook.close()

        df = pd.read_excel(
            io.BytesIO(excel_bytes), sheet_name=active_sheet, dtype=object
        )
        df.columns = [str(c).strip() for c in df.columns]
        df = df.dropna(how="all")

        if df.empty:
            st.warning(f"The active worksheet '{active_sheet}' does not contain any data rows.")
            st.stop()

        if "BO Account Number" not in df.columns:
            st.error(
                f"Column 'BO Account Number' was not found in the active worksheet "
                f"'{active_sheet}'. Please activate the worksheet containing BOID data "
                "in Excel, save the workbook, and upload it again."
            )
            st.stop()

        df["BO Account Number"] = df["BO Account Number"].apply(clean)
        df = df[df["BO Account Number"] != ""].copy()

        if df.empty:
            st.warning("No BOID values were found in Sheet2.")
            st.stop()

        st.success(
            f"Active worksheet: **{active_sheet}** — "
            f"found {len(df):,} BO account record(s)."
        )
        st.subheader("Preview")
        preview_cols = [
            c for c in ["BO Account Number", "Full Name", "BO Type", "Setup Date", "DP Name"]
            if c in df.columns
        ]
        st.dataframe(df[preview_cols], use_container_width=True, hide_index=True)

        if st.button("Generate all BOID PDFs", type="primary", use_container_width=True):
            generated = []
            progress = st.progress(0)
            status = st.empty()

            for i, (_, row) in enumerate(df.iterrows(), start=1):
                boid = get(row, "BO Account Number")
                pdf_bytes = make_pdf(row)
                filename = f"{safe_filename(boid)}.pdf"
                generated.append((filename, pdf_bytes))
                progress.progress(i / len(df))
                status.write(f"Generated {i:,} of {len(df):,}: {boid}")

            zip_buffer = io.BytesIO()
            with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
                for filename, pdf_bytes in generated:
                    zf.writestr(filename, pdf_bytes)
            zip_buffer.seek(0)

            st.session_state["bo_ack_generated"] = generated
            st.session_state["bo_ack_zip"] = zip_buffer.getvalue()
            status.success(f"Successfully generated {len(generated):,} PDF file(s).")

        if "bo_ack_generated" in st.session_state:
            generated = st.session_state["bo_ack_generated"]
            st.subheader("Download generated PDFs")
            st.download_button(
                "Download all PDFs (ZIP)",
                data=st.session_state["bo_ack_zip"],
                file_name="BO_Setup_Acknowledgements.zip",
                mime="application/zip",
                type="primary",
                use_container_width=True,
            )
            with st.expander("Download individual PDFs"):
                for filename, pdf_bytes in generated:
                    st.download_button(
                        f"Download {filename}",
                        data=pdf_bytes,
                        file_name=filename,
                        mime="application/pdf",
                        key=f"download_{filename}",
                    )

    except Exception as exc:
        st.error(f"Could not process this workbook: {exc}")
        st.exception(exc)

st.caption(
    "The application reads the active worksheet in the uploaded Excel workbook. "
    "Empty Excel cells are printed as blank. Each BOID receives a separate two-page PDF."
)
