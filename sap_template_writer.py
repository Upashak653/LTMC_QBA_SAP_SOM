"""
Drop-in replacement for the write_sheet() / generate_scoped_combined_xml()
output layer in your LTMC mapper app.

What it does NOT change: all of your row-building logic (cv_rows, md_rows,
inv_rows, origin_rows, pi_rows, td_rows, da_rows, pv_rows, tx_rows) stays
exactly as-is — those lists are already correct (right asset split, right
area pairing, right values). This module only replaces how they get written
out: instead of hand-rolled SpreadsheetML XML with your human-readable
headers in row 1, it writes into the REAL SAP template (the one with 8 fixed
header rows and technical field codes in row 5), starting at row 9.

Usage — replace your "Generate combined LTMC XML" button body with:

    from sap_template_writer import write_all_sheets_to_template

    sheets_data = {
        "Cumulative Values": (TARGET_COLUMNS, cv_rows),
        "Master Details": (md_headers2, md_rows),
        "Inventory": (inv_headers2, inv_rows),
        "Origin": (origin_headers2, origin_rows),
        "Posting Information": (pi_headers, pi_rows),
        "Time-Dependent Data": (td_headers2, td_rows),
        "Depreciation Areas": (da_headers2, da_rows),
        "Posted Values": (pv_headers2, pv_rows),
        "Transactions": (tx_headers2, tx_rows),   # script's name; mapped below
    }
    output_bytes = write_all_sheets_to_template(
        template_path="path/to/Source_data_for_Fixed_asset_Target_file.xlsx",
        sheets_data=sheets_data,
    )
    st.download_button(
        "Download Combined LTMC file (SAP template format)",
        data=output_bytes,
        file_name="Fixed_Asset_Migration_Ready.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

Same pattern applies to each individual-tab button (Master Details, Origin,
etc.) — just call write_all_sheets_to_template with a single-entry dict, or
use write_one_sheet_to_template directly.
"""

import io
import openpyxl

HEADER_ROW = 5       # technical field names (BUKRS, ANLN1, ...) live here
DESC_ROW = 8         # human-readable field descriptions live here
DATA_START_ROW = 9   # first writable row on every sheet

# Your script's internal tab names don't all match the template's real
# sheet names exactly (e.g. "Transactions" vs "Transactions (Transf. Dur. FY)").
# Add any other such aliases here if you rename tabs in your script later.
SHEET_NAME_ALIASES = {
    "Transactions": "Transactions (Transf. Dur. FY)",
}

# Pre-built label -> technical-field-code map per real template sheet,
# extracted directly from this template's row 5 (technical name) and row 8
# (human description, first line, trailing "*" stripped). If you swap in a
# different template file, regenerate this with build_field_map() below
# instead of trusting it blindly.
FIELD_MAP = {
    "Cumulative Values": {
        "Company Code": "BUKRS", "External/Legacy Asset Number": "ANLN1",
        "Asset Subnumber": "ANLN2", "Depreciation Area": "AFABE",
        "Current Fiscal Year": "GJAHR", "Cumulated Acquisition Value": "KANSW",
        "Cum. Revaluation on the Replacem. Value": "KAUFW",
        "Cumulative Investment Grants": "KINVZ",
        "Accumulated Ordinary Depreciation": "KNAFA",
        "Cumulative Special Depreciation": "KSAFA",
        "Cumulative Unplanned Depreciation": "KAAFA",
        "Cumulative Transfer of Reserves": "KMAFA",
        "Cumulative Interest": "KZINW",
        "Cumulative Revaluation of Ordinary Depr.": "KAUFN",
        "Cumulative Down Payments": "KANZA", "Currency Key": "CURRENCY",
    },
    "Master Details": {
        "Company Code": "BUKRS", "External/Legacy Asset Number": "ANLN1",
        "Asset Subnumber": "ANLN2", "Asset Class": "ANLKL",
        "Asset Description": "TXT50", "Asset Description 2": "TXA50_MORE",
        "Serial Number": "SERNR", "Inventory Number": "INVNR",
        "Quantity": "MENGE", "Base Unit of Measure": "MEINS",
        "Asset Is Managed Historically": "HISTORY",
        "Asset Main Number Text": "MAIN_DESCRIPT",
    },
    "Inventory": {
        "Company Code": "BUKRS", "External/Legacy Asset Number": "ANLN1",
        "Asset Subnumber": "ANLN2", "Last Inventory Date": "IVDAT",
        "Supplementary Inventory Specifications": "IVNOT",
        "Inventory Indicator": "IVIND",
    },
    "Origin": {
        "Company Code": "BUKRS", "External/Legacy Asset Number": "ANLN1",
        "Asset Subnumber": "ANLN2", "Account Number of Supplier": "VENDOR_NO",
        "Name of Asset Supplier": "VENDOR", "Manufacturer of Asset": "MANUFACTURER",
        "Indicator: Asset Purchased New": "PURCH_NEW",
        "Company ID of Trading Partner": "TRADE_ID",
        "Asset's Country/Region of Origin": "COUNTRY",
        "Asset Type Name": "TYPE_NAME",
        "Original Acquis. Date of AuC/Transf. Ass": "ORIG_ACQ_DATE",
        "Fiscal Year of Original Acquisition": "ORIG_ACQ_YR",
        "Original Acquisition Value": "ORIG_VALUE",
        "In-House Production Percentage": "INHOUSE_PROD_PERCENTAGE",
    },
    "Posting Information": {
        "Company Code": "BUKRS", "External/Legacy Asset Number": "ANLN1",
        "Asset Subnumber": "ANLN2", "Asset Capitalization Date": "AKTIV",
        "Deactivation Date": "DEAKT", "Planned Retirement Date": "GPLAB",
        "Asset Purchase Order Date": "BSTDT", "Results Analysis Key": "CAP_KEY",
    },
    "Time-Dependent Data": {
        "Company Code": "BUKRS", "External/Legacy Asset Number": "ANLN1",
        "Asset Subnumber": "ANLN2", "Business Area": "GSBER",
        "Cost Center": "KOSTL", "Cost Center Responsible for Asset": "KOSTLV",
        "Activity Type": "LSTAR", "Internal Order": "CAUFN",
        "Maintenance Order": "IAUFN", "Plant": "WERKS",
        "Asset Location": "STORT", "Room": "RAUMN",
        "License Plate No. of Vehicle": "KFZKZ", "Personnel Number": "PERNR",
        "Multiple-Shift Factor for Multiple Shift": "SHIFT_FACT",
        "Asset Shutdown": "XSTIL", "Fund (Only for Public Sector)": "GEBER",
        "Grant (Only for Public Sector)": "GRANT_NBR",
        "Functional Area": "FUNC_AREA_LONG", "Funds Center": "FISTL",
        "WBS Element - External Key": "PS_PSP_PNR2",
        "Tax Jurisdiction": "TAXJURCODE",
        "Internal Key for Real Estate Object": "IMKEY",
        "Real Estate Object - External Key": "RL_EST_KEY_EXT",
        "Budget Period (Only for Public Sector)": "BUDGET_PD",
        "Segment for Segmental Reporting": "SEGMENT", "Profit Center": "PRCTR",
    },
    "Depreciation Areas": {
        "Company Code": "BUKRS", "External/Legacy Asset Number": "ANLN1",
        "Asset Subnumber": "ANLN2", "Depreciation Area": "AFABE",
        "Indicator: Depr. Area Is Deactivated": "XAFBE",
        "Depreciation Key": "AFASL", "Useful Life (in Years)": "NDJAR",
        "Useful Life (in Periods)": "NDPER",
        "Exp. Usef. Life in Years at Start of FY": "NDABJ",
        "Exp. Usef. Life in Perd. at Start of FY": "NDABP",
        "Years Exp. Spec. Dep.": "ANDSJ", "Periods Exp. Spec. Dep.": "ANDSP",
        "Depreciation Key for the Changeover Year": "UMJAR",
        "No. of Units Dep. in Unit-of-Prod. Dep.": "RSTCK",
        "Depreciation Start Date": "AFABG",
        "Start Date for Special Depreciation": "SAFBG",
        "Start Date for Interest Calculation": "ZINBG",
        "Asset Acc.:  Date of Operating Readiness": "INBDA",
        "Index Series for Replacement Values": "WBIND",
        "Index Series for Replacem. Values by Age": "ALIND",
        "Variable Depreciation Portion": "APROP",
        "Asset Scrap Value": "SCHRW",
        "Indicator: Negative Values Allowed": "XNEGA",
        "Group Asset": "ANLGR", "Subnumber of Group Asset": "ANLGR2",
        "Acqu. Year of the Asset (Man. Changable)": "VYEAR",
        "Asset Acc.: Acqu. Month (in Depr. Area)": "VMNTH",
        "Scrap Value as Percentage of APC": "SCHRW_PROZ",
    },
    "Posted Values": {
        "Company Code": "BUKRS", "External/Legacy Asset Number": "ANLN1",
        "Asset Subnumber": "ANLN2", "Depreciation Area": "AFABE",
        "Current Fiscal Year": "GJAHR",
        "Posted Revaluation of Replacement Value": "AUFWB",
        "Posted Ordinary Deprec. for the Year": "NAFAG",
        "Posted Special Depreciation for the Year": "SAFAG",
        "Posted Unplanned Deprec. for the Year": "AAFAG",
        "Posted Transfer of Reserves for the Year": "MAFAG",
        "Posted Interest for the Year": "DZINSG",
        "Posted Revaluation of Acc. Ord. Deprec.": "AUFNG",
        "Currency Key": "CURRENCY",
        "Depr. Posted Until (Including Period)": "LAST_POSTED_DEPR_PERIOD",
    },
    "Transactions (Transf. Dur. FY)": {
        "Company Code": "BUKRS", "External/Legacy Asset Number": "ANLN1",
        "Asset Subnumber": "ANLN2", "Depreciation Area": "AFABE",
        "Asset Transaction Type": "ASSETTRTYP", "Current Fiscal Year": "GJAHR",
        "Sequence No. of Asset Line Items in FY": "CURRENT_NO",
        "Reference Date": "VALUEDATE", "Amount Posted": "AMOUNT",
        "Currency Key": "CURRENCY",
    },
}


def build_field_map(template_path):
    """Regenerate FIELD_MAP from a template file, if you ever swap templates
    (SAP release upgrade, different migration object, etc). Returns the same
    shape as FIELD_MAP above."""
    wb = openpyxl.load_workbook(template_path, data_only=True)
    out = {}
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        m = {}
        for col in range(1, ws.max_column + 1):
            tech = ws.cell(row=HEADER_ROW, column=col).value
            desc = ws.cell(row=DESC_ROW, column=col).value
            if not tech or not desc:
                continue
            label = str(desc).split("\n")[0].strip().rstrip("*").strip()
            m[label] = tech
        if m:
            out[sheet_name] = m
    return out


def write_one_sheet_to_template(wb, sheet_name, headers, rows):
    """Writes `rows` (list of value-lists, ordered per `headers`, your
    script's existing human-readable header lists) into `sheet_name` of an
    already-open template workbook, starting at DATA_START_ROW. Returns
    (rows_written, unmapped_headers)."""
    real_name = SHEET_NAME_ALIASES.get(sheet_name, sheet_name)
    if real_name not in wb.sheetnames:
        raise ValueError(f"'{real_name}' not found in template. Available: {wb.sheetnames}")
    ws = wb[real_name]

    label_to_tech = FIELD_MAP.get(real_name, {})
    tech_to_col = {}
    for col in range(1, ws.max_column + 1):
        tech = ws.cell(row=HEADER_ROW, column=col).value
        if tech:
            tech_to_col[tech] = col

    col_for_header = []
    unmapped = []
    for h in headers:
        tech = label_to_tech.get(h)
        col = tech_to_col.get(tech) if tech else None
        if col is None:
            unmapped.append(h)
        col_for_header.append(col)

    for i, row_vals in enumerate(rows):
        r = DATA_START_ROW + i
        for col, val in zip(col_for_header, row_vals):
            if col is not None and val != "":
                ws.cell(row=r, column=col, value=val)

    return len(rows), unmapped


def write_all_sheets_to_template(template_path, sheets_data):
    """
    template_path: path to the real SAP template file.
    sheets_data: {sheet_name: (headers, rows)} — sheet_name is your script's
        existing name (e.g. "Transactions"), headers/rows are your existing
        header list and collected row-value-lists, unchanged.

    Returns the finished workbook as bytes, ready for a Streamlit
    st.download_button — nothing is written to disk.
    """
    wb = openpyxl.load_workbook(template_path)
    report = {}
    for sheet_name, (headers, rows) in sheets_data.items():
        n, unmapped = write_one_sheet_to_template(wb, sheet_name, headers, rows)
        report[sheet_name] = {"rows_written": n, "unmapped_headers": unmapped}

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    for sheet_name, info in report.items():
        if info["unmapped_headers"]:
            print(f"[WARN] '{sheet_name}': headers with no technical-field match in "
                  f"the template, left blank: {info['unmapped_headers']}")

    return buf.getvalue()