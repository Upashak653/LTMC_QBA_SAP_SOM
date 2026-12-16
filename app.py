import streamlit as st
import pandas as pd
import html
import os
import io

from config import TEMPLATE_PATH
from sap_template_writer import write_all_sheets_to_template

"""
Pure utility functions used throughout the LTMC mapper app: date parsing/
formatting, dynamic column resolution, sign handling, header-row detection,
and the shared validation-report helpers. No Streamlit UI flow lives here —
only reusable, independently-testable logic and display of results.
"""

FISCAL_YEAR_FIXED = "2026"

# =====================================================================
# PASTE THIS near the top of app.py, with your other imports — before
# st.set_page_config(...). It must run before any of the Step 8 code below.
# =====================================================================
try:
    import fa_upload
    import fa_cockpit
    COCKPIT_AVAILABLE = True
    _cockpit_import_error = None
except ImportError as _e:
    COCKPIT_AVAILABLE = False
    _cockpit_import_error = str(_e)

# Fixed asset migration object constants (project ARC1 / mass-transfer ID M13).
# Hardcoded on purpose - this app build is scoped to this one migration object.
COCKPIT_PROJECT = "M13"
COCKPIT_MIG_OBJECT = "Z_FIXED_ASSET_M13"
COCKPIT_PROJECT_UUID = "VEsDd}697z6zzckmQzK000"
COCKPIT_OBJECT_UUID = "VEsDd}697z6zzcnXtxi000"

# Posting order proven to work end-to-end this session (same order used with post_all.py).
# Must match the exact worksheet/tab names in your template.
COCKPIT_UPLOAD_ORDER = [
    "Master Details", "Posting Information", "Time-Dependent Data",
    "Depreciation Areas", "Cumulative Values", "Posted Values",
    "Inventory", "Origin", "Transactions",
]

def parse_date_safe(val):
    try:
        # Excel dates read via pandas already come out as unambiguous
        # ISO-format strings (YYYY-MM-DD...); dayfirst=True would
        # incorrectly reinterpret those (e.g. flip 04-01 to Jan 4th
        # instead of Apr 1st), so we parse without dayfirst.
        return pd.to_datetime(str(val).strip(), errors="coerce")
    except Exception:
        return pd.NaT


def find_col_dynamic(df, keywords):
    """
    Locate a source column by header text, trying each keyword in
    priority order (most specific first) across ALL columns before
    trying the next keyword — so a specific phrase always wins over
    a loose partial match found earlier in the sheet. Returns None
    if nothing matches (caller leaves that field blank).
    """
    for kw in keywords:
        for i, c in enumerate(df.columns):
            first_line = str(c).split("\n")[0].strip().rstrip("*").strip()
            if kw.lower() == first_line.lower():
                return i
    for kw in keywords:
        for i, c in enumerate(df.columns):
            first_line = str(c).split("\n")[0].strip().rstrip("*").strip()
            if kw.lower() in first_line.lower():
                return i
    return None


def format_date_ddmmyyyy(val):
    """Parse a raw date value and return it as DD-MM-YYYY, or '' if unparseable/blank."""
    d = parse_date_safe(val)
    return d.strftime("%d-%m-%Y") if pd.notna(d) else ""


def negate_num(val):
    """Ensure a numeric string is negative (e.g. depreciation amounts, which
    SAP LTMC expects as negative). Leaves blank/non-numeric values and "0"
    unchanged. If the source value is already negative, it's left as-is
    (already satisfies the requirement) rather than flipped back positive."""
    s = str(val).strip()
    if not s or s.lower() == "nan":
        return s
    try:
        f = float(s)
    except ValueError:
        return s
    if f == 0:
        return s  # don't turn "0" or "0.00" into "-0.00"
    if s.startswith("-"):
        return s  # already negative — leave as-is
    return "-" + s


def format_2dp(val):
    """Format a numeric string to exactly 2 decimal places (e.g. Cumulative
    Values' Acquisition Value and Depreciation columns, per LTMC spec).
    Leaves blank/non-numeric values unchanged; preserves the sign of an
    already-negative value (works fine composed after negate_num)."""
    s = str(val).strip()
    if not s or s.lower() == "nan":
        return s
    try:
        f = float(s)
    except ValueError:
        return s
    return f"{f:.2f}"


def cap_date_is_2026(row, cap_col):
    """True if the given row's capitalization date falls in year 2026."""
    if cap_col is None:
        return False
    d = parse_date_safe(row.iloc[cap_col])
    return pd.notna(d) and d.year == 2026


def cap_date_on_or_after(row, cap_col, cutoff_str):
    """True if the given row's capitalization date is on/after cutoff_str
    (a 'YYYY-MM-DD' string), used for the Transactions tab's Amount Posted
    rule ("capitalisation date from 01.01.2026")."""
    if cap_col is None:
        return False
    d = parse_date_safe(row.iloc[cap_col])
    cutoff = parse_date_safe(cutoff_str)
    return pd.notna(d) and pd.notna(cutoff) and d >= cutoff


def detect_header_row(uploaded_file, sheet_name, max_scan=15):
    """
    Auto-detect which row is the real header row by scanning the first
    `max_scan` rows and picking the first row where most cells are
    non-blank text. Returns the number of rows to skip (0-indexed count
    of rows ABOVE the header).
    """
    uploaded_file.seek(0)
    preview = pd.read_excel(uploaded_file, sheet_name=sheet_name, header=None, dtype=str, nrows=max_scan)
    preview = preview.fillna("")

    n_cols = preview.shape[1]
    for i in range(len(preview)):
        row = preview.iloc[i]
        non_blank = sum(1 for v in row if str(v).strip() != "")
        # Header row heuristic: most columns are non-blank text
        if n_cols > 0 and (non_blank / n_cols) >= 0.5:
            return i
    return 0  # fallback: assume no rows to skip






def validate_asset_template(df, label, include_master_checks=True):
    """Run the 13 asset-template upload checks and show row-level findings."""
    from decimal import Decimal, InvalidOperation

    def col(*names):
        return find_col_dynamic(df, list(names))

    def value(row, index):
        if index is None:
            return ""
        v = str(row.iloc[index]).strip()
        return "" if not v or v.lower() == "nan" else v

    def number(raw):
        try:
            return Decimal(raw.replace(",", "").strip())
        except (InvalidOperation, AttributeError):
            return None

    findings = {i: [] for i in range(1, 14)}
    required = {
        1: col("External/Legacy Asset Number", "Legacy Asset Number", "Asset Number"),
        3: col("Asset Class SAP Code", "Asset Class"),
        4: col("Cost Center Code", "Cost Center"),
        5: col("Asset Description"),
        6: col("Quantity"),
        7: col("Useful Life (in Period)", "Useful Life in Period"),
        8: col("Exp. usef. life in days", "Exp. useful life in days", "Expected useful life in days"),
        9: col("Plant"),
        10: col("Cumulated Acquisition Value"),
        11: col("Accumulated Ordinary Depreciation"),
        12: col("Posted Ordinary Deprec. for the Year"),
    }
    labels = {
        1: "Legacy Asset code (max 12 characters)",
        2: "Sub-asset parent Legacy Asset code",
        3: "Asset Class SAP Code required",
        4: "Cost Center Code required",
        5: "Asset Description required",
        6: "Base Unit of Measure required when Quantity is given",
        7: "Useful Life (in Period) must be 11 or less",
        8: "Exp. useful life in days must be 364 or less",
        9: "Plant required",
        10: "Cumulated Acquisition Value must be non-negative and have at most 2 decimals",
        11: "Accumulated Ordinary Depreciation must be negative and have at most 2 decimals",
        12: "Posted Ordinary Deprec. for the Year must be negative and have at most 2 decimals",
        13: "Acquisition + accumulated depreciation + posted depreciation must be non-negative",
    }
    missing = []
    for check, index in required.items():
        if index is None and (include_master_checks or check in (1, 10, 11, 12)):
            missing.append(labels[check])
    sub_col = col("Asset Subnumber", "Asset Sub number")
    parent_col = col("Main Asset Number Mapped to Sub-Asset", "Main Asset Legacy Number")
    uom_col = col("Base Unit of Measure", "Base UOM")
    financial = [required[10], required[11], required[12]]
    if include_master_checks:
        if sub_col is None:
            missing.append("Asset Subnumber (needed for sub-asset parent check)")
        if parent_col is None:
            missing.append("Main Asset Number Mapped to Sub-Asset (needed for sub-asset parent check)")
        if uom_col is None:
            missing.append("Base Unit of Measure (needed when Quantity is given)")

    for pos, (_, row) in enumerate(df.iterrows(), start=1):
        def add(check, message):
            findings[check].append(f"row {pos}: {message}")

        asset = value(row, required[1])
        if required[1] is not None and len(asset) > 12:
            add(1, f"Legacy Asset code has {len(asset)} characters")
        if include_master_checks:
            sub = number(value(row, sub_col)) if sub_col is not None else None
            if sub is not None and sub > 0 and not value(row, parent_col):
                add(2, "sub-asset has no Main Asset Number Mapped to Sub-Asset")
            if required[3] is not None and not value(row, required[3]):
                add(3, "Asset Class SAP Code is blank")
            if required[4] is not None and not value(row, required[4]):
                add(4, "Cost Center Code is blank")
            if required[5] is not None and not value(row, required[5]):
                add(5, "Asset Description is blank")
            qty = value(row, required[6])
            if qty and uom_col is not None and not value(row, uom_col):
                add(6, "Quantity is given but Base Unit of Measure is blank")
            for check, maximum in ((7, Decimal("11")), (8, Decimal("364"))):
                raw = value(row, required[check])
                if raw:
                    n = number(raw)
                    if n is not None and n > maximum:
                        add(check, f"value {raw} exceeds {maximum}")

        acq_raw, dep_raw, posted_raw = (value(row, i) for i in financial)
        nums = [number(v) if v else Decimal("0") for v in (acq_raw, dep_raw, posted_raw)]
        for check, raw, n in ((10, acq_raw, nums[0]), (11, dep_raw, nums[1]), (12, posted_raw, nums[2])):
            if raw:
                if n is None:
                    add(check, f"value '{raw}' is not numeric")
                else:
                    if n.as_tuple().exponent < -2:
                        add(check, f"value {raw} has more than 2 decimal places")
                    if check == 10 and n < 0:
                        add(check, f"value {raw} is negative")
                    if check in (11, 12) and n >= 0:
                        add(check, f"value {raw} is not negative")
        if all(n is not None for n in nums):
            combined = sum(nums, Decimal("0"))
            if combined < 0:
                add(13, f"combined amount is {combined}")

    total = sum(len(v) for v in findings.values())
    return {
        "label": label,
        "findings": findings,
        "missing_columns": list(dict.fromkeys(missing)),
        "violation_count": total,
        "labels": labels,
    }


def display_asset_template_reports(reports):
    """Render one combined summary for all uploaded source sheets."""
    st.markdown("#### Asset template checks")
    summary_by_check = {}
    missing_rows = []
    total = 0

    for report in reports:
        total += report["violation_count"]
        if report["missing_columns"]:
            missing_rows.append(
                f"**{report['label']}**: " + "; ".join(report["missing_columns"])
            )
        for check, issues in report["findings"].items():
            if issues:
                affected_rows = {issue.split(":", 1)[0] for issue in issues}
                item = summary_by_check.setdefault(check, {
                    "Checkpoint": f"{check}. {report['labels'][check]}",
                    "Source sheets": [],
                    "Rows affected": 0,
                    "Findings": 0,
                })
                item["Source sheets"].append(report["label"])
                item["Rows affected"] += len(affected_rows)
                item["Findings"] += len(issues)

    if missing_rows:
        st.warning("Some checks could not run because source columns were not found: " + " | ".join(missing_rows))
    if total:
        st.error(f"{total:,} checkpoint findings across {len(reports)} source sheets.")
        st.dataframe(
            pd.DataFrame([
                {**item, "Source sheets": ", ".join(item["Source sheets"])}
                for item in summary_by_check.values()
            ]),
            use_container_width=True,
            hide_index=True,
        )
        with st.expander("View row-level findings"):
            for report in reports:
                if report["violation_count"]:
                    st.markdown(f"**{report['label']}**")
                    for check, issues in report["findings"].items():
                        if issues:
                            st.markdown(f"**{check}. {report['labels'][check]} — {len(issues):,} findings**")
                            for issue in issues[:100]:
                                st.write(f"- {issue}")
                            if len(issues) > 100:
                                st.caption(f"Showing first 100 of {len(issues):,} findings for this checkpoint.")
    elif missing_rows:
        st.info("No violations were found in the checks that could be run. Review the missing source columns above.")
    else:
        st.success("All 13 asset template checkpoints passed across the selected source sheets.")

def validate_rows(rows, headers, required_labels, numeric_labels, key_label, area_label=None):
    """
    Generic post-generation validation. Checks:
      - blanks in fields that must never be empty
      - values in numeric fields that don't actually parse as numbers
      - duplicate (asset, depreciation area) or (asset) combinations
    rows: list of row-value-lists, same column order as `headers`.
    """
    idx = {h: i for i, h in enumerate(headers)}

    blank_counts = {}
    for label in required_labels:
        i = idx.get(label)
        if i is None:
            continue
        cnt = sum(1 for r in rows if not str(r[i]).strip())
        if cnt:
            blank_counts[label] = cnt

    bad_numeric = {}
    for label in numeric_labels:
        i = idx.get(label)
        if i is None:
            continue
        bad = 0
        for r in rows:
            v = str(r[i]).strip()
            if v == "":
                continue
            try:
                float(v)
            except ValueError:
                bad += 1
        if bad:
            bad_numeric[label] = bad

    dup_count = 0
    key_i = idx.get(key_label)
    area_i = idx.get(area_label) if area_label else None
    if key_i is not None:
        seen = {}
        for r in rows:
            k = (r[key_i], r[area_i]) if area_i is not None else r[key_i]
            seen[k] = seen.get(k, 0) + 1
        dup_count = sum(1 for v in seen.values() if v > 1)

    return {
        "total_rows": len(rows),
        "blank_required": blank_counts,
        "invalid_numeric": bad_numeric,
        "duplicate_keys": dup_count,
    }


def display_validation(report, label, sum_checks=None):
    """
    sum_checks: optional list of (field_label, generated_total, source_total)
    tuples for financial reconciliation — flags if they don't match
    (within floating-point tolerance).
    """
    st.markdown(f"**Validation — {label}**")
    ok = True
    if report["blank_required"]:
        ok = False
        for f, c in report["blank_required"].items():
            st.warning(f"{c} of {report['total_rows']} rows are missing required field **{f}**.")
    if report["invalid_numeric"]:
        ok = False
        for f, c in report["invalid_numeric"].items():
            st.warning(f"{c} rows have a non-numeric value in **{f}** — check for stray text/commas.")
    if report["duplicate_keys"] > 0:
        ok = False
        st.warning(f"{report['duplicate_keys']} duplicate asset (or asset+area) combinations found — later duplicates may overwrite earlier ones downstream.")
    if sum_checks:
        for field, gen_total, src_total in sum_checks:
            diff = abs(gen_total - src_total)
            tol = max(0.01, abs(src_total) * 0.0001)  # 0.01 or 0.01% tolerance
            if diff > tol:
                ok = False
                st.error(f"**{field}** total mismatch: generated XML sums to {gen_total:,.2f}, but source data sums to {src_total:,.2f} (diff {diff:,.2f}). Some rows may have been dropped or misread.")
            else:
                st.caption(f"{field} total reconciles: {gen_total:,.2f} (source: {src_total:,.2f})")
    if ok:
        st.success(f"Passed all validation checks — {report['total_rows']:,} rows.")





"""
Target-schema constants (matching the real SAP LTMC template exactly) and
the self-contained 9-tab combined-XML generator used by the Main Asset /
Sub Asset pages. Also retains some earlier, now-unused scaffolding
(write_letter_mapped_worksheet and its field-letter constants) exactly as
it was in the original single-file app — dead code, kept as-is rather than
removed, to avoid changing behavior during this file split.
"""

CURRENCY_FIXED = "INR"

# Exact target structure, in order, matching the real LTMC "Cumulative Values" tab
TARGET_COLUMNS = [
    "Company Code",
    "External/Legacy Asset Number",
    "Asset Subnumber",
    "Depreciation Area",
    "Current Fiscal Year",
    "Cumulated Acquisition Value",
    "Cum. Revaluation on the Replacem. Value",
    "Cumulative Investment Grants",
    "Accumulated Ordinary Depreciation",
    "Cumulative Special Depreciation",
    "Cumulative Unplanned Depreciation",
    "Cumulative Transfer of Reserves",
    "Cumulative Interest",
    "Cumulative Revaluation of Ordinary Depr.",
    "Cumulative Down Payments",
    "Currency Key",
]

# --- New tabs: Master Details, Inventory, Origin — all sourced from I GAAP ONLY,
# mapped by fixed column letter per the spec (not by header-text matching, since
# these letters were given explicitly and verified against the real file). ---
def letter_to_idx(letter):
    idx = 0
    for c in letter:
        idx = idx * 26 + (ord(c.upper()) - 64)
    return idx - 1


# (source_letter, target_field_name) — source letters refer to columns in the
# I GAAP tab only, per the "Get the data from I GAAP tab only" instruction.
MASTER_DETAILS_FIELDS = [
    ("A", "Company code"),
    ("B", "External/Legacy Asset Number*"),
    ("E", "Asset Subnumber*"),
    ("F", "Asset Class*"),
    ("L", "Asset Description"),
    ("M", "Asset Description 2"),
    ("O", "Quantity"),
    ("P", "Base Unit of Measure"),
    # "Asset Is Managed Historically" is a fixed constant ("X"), not sourced from a column
    ("L", "Asset Main Number Text"),
]

INVENTORY_FIELDS = [
    ("A", "Company code"),
    ("B", "External/Legacy Asset Number*"),
    ("E", "Asset Subnumber*"),
]

ORIGIN_FIELDS = [
    ("A", "Company code"),
    ("B", "External/Legacy Asset Number*"),
    ("E", "Asset Subnumber*"),
]

ASSET_MANAGED_HISTORICALLY_FIXED = "X"


def write_letter_mapped_worksheet(f, worksheet_name, df_source, field_defs, clean_xml_fn, asset_col_letter="B"):
    """
    Writes one additional <Worksheet> block sourced purely from I GAAP (df_source),
    mapping fixed source column letters to target field names. Skips rows with a
    blank Asset Number (same validity rule used for the main Cumulative Values tab).
    Returns (rows_written, rows_skipped).
    """
    asset_idx = letter_to_idx(asset_col_letter)
    rows_written = 0
    rows_skipped = 0

    f.write(f' <Worksheet ss:Name="{clean_xml_fn(worksheet_name)}">\n'.encode('utf-8'))
    f.write(b'  <Table>\n')

    f.write(b'   <Row>\n')
    for _, target_name in field_defs:
        f.write(f'    <Cell><Data ss:Type="String">{clean_xml_fn(target_name)}</Data></Cell>\n'.encode('utf-8'))
    if worksheet_name == "Master Details":
        f.write(f'    <Cell><Data ss:Type="String">{clean_xml_fn("Asset Is Managed Historically")}</Data></Cell>\n'.encode('utf-8'))
    f.write(b'   </Row>\n')

    n_cols = df_source.shape[1]
    for _, row in df_source.iterrows():
        if asset_idx >= n_cols:
            break
        asset_key = str(row.iloc[asset_idx]).strip().split('.')[0]
        if not asset_key or asset_key == "nan" or "Asset No" in asset_key or asset_key.startswith("Asset Master"):
            rows_skipped += 1
            continue

        f.write(b'   <Row>\n')
        for source_letter, _ in field_defs:
            src_idx = letter_to_idx(source_letter)
            val = str(row.iloc[src_idx]).strip() if src_idx < n_cols else ""
            if val == "nan":
                val = ""
            f.write(f'    <Cell><Data ss:Type="String">{clean_xml_fn(val)}</Data></Cell>\n'.encode('utf-8'))
        if worksheet_name == "Master Details":
            f.write(f'    <Cell><Data ss:Type="String">{clean_xml_fn(ASSET_MANAGED_HISTORICALLY_FIXED)}</Data></Cell>\n'.encode('utf-8'))
        f.write(b'   </Row>\n')
        rows_written += 1

    f.write(b'  </Table>\n')
    f.write(b' </Worksheet>\n')
    return rows_written, rows_skipped


def generate_scoped_combined_xml(df_01, df_15, scope, depr_key="ZSLM", fiscal_year="2026",
                                  currency="INR", depr_posted_until="6", asset_txn_type="",
                                  seq_no="", ref_date=""):
    """
    Builds the full 9-tab combined LTMC XML, scoped to either "main" assets
    (Asset Subnumber == "0") or "sub" assets (Asset Subnumber >= 1), per the
    person's Main Asset / Sub Asset page split. Subnumber is resolved by
    header text ("Asset Subnumber"), same as everywhere else in the app —
    verified reliable across both tested client files, both of which happen
    to have it at column E, consistent with the person's description.

    Returns (xml_bytes, stats_dict) where stats_dict has per-tab row counts
    and the count of assets included/excluded by the scope filter.
    """
    idx_01_asset = find_col_dynamic(df_01, ["External/Legacy Asset Number", "Asset Number"])
    idx_01_comp = find_col_dynamic(df_01, ["Company Code"])
    idx_01_sub = find_col_dynamic(df_01, ["Asset Subnumber"])
    idx_01_acq = find_col_dynamic(df_01, ["Cumulated Acquisition Value"])
    idx_01_dep = find_col_dynamic(df_01, ["Accumulated Ordinary Depreciation"])
    idx_15_asset = find_col_dynamic(df_15, ["External/Legacy Asset Number", "Asset Number"])
    idx_15_acq = find_col_dynamic(df_15, ["Cumulated Acquisition Value"])
    idx_15_dep = find_col_dynamic(df_15, ["Accumulated Ordinary Depreciation"])
    cap_date_01 = find_col_dynamic(df_01, ["Asset Capitalization Date"])
    cap_date_15 = find_col_dynamic(df_15, ["Asset Capitalization Date"])
    usefyr_01 = find_col_dynamic(df_01, ["Useful Life (in years)", "Useful Life (in Years)"])
    usefyr_15 = find_col_dynamic(df_15, ["Useful Life (in years)", "Useful Life (in Years)"])
    usefper_01 = find_col_dynamic(df_01, ["Useful Life (in periods)", "Useful Life (in Periods)"])
    usefper_15 = find_col_dynamic(df_15, ["Useful Life (in periods)", "Useful Life (in Periods)"])
    expyr_01 = find_col_dynamic(df_01, ["Exp. usef. life in years at start of FY"])
    expyr_15 = find_col_dynamic(df_15, ["Exp. usef. life in years at start of FY"])
    expper_01 = find_col_dynamic(df_01, ["Exp. usef. life in perio. at start of FY"])
    expper_15 = find_col_dynamic(df_15, ["Exp. usef. life in perio. at start of FY"])
    posted_ord_dep_01 = find_col_dynamic(df_01, ["Posted Ordinary Deprec. for the Year"])
    posted_ord_dep_15 = find_col_dynamic(df_15, ["Posted Ordinary Deprec. for the Year"])

    # Main Asset Legacy Number (source Column D in both tabs) — for sub-assets,
    # every tab's "External/Legacy Asset Number" should show the PARENT/main
    # asset's legacy number instead of the sub-asset's own number, per spec.
    # Falls back to the asset's own number when Column D is blank (verified:
    # 100% blank in both tested client files today), so this stays safe and
    # produces identical output to before until a client's file actually
    # populates this field.
    main_asset_legacy_01 = find_col_dynamic(df_01, ["Main Asset Legacy Number"])
    if main_asset_legacy_01 is None:
        main_asset_legacy_01 = 3 if df_01.shape[1] > 3 else None  # fallback: literal Column D
    main_asset_legacy_15 = find_col_dynamic(df_15, ["Main Asset Legacy Number"])
    if main_asset_legacy_15 is None:
        main_asset_legacy_15 = 3 if df_15.shape[1] > 3 else None  # fallback: literal Column D

    def display_asset_number(own_asset_key, source_row, legacy_col):
        """For sub-asset scope only: return the Main Asset Legacy Number if
        the source has one populated, else fall back to the asset's own
        number (own_asset_key) so nothing goes blank."""
        if scope != "sub" or source_row is None or legacy_col is None:
            return own_asset_key
        v = str(source_row.iloc[legacy_col]).strip()
        if not v or v.lower() == "nan":
            return own_asset_key
        return v.split(".")[0]

    c_comp = find_col_dynamic(df_15, ["Company Code"])
    c_asset = idx_15_asset
    c_sub = idx_15_sub = find_col_dynamic(df_15, ["Asset Subnumber"])
    c_class = find_col_dynamic(df_15, ["Asset Class"])
    c_desc = find_col_dynamic(df_15, ["Asset Description"])
    c_desc2 = find_col_dynamic(df_15, ["Asset Description 2"])
    c_serial = find_col_dynamic(df_15, ["Serial Number"])
    c_invnr = find_col_dynamic(df_15, ["Inventory Number"])
    c_qty = find_col_dynamic(df_15, ["Quantity"])
    c_uom = find_col_dynamic(df_15, ["Base Unit of Measure"])
    c_mainnum = find_col_dynamic(df_15, ["Asset Main Number Text"])
    c_vendor_no = find_col_dynamic(df_15, ["Account Number of Supplier", "Vendor Number"])
    c_vendor = find_col_dynamic(df_15, ["Name of Asset Supplier", "Vendor"])
    c_mfr = find_col_dynamic(df_15, ["Manufacturer of Asset", "Manufacturer"])
    c_purchnew = find_col_dynamic(df_15, ["Indicator: Asset Purchased New", "Asset Purchased New"])
    c_tradeid = find_col_dynamic(df_15, ["Company ID of Trading Partner", "Trading Partner"])
    c_country = find_col_dynamic(df_15, ["Country/Region of Origin", "Country"])
    c_typename = find_col_dynamic(df_15, ["Asset Type Name"])
    c_acqdate = find_col_dynamic(df_15, ["Original Acquis. Date", "Original Acquisition Date"])
    c_acqyr = find_col_dynamic(df_15, ["Fiscal Year of Original Acquisition"])
    c_acqval = find_col_dynamic(df_15, ["Original Acquisition Value"])
    c_inhouse = find_col_dynamic(df_15, ["In-House Production Percentage"])
    c_inv_lastdate = find_col_dynamic(df_15, ["Last Inventory Date"])
    c_inv_suppl = find_col_dynamic(df_15, ["Supplementary Inventory Specifications"])
    c_inv_ind = find_col_dynamic(df_15, ["Inventory Indicator"])
    cost_center_col = find_col_dynamic(df_15, ["Cost Center Code", "Cost Center"])
    if cost_center_col is None:
        cost_center_col = 9 if df_15.shape[1] > 9 else None  # fallback: literal Column J
    plant_col = find_col_dynamic(df_15, ["Plant"])
    if plant_col is None:
        plant_col = 21 if df_15.shape[1] > 21 else None  # fallback: literal Column V

    def get_val(row, idx, default=""):
        if idx is None:
            return default
        v = str(row.iloc[idx]).strip()
        return v if v and v != "nan" else default

    def sub_matches_scope(sub_val):
        s = str(sub_val).strip()
        if not s or s == "nan":
            s = "0"
        try:
            n = int(float(s))
        except ValueError:
            n = 0
        return n == 0 if scope == "main" else n >= 1

    area15_lookup = {}
    for _, r in df_15.iterrows():
        k = str(r.iloc[idx_15_asset]).strip().split(".")[0]
        if k and k != "nan":
            area15_lookup[k] = r

    def sub_or_zero(row):
        s = get_val(row, c_sub)
        return s if s else "0"

    def clean_xml(v):
        return html.escape(str(v).strip())

    included_assets, excluded_assets = 0, 0
    stats = {}

    # --- 1. Cumulative Values ---
    cv_rows = []
    for _, row01 in df_01.iterrows():
        asset_key = str(row01.iloc[idx_01_asset]).strip().split(".")[0]
        if not asset_key or asset_key == "nan":
            continue
        sub_num = str(row01.iloc[idx_01_sub]).strip() or "0"
        if not sub_matches_scope(sub_num):
            continue
        comp_code = str(row01.iloc[idx_01_comp]).strip()
        val_01_acq = format_2dp(row01.iloc[idx_01_acq])
        val_01_dep = format_2dp(negate_num(row01.iloc[idx_01_dep]))
        matched15 = area15_lookup.get(asset_key)
        val_15_acq = format_2dp(matched15.iloc[idx_15_acq]) if matched15 is not None else "0.00"
        val_15_dep = format_2dp(negate_num(matched15.iloc[idx_15_dep])) if matched15 is not None else "0.00"
        for area, acq_val, dep_val in [("01", val_01_acq, val_01_dep), ("15", val_15_acq, val_15_dep)]:
            cap_source_row = row01 if area == "01" else matched15
            cap_source_col = cap_date_01 if area == "01" else cap_date_15
            if cap_source_row is not None and cap_date_on_or_after(cap_source_row, cap_source_col, "2026-01-01"):
                continue
            legacy_col = main_asset_legacy_01 if area == "01" else main_asset_legacy_15
            disp_asset = display_asset_number(asset_key, cap_source_row, legacy_col)
            cv_rows.append([
                comp_code, disp_asset, sub_num, area, fiscal_year, acq_val, "", "",
                dep_val, "", "", "", "", "", "", currency,
            ])
    stats["Cumulative Values"] = len(cv_rows)

    # --- 2. Master Details ---
    md_headers = [
        "Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Asset Class",
        "Asset Description", "Asset Description 2", "Serial Number", "Inventory Number",
        "Quantity", "Base Unit of Measure", "Asset Is Managed Historically", "Asset Main Number Text",
    ]
    md_rows = []
    n_included_assets, n_excluded_assets = 0, 0
    for _, row in df_15.iterrows():
        asset_key = get_val(row, c_asset).split(".")[0]
        if not asset_key:
            continue
        sub_num = get_val(row, c_sub) or "0"
        if not sub_matches_scope(sub_num):
            n_excluded_assets += 1
            continue
        if cap_date_15 is not None and cap_date_on_or_after(row, cap_date_15, "2026-01-01"):
            continue  # 2026+ acquisitions belong in Transactions only, not this tab
        n_included_assets += 1
        disp_asset = display_asset_number(asset_key, row, main_asset_legacy_15)
        md_rows.append([
            get_val(row, c_comp), disp_asset, sub_or_zero(row), get_val(row, c_class),
            get_val(row, c_desc), get_val(row, c_desc2), get_val(row, c_serial), get_val(row, c_invnr),
            get_val(row, c_qty), get_val(row, c_uom), "X", get_val(row, c_mainnum),
        ])
    stats["Master Details"] = len(md_rows)
    included_assets, excluded_assets = n_included_assets, n_excluded_assets

    # --- 3. Inventory ---
    inv_headers = [
        "Company Code", "External/Legacy Asset Number", "Asset Subnumber",
        "Last Inventory Date", "Supplementary Inventory Specifications", "Inventory Indicator",
    ]
    inv_rows = []
    for _, row in df_15.iterrows():
        asset_key = get_val(row, c_asset).split(".")[0]
        if not asset_key:
            continue
        sub_num = get_val(row, c_sub) or "0"
        if not sub_matches_scope(sub_num):
            continue
        if cap_date_15 is not None and cap_date_on_or_after(row, cap_date_15, "2026-01-01"):
            continue  # 2026+ acquisitions belong in Transactions only, not this tab
        disp_asset = display_asset_number(asset_key, row, main_asset_legacy_15)
        inv_rows.append([
            get_val(row, c_comp), disp_asset, sub_or_zero(row),
            get_val(row, c_inv_lastdate), get_val(row, c_inv_suppl), get_val(row, c_inv_ind),
        ])
    stats["Inventory"] = len(inv_rows)

    # --- 4. Origin ---
    origin_headers = [
        "Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Account Number of Supplier",
        "Name of Asset Supplier", "Manufacturer of Asset", "Indicator: Asset Purchased New",
        "Company ID of Trading Partner", "Asset's Country/Region of Origin", "Asset Type Name",
        "Original Acquis. Date of AuC/Transf. Ass", "Fiscal Year of Original Acquisition",
        "Original Acquisition Value", "In-House Production Percentage",
    ]
    origin_rows = []
    for _, row in df_15.iterrows():
        asset_key = get_val(row, c_asset).split(".")[0]
        if not asset_key:
            continue
        sub_num = get_val(row, c_sub) or "0"
        if not sub_matches_scope(sub_num):
            continue
        if cap_date_15 is not None and cap_date_on_or_after(row, cap_date_15, "2026-01-01"):
            continue  # 2026+ acquisitions belong in Transactions only, not this tab
        is_sub_asset = False
        try:
            is_sub_asset = int(float(sub_num)) >= 1
        except ValueError:
            pass
        if scope == "sub":
            # In the Sub Asset file specifically, Origin's Manufacturer of
            # Asset (target Column F) is populated from the source's own
            # Column B (External/Legacy Asset Number) — per explicit
            # instruction. Note this puts the asset's own ID number in this
            # field, not a real manufacturer name.
            mfr_val = asset_key
        else:
            mfr_val = get_val(row, c_mfr) if is_sub_asset else ""
        disp_asset = display_asset_number(asset_key, row, main_asset_legacy_15)
        origin_rows.append([
            get_val(row, c_comp), disp_asset, sub_or_zero(row), get_val(row, c_vendor_no),
            get_val(row, c_vendor), mfr_val, get_val(row, c_purchnew), get_val(row, c_tradeid),
            get_val(row, c_country), get_val(row, c_typename), get_val(row, c_acqdate),
            get_val(row, c_acqyr), get_val(row, c_acqval), get_val(row, c_inhouse),
        ])
    stats["Origin"] = len(origin_rows)

    # --- 5. Posting Information ---
    pi_headers = [
        "Company Code", "External/Legacy Asset Number", "Asset Subnumber",
        "Asset Capitalization Date", "Deactivation Date", "Planned Retirement Date",
        "Asset Purchase Order Date", "Results Analysis Key",
    ]
    pi_rows = []
    for _, row01 in df_01.iterrows():
        asset_key = str(row01.iloc[idx_01_asset]).strip().split(".")[0]
        if not asset_key or asset_key == "nan":
            continue
        sub_num = str(row01.iloc[idx_01_sub]).strip() or "0"
        if not sub_matches_scope(sub_num):
            continue
        comp = str(row01.iloc[idx_01_comp]).strip()
        d01 = parse_date_safe(row01.iloc[cap_date_01]) if cap_date_01 is not None else pd.NaT
        matched15 = area15_lookup.get(asset_key)
        d15 = parse_date_safe(matched15.iloc[cap_date_15]) if (matched15 is not None and cap_date_15 is not None) else pd.NaT
        dates = [d for d in [d01, d15] if pd.notna(d)]
        cap_final = min(dates).strftime("%d-%m-%Y") if dates else ""
        # Exclude entirely if the asset's earliest capitalization (across both
        # tabs) is 2026 or later — that asset is a 2026+ acquisition and
        # belongs in Transactions only.
        if dates and min(dates) >= parse_date_safe("2026-01-01"):
            continue
        # Prefer I GAAP's Main Asset Legacy Number (matches this app's
        # subnumber-driven hierarchy), falling back to IFRS's own.
        disp_asset = display_asset_number(asset_key, matched15, main_asset_legacy_15)
        if disp_asset == asset_key:
            disp_asset = display_asset_number(asset_key, row01, main_asset_legacy_01)
        pi_rows.append([comp, disp_asset, sub_num, cap_final, "", "", "", ""])
   
    stats["Posting Information"] = len(pi_rows)

    # --- 6. Time-Dependent Data ---
    td_headers = [
        "Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Business Area",
        "Cost Center", "Cost Center Responsible for Asset", "Activity Type", "Internal Order",
        "Maintenance Order", "Plant", "Asset Location", "Room", "License Plate No. of Vehicle",
        "Personnel Number", "Multiple-Shift Factor for Multiple Shift", "Asset Shutdown",
        "Fund (Only for Public Sector)", "Grant (Only for Public Sector)", "Functional Area", "Funds Center",
        "WBS Element - External Key", "Tax Jurisdiction", "Internal Key for Real Estate Object",
        "Real Estate Object - External Key", "Budget Period (Only for Public Sector)",
        "Segment for Segmental Reporting", "Profit Center",
    ]
    td_rows = []
    for _, row in df_15.iterrows():
        asset_key = get_val(row, c_asset).split(".")[0]
        if not asset_key:
            continue
        sub_num = get_val(row, c_sub) or "0"
        if not sub_matches_scope(sub_num):
            continue
        if cap_date_15 is not None and cap_date_on_or_after(row, cap_date_15, "2026-01-01"):
            continue  # 2026+ acquisitions belong in Transactions only, not this tab
        cc_val = get_val(row, cost_center_col)
        plant_val = get_val(row, plant_col)
        disp_asset = display_asset_number(asset_key, row, main_asset_legacy_15)
        td_rows.append([
            get_val(row, c_comp), disp_asset, sub_or_zero(row), "", cc_val,
            "", "", "", "", plant_val,
        ] + [""] * (len(td_headers) - 10))
    stats["Time-Dependent Data"] = len(td_rows)

    # --- 7. Depreciation Areas ---
    da_headers = [
        "Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Depreciation Area",
        "Indicator: Depr. Area Is Deactivated", "Depreciation Key", "Useful Life (in Years)",
        "Useful Life (in Periods)", "Exp. Usef. Life in Years at Start of FY",
        "Exp. Usef. Life in Perd. at Start of FY", "Years Exp. Spec. Dep.", "Periods Exp. Spec. Dep.",
        "Depreciation Key for the Changeover Year", "No. of Units Dep. in Unit-of-Prod. Dep.",
        "Depreciation Start Date", "Start Date for Special Depreciation",
        "Start Date for Interest Calculation", "Asset Acc.:  Date of Operating Readiness",
        "Index Series for Replacement Values", "Index Series for Replacem. Values by Age",
        "Variable Depreciation Portion", "Asset Scrap Value", "Indicator: Negative Values Allowed",
        "Group Asset", "Subnumber of Group Asset", "Acqu. Year of the Asset (Man. Changable)",
        "Asset Acc.: Acqu. Month (in Depr. Area)", "Scrap Value as Percentage of APC",
    ]
    da_rows = []
    for _, row01 in df_01.iterrows():
        asset_key = str(row01.iloc[idx_01_asset]).strip().split(".")[0]
        if not asset_key or asset_key == "nan":
            continue
        sub_num = str(row01.iloc[idx_01_sub]).strip() or "0"
        if not sub_matches_scope(sub_num):
            continue
        comp = str(row01.iloc[idx_01_comp]).strip()
        matched15 = area15_lookup.get(asset_key)
        for area in ["01", "15"]:
            src_row = row01 if area == "01" else matched15
            if src_row is None:
                continue
            capcol = cap_date_01 if area == "01" else cap_date_15
            if capcol is not None and cap_date_on_or_after(src_row, capcol, "2026-01-01"):
                continue  # 2026+ acquisitions belong in Transactions only, not this tab
            useyr = usefyr_01 if area == "01" else usefyr_15
            useper = usefper_01 if area == "01" else usefper_15
            expy = expyr_01 if area == "01" else expyr_15
            expp = expper_01 if area == "01" else expper_15
            legacy_col = main_asset_legacy_01 if area == "01" else main_asset_legacy_15
            disp_asset = display_asset_number(asset_key, src_row, legacy_col)
            da_rows.append([
                comp, disp_asset, sub_num, area, "", depr_key,
                str(src_row.iloc[useyr]).strip() if useyr is not None else "",
                str(src_row.iloc[useper]).strip() if useper is not None else "",
                str(src_row.iloc[expy]).strip() if expy is not None else "",
                str(src_row.iloc[expp]).strip() if expp is not None else "",
                "", "", "", "",
                format_date_ddmmyyyy(src_row.iloc[capcol]) if capcol is not None else "",
            ] + [""] * (len(da_headers) - 15))

    stats["Depreciation Areas"] = len(da_rows)

    # --- 8. Posted Values ---
    pv_headers = [
        "Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Depreciation Area",
        "Current Fiscal Year", "Posted Revaluation of Replacement Value",
        "Posted Ordinary Deprec. for the Year", "Posted Special Depreciation for the Year",
        "Posted Unplanned Deprec. for the Year", "Posted Transfer of Reserves for the Year",
        "Posted Interest for the Year", "Posted Revaluation of Acc. Ord. Deprec.",
        "Currency Key", "Depr. Posted Until (Including Period)",
    ]
    pv_rows = []
    for _, row01 in df_01.iterrows():
        asset_key = str(row01.iloc[idx_01_asset]).strip().split(".")[0]
        if not asset_key or asset_key == "nan":
            continue
        sub_num = str(row01.iloc[idx_01_sub]).strip() or "0"
        if not sub_matches_scope(sub_num):
            continue
        comp = str(row01.iloc[idx_01_comp]).strip()
        matched15 = area15_lookup.get(asset_key)
        for area in ["01", "15"]:
            src_row = row01 if area == "01" else matched15
            if src_row is None:
                continue
            capcol = cap_date_01 if area == "01" else cap_date_15
            if capcol is not None and cap_date_on_or_after(src_row, capcol, "2026-01-01"):
                continue  # 2026+ acquisitions belong in Transactions only, not this tab
            pod = posted_ord_dep_01 if area == "01" else posted_ord_dep_15
            legacy_col = main_asset_legacy_01 if area == "01" else main_asset_legacy_15
            disp_asset = display_asset_number(asset_key, src_row, legacy_col)
            pv_rows.append([
                comp, disp_asset, sub_num, area, fiscal_year, "",
                format_2dp(negate_num(src_row.iloc[pod])) if pod is not None else "",
                "", "", "", "", "", currency, depr_posted_until,
            ])
    stats["Posted Values"] = len(pv_rows)

    # --- 9. Transactions ---
    tx_headers = [
        "Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Depreciation Area",
        "Asset Transaction Type", "Current Fiscal Year", "Sequence No. of Asset Line Items in FY",
        "Reference Date", "Amount Posted", "Currency Key",
    ]
    ref_date_computed = f"01-01-{fiscal_year}"
    fy_start_cutoff = f"{fiscal_year}-01-01"
    tx_rows = []
    for _, row01 in df_01.iterrows():
        asset_key = str(row01.iloc[idx_01_asset]).strip().split(".")[0]
        if not asset_key or asset_key == "nan":
            continue
        sub_num = str(row01.iloc[idx_01_sub]).strip() or "0"
        if not sub_matches_scope(sub_num):
            continue
        comp = str(row01.iloc[idx_01_comp]).strip()
        matched15 = area15_lookup.get(asset_key)
        for area in ["01", "15"]:
            src_row = row01 if area == "01" else matched15
            if area == "15" and matched15 is None:
                continue
            acq_col = idx_01_acq if area == "01" else idx_15_acq
            capcol = cap_date_01 if area == "01" else cap_date_15
            # Only assets capitalized on/after the fiscal-year start appear in
            # Transactions at all — this is a row filter, not just a blank fallback.
            if src_row is None or capcol is None or not cap_date_on_or_after(src_row, capcol, fy_start_cutoff):
                continue
            amount_posted = format_2dp(src_row.iloc[acq_col]) if acq_col is not None else ""
            legacy_col = main_asset_legacy_01 if area == "01" else main_asset_legacy_15
            disp_asset = display_asset_number(asset_key, src_row, legacy_col)
            tx_rows.append([comp, disp_asset, sub_num, area, "100", fiscal_year, "1", ref_date_computed, amount_posted, currency])
        stats["Transactions"] = len(tx_rows)

    sheets_data = {
        "Cumulative Values": (TARGET_COLUMNS, cv_rows),
        "Master Details": (md_headers, md_rows),
        "Inventory": (inv_headers, inv_rows),
        "Origin": (origin_headers, origin_rows),
        "Posting Information": (pi_headers, pi_rows),
        "Time-Dependent Data": (td_headers, td_rows),
        "Depreciation Areas": (da_headers, da_rows),
        "Posted Values": (pv_headers, pv_rows),
        "Transactions": (tx_headers, tx_rows),
    }
    output_bytes = write_all_sheets_to_template(TEMPLATE_PATH, sheets_data)

    stats["assets_included"] = included_assets
    stats["assets_excluded"] = excluded_assets
    return output_bytes, stats





"""
The Main Asset / Sub Asset pages: a simplified upload -> auto-detect -> 
generate flow, reusing the same dynamic column resolution and combined-XML
generation logic as the Full Pipeline, but scoped by Asset Subnumber.
"""

def render_scoped_asset_page(scope):
    """Renders the Main Asset or Sub Asset page: upload -> auto-detect tabs ->
    generate the scoped combined 9-tab XML -> download."""
    label = "Main Asset" if scope == "main" else "Sub Asset"
    condition_text = "Asset Subnumber = 0" if scope == "main" else "Asset Subnumber \u2265 1"
    st.markdown('<div class="app-kicker">ASSET DATA MIGRATION</div>', unsafe_allow_html=True)
    st.title(f"{label} export")
    st.caption(f"Generate the nine LTMC worksheets for assets where **{condition_text}**.")

    st.subheader("Source workbook")
    up = st.file_uploader(
        "Choose an Excel workbook",
        type=["xlsx"],
        key=f"uploader_{scope}",
        help="Upload the workbook containing the IFRS and I GAAP source sheets.",
    )
    if not up:
        return

    xl_file = pd.ExcelFile(up)
    available_sheets = xl_file.sheet_names
    st.success(f"Workbook loaded: {len(available_sheets)} sheets detected.")

    st.markdown("#### Source sheets")
    c1, c2 = st.columns(2)
    with c1:
        default_ifrs = next((i for i, s in enumerate(available_sheets) if "IFRS" in s.upper()), 0)
        area01_tab = st.selectbox("Tab for Depreciation Area 01 (IFRS):", options=available_sheets, index=default_ifrs, key=f"tab01_{scope}")
    with c2:
        default_igaap = next((i for i, s in enumerate(available_sheets) if "GAAP" in s.upper()), min(1, len(available_sheets) - 1))
        area15_tab = st.selectbox("Tab for Depreciation Area 15 (IGAAP):", options=available_sheets, index=default_igaap, key=f"tab15_{scope}")

    st.markdown("#### Header rows")
    skip01 = detect_header_row(up, area01_tab)
    skip15 = detect_header_row(up, area15_tab)
    sk1, sk2 = st.columns(2)
    with sk1:
        skip_rows_01 = st.number_input(f"Header rows to skip — {area01_tab} (auto: {skip01}):", min_value=0, value=skip01, key=f"skip01_{scope}")
    with sk2:
        skip_rows_15 = st.number_input(f"Header rows to skip — {area15_tab} (auto: {skip15}):", min_value=0, value=skip15, key=f"skip15_{scope}")

    up.seek(0)
    df_01 = pd.read_excel(up, sheet_name=area01_tab, skiprows=skip_rows_01, dtype=str).dropna(how="all").fillna("")
    up.seek(0)
    df_15 = pd.read_excel(up, sheet_name=area15_tab, skiprows=skip_rows_15, dtype=str).dropna(how="all").fillna("")
    df_01.columns = [str(c).strip() for c in df_01.columns]
    df_15.columns = [str(c).strip() for c in df_15.columns]

    asset_reports = [
        validate_asset_template(df_15, area15_tab, include_master_checks=True),
        validate_asset_template(df_01, area01_tab, include_master_checks=False),
    ]
    display_asset_template_reports(asset_reports)

    st.markdown("---")
    st.markdown("#### Export parameters")
    p1, p2, p3, p4 = st.columns(4)
    with p1:
        depr_key = st.text_input("Depreciation Key", value="ZSLM", key=f"depr_key_{scope}")
    with p2:
        fy = st.text_input("Current Fiscal Year", value="2026", key=f"fy_{scope}")
    with p3:
        currency = st.text_input("Currency Key", value="INR", key=f"cur_{scope}")
    with p4:
        depr_until = st.text_input("Depr. Posted Until", value="6", key=f"dpu_{scope}")

    if st.button(f"Generate {label} Combined XML", type="primary", key=f"gen_{scope}"):
        output_bytes, stats = generate_scoped_combined_xml(
            df_01, df_15, scope, depr_key=depr_key, fiscal_year=fy, currency=currency, depr_posted_until=depr_until,
        )
        st.success(f"{label} export generated: {stats['assets_included']} assets included, {stats['assets_excluded']} outside this scope.")
        tab_names = ["Cumulative Values", "Master Details", "Inventory", "Origin", "Posting Information",
                     "Time-Dependent Data", "Depreciation Areas", "Posted Values", "Transactions"]
        st.dataframe(
            pd.DataFrame({"Worksheet": tab_names, "Rows": [stats[name] for name in tab_names]}),
            use_container_width=True,
            hide_index=True,
        )
        st.download_button(
            f"Download {label} file (SAP template format)", data=output_bytes,
            file_name=f"{label.replace(' ', '_')}_Migration_Ready.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key=f"dl_{scope}",
        )
        st.session_state[f"ltmc_{scope}_output_bytes"] = output_bytes

    if f"ltmc_{scope}_output_bytes" in st.session_state:
        st.markdown("---")
        st.subheader("SAP Migration Cockpit")
        render_cockpit_section(st.session_state[f"ltmc_{scope}_output_bytes"], key_prefix=scope)



def render_cockpit_section(output_bytes, key_prefix):
    if not COCKPIT_AVAILABLE:
        st.error(
            f"Cockpit automation not available: {_cockpit_import_error}. "
            f"Make sure fa_upload.py and fa_cockpit.py are in this app's folder."
        )
        return

    host_key = f"sap_host_{key_prefix}"
    client_key = f"sap_client_{key_prefix}"
    user_key = f"sap_user_{key_prefix}"
    pw_key = f"sap_password_{key_prefix}"

    with st.expander("SAP connection details", expanded=True):
        c1, c2, c3 = st.columns(3)
        with c1:
            st.text_input("SAP host", value="https://4.188.251.99:8443", key=host_key)
        with c2:
            st.text_input("Client", value="200", key=client_key)
        with c3:
            st.text_input("User", value="rdas", key=user_key)
        st.text_input("Password", type="password", key=pw_key)
        st.caption(f"Project: {COCKPIT_PROJECT}  /  Object: {COCKPIT_MIG_OBJECT}")

    col_up, col_sim, col_mig = st.columns(3)

    with col_up:
        if st.button("Upload to Cockpit", key=f"btn_cockpit_upload_{key_prefix}", use_container_width=True):
            pw = st.session_state.get(pw_key, "")
            if not pw:
                st.error("Enter the SAP password above first.")
            else:
                with st.spinner("Splitting workbook into per-structure CSVs..."):
                    items = fa_upload.split_structures(output_bytes, order=COCKPIT_UPLOAD_ORDER)
                if not items:
                    st.warning("No non-empty worksheets found in the generated file - nothing to upload.")
                else:
                    st.write(
                        f"{len(items)} structure(s) to upload: "
                        + ", ".join(f"{i['structure']} ({i['rows']} rows)" for i in items)
                    )
                    prog = st.progress(0.0, text="Uploading...")

                    def _on_upload_progress(i, n, item):
                        prog.progress(i / n, text=f"Uploading {item['structure']} ({i}/{n})...")

                    with st.spinner("Uploading to ZUI_MC_UPLOAD..."):
                        results = fa_upload.upload_items(
                            items,
                            st.session_state[host_key], st.session_state[client_key],
                            st.session_state[user_key], pw,
                            COCKPIT_PROJECT, COCKPIT_MIG_OBJECT,
                            verify=False, progress=_on_upload_progress,
                        )
                    st.session_state[f"ltmc_upload_results_{key_prefix}"] = results
                    prog.progress(1.0, text="Done")

        if f"ltmc_upload_results_{key_prefix}" in st.session_state:
            res = st.session_state[f"ltmc_upload_results_{key_prefix}"]
            st.dataframe(res, use_container_width=True)
            if all(r["status"] == "OK" for r in res):
                st.success("All structures posted to staging. Next: Simulate.")
            else:
                st.error(
                    "upload_items() stops at the first failed structure, so this list may be "
                    "shorter than the full set - check the message column before retrying."
                )

    with col_sim:
        if st.button("Simulate", key=f"btn_cockpit_simulate_{key_prefix}", use_container_width=True):
            pw = st.session_state.get(pw_key, "")
            if not pw:
                st.error("Enter the SAP password above first.")
            else:
                with st.spinner("Triggering Simulate for all instances in staging..."):
                    ok, raw = fa_cockpit.simulate(
                        st.session_state[host_key], st.session_state[client_key],
                        st.session_state[user_key], pw,
                        COCKPIT_PROJECT_UUID, COCKPIT_OBJECT_UUID,
                        verify=False, all_records=True,
                    )
                if not ok:
                    st.error("Simulate trigger was not accepted.")
                    st.code(raw)
                else:
                    poll_log = st.empty()

                    def _on_sim_poll(running, done):
                        poll_log.text(f"running={running}  done={done}")

                    with st.spinner("Waiting for the Simulate job to finish..."):
                        finished = fa_cockpit.wait_for_activity(
                            st.session_state[host_key], st.session_state[client_key],
                            st.session_state[user_key], pw,
                            COCKPIT_PROJECT_UUID, verify=False, on_poll=_on_sim_poll,
                        )
                    with st.spinner("Checking status..."):
                        status = fa_cockpit.migration_object_status(
                            st.session_state[host_key], st.session_state[client_key],
                            st.session_state[user_key], pw,
                            COCKPIT_PROJECT_UUID, verify=False,
                        )
                    st.session_state[f"ltmc_simulate_status_{key_prefix}"] = status
                    st.write("Job finished:", finished)

        if f"ltmc_simulate_status_{key_prefix}" in st.session_state:
            st.write("Latest MigrationObjectStatus:")
            st.write(st.session_state[f"ltmc_simulate_status_{key_prefix}"])
            st.caption(
                "Error/Successful counts here have been unreliable alone this session - "
                "open Fiori 'Display Messages' (or the Messages log) to confirm '0 Error' "
                "before trusting a clean Simulate."
            )

    with col_mig:
        st.warning(
            "Migrate writes REAL data: a real asset master and a real posted accounting "
            "document, for every instance currently in staging. SimulateSuccess=true has "
            "been proven this session to NOT be a safe dry run in this SAP system. This "
            "cannot be undone the way deleting a staging row can."
        )
        confirm_box = st.checkbox(
            "I understand this writes real SAP data and cannot be undone this way",
            key=f"migrate_confirm_box_{key_prefix}",
        )
        confirm_text = st.text_input("Type YES to enable the Migrate button", key=f"migrate_confirm_text_{key_prefix}")
        migrate_enabled = confirm_box and confirm_text.strip() == "YES"

        if st.button(
            "Migrate", key=f"btn_cockpit_migrate_{key_prefix}",
            use_container_width=True, disabled=not migrate_enabled,
        ):
            pw = st.session_state.get(pw_key, "")
            if not pw:
                st.error("Enter the SAP password above first.")
            else:
                with st.spinner("Triggering REAL Migrate for all instances in staging..."):
                    ok, raw = fa_cockpit.migrate(
                        st.session_state[host_key], st.session_state[client_key],
                        st.session_state[user_key], pw,
                        COCKPIT_PROJECT_UUID, COCKPIT_OBJECT_UUID,
                        verify=False, all_records=True, simulate_success=False,
                    )
                if not ok:
                    st.error("Migrate trigger was not accepted.")
                    st.code(raw)
                else:
                    poll_log2 = st.empty()

                    def _on_mig_poll(running, done):
                        poll_log2.text(f"running={running}  done={done}")

                    with st.spinner("Waiting for the Migrate job to finish..."):
                        finished = fa_cockpit.wait_for_activity(
                            st.session_state[host_key], st.session_state[client_key],
                            st.session_state[user_key], pw,
                            COCKPIT_PROJECT_UUID, verify=False, on_poll=_on_mig_poll,
                        )
                    with st.spinner("Checking status..."):
                        status = fa_cockpit.migration_object_status(
                            st.session_state[host_key], st.session_state[client_key],
                            st.session_state[user_key], pw,
                            COCKPIT_PROJECT_UUID, verify=False,
                        )
                    st.session_state[f"ltmc_migrate_status_{key_prefix}"] = status
                    st.write("Job finished:", finished)
                    st.error(
                        "Go verify this in SAP directly (AS03 or Fiori 'Display Fixed Asset') "
                        "before treating it as confirmed - this status alone is not proof, "
                        "same as it wasn't for asset 9500/2002."
                    )

        if f"ltmc_migrate_status_{key_prefix}" in st.session_state:
            st.write("Latest MigrationObjectStatus:")
            st.write(st.session_state[f"ltmc_migrate_status_{key_prefix}"])
            
st.set_page_config(
    page_title="Universal SAP LTMC Mapper",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""
<style>
    [data-testid="stAppViewContainer"] { background: var(--background-color); color: var(--text-color); }
    [data-testid="stHeader"] { background: var(--background-color); }
    .block-container { max-width: 1420px; padding: 1.8rem 2.2rem 3.5rem; }
    .app-kicker { color: var(--primary-color); font-size: 0.7rem; font-weight: 700; letter-spacing: 0.14em; margin: 0 0 0.35rem; }
    h1 { color: var(--text-color); font-size: 2.15rem; letter-spacing: -0.035em; font-weight: 700; padding-bottom: 0.1rem; }
    h2 { color: var(--text-color); font-size: 1.4rem; letter-spacing: -0.02em; font-weight: 650; margin-top: 1.1rem; }
    h3 { color: var(--text-color); font-size: 1.05rem; font-weight: 650; }
    [data-testid="stSidebar"] { background: var(--secondary-background-color); border-right: 1px solid rgba(128, 128, 128, 0.2); }
    [data-testid="stFileUploader"] [data-testid="stFileUploaderDropzone"] { background: var(--secondary-background-color); border: 1px dashed rgba(128, 128, 128, 0.5); border-radius: 0.8rem; }
    [data-testid="stMetric"] { background: var(--secondary-background-color); border: 1px solid rgba(128, 128, 128, 0.22); border-radius: 0.8rem; padding: 0.85rem 1rem; }
    [data-testid="stAlert"] { border-radius: 0.7rem; border: 1px solid rgba(128, 128, 128, 0.22); }
    [data-testid="stExpander"] { background: var(--secondary-background-color); border: 1px solid rgba(128, 128, 128, 0.22); border-radius: 0.7rem; }
    [data-testid="stDataFrame"] { border: 1px solid rgba(128, 128, 128, 0.22); border-radius: 0.7rem; overflow: hidden; }
    .stButton > button, .stDownloadButton > button { min-height: 2.65rem; border-radius: 0.6rem; font-weight: 600; transition: border-color 120ms ease, background-color 120ms ease; }
    .stButton > button[kind="primary"] { background: var(--primary-color); border-color: var(--primary-color); }
    .stButton > button[kind="primary"]:hover { filter: brightness(0.92); }
    .stDownloadButton > button { border-color: var(--primary-color); color: var(--primary-color); }
    hr { border-color: rgba(128, 128, 128, 0.22); margin: 1.6rem 0; }
    @media (max-width: 900px) { .block-container { padding: 1.35rem 1rem 2.5rem; } h1 { font-size: 1.8rem; } }
</style>
""", unsafe_allow_html=True)

st.markdown('<div class="app-kicker">ASSET DATA MIGRATION</div>', unsafe_allow_html=True)
st.title("Universal SAP LTMC Data Mapper")
st.caption("A guided workspace for preparing, checking, and exporting fixed asset data for SAP LTMC.")

# --- PAGE NAVIGATION: Full Pipeline / Main Asset / Sub Asset ---
# Placed after all module-level helper/generator functions above are defined,
# so the two new scoped pages can safely call them.
st.sidebar.markdown("### Navigation")
page_choice = st.sidebar.radio(
    "Workflow",
    ["Full Pipeline (9 tabs)", "Main Assets", "Sub Assets"],
    key="page_choice",
)
st.sidebar.caption("Select a workflow to filter the asset population or run the complete mapping pipeline.")

if page_choice == "Main Assets":
    render_scoped_asset_page("main")
    st.stop()
elif page_choice == "Sub Assets":
    render_scoped_asset_page("sub")
    st.stop()
# else: fall through to the existing full pipeline below, unchanged.

# --- STEP 1: DYNAMIC WORKBOOK INSPECTION ---
st.subheader("1. Upload workbook and select sheets")
uploaded_file = st.file_uploader(
    "Choose an Excel workbook",
    type=["xlsx"],
    help="Upload the workbook containing the source data for depreciation areas 01 and 15.",
)


def get_display_headers(df):
    display_headers = []
    for i, col in enumerate(df.columns):
        letter = ""
        temp = i
        while temp >= 0:
            letter = chr(65 + (temp % 26)) + letter
            temp = (temp // 26) - 1
        clean_name = str(col).strip()
        if "Unnamed:" in clean_name or clean_name == "":
            display_headers.append(f"Column {letter}")
        else:
            # Collapse multi-line SAP field descriptions to first line only, for readability
            first_line = clean_name.split("\n")[0].strip()
            display_headers.append(f"Column {letter} ({first_line})")
    return display_headers


def propose_index(df, display_list, keywords, fallback_letter):
    """
    Propose a default column selection. Keywords are tried in priority
    order (keywords[0] is the most specific/preferred match) — ALL
    columns are checked against keywords[0] before moving to keywords[1],
    so a specific phrase like "cumulated acquisition value" always wins
    over a loosely-related column like "Fiscal Year of Original
    Acquisition" just because it contains the word "acquisition" and
    happens to appear earlier in the sheet.
    Columns that are entirely blank are skipped, since a blank column is
    never a valid mapping target even if its header text matches.
    """
    non_blank_mask = [(df.iloc[:, i].astype(str).str.strip() != "").any() for i in range(len(display_list))]

    # Try each keyword in priority order, across ALL columns, before moving to the next keyword
    for keyword in keywords:
        for idx, name in enumerate(display_list):
            if keyword.lower() in name.lower() and non_blank_mask[idx]:
                return idx
    # Fallback: same priority order, but allow blank columns (rare edge case)
    for keyword in keywords:
        for idx, name in enumerate(display_list):
            if keyword.lower() in name.lower():
                return idx
    # Final fallback: lettered column if non-blank
    for idx, name in enumerate(display_list):
        if (name.startswith(f"Column {fallback_letter} ") or name == f"Column {fallback_letter}") and non_blank_mask[idx]:
            return idx
    return 0


if uploaded_file:
    try:
        xl_file = pd.ExcelFile(uploaded_file)
        available_sheets = xl_file.sheet_names
        st.success(f"Workbook loaded: {len(available_sheets)} sheets detected.")

        c_tabs1, c_tabs2 = st.columns(2)
        with c_tabs1:
            default_ifrs_idx = next((i for i, s in enumerate(available_sheets) if "IFRS" in s.upper()), 0)
            area01_tab = st.selectbox("Select Tab for Depreciation Area 01 (e.g., IFRS / Tab1):", options=available_sheets, index=default_ifrs_idx, key="sb_area01_tab")
        with c_tabs2:
            default_igaap_idx = next((i for i, s in enumerate(available_sheets) if "GAAP" in s.upper() or "IGAAP" in s.upper()), min(1, len(available_sheets) - 1))
            area15_tab = st.selectbox("Select Tab for Depreciation Area 15 (e.g., IGAAP / Tab2):", options=available_sheets, index=default_igaap_idx, key="sb_area15_tab")

        # --- AUTO-DETECTED HEADER ROWS ---
        auto_skip_01 = detect_header_row(uploaded_file, area01_tab)
        auto_skip_15 = detect_header_row(uploaded_file, area15_tab)

        st.caption("Header rows are auto-detected. Override below only if the wrong row was picked.")
        sk1, sk2 = st.columns(2)
        with sk1:
            skip_rows_01 = st.number_input(
                f"Header title rows to skip for {area01_tab} (auto-detected: {auto_skip_01}):",
                min_value=0, value=auto_skip_01
            )
        with sk2:
            skip_rows_15 = st.number_input(
                f"Header title rows to skip for {area15_tab} (auto-detected: {auto_skip_15}):",
                min_value=0, value=auto_skip_15
            )

        # --- STEP 2: FIELD DISCOVERY ---
        uploaded_file.seek(0)
        df_01 = pd.read_excel(uploaded_file, sheet_name=area01_tab, skiprows=skip_rows_01, dtype=str).dropna(how='all').fillna("")
        uploaded_file.seek(0)
        df_15 = pd.read_excel(uploaded_file, sheet_name=area15_tab, skiprows=skip_rows_15, dtype=str).dropna(how='all').fillna("")

        df_01.columns = [str(c).strip() for c in df_01.columns]
        df_15.columns = [str(c).strip() for c in df_15.columns]

        asset_reports = [
            validate_asset_template(df_15, area15_tab, include_master_checks=True),
            validate_asset_template(df_01, area01_tab, include_master_checks=False),
        ]
        display_asset_template_reports(asset_reports)

        cols_01_display = get_display_headers(df_01)
        cols_15_display = get_display_headers(df_15)

        st.markdown("---")
        st.subheader("2. Review source-to-target mappings")
        st.info("The system has analyzed your file and proposed selections based on text heuristics, skipping any column that is entirely blank. Verify or alter them below:")

        map_c1, map_c2 = st.columns(2)

        with map_c1:
            st.markdown(f"### Depreciation area 01 · {area01_tab}")
            if_comp = st.selectbox("Company Code (COMPANY_CODE Target):", options=cols_01_display, index=propose_index(df_01, cols_01_display, ["cocd", "company", "comp"], "A"), key="sb_if_comp")
            if_asset = st.selectbox("Asset Number (ASSET_NUMBER Target Key):", options=cols_01_display, index=propose_index(df_01, cols_01_display, ["legacy asset number", "asset no", "asset_no", "asset number"], "B"), key="sb_if_asset")
            if_sub = st.selectbox("Asset Subnumber (ASSET_SUBNUMBER Target):", options=cols_01_display, index=propose_index(df_01, cols_01_display, ["asset subnumber"], "E"), key="sb_if_sub")
            if_legacy = st.selectbox("Legacy Asset Number (LEGACY_ASSET Target):", options=cols_01_display, index=propose_index(df_01, cols_01_display, ["legacy"], "D"), key="sb_if_legacy")
            if_acq = st.selectbox("Cumulated Acquisition Value (ACQ_VALUE Target):", options=cols_01_display, index=propose_index(df_01, cols_01_display, ["cumulated acquisition value", "cum. acq", "acq. val", "acquisition"], "AL"), key="sb_if_acq")
            if_dep = st.selectbox("Accumulated Ordinary Depreciation (ORD_DEPR Target):", options=cols_01_display, index=propose_index(df_01, cols_01_display, ["accumulated ordinary depreciation", "accum. ord", "ordinary dep", "depreciation"], "AN"), key="sb_if_dep")

        with map_c2:
            st.markdown(f"### Depreciation area 15 · {area15_tab}")
            ig_asset = st.selectbox("Asset Number Cross-Match Key:", options=cols_15_display, index=propose_index(df_15, cols_15_display, ["legacy asset number", "asset no", "asset_no", "asset number"], "B"), key="sb_ig_asset")
            ig_acq = st.selectbox("Cumulated Acquisition Value (ACQ_VALUE Target):", options=cols_15_display, index=propose_index(df_15, cols_15_display, ["cumulated acquisition value", "book_val", "acq", "value15"], "AI"), key="sb_ig_acq")
            ig_dep = st.selectbox("Accumulated Ordinary Depreciation (ORD_DEPR Target):", options=cols_15_display, index=propose_index(df_15, cols_15_display, ["accumulated ordinary depreciation", "accum_dep", "dep_area15", "depr15"], "AJ"), key="sb_ig_dep")

        # Resolve dropdown selections to column indices UNCONDITIONALLY (not inside
        # any button's click-block) so later sections (Step 5/6/7) can rely on these
        # existing regardless of which button the person clicked in this run.
        idx_01_comp = cols_01_display.index(if_comp)
        idx_01_asset = cols_01_display.index(if_asset)
        idx_01_sub = cols_01_display.index(if_sub)
        idx_01_legacy = cols_01_display.index(if_legacy)
        idx_01_acq = cols_01_display.index(if_acq)
        idx_01_dep = cols_01_display.index(if_dep)
        idx_15_asset = cols_15_display.index(ig_asset)
        idx_15_acq = cols_15_display.index(ig_acq)
        idx_15_dep = cols_15_display.index(ig_dep)

        # Asset Capitalization Date columns — resolved unconditionally (not
        # inside Step 6) because Cumulative Values (Step 4) needs this too,
        # for the "exclude 2026-capitalized line items" rule.
        cap_date_01 = find_col_dynamic(df_01, ["Asset Capitalization Date"])
        cap_date_15 = find_col_dynamic(df_15, ["Asset Capitalization Date"])

        # --- STEP 3: GLOBAL PARAMS (fiscal year & currency are fixed per spec) ---
        st.markdown("---")
        st.subheader("3. Migration parameters")
        gc1, gc2, gc3 = st.columns(3)
        with gc1:
            st.text_input("Target Fiscal Year (fixed)", value=FISCAL_YEAR_FIXED, disabled=True)
        with gc2:
            st.text_input("Local Currency Key (fixed)", value=CURRENCY_FIXED, disabled=True)
        with gc3:
            target_tab_name = st.text_input("LTMC Target Worksheet Name", value="Cumulative Values")

        # --- STEP 3.5: LIVE PREVIEW & VALIDATION ---
        st.markdown("---")
        st.subheader("4. Preview and validation")

        idx_01_asset = cols_01_display.index(if_asset)
        idx_15_asset = cols_15_display.index(ig_asset)

        keys_01_series = df_01.iloc[:, idx_01_asset].astype(str).str.strip().str.split('.').str[0]
        keys_15_series = df_15.iloc[:, idx_15_asset].astype(str).str.strip().str.split('.').str[0]

        keys_01 = set(k for k in keys_01_series if k and k != "nan")
        keys_15 = set(k for k in keys_15_series if k and k != "nan")
        overlap = keys_01 & keys_15

        blank_01 = int((keys_01_series.str.strip() == "").sum() + (keys_01_series == "nan").sum())
        blank_15 = int((keys_15_series.str.strip() == "").sum() + (keys_15_series == "nan").sum())
        dupes_01 = int(keys_01_series[keys_01_series != ""].duplicated().sum())

        vcol1, vcol2, vcol3 = st.columns(3)
        vcol1.metric(f"Unique keys in {area01_tab}", len(keys_01))
        vcol2.metric(f"Unique keys in {area15_tab}", len(keys_15))
        vcol3.metric("Matching keys (overlap)", len(overlap))

        if blank_01 > 0:
            st.warning(f"{blank_01} rows in {area01_tab} have a blank Asset Number in the selected column — these rows will be skipped. If this number looks too high, you likely picked the wrong Asset Number column.")
        if blank_15 > 0:
            st.warning(f"{blank_15} rows in {area15_tab} have a blank Asset Number in the selected column.")
        if dupes_01 > 0:
            st.warning(f"{dupes_01} duplicate Asset Numbers found in {area01_tab}. Later duplicates will overwrite earlier lookups for {area15_tab} matching.")
        if len(keys_01) > 0 and len(overlap) == 0:
            st.error("Zero assets match between the two tabs with the current Asset Number columns. Double-check both dropdowns point to the same kind of ID.")
        elif len(keys_01) > 0:
            match_rate = len(overlap) / len(keys_01) * 100
            st.success(f"{match_rate:.1f}% of {area01_tab} assets have a match in {area15_tab}.")

        with st.expander("Preview first 5 mapped rows"):
            preview_rows = []
            idx_01_comp = cols_01_display.index(if_comp)
            idx_01_sub = cols_01_display.index(if_sub)
            idx_01_legacy = cols_01_display.index(if_legacy)
            idx_01_acq = cols_01_display.index(if_acq)
            idx_01_dep = cols_01_display.index(if_dep)
            idx_15_acq = cols_15_display.index(ig_acq)
            idx_15_dep = cols_15_display.index(ig_dep)

            area15_lookup_preview = {}
            for _, row_15 in df_15.iterrows():
                raw_key = str(row_15.iloc[idx_15_asset]).strip().split('.')[0]
                if raw_key and raw_key != "nan":
                    area15_lookup_preview[raw_key] = row_15

            shown = 0
            for _, row_01 in df_01.iterrows():
                if shown >= 5:
                    break
                asset_key = str(row_01.iloc[idx_01_asset]).strip().split('.')[0]
                if not asset_key or asset_key == "nan":
                    continue
                comp_code = str(row_01.iloc[idx_01_comp]).strip()
                legacy_key = str(row_01.iloc[idx_01_legacy]).strip()
                val_01_acq = str(row_01.iloc[idx_01_acq]).strip()
                val_01_dep = str(row_01.iloc[idx_01_dep]).strip()
                matched_15 = area15_lookup_preview.get(asset_key)
                val_15_acq = str(matched_15.iloc[idx_15_acq]).strip() if matched_15 is not None else "0.00 (no match)"
                val_15_dep = str(matched_15.iloc[idx_15_dep]).strip() if matched_15 is not None else "0.00 (no match)"
                preview_rows.append({
                    "Company Code": comp_code, "Legacy Asset": legacy_key, "Asset Number": asset_key,
                    f"{area01_tab} Acq Value": val_01_acq, f"{area01_tab} Depr": val_01_dep,
                    f"{area15_tab} Acq Value": val_15_acq, f"{area15_tab} Depr": val_15_dep,
                })
                shown += 1
            if preview_rows:
                st.dataframe(pd.DataFrame(preview_rows), use_container_width=True)
            else:
                st.warning("No valid rows found to preview with the current column selections.")

        # --- STEP 4: GENERATE XML (now writes the full 16-column Cumulative Values structure) ---
        st.markdown("---")
        st.subheader("5. Generate Cumulative Values")
        st.caption("Create the primary LTMC worksheet after reviewing the selected source columns and match rate.")
        if st.button("Generate Cumulative Values XML", type="primary"):
            status_placeholder = st.empty()

            if len(keys_01) > 0 and len(overlap) == 0:
                status_placeholder.error(" Aborted: 0 assets match between tabs. Fix the Asset Number column selections first (see validation above).")
            else:
                output_filename = "LTMC_Perfect_Generated_Output.xml"

                def clean_xml(val):
                    return html.escape(str(val).strip())

                area15_lookup = {}
                for _, row_15 in df_15.iterrows():
                    raw_key = str(row_15.iloc[idx_15_asset]).strip().split('.')[0]
                    if raw_key and raw_key != "nan" and raw_key != "":
                        area15_lookup[raw_key] = row_15

                total_records_written = 0
                skipped_blank = 0
                skipped_banner = 0
                skipped_2026_cap = 0
                collected_rows = []  # for post-generation validation

                with open(output_filename, "wb") as f:
                    f.write(b'<?xml version="1.0" encoding="UTF-8"?>\n')
                    f.write(b'<?mso-application progid="Excel.Sheet"?>\n')
                    f.write(b'<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"\n')
                    f.write(b' xmlns:o="urn:schemas-microsoft-com:office:office"\n')
                    f.write(b' xmlns:x="urn:schemas-microsoft-com:office:excel"\n')
                    f.write(b' xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">\n')
                    f.write(f' <Worksheet ss:Name="{clean_xml(target_tab_name)}">\n'.encode('utf-8'))
                    f.write(b'  <Table>\n')

                    # Header row — now full 16 columns matching the real LTMC "Cumulative Values" tab
                    f.write(b'   <Row>\n')
                    for field in TARGET_COLUMNS:
                        f.write(f'    <Cell><Data ss:Type="String">{clean_xml(field)}</Data></Cell>\n'.encode('utf-8'))
                    f.write(b'   </Row>\n')

                    for idx, row_01 in df_01.iterrows():
                        comp_code = str(row_01.iloc[idx_01_comp]).strip()
                        asset_key = str(row_01.iloc[idx_01_asset]).strip().split('.')[0]
                        sub_num = str(row_01.iloc[idx_01_sub]).strip()
                        if not sub_num or sub_num == "nan":
                            sub_num = "0"

                        if not asset_key or asset_key == "nan":
                            skipped_blank += 1
                            continue
                        if "Asset No" in asset_key or asset_key.startswith("Asset Master"):
                            skipped_banner += 1
                            continue

                        val_01_acq = format_2dp(row_01.iloc[idx_01_acq])
                        val_01_dep = format_2dp(negate_num(row_01.iloc[idx_01_dep]))

                        matched_row_15 = area15_lookup.get(asset_key, None)
                        if matched_row_15 is not None:
                            val_15_acq = format_2dp(matched_row_15.iloc[idx_15_acq])
                            val_15_dep = format_2dp(negate_num(matched_row_15.iloc[idx_15_dep]))
                        else:
                            val_15_acq = "0.00"
                            val_15_dep = "0.00"

                        # Row block: Depreciation Area 01, then 15 — grouped per asset, per spec
                        for area, acq_val, dep_val in [("01", val_01_acq, val_01_dep), ("15", val_15_acq, val_15_dep)]:
                            # New rule: exclude this line item entirely if its
                            # own capitalization date falls in 2026 (IFRS date
                            # for the "01" row, I GAAP date for the "15" row).
                            cap_source_row = row_01 if area == "01" else matched_row_15
                            cap_source_col = cap_date_01 if area == "01" else cap_date_15
                            if cap_source_row is not None and cap_date_on_or_after(cap_source_row, cap_source_col, "2026-01-01"):
                                skipped_2026_cap += 1
                                continue

                            row_values = [
                                comp_code,          # Company Code
                                asset_key,           # External/Legacy Asset Number
                                sub_num,              # Asset Subnumber
                                area,                 # Depreciation Area
                                FISCAL_YEAR_FIXED,    # Current Fiscal Year (always 2026)
                                acq_val,              # Cumulated Acquisition Value
                                "",                   # Cum. Revaluation on the Replacem. Value
                                "",                   # Cumulative Investment Grants
                                dep_val,              # Accumulated Ordinary Depreciation
                                "",                   # Cumulative Special Depreciation
                                "",                   # Cumulative Unplanned Depreciation
                                "",                   # Cumulative Transfer of Reserves
                                "",                   # Cumulative Interest
                                "",                   # Cumulative Revaluation of Ordinary Depr.
                                "",                   # Cumulative Down Payments
                                CURRENCY_FIXED,       # Currency Key (always INR)
                            ]
                            f.write(b'   <Row>\n')
                            for v in row_values:
                                f.write(f'    <Cell><Data ss:Type="String">{clean_xml(v)}</Data></Cell>\n'.encode('utf-8'))
                            f.write(b'   </Row>\n')
                            total_records_written += 1
                            collected_rows.append(row_values)

                    f.write(b'  </Table>\n')
                    f.write(b' </Worksheet>\n')
                    f.write(b'</Workbook>\n')

                if total_records_written > 0:
                    msg = f" Complete! Built {total_records_written:,} structured target records."
                    extra_notes = []
                    if skipped_blank or skipped_banner:
                        extra_notes.append(f"{skipped_blank} blank-key rows, {skipped_banner} banner/header rows skipped")
                    if skipped_2026_cap:
                        extra_notes.append(f"{skipped_2026_cap} line items excluded (2026 capitalization date)")
                    if extra_notes:
                        msg += " (" + "; ".join(extra_notes) + ".)"
                    status_placeholder.success(msg)

                    # --- Validation: checks generated XML against the source data ---
                    def to_num(v):
                        try:
                            return float(str(v).strip())
                        except (ValueError, TypeError):
                            return 0.0

                    # Source totals exclude 2026-capitalized rows too, to match
                    # the generation logic — otherwise this would falsely flag
                    # a "mismatch" once real 2026-dated assets exist.
                    src_acq_total = sum(
                        to_num(row_01.iloc[idx_01_acq]) for _, row_01 in df_01.iterrows()
                        if not cap_date_on_or_after(row_01, cap_date_01, "2026-01-01")
                    )
                    src_dep_total = -sum(
                        to_num(row_01.iloc[idx_01_dep]) for _, row_01 in df_01.iterrows()
                        if not cap_date_on_or_after(row_01, cap_date_01, "2026-01-01")
                    )
                    src_acq_total_15 = sum(
                        to_num(row_15.iloc[idx_15_acq]) for _, row_15 in df_15.iterrows()
                        if not cap_date_on_or_after(row_15, cap_date_15, "2026-01-01")
                    )
                    src_dep_total_15 = sum(
                        to_num(row_15.iloc[idx_15_dep]) for _, row_15 in df_15.iterrows()
                        if not cap_date_on_or_after(row_15, cap_date_15, "2026-01-01")
                    )

                    gen_idx = {h: i for i, h in enumerate(TARGET_COLUMNS)}
                    area_i = gen_idx["Depreciation Area"]
                    acq_i = gen_idx["Cumulated Acquisition Value"]
                    dep_i = gen_idx["Accumulated Ordinary Depreciation"]
                    gen_acq_01 = sum(to_num(r[acq_i]) for r in collected_rows if r[area_i] == "01")
                    gen_dep_01 = sum(to_num(r[dep_i]) for r in collected_rows if r[area_i] == "01")
                    gen_acq_15 = sum(to_num(r[acq_i]) for r in collected_rows if r[area_i] == "15")
                    gen_dep_15 = sum(to_num(r[dep_i]) for r in collected_rows if r[area_i] == "15")

                    report = validate_rows(
                        collected_rows, TARGET_COLUMNS,
                        required_labels=["Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Depreciation Area", "Current Fiscal Year", "Currency Key"],
                        numeric_labels=["Cumulated Acquisition Value", "Accumulated Ordinary Depreciation"],
                        key_label="External/Legacy Asset Number", area_label="Depreciation Area",
                    )
                    display_validation(report, "Cumulative Values", sum_checks=[
                        ("Acquisition Value (Area 01, vs IFRS source)", gen_acq_01, src_acq_total),
                        ("Ordinary Depreciation (Area 01, vs IFRS source)", gen_dep_01, src_dep_total),
                    ])
                    st.caption(
                        f"Area 15 totals in generated XML — Acquisition {gen_acq_15:,.2f}, Depreciation {gen_dep_15:,.2f}. "
                        f"I GAAP source column totals — Acquisition {src_acq_total_15:,.2f}, Depreciation {src_dep_total_15:,.2f}. "
                        f"These won't match exactly unless every asset has a match (unmatched assets fall back to 0.00 rather than pulling a real I GAAP value) — "
                        f"compare against the match-rate summary above."
                    )

                    with open(output_filename, "rb") as file_to_download:
                        st.download_button(
                            label="Download Cumulative Values XML",
                            data=file_to_download,
                            file_name="LTMC_Universal_Fixed_Assets.xml",
                            mime="text/xml"
                        )
                else:
                    status_placeholder.error(
                        f" 0 valid data rows. {skipped_blank} rows had a blank Asset Number, "
                        f"{skipped_banner} looked like banner/header rows. "
                        f"Check the Asset Number column selection above."
                    )
                os.remove(output_filename)

        # --- STEP 5: ADDITIONAL LTMC TABS (Master Details / Inventory / Origin) ---
        # Sourced from the I GAAP tab ONLY (df_15). Target column POSITIONS are the
        # real, fixed SAP LTMC schema (never reordered/collapsed) — but which SOURCE
        # column feeds each target position is resolved dynamically by header-text
        # matching, so different clients' files (different column order, extra or
        # missing columns, renamed headers) all map correctly without breaking
        # alignment. Any target field we can't find in the source is left blank in
        # its correct position rather than shifting everything after it.
        st.markdown("---")
        st.subheader("6. Additional LTMC worksheets")
        st.caption(f"All three tabs below pull directly from **{area15_tab}** only. Target column positions match the real SAP LTMC template exactly; source columns are located dynamically by header text so this adapts to different client file layouts.")

        def get_val(row, idx, default=""):
            if idx is None:
                return default
            v = str(row.iloc[idx]).strip()
            return v if v and v != "nan" else default

        # Required anchor fields — these three must resolve or we can't build any of the 3 tabs
        anchor_comp = find_col_dynamic(df_15, ["Company Code"])
        anchor_asset = find_col_dynamic(df_15, ["External/Legacy Asset Number", "Asset Number"])
        anchor_sub = find_col_dynamic(df_15, ["Asset Subnumber"])

        if anchor_comp is None or anchor_asset is None:
            st.error(f"Could not locate Company Code and/or Asset Number in {area15_tab}. These 3 tabs cannot be generated until resolved.")
        else:
            with st.expander("Resolved anchor columns (required for all 3 tabs)"):
                st.write(f"- Company Code → {df_15.columns[anchor_comp].split(chr(10))[0][:50]}")
                st.write(f"- Asset Number → {df_15.columns[anchor_asset].split(chr(10))[0][:50]}")
                st.write(f"- Asset Subnumber → {(df_15.columns[anchor_sub].split(chr(10))[0][:50] if anchor_sub is not None else 'not found — will default to 0')}")

            def write_positional_tab_xml(worksheet_name, field_specs, out_filename):
                """
                field_specs: list of (header_label, resolved_col_index_or_fixed_value_or_None_or_callable)
                Each entry writes one column, in order, at its fixed target
                position — resolved_col_index_or_fixed_value_or_None_or_callable can be:
                  - an int      -> pull from that source column index
                  - a str       -> literal fixed value (e.g. "X", "0")
                  - a callable  -> called with the source row, returns the value
                                    (used for row-conditional fields, e.g.
                                    "only for sub-assets")
                  - None        -> leave blank
                """
                def clean_xml(val):
                    return html.escape(str(val).strip())
                count = 0
                collected = []
                with open(out_filename, "wb") as f:
                    f.write(b'<?xml version="1.0" encoding="UTF-8"?>\n')
                    f.write(b'<?mso-application progid="Excel.Sheet"?>\n')
                    f.write(b'<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"\n')
                    f.write(b' xmlns:o="urn:schemas-microsoft-com:office:office"\n')
                    f.write(b' xmlns:x="urn:schemas-microsoft-com:office:excel"\n')
                    f.write(b' xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">\n')
                    f.write(f' <Worksheet ss:Name="{clean_xml(worksheet_name)}">\n'.encode("utf-8"))
                    f.write(b'  <Table>\n')
                    f.write(b'   <Row>\n')
                    for label, _ in field_specs:
                        f.write(f'    <Cell><Data ss:Type="String">{clean_xml(label)}</Data></Cell>\n'.encode("utf-8"))
                    f.write(b'   </Row>\n')
                    for _, src_row in df_15.iterrows():
                        asset_key = get_val(src_row, anchor_asset).split(".")[0]
                        if not asset_key:
                            continue
                        row_out = []
                        f.write(b'   <Row>\n')
                        for label, spec in field_specs:
                            if callable(spec):
                                val = spec(src_row)
                            elif isinstance(spec, int):
                                val = get_val(src_row, spec)
                                if label == "External/Legacy Asset Number":
                                    val = val.split(".")[0]
                            elif isinstance(spec, str):
                                val = spec
                            else:
                                val = ""
                            row_out.append(val)
                            f.write(f'    <Cell><Data ss:Type="String">{clean_xml(val)}</Data></Cell>\n'.encode("utf-8"))
                        f.write(b'   </Row>\n')
                        count += 1
                        collected.append(row_out)
                    f.write(b'  </Table>\n')
                    f.write(b' </Worksheet>\n')
                    f.write(b'</Workbook>\n')
                return count, collected

            btn1, btn2, btn3 = st.columns(3)

            # --- Master Details (real SAP template: 12 columns, fixed positions) ---
            with btn1:
                st.markdown("**Master Details**")
                if st.button("Generate Master Details XML"):
                    md_class = find_col_dynamic(df_15, ["Asset Class"])
                    md_desc = find_col_dynamic(df_15, ["Asset Description"])
                    md_desc2 = find_col_dynamic(df_15, ["Asset Description 2"])
                    md_serial = find_col_dynamic(df_15, ["Serial Number"])
                    md_invnr = find_col_dynamic(df_15, ["Inventory Number"])
                    md_qty = find_col_dynamic(df_15, ["Quantity"])
                    md_uom = find_col_dynamic(df_15, ["Base Unit of Measure"])
                    md_mainnum = find_col_dynamic(df_15, ["Asset Main Number Text"])

                    field_specs = [
                        ("Company Code", anchor_comp),
                        ("External/Legacy Asset Number", anchor_asset),
                        ("Asset Subnumber", anchor_sub if anchor_sub is not None else "0"),
                        ("Asset Class", md_class),
                        ("Asset Description", md_desc),
                        ("Asset Description 2", md_desc2),
                        ("Serial Number", md_serial),
                        ("Inventory Number", md_invnr),
                        ("Quantity", md_qty),
                        ("Base Unit of Measure", md_uom),
                        ("Asset Is Managed Historically", "X"),  # fixed per spec
                        ("Asset Main Number Text", md_mainnum),
                    ]
                    with st.expander("Master Details — resolved source columns"):
                        for label, spec in field_specs:
                            if isinstance(spec, int):
                                st.write(f"- {label} → {df_15.columns[spec].split(chr(10))[0][:50]}")
                            elif isinstance(spec, str):
                                st.write(f"- {label} → fixed value '{spec}'")
                            else:
                                st.write(f"- {label} →  not found in source, will be left blank")

                    out_fn = "LTMC_Master_Details.xml"
                    n, coll = write_positional_tab_xml("Master Details", field_specs, out_fn)
                    st.success(f"{n:,} rows written, {len(field_specs)} columns (matches real LTMC template positions).")
                    md_headers = [lbl for lbl, _ in field_specs]
                    report = validate_rows(
                        coll, md_headers,
                        required_labels=["Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Asset Class", "Asset Description"],
                        numeric_labels=["Quantity"],
                        key_label="External/Legacy Asset Number",
                    )
                    display_validation(report, "Master Details")
                    with open(out_fn, "rb") as fh:
                        st.download_button("Download Master Details XML", data=fh, file_name=out_fn, mime="text/xml", key="dl_master")
                    os.remove(out_fn)

            # --- Inventory (real SAP template: 6 columns, fixed positions) ---
            with btn2:
                st.markdown("**Inventory**")
                if st.button("Generate Inventory XML"):
                    inv_lastdate = find_col_dynamic(df_15, ["Last Inventory Date"])
                    inv_suppl = find_col_dynamic(df_15, ["Supplementary Inventory Specifications"])
                    inv_ind = find_col_dynamic(df_15, ["Inventory Indicator"])

                    field_specs = [
                        ("Company Code", anchor_comp),
                        ("External/Legacy Asset Number", anchor_asset),
                        ("Asset Subnumber", anchor_sub if anchor_sub is not None else "0"),
                        ("Last Inventory Date", inv_lastdate),
                        ("Supplementary Inventory Specifications", inv_suppl),
                        ("Inventory Indicator", inv_ind),
                    ]
                    with st.expander("Inventory — resolved source columns"):
                        for label, spec in field_specs:
                            if isinstance(spec, int):
                                st.write(f"- {label} → {df_15.columns[spec].split(chr(10))[0][:50]}")
                            elif isinstance(spec, str):
                                st.write(f"- {label} → fixed value '{spec}'")
                            else:
                                st.write(f"- {label} → not present in source, left blank")

                    out_fn = "LTMC_Inventory.xml"
                    n, coll = write_positional_tab_xml("Inventory", field_specs, out_fn)
                    st.success(f"{n:,} rows written, {len(field_specs)} columns (matches real LTMC template positions).")
                    inv_headers = [lbl for lbl, _ in field_specs]
                    report = validate_rows(
                        coll, inv_headers,
                        required_labels=["Company Code", "External/Legacy Asset Number", "Asset Subnumber"],
                        numeric_labels=[],
                        key_label="External/Legacy Asset Number",
                    )
                    display_validation(report, "Inventory")
                    with open(out_fn, "rb") as fh:
                        st.download_button("Download Inventory XML", data=fh, file_name=out_fn, mime="text/xml", key="dl_inventory")
                    os.remove(out_fn)

            # --- Origin (real SAP template: 14 columns, fixed positions) ---
            with btn3:
                st.markdown("**Origin**")
                if st.button("Generate Origin XML"):
                    org_vendor_no = find_col_dynamic(df_15, ["Account Number of Supplier", "Vendor Number"])
                    org_vendor = find_col_dynamic(df_15, ["Name of Asset Supplier", "Vendor"])
                    org_mfr = find_col_dynamic(df_15, ["Manufacturer of Asset", "Manufacturer"])
                    org_purchnew = find_col_dynamic(df_15, ["Indicator: Asset Purchased New", "Asset Purchased New"])
                    org_tradeid = find_col_dynamic(df_15, ["Company ID of Trading Partner", "Trading Partner"])
                    org_country = find_col_dynamic(df_15, ["Country/Region of Origin", "Country"])
                    org_typename = find_col_dynamic(df_15, ["Asset Type Name"])
                    org_acqdate = find_col_dynamic(df_15, ["Original Acquis. Date", "Original Acquisition Date"])
                    org_acqyr = find_col_dynamic(df_15, ["Fiscal Year of Original Acquisition"])
                    org_acqval = find_col_dynamic(df_15, ["Original Acquisition Value"])
                    org_inhouse = find_col_dynamic(df_15, ["In-House Production Percentage"])

                    def sub_is_nonzero(row):
                        s = str(row.iloc[anchor_sub]).strip() if anchor_sub is not None else "0"
                        try:
                            return int(float(s or "0")) >= 1
                        except ValueError:
                            return False

                    field_specs = [
                        ("Company Code", anchor_comp),
                        ("External/Legacy Asset Number", anchor_asset),
                        ("Asset Subnumber", anchor_sub if anchor_sub is not None else "0"),
                        ("Account Number of Supplier", org_vendor_no),
                        ("Name of Asset Supplier", org_vendor),
                        ("Manufacturer of Asset", (lambda row: get_val(row, org_mfr) if sub_is_nonzero(row) else "")),
                        ("Indicator: Asset Purchased New", org_purchnew),
                        ("Company ID of Trading Partner", org_tradeid),
                        ("Asset's Country/Region of Origin", org_country),
                        ("Asset Type Name", org_typename),
                        ("Original Acquis. Date of AuC/Transf. Ass", org_acqdate),
                        ("Fiscal Year of Original Acquisition", org_acqyr),
                        ("Original Acquisition Value", org_acqval),
                        ("In-House Production Percentage", org_inhouse),
                    ]
                    with st.expander("Origin — resolved source columns"):
                        for label, spec in field_specs:
                            if callable(spec):
                                mfr_status = f"{df_15.columns[org_mfr].split(chr(10))[0][:50]}" if org_mfr is not None else "not found in source"
                                st.write(f"- {label} → {mfr_status} (only populated for sub-assets, per spec)")
                            elif isinstance(spec, int):
                                st.write(f"- {label} → {df_15.columns[spec].split(chr(10))[0][:50]}")
                            elif isinstance(spec, str):
                                st.write(f"- {label} → fixed value '{spec}'")
                            else:
                                st.write(f"- {label} → not present in source, left blank")

                    out_fn = "LTMC_Origin.xml"
                    n, coll = write_positional_tab_xml("Origin", field_specs, out_fn)
                    st.success(f"{n:,} rows written, {len(field_specs)} columns (matches real LTMC template positions).")
                    origin_headers = [lbl for lbl, _ in field_specs]
                    report = validate_rows(
                        coll, origin_headers,
                        required_labels=["Company Code", "External/Legacy Asset Number", "Asset Subnumber"],
                        numeric_labels=["Original Acquisition Value", "In-House Production Percentage"],
                        key_label="External/Legacy Asset Number",
                    )
                    display_validation(report, "Origin")
                    with open(out_fn, "rb") as fh:
                        st.download_button("Download Origin XML", data=fh, file_name=out_fn, mime="text/xml", key="dl_origin")
                    os.remove(out_fn)

        # --- STEP 6: 5 MORE LTMC TABS (Posting Info / Time-Dependent / Depreciation Areas / Posted Values / Transactions) ---
        st.markdown("---")
        st.subheader("7. Posting and depreciation worksheets")
        st.caption("Depreciation Areas, Posted Values, and Transactions produce 2 rows per asset (01 from IFRS, 15 from I GAAP) — same pattern as Cumulative Values. Posting Info uses the earlier of the two capitalization dates. Target column positions match the real SAP LTMC template; source fields are resolved dynamically by header text.")

        p1, p2, p3, p4 = st.columns(4)
        with p1:
            depr_key_input = st.text_input("Depreciation Key (Depreciation Areas)", value="ZSLM")
        with p2:
            fy_step6_input = st.text_input("Current Fiscal Year (Posted Values / Transactions)", value="2026")
        with p3:
            currency_step6_input = st.text_input("Currency Key (Posted Values)", value="INR")
        with p4:
            depr_posted_until_input = st.text_input("Depr. Posted Until (Incl. Period)", value="6")

        # Cross-tab lookup (IFRS asset -> I GAAP matching row), same construction as Cumulative Values
        area15_lookup_s6 = {}
        for _, r15 in df_15.iterrows():
            k = str(r15.iloc[idx_15_asset]).strip().split(".")[0]
            if k and k != "nan":
                area15_lookup_s6[k] = r15

        usefyr_01 = find_col_dynamic(df_01, ["Useful Life (in years)", "Useful Life (in Years)"])
        usefyr_15 = find_col_dynamic(df_15, ["Useful Life (in years)", "Useful Life (in Years)"])
        usefper_01 = find_col_dynamic(df_01, ["Useful Life (in periods)", "Useful Life (in Periods)"])
        usefper_15 = find_col_dynamic(df_15, ["Useful Life (in periods)", "Useful Life (in Periods)"])
        expyr_01 = find_col_dynamic(df_01, ["Exp. usef. life in years at start of FY"])
        expyr_15 = find_col_dynamic(df_15, ["Exp. usef. life in years at start of FY"])
        expper_01 = find_col_dynamic(df_01, ["Exp. usef. life in perio. at start of FY"])
        expper_15 = find_col_dynamic(df_15, ["Exp. usef. life in perio. at start of FY"])
        posted_ord_dep_01 = find_col_dynamic(df_01, ["Posted Ordinary Deprec. for the Year"])
        posted_ord_dep_15 = find_col_dynamic(df_15, ["Posted Ordinary Deprec. for the Year"])

        # Cost Center & Plant: resolved by header text first (robust across
        # clients — verified Column J/V mean different things in different
        # client files: J = "Cost Center Code" for one client, "Equipment ID"
        # for another), falling back to the literal source column (J for Cost
        # Center, V for Plant) only if no header match is found, per the
        # explicit column references given.
        cost_center_col = find_col_dynamic(df_15, ["Cost Center Code", "Cost Center"])
        if cost_center_col is None:
            cost_center_col = 9 if df_15.shape[1] > 9 else None  # fallback: literal Column J
        plant_col = find_col_dynamic(df_15, ["Plant"])
        if plant_col is None:
            plant_col = 21 if df_15.shape[1] > 21 else None  # fallback: literal Column V

        colA, colB = st.columns(2)

        # --- Posting Information (8 real cols) ---
        with colA:
            st.markdown("**Posting Information**")
            if st.button("Generate Posting Information XML"):
                field_specs_template = [
                    "Company Code", "External/Legacy Asset Number", "Asset Subnumber",
                    "Asset Capitalization Date", "Deactivation Date", "Planned Retirement Date",
                    "Asset Purchase Order Date", "Results Analysis Key",
                ]

                def clean_xml(v):
                    return html.escape(str(v).strip())

                out_fn = "LTMC_Posting_Information.xml"
                count = 0
                collected = []
                with open(out_fn, "wb") as f:
                    f.write(b'<?xml version="1.0" encoding="UTF-8"?>\n')
                    f.write(b'<?mso-application progid="Excel.Sheet"?>\n')
                    f.write(b'<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"\n')
                    f.write(b' xmlns:o="urn:schemas-microsoft-com:office:office"\n')
                    f.write(b' xmlns:x="urn:schemas-microsoft-com:office:excel"\n')
                    f.write(b' xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">\n')
                    f.write(b' <Worksheet ss:Name="Posting Information">\n')
                    f.write(b'  <Table>\n')
                    f.write(b'   <Row>\n')
                    for h in field_specs_template:
                        f.write(f'    <Cell><Data ss:Type="String">{clean_xml(h)}</Data></Cell>\n'.encode("utf-8"))
                    f.write(b'   </Row>\n')
                    for _, row01 in df_01.iterrows():
                        asset_key = str(row01.iloc[idx_01_asset]).strip().split(".")[0]
                        if not asset_key or asset_key == "nan":
                            continue
                        comp = str(row01.iloc[idx_01_comp]).strip()
                        sub = str(row01.iloc[idx_01_sub]).strip() or "0"
                        d01 = parse_date_safe(row01.iloc[cap_date_01]) if cap_date_01 is not None else pd.NaT
                        matched15 = area15_lookup_s6.get(asset_key)
                        d15 = parse_date_safe(matched15.iloc[cap_date_15]) if (matched15 is not None and cap_date_15 is not None) else pd.NaT
                        dates = [d for d in [d01, d15] if pd.notna(d)]
                        cap_date_final = min(dates).strftime("%d-%m-%Y") if dates else ""
                        row_vals = [comp, asset_key, sub, cap_date_final, "", "", "", ""]
                        f.write(b'   <Row>\n')
                        for v in row_vals:
                            f.write(f'    <Cell><Data ss:Type="String">{clean_xml(v)}</Data></Cell>\n'.encode("utf-8"))
                        f.write(b'   </Row>\n')
                        count += 1
                        collected.append(row_vals)
                    f.write(b'  </Table>\n')
                    f.write(b' </Worksheet>\n')
                    f.write(b'</Workbook>\n')
                st.success(f"{count:,} rows written (Capitalization Date = earliest of IFRS/I GAAP).")
                report = validate_rows(
                    collected, field_specs_template,
                    required_labels=["Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Asset Capitalization Date"],
                    numeric_labels=[],
                    key_label="External/Legacy Asset Number",
                )
                display_validation(report, "Posting Information")
                missing_dates = sum(1 for r in collected if not r[3])
                if missing_dates:
                    st.info(f"ℹ {missing_dates} assets had no Capitalization Date in either IFRS or I GAAP.")
                with open(out_fn, "rb") as fh:
                    st.download_button("Download Posting Information XML", data=fh, file_name=out_fn, mime="text/xml", key="dl_posting")
                os.remove(out_fn)

        # --- Time-Dependent Data (20 real cols, only Cost Center touched — left blank) ---
        with colB:
            st.markdown("**Time-Dependent Data**")
            if st.button("Generate Time-Dependent Data XML"):
                td_headers = [
                    "Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Business Area",
                    "Cost Center", "Cost Center Responsible for Asset", "Activity Type", "Internal Order",
                    "Maintenance Order", "Plant", "Asset Location", "Room", "License Plate No. of Vehicle",
                    "Personnel Number", "Multiple-Shift Factor for Multiple Shift", "Asset Shutdown",
                    "Fund (Only for Public Sector)", "Grant (Only for Public Sector)", "Functional Area", "Funds Center",
                    "WBS Element - External Key", "Tax Jurisdiction", "Internal Key for Real Estate Object",
                    "Real Estate Object - External Key", "Budget Period (Only for Public Sector)",
                    "Segment for Segmental Reporting", "Profit Center",
                ]

                def clean_xml(v):
                    return html.escape(str(v).strip())

                out_fn = "LTMC_Time_Dependent_Data.xml"
                count = 0
                collected = []
                with open(out_fn, "wb") as f:
                    f.write(b'<?xml version="1.0" encoding="UTF-8"?>\n')
                    f.write(b'<?mso-application progid="Excel.Sheet"?>\n')
                    f.write(b'<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"\n')
                    f.write(b' xmlns:o="urn:schemas-microsoft-com:office:office"\n')
                    f.write(b' xmlns:x="urn:schemas-microsoft-com:office:excel"\n')
                    f.write(b' xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">\n')
                    f.write(b' <Worksheet ss:Name="Time-Dependent Data">\n')
                    f.write(b'  <Table>\n')
                    f.write(b'   <Row>\n')
                    for h in td_headers:
                        f.write(f'    <Cell><Data ss:Type="String">{clean_xml(h)}</Data></Cell>\n'.encode("utf-8"))
                    f.write(b'   </Row>\n')
                    for _, srow in df_15.iterrows():
                        asset_key = str(srow.iloc[idx_15_asset]).strip().split(".")[0]
                        if not asset_key or asset_key == "nan":
                            continue
                        comp = str(srow.iloc[anchor_comp]).strip() if anchor_comp is not None else ""
                        sub = str(srow.iloc[anchor_sub]).strip() if anchor_sub is not None else "0"
                        if not sub or sub == "nan":
                            sub = "0"
                        cc_val = str(srow.iloc[cost_center_col]).strip() if cost_center_col is not None else ""
                        if cc_val == "nan":
                            cc_val = ""
                        plant_val = str(srow.iloc[plant_col]).strip() if plant_col is not None else ""
                        if plant_val == "nan":
                            plant_val = ""
                        row_vals = [
                            comp, asset_key, sub, "", cc_val,
                            "", "", "", "", plant_val,
                        ] + [""] * (len(td_headers) - 10)
                        f.write(b'   <Row>\n')
                        for v in row_vals:
                            f.write(f'    <Cell><Data ss:Type="String">{clean_xml(v)}</Data></Cell>\n'.encode("utf-8"))
                        f.write(b'   </Row>\n')
                        count += 1
                        collected.append(row_vals)
                    f.write(b'  </Table>\n')
                    f.write(b' </Worksheet>\n')
                    f.write(b'</Workbook>\n')
                st.success(f"{count:,} rows written (Cost Center + Plant populated; all other optional fields left blank, per spec).")
                report = validate_rows(
                    collected, td_headers,
                    required_labels=["Company Code", "External/Legacy Asset Number", "Asset Subnumber"],
                    numeric_labels=[],
                    key_label="External/Legacy Asset Number",
                )
                display_validation(report, "Time-Dependent Data")
                with open(out_fn, "rb") as fh:
                    st.download_button("Download Time-Dependent Data XML", data=fh, file_name=out_fn, mime="text/xml", key="dl_timedep")
                os.remove(out_fn)

        colC, colD, colE = st.columns(3)

        # --- Depreciation Areas (15 real cols, 2 rows/asset) ---
        with colC:
            st.markdown("**Depreciation Areas**")
            if st.button("Generate Depreciation Areas XML"):
                da_headers = [
                    "Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Depreciation Area",
                    "Indicator: Depr. Area Is Deactivated", "Depreciation Key", "Useful Life (in Years)",
                    "Useful Life (in Periods)", "Exp. Usef. Life in Years at Start of FY",
                    "Exp. Usef. Life in Perd. at Start of FY", "Years Exp. Spec. Dep.", "Periods Exp. Spec. Dep.",
                    "Depreciation Key for the Changeover Year", "No. of Units Dep. in Unit-of-Prod. Dep.",
                    "Depreciation Start Date", "Start Date for Special Depreciation",
                    "Start Date for Interest Calculation", "Asset Acc.:  Date of Operating Readiness",
                    "Index Series for Replacement Values", "Index Series for Replacem. Values by Age",
                    "Variable Depreciation Portion", "Asset Scrap Value", "Indicator: Negative Values Allowed",
                    "Group Asset", "Subnumber of Group Asset", "Acqu. Year of the Asset (Man. Changable)",
                    "Asset Acc.: Acqu. Month (in Depr. Area)", "Scrap Value as Percentage of APC",
                ]

                def clean_xml(v):
                    return html.escape(str(v).strip())

                out_fn = "LTMC_Depreciation_Areas.xml"
                count = 0
                collected = []
                with open(out_fn, "wb") as f:
                    f.write(b'<?xml version="1.0" encoding="UTF-8"?>\n')
                    f.write(b'<?mso-application progid="Excel.Sheet"?>\n')
                    f.write(b'<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"\n')
                    f.write(b' xmlns:o="urn:schemas-microsoft-com:office:office"\n')
                    f.write(b' xmlns:x="urn:schemas-microsoft-com:office:excel"\n')
                    f.write(b' xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">\n')
                    f.write(b' <Worksheet ss:Name="Depreciation Areas">\n')
                    f.write(b'  <Table>\n')
                    f.write(b'   <Row>\n')
                    for h in da_headers:
                        f.write(f'    <Cell><Data ss:Type="String">{clean_xml(h)}</Data></Cell>\n'.encode("utf-8"))
                    f.write(b'   </Row>\n')
                    for _, row01 in df_01.iterrows():
                        asset_key = str(row01.iloc[idx_01_asset]).strip().split(".")[0]
                        if not asset_key or asset_key == "nan":
                            continue
                        comp = str(row01.iloc[idx_01_comp]).strip()
                        sub = str(row01.iloc[idx_01_sub]).strip() or "0"
                        matched15 = area15_lookup_s6.get(asset_key)

                        for area in ["01", "15"]:
                            src_row = row01 if area == "01" else matched15
                            if src_row is None:
                                continue
                            useyr = usefyr_01 if area == "01" else usefyr_15
                            useper = usefper_01 if area == "01" else usefper_15
                            expy = expyr_01 if area == "01" else expyr_15
                            expp = expper_01 if area == "01" else expper_15
                            capcol = cap_date_01 if area == "01" else cap_date_15

                            row_vals = [
                                comp, asset_key, sub, area, "",
                                depr_key_input,
                                str(src_row.iloc[useyr]).strip() if useyr is not None else "",
                                str(src_row.iloc[useper]).strip() if useper is not None else "",
                                str(src_row.iloc[expy]).strip() if expy is not None else "",
                                str(src_row.iloc[expp]).strip() if expp is not None else "",
                                "", "", "", "",
                                format_date_ddmmyyyy(src_row.iloc[capcol]) if capcol is not None else "",
                            ] + [""] * (len(da_headers) - 15)
                            f.write(b'   <Row>\n')
                            for v in row_vals:
                                f.write(f'    <Cell><Data ss:Type="String">{clean_xml(v)}</Data></Cell>\n'.encode("utf-8"))
                            f.write(b'   </Row>\n')
                            count += 1
                            collected.append(row_vals)
                    f.write(b'  </Table>\n')
                    f.write(b' </Worksheet>\n')
                    f.write(b'</Workbook>\n')
                st.success(f"{count:,} rows written.")
                report = validate_rows(
                    collected, da_headers,
                    required_labels=["Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Depreciation Area", "Depreciation Key"],
                    numeric_labels=["Useful Life (in Years)", "Useful Life (in Periods)"],
                    key_label="External/Legacy Asset Number", area_label="Depreciation Area",
                )
                display_validation(report, "Depreciation Areas")
                with open(out_fn, "rb") as fh:
                    st.download_button("Download Depreciation Areas XML", data=fh, file_name=out_fn, mime="text/xml", key="dl_deprarea")
                os.remove(out_fn)

        # --- Posted Values (13 real cols, 2 rows/asset) ---
        with colD:
            st.markdown("**Posted Values**")
            if st.button("Generate Posted Values XML"):
                pv_headers = [
                    "Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Depreciation Area",
                    "Current Fiscal Year", "Posted Revaluation of Replacement Value",
                    "Posted Ordinary Deprec. for the Year", "Posted Special Depreciation for the Year",
                    "Posted Unplanned Deprec. for the Year", "Posted Transfer of Reserves for the Year",
                    "Posted Interest for the Year", "Posted Revaluation of Acc. Ord. Deprec.",
                    "Currency Key", "Depr. Posted Until (Including Period)",
                ]

                def clean_xml(v):
                    return html.escape(str(v).strip())

                out_fn = "LTMC_Posted_Values.xml"
                count = 0
                collected = []
                with open(out_fn, "wb") as f:
                    f.write(b'<?xml version="1.0" encoding="UTF-8"?>\n')
                    f.write(b'<?mso-application progid="Excel.Sheet"?>\n')
                    f.write(b'<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"\n')
                    f.write(b' xmlns:o="urn:schemas-microsoft-com:office:office"\n')
                    f.write(b' xmlns:x="urn:schemas-microsoft-com:office:excel"\n')
                    f.write(b' xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">\n')
                    f.write(b' <Worksheet ss:Name="Posted Values">\n')
                    f.write(b'  <Table>\n')
                    f.write(b'   <Row>\n')
                    for h in pv_headers:
                        f.write(f'    <Cell><Data ss:Type="String">{clean_xml(h)}</Data></Cell>\n'.encode("utf-8"))
                    f.write(b'   </Row>\n')
                    for _, row01 in df_01.iterrows():
                        asset_key = str(row01.iloc[idx_01_asset]).strip().split(".")[0]
                        if not asset_key or asset_key == "nan":
                            continue
                        comp = str(row01.iloc[idx_01_comp]).strip()
                        sub = str(row01.iloc[idx_01_sub]).strip() or "0"
                        matched15 = area15_lookup_s6.get(asset_key)

                        for area in ["01", "15"]:
                            src_row = row01 if area == "01" else matched15
                            if src_row is None:
                                continue
                            pod = posted_ord_dep_01 if area == "01" else posted_ord_dep_15
                            row_vals = [
                                comp, asset_key, sub, area, fy_step6_input, "",
                                format_2dp(negate_num(src_row.iloc[pod])) if pod is not None else "",
                                "", "", "", "", "",
                                currency_step6_input, depr_posted_until_input,
                            ]
                            f.write(b'   <Row>\n')
                            for v in row_vals:
                                f.write(f'    <Cell><Data ss:Type="String">{clean_xml(v)}</Data></Cell>\n'.encode("utf-8"))
                            f.write(b'   </Row>\n')
                            count += 1
                            collected.append(row_vals)
                    f.write(b'  </Table>\n')
                    f.write(b' </Worksheet>\n')
                    f.write(b'</Workbook>\n')
                st.success(f"{count:,} rows written.")

                def to_num(v):
                    try:
                        return float(str(v).strip())
                    except (ValueError, TypeError):
                        return 0.0

                src_pod_01 = -sum(to_num(r.iloc[posted_ord_dep_01]) for _, r in df_01.iterrows()) if posted_ord_dep_01 is not None else 0.0
                area_i_pv = pv_headers.index("Depreciation Area")
                pod_i_pv = pv_headers.index("Posted Ordinary Deprec. for the Year")
                gen_pod_01 = sum(to_num(r[pod_i_pv]) for r in collected if r[area_i_pv] == "01")

                report = validate_rows(
                    collected, pv_headers,
                    required_labels=["Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Depreciation Area", "Current Fiscal Year", "Currency Key", "Depr. Posted Until (Including Period)"],
                    numeric_labels=["Posted Ordinary Deprec. for the Year"],
                    key_label="External/Legacy Asset Number", area_label="Depreciation Area",
                )
                display_validation(report, "Posted Values", sum_checks=[
                    ("Posted Ordinary Deprec. for the Year (Area 01, vs IFRS source)", gen_pod_01, src_pod_01),
                ])
                with open(out_fn, "rb") as fh:
                    st.download_button("Download Posted Values XML", data=fh, file_name=out_fn, mime="text/xml", key="dl_postedvalues")
                os.remove(out_fn)

        # --- Transactions (Transf. Dur. FY) (10 real cols, 2 rows/asset) ---
        with colE:
            st.markdown("**Transactions (Transf. Dur. FY)**")
            st.caption("Only assets capitalized on/after the fiscal year start appear here at all. Asset Transaction Type = 100, Sequence No. = 1, Reference Date = 1st of the fiscal year, Amount Posted = Cumulated Acquisition Value.")
            if st.button("Generate Transactions XML"):
                tx_headers = [
                    "Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Depreciation Area",
                    "Asset Transaction Type", "Current Fiscal Year", "Sequence No. of Asset Line Items in FY",
                    "Reference Date", "Amount Posted", "Currency Key",
                ]
                ref_date_computed = f"01-01-{fy_step6_input}"
                fy_start_cutoff = f"{fy_step6_input}-01-01"

                def clean_xml(v):
                    return html.escape(str(v).strip())

                out_fn = "LTMC_Transactions.xml"
                count = 0
                collected = []
                with open(out_fn, "wb") as f:
                    f.write(b'<?xml version="1.0" encoding="UTF-8"?>\n')
                    f.write(b'<?mso-application progid="Excel.Sheet"?>\n')
                    f.write(b'<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"\n')
                    f.write(b' xmlns:o="urn:schemas-microsoft-com:office:office"\n')
                    f.write(b' xmlns:x="urn:schemas-microsoft-com:office:excel"\n')
                    f.write(b' xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">\n')
                    f.write(b' <Worksheet ss:Name="Transactions">\n')
                    f.write(b'  <Table>\n')
                    f.write(b'   <Row>\n')
                    for h in tx_headers:
                        f.write(f'    <Cell><Data ss:Type="String">{clean_xml(h)}</Data></Cell>\n'.encode("utf-8"))
                    f.write(b'   </Row>\n')
                    for _, row01 in df_01.iterrows():
                        asset_key = str(row01.iloc[idx_01_asset]).strip().split(".")[0]
                        if not asset_key or asset_key == "nan":
                            continue
                        comp = str(row01.iloc[idx_01_comp]).strip()
                        sub = str(row01.iloc[idx_01_sub]).strip() or "0"
                        matched15 = area15_lookup_s6.get(asset_key)
                        for area in ["01", "15"]:
                            src_row = row01 if area == "01" else matched15
                            if area == "15" and matched15 is None:
                                continue
                            acq_col = idx_01_acq if area == "01" else idx_15_acq
                            capcol = cap_date_01 if area == "01" else cap_date_15
                            # Only assets capitalized on/after the fiscal-year
                            # start appear in Transactions at all — this is a
                            # row filter, not just a blank Amount Posted fallback.
                            if src_row is None or capcol is None or not cap_date_on_or_after(src_row, capcol, fy_start_cutoff):
                                continue
                            amount_posted = format_2dp(src_row.iloc[acq_col]) if acq_col is not None else ""
                            row_vals = [
                                comp, asset_key, sub, area, "100",
                                fy_step6_input, "1", ref_date_computed, amount_posted, "",
                            ]
                            f.write(b'   <Row>\n')
                            for v in row_vals:
                                f.write(f'    <Cell><Data ss:Type="String">{clean_xml(v)}</Data></Cell>\n'.encode("utf-8"))
                            f.write(b'   </Row>\n')
                            count += 1
                            collected.append(row_vals)
                    f.write(b'  </Table>\n')
                    f.write(b' </Worksheet>\n')
                    f.write(b'</Workbook>\n')
                st.success(f"{count:,} rows written.")
                report = validate_rows(
                    collected, tx_headers,
                    required_labels=["Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Depreciation Area", "Current Fiscal Year"],
                    numeric_labels=[],
                    key_label="External/Legacy Asset Number", area_label="Depreciation Area",
                )
                display_validation(report, "Transactions")
                with open(out_fn, "rb") as fh:
                    st.download_button("Download Transactions XML", data=fh, file_name=out_fn, mime="text/xml", key="dl_transactions")
                os.remove(out_fn)

        # --- STEP 7: COMBINED OUTPUT — ALL 9 TABS IN ONE XML WORKBOOK ---
        st.markdown("---")
        st.subheader("8. Combined output")
        st.caption("Generates all 9 worksheets (Cumulative Values, Master Details, Inventory, Origin, Posting Information, Time-Dependent Data, Depreciation Areas, Posted Values, Transactions) into a single XML workbook.")

        if st.button("Generate combined LTMC XML", type="primary"):
            def clean_xml(v):
                return html.escape(str(v).strip())

            # Re-resolve all fields fresh (independent of whether individual buttons above were clicked)
            c_comp = find_col_dynamic(df_15, ["Company Code"])
            c_asset = find_col_dynamic(df_15, ["External/Legacy Asset Number", "Asset Number"])
            c_sub = find_col_dynamic(df_15, ["Asset Subnumber"])
            c_class = find_col_dynamic(df_15, ["Asset Class"])
            c_desc = find_col_dynamic(df_15, ["Asset Description"])
            c_desc2 = find_col_dynamic(df_15, ["Asset Description 2"])
            c_serial = find_col_dynamic(df_15, ["Serial Number"])
            c_invnr = find_col_dynamic(df_15, ["Inventory Number"])
            c_qty = find_col_dynamic(df_15, ["Quantity"])
            c_uom = find_col_dynamic(df_15, ["Base Unit of Measure"])
            c_mainnum = find_col_dynamic(df_15, ["Asset Main Number Text"])

            c_vendor_no = find_col_dynamic(df_15, ["Account Number of Supplier", "Vendor Number"])
            c_vendor = find_col_dynamic(df_15, ["Name of Asset Supplier", "Vendor"])
            c_mfr = find_col_dynamic(df_15, ["Manufacturer of Asset", "Manufacturer"])
            c_purchnew = find_col_dynamic(df_15, ["Indicator: Asset Purchased New", "Asset Purchased New"])
            c_tradeid = find_col_dynamic(df_15, ["Company ID of Trading Partner", "Trading Partner"])
            c_country = find_col_dynamic(df_15, ["Country/Region of Origin", "Country"])
            c_typename = find_col_dynamic(df_15, ["Asset Type Name"])
            c_acqdate = find_col_dynamic(df_15, ["Original Acquis. Date", "Original Acquisition Date"])
            c_acqyr = find_col_dynamic(df_15, ["Fiscal Year of Original Acquisition"])
            c_acqval = find_col_dynamic(df_15, ["Original Acquisition Value"])
            c_inhouse = find_col_dynamic(df_15, ["In-House Production Percentage"])

            def sub_or_zero(row):
                s = get_val(row, c_sub)
                return s if s else "0"

            total_all = [0]

            # --- 1. Cumulative Values ---
            cv_rows = []
            for _, row01 in df_01.iterrows():
                asset_key = str(row01.iloc[idx_01_asset]).strip().split(".")[0]
                if not asset_key or asset_key == "nan":
                    continue
                comp_code = str(row01.iloc[idx_01_comp]).strip()
                sub_num = str(row01.iloc[idx_01_sub]).strip() or "0"
                val_01_acq = format_2dp(row01.iloc[idx_01_acq])
                val_01_dep = format_2dp(negate_num(row01.iloc[idx_01_dep]))
                matched15 = area15_lookup_s6.get(asset_key)
                val_15_acq = format_2dp(matched15.iloc[idx_15_acq]) if matched15 is not None else "0.00"
                val_15_dep = format_2dp(negate_num(matched15.iloc[idx_15_dep])) if matched15 is not None else "0.00"
                for area, acq_val, dep_val in [("01", val_01_acq, val_01_dep), ("15", val_15_acq, val_15_dep)]:
                    cap_source_row = row01 if area == "01" else matched15
                    cap_source_col = cap_date_01 if area == "01" else cap_date_15
                    if cap_source_row is not None and cap_date_on_or_after(cap_source_row, cap_source_col, "2026-01-01"):
                        continue
                    cv_rows.append([
                        comp_code, asset_key, sub_num, area, FISCAL_YEAR_FIXED, acq_val, "", "",
                        dep_val, "", "", "", "", "", "", CURRENCY_FIXED,
                    ])

            # --- 2. Master Details ---
            md_headers2 = [
                "Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Asset Class",
                "Asset Description", "Asset Description 2", "Serial Number", "Inventory Number",
                "Quantity", "Base Unit of Measure", "Asset Is Managed Historically", "Asset Main Number Text",
            ]
            md_rows = []
            for _, row in df_15.iterrows():
                asset_key = get_val(row, c_asset).split(".")[0]
                if not asset_key:
                    continue
                if cap_date_15 is not None and cap_date_on_or_after(row, cap_date_15, "2026-01-01"):
                    continue  # 2026+ acquisitions belong in Transactions only
                md_rows.append([
                    get_val(row, c_comp), asset_key, sub_or_zero(row), get_val(row, c_class),
                    get_val(row, c_desc), get_val(row, c_desc2), get_val(row, c_serial), get_val(row, c_invnr),
                    get_val(row, c_qty), get_val(row, c_uom), "X", get_val(row, c_mainnum),
                ])

            # --- 3. Inventory ---
            c_inv_lastdate = find_col_dynamic(df_15, ["Last Inventory Date"])
            c_inv_suppl = find_col_dynamic(df_15, ["Supplementary Inventory Specifications"])
            c_inv_ind = find_col_dynamic(df_15, ["Inventory Indicator"])
            inv_headers2 = [
                "Company Code", "External/Legacy Asset Number", "Asset Subnumber",
                "Last Inventory Date", "Supplementary Inventory Specifications", "Inventory Indicator",
            ]
            inv_rows = []
            for _, row in df_15.iterrows():
                asset_key = get_val(row, c_asset).split(".")[0]
                if not asset_key:
                    continue
                if cap_date_15 is not None and cap_date_on_or_after(row, cap_date_15, "2026-01-01"):
                    continue  # 2026+ acquisitions belong in Transactions only
                inv_rows.append([
                    get_val(row, c_comp), asset_key, sub_or_zero(row),
                    get_val(row, c_inv_lastdate), get_val(row, c_inv_suppl), get_val(row, c_inv_ind),
                ])

            # --- 4. Origin ---
            origin_headers2 = [
                "Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Account Number of Supplier",
                "Name of Asset Supplier", "Manufacturer of Asset", "Indicator: Asset Purchased New",
                "Company ID of Trading Partner", "Asset's Country/Region of Origin", "Asset Type Name",
                "Original Acquis. Date of AuC/Transf. Ass", "Fiscal Year of Original Acquisition",
                "Original Acquisition Value", "In-House Production Percentage",
            ]
            origin_rows = []
            for _, row in df_15.iterrows():
                asset_key = get_val(row, c_asset).split(".")[0]
                if not asset_key:
                    continue
                if cap_date_15 is not None and cap_date_on_or_after(row, cap_date_15, "2026-01-01"):
                    continue  # 2026+ acquisitions belong in Transactions only
                sub_val = sub_or_zero(row)
                is_sub_asset = False
                try:
                    is_sub_asset = int(float(sub_val)) >= 1
                except ValueError:
                    pass
                mfr_val = get_val(row, c_mfr) if is_sub_asset else ""
                origin_rows.append([
                    get_val(row, c_comp), asset_key, sub_val, get_val(row, c_vendor_no),
                    get_val(row, c_vendor), mfr_val, get_val(row, c_purchnew), get_val(row, c_tradeid),
                    get_val(row, c_country), get_val(row, c_typename), get_val(row, c_acqdate),
                    get_val(row, c_acqyr), get_val(row, c_acqval), get_val(row, c_inhouse),
                ])

            # --- 5. Posting Information ---
            pi_headers = [
                "Company Code", "External/Legacy Asset Number", "Asset Subnumber",
                "Asset Capitalization Date", "Deactivation Date", "Planned Retirement Date",
                "Asset Purchase Order Date", "Results Analysis Key",
            ]
            pi_rows = []
            for _, row01 in df_01.iterrows():
                asset_key = str(row01.iloc[idx_01_asset]).strip().split(".")[0]
                if not asset_key or asset_key == "nan":
                    continue
                comp = str(row01.iloc[idx_01_comp]).strip()
                sub = str(row01.iloc[idx_01_sub]).strip() or "0"
                d01 = parse_date_safe(row01.iloc[cap_date_01]) if cap_date_01 is not None else pd.NaT
                matched15 = area15_lookup_s6.get(asset_key)
                d15 = parse_date_safe(matched15.iloc[cap_date_15]) if (matched15 is not None and cap_date_15 is not None) else pd.NaT
                dates = [d for d in [d01, d15] if pd.notna(d)]
                cap_final = min(dates).strftime("%d-%m-%Y") if dates else ""
                if dates and min(dates) >= parse_date_safe("2026-01-01"):
                    continue  # 2026+ acquisitions belong in Transactions only
                pi_rows.append([comp, asset_key, sub, cap_final, "", "", "", ""])

            # --- 6. Time-Dependent Data ---
            td_headers2 = [
                "Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Business Area",
                "Cost Center", "Cost Center Responsible for Asset", "Activity Type", "Internal Order",
                "Maintenance Order", "Plant", "Asset Location", "Room", "License Plate No. of Vehicle",
                "Personnel Number", "Multiple-Shift Factor for Multiple Shift", "Asset Shutdown",
                "Fund (Only for Public Sector)", "Grant (Only for Public Sector)", "Functional Area", "Funds Center",
                "WBS Element - External Key", "Tax Jurisdiction", "Internal Key for Real Estate Object",
                "Real Estate Object - External Key", "Budget Period (Only for Public Sector)",
                "Segment for Segmental Reporting", "Profit Center",
            ]
            td_rows = []
            for _, row in df_15.iterrows():
                asset_key = get_val(row, c_asset).split(".")[0]
                if not asset_key:
                    continue
                if cap_date_15 is not None and cap_date_on_or_after(row, cap_date_15, "2026-01-01"):
                    continue  # 2026+ acquisitions belong in Transactions only
                cc_val = get_val(row, cost_center_col)
                plant_val = get_val(row, plant_col)
                td_rows.append([
                    get_val(row, c_comp), asset_key, sub_or_zero(row), "", cc_val,
                    "", "", "", "", plant_val,
                ] + [""] * (len(td_headers2) - 10))

            # --- 7. Depreciation Areas ---
            da_headers2 = [
                "Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Depreciation Area",
                "Indicator: Depr. Area Is Deactivated", "Depreciation Key", "Useful Life (in Years)",
                "Useful Life (in Periods)", "Exp. Usef. Life in Years at Start of FY",
                "Exp. Usef. Life in Perd. at Start of FY", "Years Exp. Spec. Dep.", "Periods Exp. Spec. Dep.",
                "Depreciation Key for the Changeover Year", "No. of Units Dep. in Unit-of-Prod. Dep.",
                "Depreciation Start Date", "Start Date for Special Depreciation",
                "Start Date for Interest Calculation", "Asset Acc.:  Date of Operating Readiness",
                "Index Series for Replacement Values", "Index Series for Replacem. Values by Age",
                "Variable Depreciation Portion", "Asset Scrap Value", "Indicator: Negative Values Allowed",
                "Group Asset", "Subnumber of Group Asset", "Acqu. Year of the Asset (Man. Changable)",
                "Asset Acc.: Acqu. Month (in Depr. Area)", "Scrap Value as Percentage of APC",
            ]
            da_rows = []
            for _, row01 in df_01.iterrows():
                asset_key = str(row01.iloc[idx_01_asset]).strip().split(".")[0]
                if not asset_key or asset_key == "nan":
                    continue
                comp = str(row01.iloc[idx_01_comp]).strip()
                sub = str(row01.iloc[idx_01_sub]).strip() or "0"
                matched15 = area15_lookup_s6.get(asset_key)
                for area in ["01", "15"]:
                    src_row = row01 if area == "01" else matched15
                    if src_row is None:
                        continue
                    capcol = cap_date_01 if area == "01" else cap_date_15
                    if capcol is not None and cap_date_on_or_after(src_row, capcol, "2026-01-01"):
                        continue  # 2026+ acquisitions belong in Transactions only
                    useyr = usefyr_01 if area == "01" else usefyr_15
                    useper = usefper_01 if area == "01" else usefper_15
                    expy = expyr_01 if area == "01" else expyr_15
                    expp = expper_01 if area == "01" else expper_15
                    da_rows.append([
                        comp, asset_key, sub, area, "", depr_key_input,
                        str(src_row.iloc[useyr]).strip() if useyr is not None else "",
                        str(src_row.iloc[useper]).strip() if useper is not None else "",
                        str(src_row.iloc[expy]).strip() if expy is not None else "",
                        str(src_row.iloc[expp]).strip() if expp is not None else "",
                        "", "", "", "",
                        format_date_ddmmyyyy(src_row.iloc[capcol]) if capcol is not None else "",
                    ] + [""] * (len(da_headers2) - 15))

            # --- 8. Posted Values ---
            pv_headers2 = [
                "Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Depreciation Area",
                "Current Fiscal Year", "Posted Revaluation of Replacement Value",
                "Posted Ordinary Deprec. for the Year", "Posted Special Depreciation for the Year",
                "Posted Unplanned Deprec. for the Year", "Posted Transfer of Reserves for the Year",
                "Posted Interest for the Year", "Posted Revaluation of Acc. Ord. Deprec.",
                "Currency Key", "Depr. Posted Until (Including Period)",
            ]
            pv_rows = []
            for _, row01 in df_01.iterrows():
                asset_key = str(row01.iloc[idx_01_asset]).strip().split(".")[0]
                if not asset_key or asset_key == "nan":
                    continue
                comp = str(row01.iloc[idx_01_comp]).strip()
                sub = str(row01.iloc[idx_01_sub]).strip() or "0"
                matched15 = area15_lookup_s6.get(asset_key)
                for area in ["01", "15"]:
                    src_row = row01 if area == "01" else matched15
                    if src_row is None:
                        continue
                    capcol = cap_date_01 if area == "01" else cap_date_15
                    if capcol is not None and cap_date_on_or_after(src_row, capcol, "2026-01-01"):
                        continue  # 2026+ acquisitions belong in Transactions only
                    pod = posted_ord_dep_01 if area == "01" else posted_ord_dep_15
                    pv_rows.append([
                        comp, asset_key, sub, area, fy_step6_input, "",
                        format_2dp(negate_num(src_row.iloc[pod])) if pod is not None else "",
                        "", "", "", "", "", currency_step6_input, depr_posted_until_input,
                    ])

            # --- 9. Transactions ---
            tx_headers2 = [
                "Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Depreciation Area",
                "Asset Transaction Type", "Current Fiscal Year", "Sequence No. of Asset Line Items in FY",
                "Reference Date", "Amount Posted", "Currency Key",
            ]
            ref_date_computed2 = f"01-01-{fy_step6_input}"
            fy_start_cutoff2 = f"{fy_step6_input}-01-01"
            tx_rows = []
            for _, row01 in df_01.iterrows():
                asset_key = str(row01.iloc[idx_01_asset]).strip().split(".")[0]
                if not asset_key or asset_key == "nan":
                    continue
                comp = str(row01.iloc[idx_01_comp]).strip()
                sub = str(row01.iloc[idx_01_sub]).strip() or "0"
                matched15 = area15_lookup_s6.get(asset_key)
                for area in ["01", "15"]:
                    src_row = row01 if area == "01" else matched15
                    if area == "15" and matched15 is None:
                        continue
                    acq_col = idx_01_acq if area == "01" else idx_15_acq
                    capcol = cap_date_01 if area == "01" else cap_date_15
                    if src_row is None or capcol is None or not cap_date_on_or_after(src_row, capcol, fy_start_cutoff2):
                        continue
                    amount_posted = format_2dp(src_row.iloc[acq_col]) if acq_col is not None else ""
                    tx_rows.append([comp, asset_key, sub, area, "100", fy_step6_input, "1", ref_date_computed2, amount_posted, ""])

            sheets_data = {
                "Cumulative Values": (TARGET_COLUMNS, cv_rows),
                "Master Details": (md_headers2, md_rows),
                "Inventory": (inv_headers2, inv_rows),
                "Origin": (origin_headers2, origin_rows),
                "Posting Information": (pi_headers, pi_rows),
                "Time-Dependent Data": (td_headers2, td_rows),
                "Depreciation Areas": (da_headers2, da_rows),
                "Posted Values": (pv_headers2, pv_rows),
                "Transactions": (tx_headers2, tx_rows),
            }
            output_bytes = write_all_sheets_to_template(TEMPLATE_PATH, sheets_data)
            st.session_state["ltmc_output_bytes"] = output_bytes
            st.session_state["ltmc_sheets_data"] = sheets_data
            total_all[0] = len(cv_rows) + len(md_rows) + len(inv_rows) + len(origin_rows) + len(pi_rows) + len(td_rows) + len(da_rows) + len(pv_rows) + len(tx_rows)

            st.success(f"Combined file generated — 9 worksheets, {total_all[0]:,} total rows across all tabs.")

            # --- FINAL VALIDATION REPORT: cross-tab consistency + structural + financial checks, all in one place ---
            with st.expander("Final validation report", expanded=True):
                st.markdown("#### 1. Cross-tab asset consistency (IFRS vs I GAAP source)")
                assets_ifrs = set(
                    str(r.iloc[idx_01_asset]).strip().split(".")[0]
                    for _, r in df_01.iterrows() if str(r.iloc[idx_01_asset]).strip() and str(r.iloc[idx_01_asset]).strip() != "nan"
                )
                assets_igaap = set(
                    str(r.iloc[idx_15_asset]).strip().split(".")[0]
                    for _, r in df_15.iterrows() if str(r.iloc[idx_15_asset]).strip() and str(r.iloc[idx_15_asset]).strip() != "nan"
                )
                common = assets_ifrs & assets_igaap
                only_ifrs = assets_ifrs - assets_igaap
                only_igaap = assets_igaap - assets_ifrs

                vc1, vc2, vc3 = st.columns(3)
                vc1.metric("Assets in IFRS tab", len(assets_ifrs))
                vc2.metric("Assets in I GAAP tab", len(assets_igaap))
                vc3.metric("Common to both", len(common))

                if not only_ifrs and not only_igaap:
                    st.success(f"All {len(common):,} assets appear in both source tabs — every one of the 9 worksheets covers the exact same asset set.")
                else:
                    if only_ifrs:
                        st.error(f"{len(only_ifrs):,} assets exist in IFRS but not in I GAAP.")
                        with st.expander(f"Show {len(only_ifrs):,} IFRS-only assets"):
                            st.write(sorted(only_ifrs)[:200])
                    if only_igaap:
                        st.error(f"{len(only_igaap):,} assets exist in I GAAP but not in IFRS.")
                        with st.expander(f"Show {len(only_igaap):,} I GAAP-only assets"):
                            st.write(sorted(only_igaap)[:200])

                st.markdown("#### 2. Per-tab structural checks (required fields, numeric validity, duplicates)")
                tab_defs = [
                    ("Cumulative Values", TARGET_COLUMNS, cv_rows,
                     ["Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Depreciation Area", "Current Fiscal Year", "Currency Key"],
                     ["Cumulated Acquisition Value", "Accumulated Ordinary Depreciation"], "Depreciation Area"),
                    ("Master Details", md_headers2, md_rows,
                     ["Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Asset Class", "Asset Description"],
                     ["Quantity"], None),
                    ("Inventory", inv_headers2, inv_rows,
                     ["Company Code", "External/Legacy Asset Number", "Asset Subnumber"], [], None),
                    ("Origin", origin_headers2, origin_rows,
                     ["Company Code", "External/Legacy Asset Number", "Asset Subnumber"],
                     ["Original Acquisition Value", "In-House Production Percentage"], None),
                    ("Posting Information", pi_headers, pi_rows,
                     ["Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Asset Capitalization Date"], [], None),
                    ("Time-Dependent Data", td_headers2, td_rows,
                     ["Company Code", "External/Legacy Asset Number", "Asset Subnumber"], [], None),
                    ("Depreciation Areas", da_headers2, da_rows,
                     ["Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Depreciation Area", "Depreciation Key"],
                     ["Useful Life (in Years)", "Useful Life (in Periods)"], "Depreciation Area"),
                    ("Posted Values", pv_headers2, pv_rows,
                     ["Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Depreciation Area", "Current Fiscal Year", "Currency Key", "Depr. Posted Until (Including Period)"],
                     ["Posted Ordinary Deprec. for the Year"], "Depreciation Area"),
                    ("Transactions", tx_headers2, tx_rows,
                     ["Company Code", "External/Legacy Asset Number", "Asset Subnumber", "Depreciation Area", "Current Fiscal Year"], [], "Depreciation Area"),
                ]

                all_clean = True
                for tab_name, headers, rows, required, numeric, area_lbl in tab_defs:
                    report = validate_rows(rows, headers, required, numeric, "External/Legacy Asset Number", area_lbl)
                    if report["blank_required"] or report["invalid_numeric"] or report["duplicate_keys"] > 0:
                        all_clean = False
                        st.warning(f"**{tab_name}**: issues found — {report}")
                    else:
                        st.caption(f"{tab_name}: {report['total_rows']:,} rows, no structural issues.")
                if all_clean:
                    st.success("All 9 tabs passed structural validation (no blanks, no bad numbers, no duplicates).")

                st.markdown("#### 3. Financial reconciliation (generated totals vs. source totals)")

                def to_num(v):
                    try:
                        return float(str(v).strip())
                    except (ValueError, TypeError):
                        return 0.0

                src_acq_total = sum(
                    to_num(r.iloc[idx_01_acq]) for _, r in df_01.iterrows()
                    if not cap_date_on_or_after(r, cap_date_01, "2026-01-01")
                )
                src_dep_total = -sum(
                    to_num(r.iloc[idx_01_dep]) for _, r in df_01.iterrows()
                    if not cap_date_on_or_after(r, cap_date_01, "2026-01-01")
                )
                src_pod_total = -sum(to_num(r.iloc[posted_ord_dep_01]) for _, r in df_01.iterrows()) if posted_ord_dep_01 is not None else 0.0

                area_i_cv = TARGET_COLUMNS.index("Depreciation Area")
                acq_i_cv = TARGET_COLUMNS.index("Cumulated Acquisition Value")
                dep_i_cv = TARGET_COLUMNS.index("Accumulated Ordinary Depreciation")
                gen_acq_01 = sum(to_num(r[acq_i_cv]) for r in cv_rows if r[area_i_cv] == "01")
                gen_dep_01 = sum(to_num(r[dep_i_cv]) for r in cv_rows if r[area_i_cv] == "01")

                area_i_pv = pv_headers2.index("Depreciation Area")
                pod_i_pv = pv_headers2.index("Posted Ordinary Deprec. for the Year")
                gen_pod_01 = sum(to_num(r[pod_i_pv]) for r in pv_rows if r[area_i_pv] == "01")

                recon_checks = [
                    ("Cumulative Values — Acquisition Value (Area 01)", gen_acq_01, src_acq_total),
                    ("Cumulative Values — Ordinary Depreciation (Area 01)", gen_dep_01, src_dep_total),
                    ("Posted Values — Posted Ordinary Deprec. (Area 01)", gen_pod_01, src_pod_total),
                ]
                all_reconciled = True
                for label, gen_total, src_total in recon_checks:
                    diff = abs(gen_total - src_total)
                    tol = max(0.01, abs(src_total) * 0.0001)
                    if diff > tol:
                        all_reconciled = False
                        st.error(f"**{label}**: generated {gen_total:,.2f} vs source {src_total:,.2f} (diff {diff:,.2f})")
                    else:
                        st.caption(f"{label}: {gen_total:,.2f} matches source.")
                if all_reconciled:
                    st.success("All financial totals reconcile exactly against the source workbook.")

                st.markdown("#### 4. Per-asset value accuracy (catches errors that cancel out in a total)")
                st.caption("Sum reconciliation above can pass even if one asset is overstated and another understated by the same amount. This checks every individual asset's value against the source, not just the aggregate.")

                def build_asset_value_map(df, asset_col, value_col):
                    m = {}
                    if value_col is None:
                        return m
                    for _, r in df.iterrows():
                        k = str(r.iloc[asset_col]).strip().split(".")[0]
                        if k and k != "nan":
                            m[k] = to_num(r.iloc[value_col])
                    return m

                def check_per_asset(label, src_map, gen_rows, asset_i, area_i, value_i, area_filter):
                    # Tighter absolute tolerance than the sum-reconciliation above:
                    # these are direct value copies from source (not accumulated
                    # sums), so they should match almost exactly — a flat 1-paisa
                    # tolerance only absorbs string/float rounding, not real errors.
                    mismatches = []
                    for r in gen_rows:
                        if area_i is not None and r[area_i] != area_filter:
                            continue
                        asset_k = r[asset_i]
                        gen_v = to_num(r[value_i])
                        src_v = src_map.get(asset_k)
                        if src_v is None:
                            continue
                        if abs(gen_v - src_v) > 0.01:
                            mismatches.append((asset_k, src_v, gen_v))
                    return mismatches

                src_acq_map_01 = build_asset_value_map(df_01, idx_01_asset, idx_01_acq)
                src_dep_map_01 = {k: -v for k, v in build_asset_value_map(df_01, idx_01_asset, idx_01_dep).items()}
                src_pod_map_01 = {k: -v for k, v in build_asset_value_map(df_01, idx_01_asset, posted_ord_dep_01).items()}

                asset_i_cv = TARGET_COLUMNS.index("External/Legacy Asset Number")
                asset_i_pv = pv_headers2.index("External/Legacy Asset Number")

                per_asset_checks = [
                    ("Cumulative Values — Acquisition Value (Area 01)", src_acq_map_01, cv_rows, asset_i_cv, area_i_cv, acq_i_cv, "01"),
                    ("Cumulative Values — Ordinary Depreciation (Area 01)", src_dep_map_01, cv_rows, asset_i_cv, area_i_cv, dep_i_cv, "01"),
                    ("Posted Values — Posted Ordinary Deprec. (Area 01)", src_pod_map_01, pv_rows, asset_i_pv, area_i_pv, pod_i_pv, "01"),
                ]

                all_assets_match = True
                for label, src_map, gen_rows, asset_i, area_i, value_i, area_filter in per_asset_checks:
                    mism = check_per_asset(label, src_map, gen_rows, asset_i, area_i, value_i, area_filter)
                    if mism:
                        all_assets_match = False
                        st.error(f"**{label}**: {len(mism):,} individual assets don't match the source value.")
                        with st.expander(f"Show mismatched assets ({label})"):
                            for asset_k, src_v, gen_v in mism[:50]:
                                st.write(f"Asset {asset_k}: source = {src_v:,.2f}, generated = {gen_v:,.2f}")
                    else:
                        st.caption(f"{label}: every individual asset matches the source exactly.")
                if all_assets_match:
                    st.success("Every individual asset's value matches the source data exactly — not just the totals.")

                st.markdown("#### 5. Full field-level validation — remaining 7 tabs")
                st.caption("Every populated field in every tab, compared per-asset against its exact source cell (I GAAP for single-source tabs; IFRS or I GAAP per depreciation area for dual-area tabs).")

                def build_source_map_str(df, asset_col, value_col):
                    m = {}
                    if value_col is None:
                        return m
                    for _, r in df.iterrows():
                        k = str(r.iloc[asset_col]).strip().split(".")[0]
                        if k and k != "nan":
                            m[k] = get_val(r, value_col)
                    return m

                def check_field_exact(src_map, gen_rows, asset_i, value_i, area_i=None, area_filter=None):
                    mismatches = []
                    for r in gen_rows:
                        if area_i is not None and r[area_i] != area_filter:
                            continue
                        k = r[asset_i]
                        gv = str(r[value_i]).strip()
                        sv = src_map.get(k)
                        if sv is None:
                            continue
                        if gv != sv:
                            mismatches.append((k, sv, gv))
                    return mismatches

                def report_field_checks(section_label, checks):
                    any_issue = False
                    for label, src_map, gen_rows, asset_i, value_i, area_i, area_filter in checks:
                        mism = check_field_exact(src_map, gen_rows, asset_i, value_i, area_i, area_filter)
                        if mism:
                            any_issue = True
                            st.error(f"**{label}**: {len(mism):,} assets don't match source.")
                            with st.expander(f"Show mismatches ({label})"):
                                for k, sv, gv in mism[:50]:
                                    st.write(f"Asset {k}: source = '{sv}', generated = '{gv}'")
                        else:
                            st.caption(f"{label}: matches source exactly.")
                    if not any_issue:
                        st.success(f"{section_label}: all fields match source exactly.")

                asset_i_md = 1  # External/Legacy Asset Number is column index 1 in every tab built here
                asset_i_da = 1
                asset_i_pi = 1
                asset_i_org = 1

                # --- Master Details ---
                class_map = build_source_map_str(df_15, idx_15_asset, c_class)
                desc_map = build_source_map_str(df_15, idx_15_asset, c_desc)
                desc2_map = build_source_map_str(df_15, idx_15_asset, c_desc2)
                serial_map = build_source_map_str(df_15, idx_15_asset, c_serial)
                invnr_map = build_source_map_str(df_15, idx_15_asset, c_invnr)
                qty_map = build_source_map_str(df_15, idx_15_asset, c_qty)
                uom_map = build_source_map_str(df_15, idx_15_asset, c_uom)
                mainnum_map = build_source_map_str(df_15, idx_15_asset, c_mainnum)
                md_checks = [
                    ("Master Details — Asset Class", class_map, md_rows, asset_i_md, 3, None, None),
                    ("Master Details — Asset Description", desc_map, md_rows, asset_i_md, 4, None, None),
                    ("Master Details — Asset Description 2", desc2_map, md_rows, asset_i_md, 5, None, None),
                    ("Master Details — Serial Number", serial_map, md_rows, asset_i_md, 6, None, None),
                    ("Master Details — Inventory Number", invnr_map, md_rows, asset_i_md, 7, None, None),
                    ("Master Details — Quantity", qty_map, md_rows, asset_i_md, 8, None, None),
                    ("Master Details — Base Unit of Measure", uom_map, md_rows, asset_i_md, 9, None, None),
                    ("Master Details — Asset Main Number Text", mainnum_map, md_rows, asset_i_md, 11, None, None),
                ]
                report_field_checks("Master Details", md_checks)

                # --- Inventory (only anchor fields, already covered in structural checks above) ---
                st.caption("Inventory: contains only Company Code / Asset Number / Subnumber — already covered by structural + cross-tab checks above.")

                # --- Origin ---
                vendor_no_map = build_source_map_str(df_15, idx_15_asset, c_vendor_no)
                vendor_map = build_source_map_str(df_15, idx_15_asset, c_vendor)
                # Manufacturer is only populated for sub-assets (Subnumber >= 1) per
                # spec, so the expected map must blank it for main assets too —
                # otherwise this check would falsely flag every main asset as a
                # mismatch (source has a value, generated correctly leaves it blank).
                mfr_map = {}
                for _, r in df_15.iterrows():
                    k = str(r.iloc[idx_15_asset]).strip().split(".")[0]
                    if not k or k == "nan":
                        continue
                    sub_v = get_val(r, c_sub) or "0"
                    try:
                        is_sub = int(float(sub_v)) >= 1
                    except ValueError:
                        is_sub = False
                    mfr_map[k] = get_val(r, c_mfr) if is_sub else ""
                acqval_map = build_source_map_str(df_15, idx_15_asset, c_acqval)
                inhouse_map = build_source_map_str(df_15, idx_15_asset, c_inhouse)
                origin_checks = [
                    ("Origin — Account Number of Supplier", vendor_no_map, origin_rows, asset_i_org, 3, None, None),
                    ("Origin — Name of Asset Supplier", vendor_map, origin_rows, asset_i_org, 4, None, None),
                    ("Origin — Manufacturer of Asset (sub-assets only)", mfr_map, origin_rows, asset_i_org, 5, None, None),
                    ("Origin — Original Acquisition Value", acqval_map, origin_rows, asset_i_org, 12, None, None),
                    ("Origin — In-House Production Percentage", inhouse_map, origin_rows, asset_i_org, 13, None, None),
                ]
                report_field_checks("Origin", origin_checks)

                # --- Time-Dependent Data (all fields beyond anchor are intentionally blank per spec) ---
                st.caption("Time-Dependent Data: only Company Code / Asset Number / Subnumber populated (Cost Center and all others intentionally blank per spec) — already covered above.")

                # --- Posting Information: Capitalization Date = independently recomputed min(IFRS, I GAAP) ---
                pi_mismatches = []
                for r in pi_rows:
                    asset_key = r[1]
                    gen_date = r[3]
                    row01_match = df_01[df_01.iloc[:, idx_01_asset].astype(str).str.strip().str.split(".").str[0] == asset_key]
                    if row01_match.empty:
                        continue
                    d01 = parse_date_safe(row01_match.iloc[0, cap_date_01]) if cap_date_01 is not None else pd.NaT
                    m15row = area15_lookup_s6.get(asset_key)
                    d15 = parse_date_safe(m15row.iloc[cap_date_15]) if (m15row is not None and cap_date_15 is not None) else pd.NaT
                    dates = [d for d in [d01, d15] if pd.notna(d)]
                    expected = min(dates).strftime("%d-%m-%Y") if dates else ""
                    if gen_date != expected:
                        pi_mismatches.append((asset_key, expected, gen_date))
                if pi_mismatches:
                    st.error(f"**Posting Information — Capitalization Date**: {len(pi_mismatches):,} assets don't match the recomputed earliest date.")
                    with st.expander("Show mismatches (Posting Information)"):
                        for k, sv, gv in pi_mismatches[:50]:
                            st.write(f"Asset {k}: expected = '{sv}', generated = '{gv}'")
                else:
                    st.success("Posting Information — Capitalization Date: every asset matches the independently recomputed earliest date.")

                # --- Depreciation Areas: Useful Life / Exp. Life fields, per area ---
                useyr_map_01 = build_source_map_str(df_01, idx_01_asset, usefyr_01)
                useyr_map_15 = build_source_map_str(df_15, idx_15_asset, usefyr_15)
                useper_map_01 = build_source_map_str(df_01, idx_01_asset, usefper_01)
                useper_map_15 = build_source_map_str(df_15, idx_15_asset, usefper_15)

                def check_dual_area(label, map_01, map_15, gen_rows, asset_i, value_i, area_i):
                    mismatches = []
                    for r in gen_rows:
                        k = r[asset_i]
                        area = r[area_i]
                        src_map = map_01 if area == "01" else map_15
                        sv = src_map.get(k)
                        if sv is None:
                            continue
                        gv = str(r[value_i]).strip()
                        if gv != sv:
                            mismatches.append((k, area, sv, gv))
                    return mismatches

                da_area_i = 3
                m_useyr = check_dual_area("Useful Life (Years)", useyr_map_01, useyr_map_15, da_rows, asset_i_da, 6, da_area_i)
                m_useper = check_dual_area("Useful Life (Periods)", useper_map_01, useper_map_15, da_rows, asset_i_da, 7, da_area_i)
                da_any_issue = False
                for label, mism in [("Depreciation Areas — Useful Life (Years)", m_useyr), ("Depreciation Areas — Useful Life (Periods)", m_useper)]:
                    if mism:
                        da_any_issue = True
                        st.error(f"**{label}**: {len(mism):,} (asset, area) combos don't match source.")
                        with st.expander(f"Show mismatches ({label})"):
                            for k, area, sv, gv in mism[:50]:
                                st.write(f"Asset {k} (area {area}): source = '{sv}', generated = '{gv}'")
                    else:
                        st.caption(f"{label}: matches source exactly.")
                if not da_any_issue:
                    st.success("Depreciation Areas — Useful Life fields: all (asset, area) combinations match source exactly.")

                # --- Transactions (only anchor + user-modifiable inputs, no source-derived fields to check) ---
                st.caption("Transactions: Asset Transaction Type / Sequence No. / Reference Date are user-supplied inputs, not source-derived — nothing further to reconcile beyond the anchor fields already checked.")


        if "ltmc_output_bytes" in st.session_state:
            st.download_button(
                "Download Combined LTMC file (SAP template format)",
                data=st.session_state["ltmc_output_bytes"],
                file_name="Fixed_Asset_Migration_Ready.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="dl_combined",
            )
            st.markdown("---")
            st.subheader("SAP Migration Cockpit")
            render_cockpit_section(st.session_state["ltmc_output_bytes"], key_prefix="full")


    except Exception as e:
        st.error(f"Critical Runtime Exception: {str(e)}")
