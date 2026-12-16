"""fa_demo_data.py - injects one demo data row into the Origin and Transactions worksheets
of a Fixed Asset source XML, using the SAME asset key already present in the file (so it
lines up with whatever Master Details/etc already carry), so those two currently-untested
structures (0 rows in the real client file) can be posted and verified too.

All injected cells are written as plain ss:Type="String" with the final value already in
the right shape (dates as YYYYMMDD, no ss:Index attributes at all) - there's no ambiguity
to resolve since these rows don't come from SAP's own export, they're authored here.

Usage:
    python3 fa_demo_data.py clean3.xml demo.xml
    # then: fa_xml_source.parse_source_xml("demo.xml") will now also yield Origin/Transactions
"""
import re
import sys

SKIP_SHEETS = {"Introduction", "Field List"}


def _find_key(xml_text):
    """Pull BUKRS/ANLN1/ANLN2 from Master Details' existing data row, so the demo rows
    use the same asset the rest of the file already carries."""
    parts = re.split(r'(<Worksheet ss:Name="[^"]*")', xml_text)
    for i, p in enumerate(parts):
        m = re.match(r'<Worksheet ss:Name="([^"]*)"', p)
        if m and m.group(1) == "Master Details":
            body = parts[i + 1]
            rows = list(re.finditer(r'<Row[^>]*>(?:.*?)</Row>', body, re.S))
            data_row = rows[8].group(0)
            vals = []
            for cm in re.finditer(r'<Cell[^>]*>(.*?)</Cell>|<Cell[^>]*/>', data_row, re.S):
                dm = re.search(r'<Data[^>]*>(.*?)</Data>', cm.group(0), re.S)
                vals.append(dm.group(1) if dm else "")
            return vals[0], vals[1], vals[2]  # BUKRS, ANLN1, ANLN2
    raise ValueError("Master Details has no existing data row to copy the asset key from")


def _row_xml(values):
    cells = "".join(
        f'<Cell><Data ss:Type="String">{v}</Data></Cell>' if v != "" else "<Cell/>"
        for v in values
    )
    return f'<Row ss:AutoFitHeight="0">{cells}</Row>'


# field order confirmed from the real file's row 5 (technical field names) for each sheet;
# blanks are left blank deliberately (optional/coded fields), to avoid guessing values SAP
# would reject - only the fields a working demo actually needs are filled in.
DEMO_ORIGIN_FIELDS = [
    "BUKRS", "ANLN1", "ANLN2", "VENDOR_NO", "VENDOR", "MANUFACTURER", "PURCH_NEW",
    "TRADE_ID", "COUNTRY", "TYPE_NAME", "ORIG_ACQ_DATE", "ORIG_ACQ_YR", "ORIG_VALUE",
    "INHOUSE_PROD_PERCENTAGE",
]
DEMO_TRANSACTIONS_FIELDS = [
    "BUKRS", "ANLN1", "ANLN2", "AFABE", "ASSETTRTYP", "GJAHR", "CURRENT_NO",
    "VALUEDATE", "AMOUNT", "CURRENCY",
]


def build_demo_rows(bukrs, anln1, anln2):
    origin_values = {
        "BUKRS": bukrs, "ANLN1": anln1, "ANLN2": anln2,
        "VENDOR": "Demo Vendor Pvt Ltd",
        "ORIG_ACQ_DATE": "20240401",
        "ORIG_ACQ_YR": "2024",
        "ORIG_VALUE": "200000",
    }
    transactions_values = {
        "BUKRS": bukrs, "ANLN1": anln1, "ANLN2": anln2,
        "AFABE": "01",
        "ASSETTRTYP": "100",  # external asset acquisition - matches AMOUNT/VALUEDATE below
        "GJAHR": "2026",
        "CURRENT_NO": "1",  # running line number for this transaction - only one row, so 1
        "VALUEDATE": "20260101",
        "AMOUNT": "50000",
        # ASSUMPTION: company code ARC1 runs in INR. If that's wrong, SAP will reject this
        # with a currency-mismatch error, not a missing-field one - change this if so.
        "CURRENCY": "INR",
    }
    origin_row = [origin_values.get(f, "") for f in DEMO_ORIGIN_FIELDS]
    transactions_row = [transactions_values.get(f, "") for f in DEMO_TRANSACTIONS_FIELDS]
    return {
        "Origin": origin_row,
        "Transactions (Transf. Dur. FY)": transactions_row,
    }


def inject_demo_rows(xml_text):
    bukrs, anln1, anln2 = _find_key(xml_text)
    demo_rows = build_demo_rows(bukrs, anln1, anln2)

    parts = re.split(r'(<Worksheet ss:Name="[^"]*")', xml_text)
    out_parts = []
    report = []
    i = 0
    while i < len(parts):
        p = parts[i]
        m = re.match(r'<Worksheet ss:Name="([^"]*)"', p)
        if not m:
            out_parts.append(p)
            i += 1
            continue
        name = m.group(1)
        out_parts.append(p)
        i += 1
        if i >= len(parts):
            break
        body = parts[i]
        i += 1
        if name in demo_rows:
            row_spans = list(re.finditer(r'<Row[^>]*>(?:.*?)</Row>', body, re.S))
            if not row_spans:
                out_parts.append(body)
                continue
            last_end = row_spans[-1].end()
            new_row = _row_xml(demo_rows[name])
            body = body[:last_end] + new_row + body[last_end:]
            report.append(name)
        out_parts.append(body)
    return "".join(out_parts), report, (bukrs, anln1, anln2)


def main():
    if len(sys.argv) != 3:
        print("usage: python3 fa_demo_data.py INPUT.xml OUTPUT.xml")
        sys.exit(1)
    in_path, out_path = sys.argv[1], sys.argv[2]
    with open(in_path, "r", encoding="utf-8", errors="replace") as f:
        xml_text = f.read()
    new_text, report, key = inject_demo_rows(xml_text)
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(new_text)
    print(f"Asset key used: BUKRS={key[0]} ANLN1={key[1]} ANLN2={key[2]}")
    print(f"Injected a demo data row into: {', '.join(report) if report else '(none found)'}")
    print(f"Wrote {out_path}")


if __name__ == "__main__":
    main()