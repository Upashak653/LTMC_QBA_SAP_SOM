"""fa_key_swap.py - rewrites the asset key (BUKRS/ANLN1/ANLN2, default: just ANLN1) in the
raw SAP "Source data for Fixed asset..." SpreadsheetML XML file, consistently across every
data sheet, so you can re-run a full posting test against a project (e.g. M13) without
colliding with an asset number that's already sitting in staging.

Only touches data rows (row 9+, 0-indexed 8+) and only the column whose technical field name
(row 5, 0-indexed 4) matches --field. Leaves everything else in the file byte-for-byte
unchanged, including Introduction/Field List sheets.

Usage:
    python3 fa_key_swap.py INPUT.xml OUTPUT.xml --old 2 --new 9001
    python3 fa_key_swap.py INPUT.xml OUTPUT.xml --old 2 --new 9001 --field ANLN1

Then re-run the same test you already ran, pointing at OUTPUT.xml instead:
    import fa_xml_source, fa_upload, getpass
    items = fa_xml_source.parse_source_xml("OUTPUT.xml")
    results = fa_upload.upload_items(items, host, "200", user, getpass.getpass(),
                                      project="M13", mig_object="Z_FIXED_ASSET_M13",
                                      verify=False)
    for r in results: print(r)
"""
import argparse
import re

SKIP_SHEETS = {"Introduction", "Field List"}
STRUCT_ROW = 3        # 0-indexed row 4
HEADER_ROW = 4         # 0-indexed row 5
DATA_START_ROW = 8    # 0-indexed row 9


def _decode_entities(s):
    return (s.replace("&amp;", "&").replace("&lt;", "<").replace("&gt;", ">")
             .replace("&quot;", '"').replace("&apos;", "'").replace("&#10;", "\n"))


def _cell_value(cell_xml):
    m = re.search(r'<Data[^>]*>(.*?)</Data>', cell_xml, re.S)
    return _decode_entities(m.group(1)) if m else ""


def _header_index(row_xml, field_name):
    """Return the 1-based ACTUAL column number (honoring ss:Index gaps - see note in
    fa_xml_source.py's _rows_of) for the cell whose decoded value == field_name, or
    None if not found."""
    next_col = 1
    for cell_match in re.finditer(r'<Cell[^>]*/>|<Cell[^>]*>(.*?)</Cell>', row_xml, re.S):
        cell_xml = cell_match.group(0)
        idx_m = re.search(r'ss:Index="(\d+)"', cell_xml)
        col = int(idx_m.group(1)) if idx_m else next_col
        if _cell_value(cell_xml).strip() == field_name:
            return col
        next_col = col + 1
    return None


def _swap_in_row(row_xml, target_col, old_value, new_value, counters):
    """Replace the Data text of the cell at ACTUAL column target_col (1-based, honoring
    ss:Index gaps) in this row, if its current value == old_value exactly."""
    next_col_holder = {"next": 1}

    def repl(cell_match):
        cell_xml = cell_match.group(0)
        idx_m = re.search(r'ss:Index="(\d+)"', cell_xml)
        col = int(idx_m.group(1)) if idx_m else next_col_holder["next"]
        next_col_holder["next"] = col + 1
        if col != target_col:
            return cell_xml
        cur = _cell_value(cell_xml)
        if cur.strip() != old_value:
            return cell_xml
        counters["hits"] += 1

        def data_repl(data_match):
            full = data_match.group(0)
            inner_start = full.index(">") + 1
            inner_end = full.rindex("<")
            return full[:inner_start] + new_value + full[inner_end:]

        return re.sub(r'<Data[^>]*>.*?</Data>', data_repl, cell_xml, count=1, flags=re.S)

    return re.sub(r'<Cell[^>]*/>|<Cell[^>]*>(?:.*?)</Cell>', repl, row_xml, flags=re.S)


def swap_key(xml_text, old_value, new_value, field_name="ANLN1"):
    """Returns (new_xml_text, report) where report is {sheet_name: hits_replaced}."""
    parts = re.split(r'(<Worksheet ss:Name="[^"]*")', xml_text)
    report = {}
    out_parts = []
    cur_name = None
    i = 0
    while i < len(parts):
        p = parts[i]
        m = re.match(r'<Worksheet ss:Name="([^"]*)"', p)
        if not m:
            out_parts.append(p)
            i += 1
            continue
        cur_name = m.group(1)
        out_parts.append(p)  # the opening tag fragment itself
        i += 1
        if i >= len(parts):
            break
        body = parts[i]
        i += 1
        if cur_name in SKIP_SHEETS:
            out_parts.append(body)
            continue

        row_spans = list(re.finditer(r'<Row[^>]*>(?:.*?)</Row>', body, re.S))
        if len(row_spans) <= HEADER_ROW:
            out_parts.append(body)
            continue

        header_row_xml = row_spans[HEADER_ROW].group(0)
        target_col = _header_index(header_row_xml, field_name)
        if target_col is None:
            out_parts.append(body)
            continue

        counters = {"hits": 0}
        new_body_chunks = []
        last_end = 0
        for ri, rm in enumerate(row_spans):
            new_body_chunks.append(body[last_end:rm.start()])
            if ri >= DATA_START_ROW:
                new_row = _swap_in_row(rm.group(0), target_col, old_value, new_value, counters)
                new_body_chunks.append(new_row)
            else:
                new_body_chunks.append(rm.group(0))
            last_end = rm.end()
        new_body_chunks.append(body[last_end:])
        new_body = "".join(new_body_chunks)
        out_parts.append(new_body)
        if counters["hits"]:
            report[cur_name] = counters["hits"]

    return "".join(out_parts), report


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("output")
    ap.add_argument("--old", required=True, help="current key value to replace, e.g. 2")
    ap.add_argument("--new", required=True, help="new key value, e.g. 9001")
    ap.add_argument("--field", default="ANLN1",
                    help="technical field name to swap (default: ANLN1)")
    args = ap.parse_args()

    with open(args.input, "r", encoding="utf-8", errors="replace") as f:
        xml_text = f.read()

    new_text, report = swap_key(xml_text, args.old, args.new, args.field)

    with open(args.output, "w", encoding="utf-8") as f:
        f.write(new_text)

    if not report:
        print(f"No cells changed. Check --field '{args.field}' and --old '{args.old}' "
              f"match what's actually in the file.")
    else:
        print(f"Replaced {args.field} '{args.old}' -> '{args.new}' in:")
        for sheet, hits in report.items():
            print(f"  {sheet:35} ({hits} row(s))")
        print(f"\nWrote {args.output}")


if __name__ == "__main__":
    main()
