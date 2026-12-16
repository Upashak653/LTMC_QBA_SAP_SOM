"""fa_upload.py - posts a filled Fixed Asset Migrate-Your-Data workbook (output of
sap_template_writer.write_all_sheets_to_template) into SAP Migration Cockpit staging via the
custom OData V4 service ZUI_MC_UPLOAD (entities StagingVH, Upload).

Same conventions as sap_template_writer.py:
  HEADER_ROW      = 5  (technical field names)
  DATA_START_ROW  = 9  (first data row)
Structure code (e.g. S_FA_...) is read from column A, rows 1-4 (same slot as the vendor
upload's "internal structure code" row).

One CSV is built per worksheet and POSTed individually, in a caller-supplied ORDER, stopping
at the first failure (later structures typically depend on the asset master key created by
an earlier one, so continuing past a failure just produces a wall of cascade-failures).

Usage from Streamlit (app.py):

    import fa_upload

    order = ["Master Details", "Posting Information", "Time-Dependent Data",
             "Depreciation Areas", "Cumulative Values", "Posted Values",
             "Inventory", "Origin", "Transactions"]   # <- REPLACE with your real sequence

    results = fa_upload.upload_workbook(
        output_bytes, order,
        host=host, client=client, user=user, password=password,
        project=project, mig_object=mig_object,
        verify=verify,                      # False only against the self-signed test cert
        progress=lambda i, n, item: bar.progress(i / n, text=f"Uploading {item['tab']} ({i}/{n})"),
    )
    st.table(results)   # tab, structure, rows, status, http, message

SECURITY:
  - Never hardcode the password. Caller supplies it (getpass at a CLI, st.text_input(type="password")
    in Streamlit, or an env var the caller reads itself) and passes it in per call.
  - verify=False is for the self-signed test cert ONLY. Before production, replace with
    verify="/path/to/pinned-ca-bundle.pem" or verify=True against a properly trusted cert.
"""
import base64
import csv
import io

import requests
from openpyxl import load_workbook

HEADER_ROW = 5
DATA_START_ROW = 9
SERVICE_PATH = "/sap/opu/odata4/sap/zsb_mc_upload/srvd/sap/zui_mc_upload/0001"


def split_structures(xlsx_bytes, order=None):
    """A filled .xlsx (sap_template_writer.write_all_sheets_to_template output) ->
    [{"tab", "structure", "filename", "csv_bytes", "rows"}], one per non-empty worksheet.

    order: optional list of sheet (tab) names giving upload sequence. Sheets not listed are
    appended afterward in workbook order; listed names not present in the workbook are ignored.
    Pass the real Migration Cockpit processing sequence for this object - do not assume
    worksheet order equals posting order.
    """
    wb = load_workbook(io.BytesIO(xlsx_bytes), read_only=True, data_only=True)
    out = []
    for name in wb.sheetnames:
        ws = wb[name]
        header_row = next(ws.iter_rows(min_row=HEADER_ROW, max_row=HEADER_ROW, values_only=True), ())
        headers = [str(h) for h in header_row if h]
        if not headers:
            continue
        n = len(headers)
        rows = []
        for r in ws.iter_rows(min_row=DATA_START_ROW, values_only=True):
            r = r[:n]
            if all(c in (None, "") for c in r):
                continue
            rows.append(r)
        if not rows:
            continue
        struct = None
        for r in ws.iter_rows(min_row=1, max_row=4, max_col=1, values_only=True):
            if r[0]:
                struct = str(r[0]).strip()
        struct = struct or name
        buf = io.StringIO()
        w = csv.writer(buf)
        w.writerow(headers)
        for r in rows:
            w.writerow(["" if c is None else str(c) for c in r])
        safe = "".join(c if c.isalnum() or c in "_-" else "_" for c in struct)
        out.append({"tab": name, "structure": struct, "filename": f"{safe}.csv",
                    "csv_bytes": buf.getvalue().encode("utf-8"), "rows": len(rows)})

    if order:
        rank = {name: i for i, name in enumerate(order)}
        out.sort(key=lambda s: rank.get(s["tab"], len(order)))

    return out


def get_token(session, base, params):
    r = session.get(f"{base}/", params=params, headers={"x-csrf-token": "fetch"})
    token = r.headers.get("x-csrf-token")
    if not token or token.lower() == "required":
        raise RuntimeError(f"No CSRF token (HTTP {r.status_code}). {r.text[:500]}")
    return token


def upload_one(session, base, params, token, project, mig_object, item):
    payload = {
        "Project": project,
        "MigObject": mig_object,
        "Structure": item["structure"],
        "FileName": item["filename"],
        "MimeType": "text/csv",
        "FileContent": base64.urlsafe_b64encode(item["csv_bytes"]).decode("ascii"),
    }
    r = session.post(f"{base}/Upload", params=params,
                      headers={"x-csrf-token": token, "Content-Type": "application/json"},
                      json=payload)
    ok = r.status_code in (200, 201, 204)
    try:
        body = r.json()
    except ValueError:
        body = {}
    message = body.get("Message") or body.get("error", {}).get("message") or r.text[:300]
    return ok, r.status_code, message


def upload_items(items, host, client, user, password, project, mig_object, verify=True, progress=None):
    """items: from split_structures(). progress(i, n, item), if given, is called just before
    each upload. Returns one result dict per structure: tab, structure, rows, status ('OK'/'FAIL'),
    http, message. Stops after the first failed structure."""
    base = host.rstrip("/") + SERVICE_PATH
    params = {"sap-client": client}
    results = []
    with requests.Session() as s:
        s.auth = (user, password)
        s.verify = verify
        s.headers.update({"Accept": "application/json"})
        token = get_token(s, base, params)
        for i, item in enumerate(items, 1):
            if progress:
                progress(i, len(items), item)
            ok, status, message = upload_one(s, base, params, token, project, mig_object, item)
            results.append({"tab": item["tab"], "structure": item["structure"], "rows": item["rows"],
                            "status": "OK" if ok else "FAIL", "http": status, "message": message})
            if not ok:
                break
    return results


def upload_workbook(xlsx_bytes, order, host, client, user, password, project, mig_object,
                     verify=True, progress=None):
    """Convenience wrapper: split the filled template, then upload_items() in the given order."""
    items = split_structures(xlsx_bytes, order=order)
    return upload_items(items, host, client, user, password, project, mig_object, verify, progress)