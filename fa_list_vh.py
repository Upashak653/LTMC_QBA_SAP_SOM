"""List what the StagingVH value help returns, to find the real project / object / structure
names for Fixed Asset - same tool that found Z_VENDOR_2_M12 for the vendor project, needed
here for the same reason: the migration object's technical name is project-specific
(SAP appends the project ID when it copies the standard object), so it can't be guessed.

Run:  py fa_list_vh.py ARC1           everything under project ARC1 (should show the one
                                      Fixed Asset object and its structures)
      py fa_list_vh.py FA             every object across every project whose name contains FA
      py fa_list_vh.py FA --full      same, with every structure and staging table listed

Uses SAP_HOST, SAP_USER, SAP_CLIENT like fa_upload.py / fa_test_upload.py. Run:
      $env:SAP_HOST="https://<host>:<port>"
      $env:SAP_USER="rdas"
      py fa_list_vh.py ARC1
(password prompted at runtime, or set SAP_PASSWORD)
"""
import getpass
import os
import sys
from collections import defaultdict

import requests
import urllib3

urllib3.disable_warnings()

base = os.environ["SAP_HOST"].rstrip("/") + "/sap/opu/odata4/sap/zsb_mc_upload/srvd/sap/zui_mc_upload/0001/StagingVH"
auth = (os.environ["SAP_USER"], os.getenv("SAP_PASSWORD") or getpass.getpass())
params = {"sap-client": os.getenv("SAP_CLIENT", "200")}
headers = {"Accept": "application/json"}

args = [a for a in sys.argv[1:] if not a.startswith("--")]
needle = args[0].upper() if args else ""
full = "--full" in sys.argv

# Page through everything; filter on our side so we don't depend on server $filter support
rows, skip, page = [], 0, 500
while True:
    r = requests.get(base, params={**params, "$top": str(page), "$skip": str(skip)},
                     auth=auth, headers=headers, verify=False)
    if r.status_code != 200:
        print(f"HTTP {r.status_code}\n{r.text[:2000]}")
        sys.exit(1)
    batch = r.json().get("value", [])
    rows += batch
    if len(batch) < page:
        break
    skip += page

objs = defaultdict(list)
for row in rows:
    proj = row.get("MassTransferId", "")
    obj = row.get("MigObject", "")
    if needle in proj.upper() or needle in obj.upper():
        objs[(proj, obj)].append(row)

print(f"{len(rows)} rows in total, {len(objs)} object(s) matching '{needle or '*'}'\n")
for (proj, obj), items in sorted(objs.items()):
    print(f"{proj:6} {obj:40} {len(items)} structure(s)")
    if full:
        for it in sorted(items, key=lambda x: x.get("Structure", "")):
            print(f"         {it.get('Structure', ''):28} {it.get('StagingTable', '')}")