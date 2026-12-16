"""fa_cockpit.py - Simulate and Migrate for the Fixed Asset migration object, via SAP's
standard Migration Cockpit OData V2 service (NOT ZUI_MC_UPLOAD - this is a different,
standard SAP service behind the Fiori "Migrate Your Data" app itself, confirmed working
this way for the vendor project's Simulate/Migrate buttons).

Service: /sap/opu/odata/ltb/MIG_MC_ODATA_SRV  (OData V2, $batch / changeset calls)

You MUST supply PROJECT_UUID and OBJECT_UUID for your Fixed Asset project (ARC1) before this
works - these are internal GUIDs, not the same as the Project/MigObject strings used by
ZUI_MC_UPLOAD. How to get them (same method that worked for vendor):

  1. Open the Migrate Your Data app for project ARC1, Fixed Asset object, in Chrome.
  2. DevTools -> Network tab, filter XHR/Fetch, clear the log.
  3. Reload the object list page (or click into the object) so a call to
     ".../to_MigrationObjects?...$filter=IsCopied eq true" fires.
  4. Open that request's RESPONSE (not the request) - find the row whose description matches
     "Fixed asset (incl. balances and transactions)" and read its "Uuid" field -> OBJECT_UUID.
  5. PROJECT_UUID is the GUID inside the MigrationProjectSet('...') segment of that same URL,
     or any other call on the page - it's constant across all objects in project ARC1.
  6. Paste both values in below, or pass them as arguments from app.py - do not hardcode them
     if this file is committed anywhere shared; treat them like config, same as TEMPLATE_PATH.

Usage from Streamlit (app.py), after fa_upload.upload_workbook() has returned all-OK results:

    import fa_cockpit

    ok, raw = fa_cockpit.simulate(host, client, user, password,
                                   project_uuid=PROJECT_UUID, object_uuid=OBJECT_UUID,
                                   verify=verify, simulate_success=False)
    if ok:
        finished = fa_cockpit.wait_for_activity(host, client, user, password,
                                                 project_uuid=PROJECT_UUID, verify=verify,
                                                 on_poll=lambda running, done: bar.progress(...))
        # then re-check the object's own Errors/Successful counts before calling it a pass -
        # `ok`/`finished` only mean the request was accepted and the job stopped running,
        # NOT that the simulation or migration actually succeeded.

    ok, raw = fa_cockpit.migrate(host, client, user, password,
                                 project_uuid=PROJECT_UUID, object_uuid=OBJECT_UUID,
                                 verify=verify, simulate_success=False)
    # simulate_success=True on migrate() is a dry run of Migrate itself (not the same as
    # calling simulate() above) - use it the first few times before letting it write real
    # records, the same caution the vendor project used.

SECURITY: no hardcoded password here either - same rule as fa_upload.py. verify=False is
test-cert-only; replace with a pinned CA bundle path before production.
"""
import time
import uuid as uuidlib

import requests

SERVICE_PATH = "/sap/opu/odata/ltb/MIG_MC_ODATA_SRV"


def _csrf(session, base, client):
    r = session.get(f"{base}/", params={"sap-client": client},
                     headers={"x-csrf-token": "fetch", "X-Requested-With": "XMLHttpRequest"})
    token = r.headers.get("x-csrf-token")
    if not token or token.lower() == "required":
        raise RuntimeError(f"No CSRF token (HTTP {r.status_code}). {r.text[:500]}")
    return token


def _batch_changeset_body(method_line):
    batch_b = f"batch_{uuidlib.uuid4().hex[:16]}"
    changeset_b = f"changeset_{uuidlib.uuid4().hex[:16]}"
    body = (
        f"--{batch_b}\r\n"
        f"Content-Type: multipart/mixed; boundary={changeset_b}\r\n\r\n"
        f"--{changeset_b}\r\n"
        "Content-Type: application/http\r\n"
        "Content-Transfer-Encoding: binary\r\n\r\n"
        f"{method_line} HTTP/1.1\r\n"
        "Accept: application/json\r\n"
        "Accept-Language: en-US\r\n"
        "DataServiceVersion: 2.0\r\n"
        "MaxDataServiceVersion: 2.0\r\n"
        "Content-Type: application/json\r\n\r\n\r\n"
        f"--{changeset_b}--\r\n\r\n"
        f"--{batch_b}--\r\n"
    )
    return batch_b, body


def simulate(host, client, user, password, project_uuid, object_uuid,
             verify=True, all_records=True, record_key=""):
    """Trigger Simulate for one migration object - same call as clicking the button.
    Returns (ok, raw_response_text). ok only means the request was accepted; the
    simulation job itself still runs server-side - use wait_for_activity() to know
    when it's actually done, then check the object's own Errors/Successful counts."""
    base = host.rstrip("/") + SERVICE_PATH
    with requests.Session() as s:
        s.auth = (user, password)
        s.verify = verify
        token = _csrf(s, base, client)
        method_line = (
            f"POST Simulation?sap-client={client}"
            f"&AllErrorRecords=false"
            f"&AllRecords={'true' if all_records else 'false'}"
            f"&ObjectUUID='{object_uuid}'"
            f"&PercentageOfAllRecords=0l"
            f"&ProjectUUID='{project_uuid}'"
            f"&RandomRecords=0l"
            f"&RecordKey='{record_key}'"
        )
        batch_b, body = _batch_changeset_body(method_line)
        headers = {
            "Accept": "multipart/mixed",
            "Content-Type": f"multipart/mixed;boundary={batch_b}",
            "DataServiceVersion": "2.0",
            "MaxDataServiceVersion": "2.0",
            "x-csrf-token": token,
            "X-Requested-With": "XMLHttpRequest",
        }
        r = s.post(f"{base}/$batch", params={"sap-client": client}, headers=headers, data=body)
        r.raise_for_status()
        ok = "HTTP/1.1 400" not in r.text and "HTTP/1.1 500" not in r.text and "HTTP/1.1 404" not in r.text
        return ok, r.text


def migrate(host, client, user, password, project_uuid, object_uuid,
            verify=True, all_records=True, record_key="", simulate_success=False, single_step=False):
    """Trigger Migrate for one migration object - same call as clicking the button.
    Returns (ok, raw_response_text). Same caveat as simulate(): ok only means
    the request was accepted, not that the migration finished or succeeded - use
    wait_for_activity() to know when the job stops running, then check the object's own
    Successful/Errors counts (via to_MigrationObjects) for the real outcome.

    This runs the REAL migration (writes records into SAP) unless you pass
    simulate_success=True, which is a dry run - do that first the first few times you use
    this, the same way you'd be careful clicking the real button."""
    base = host.rstrip("/") + SERVICE_PATH
    with requests.Session() as s:
        s.auth = (user, password)
        s.verify = verify
        token = _csrf(s, base, client)
        method_line = (
            f"POST StartMigration?sap-client={client}"
            f"&AllErrorRecords=false"
            f"&AllRecords={'true' if all_records else 'false'}"
            f"&ObjectUUID='{object_uuid}'"
            f"&PercentageOfAllRecords=0l"
            f"&ProjectUUID='{project_uuid}'"
            f"&RandomRecords=0l"
            f"&RecordKey='{record_key}'"
            f"&SimulateSuccess={'true' if simulate_success else 'false'}"
            f"&SingleStep={'true' if single_step else 'false'}"
        )
        batch_b, body = _batch_changeset_body(method_line)
        headers = {
            "Accept": "multipart/mixed",
            "Content-Type": f"multipart/mixed;boundary={batch_b}",
            "DataServiceVersion": "2.0",
            "MaxDataServiceVersion": "2.0",
            "x-csrf-token": token,
            "X-Requested-With": "XMLHttpRequest",
        }
        r = s.post(f"{base}/$batch", params={"sap-client": client}, headers=headers, data=body)
        r.raise_for_status()
        ok = "HTTP/1.1 400" not in r.text and "HTTP/1.1 500" not in r.text and "HTTP/1.1 404" not in r.text
        return ok, r.text


def migration_object_status(host, client, user, password, project_uuid, verify=True):
    """The real outcome, not just 'did the job stop running': returns the JSON for every
    migration object in this project (the same to_MigrationObjects call the Fiori app
    itself uses to paint the Simulation/Migration Errors & Successful numbers you see on
    screen). Use this after wait_for_activity() returns True to confirm what actually
    happened, not just that the job finished."""
    base = host.rstrip("/") + SERVICE_PATH
    with requests.Session() as s:
        s.auth = (user, password)
        s.verify = verify
        r = s.get(f"{base}/MigrationProjectSet('{project_uuid}')/to_MigrationObjects",
                  params={"sap-client": client, "search": "", "$filter": "IsCopied eq true"},
                  headers={"Accept": "application/json", "X-Requested-With": "XMLHttpRequest"})
        r.raise_for_status()
        return r.json().get("d", {}).get("results", r.json())


def activity_counts(host, client, user, password, project_uuid, verify=True):
    """The same two counts the Fiori app itself polls: (running_count, done_or_error_count)."""
    base = host.rstrip("/") + SERVICE_PATH
    with requests.Session() as s:
        s.auth = (user, password)
        s.verify = verify

        def count(filt):
            r = s.get(f"{base}/MigrationProjectSet('{project_uuid}')/to_ActivityMonitor/$count",
                      params={"sap-client": client, "$filter": filt},
                      headers={"Accept": "text/plain", "X-Requested-With": "XMLHttpRequest"})
            r.raise_for_status()
            return int(r.text.strip())

        running = count("EventStatus eq 'S' or EventStatus eq 'A' or EventStatus eq 'B'")
        done = count("EventStatus eq 'E' or EventStatus eq 'X'")
        return running, done


def wait_for_activity(host, client, user, password, project_uuid,
                       verify=True, poll_seconds=3, timeout_seconds=300, on_poll=None):
    """Poll until the running-job count drops to 0, or timeout. Returns True if it
    finished in time. This tells you the job stopped running - NOT whether it succeeded;
    check the migration object's own Errors/Successful counts (via to_MigrationObjects)
    after this returns to know the real outcome."""
    start = time.time()
    while time.time() - start < timeout_seconds:
        running, done = activity_counts(host, client, user, password, project_uuid, verify)
        if on_poll:
            on_poll(running, done)
        if running == 0:
            return True
        time.sleep(poll_seconds)
    return False


if __name__ == "__main__":
    import getpass

    host = input("SAP host (e.g. https://4.188.251.99:8443): ").strip()
    client = input("Client [200]: ").strip() or "200"
    user = input("User [rdas]: ").strip() or "rdas"
    pw = getpass.getpass("Password: ")
    project_uuid = input("Project UUID (ARC1's GUID): ").strip()
    object_uuid = input("Object UUID (Fixed Asset's GUID): ").strip()

    action = input("simulate or migrate? [simulate]: ").strip().lower() or "simulate"
    if action == "migrate":
        ok, raw = migrate(host, client, user, pw, project_uuid, object_uuid, verify=False)
    else:
        ok, raw = simulate(host, client, user, pw, project_uuid, object_uuid, verify=False)
    print("ok:", ok)
    if not ok:
        print(raw)