"""run_migrate.py - Migrate for the Fixed Asset object in project ARC1/M13. Mirrors
run_simulate.py's structure. Needs fa_cockpit.py in the same folder.

PROVEN FACT (16 Dec 2026 test, asset 9500): SimulateSuccess=true does NOT behave as a dry run.
It created a real asset master (internal number 2002) and posted a real FAA_POST accounting
document. fa_cockpit.py's migrate() docstring claims it's a safe dry run - that claim is false,
at least for this SAP system/config. Do not rely on it. Every call to this script writes real
data to SAP, regardless of flags. The --real flag below changes nothing about what actually
happens in SAP - it's kept only so the command line documents intent - but the confirmation
prompt now fires every time, because there is no verified safe mode.

Usage:
    py run_migrate.py            -> still a REAL migrate. Asks for typed confirmation.
    py run_migrate.py --real     -> same effect, same confirmation. No functional difference
                                     right now; kept for clarity until/unless a genuine dry-run
                                     mechanism is found.

Defaults to AllRecords=True (same as run_simulate.py), so this attempts every instance
currently in staging.
"""
import getpass

import fa_cockpit

PROJECT_UUID = "VEsDd}697z6zzckmQzK000"
OBJECT_UUID = "VEsDd}697z6zzcnXtxi000"


def main():
    print("This WILL run a REAL Migrate - it creates real asset master(s) and posts real")
    print("accounting document(s) in SAP for every instance currently in staging. This is NOT")
    print("reversible the way deleting a staging row is - undoing it means retiring/deleting a")
    print("real asset master record through normal SAP transactions.")
    confirm = input("Type YES (all caps) to proceed: ").strip()
    if confirm != "YES":
        print("Not confirmed - aborting. Nothing was sent to SAP.")
        return

    host = input("SAP host (e.g. https://4.188.251.99:8443): ").strip()
    client = input("Client [200]: ").strip() or "200"
    user = input("User [rdas]: ").strip() or "rdas"
    pw = getpass.getpass("Password: ")

    print("\nTriggering Migrate for ALL instances in staging...")
    ok, raw = fa_cockpit.migrate(host, client, user, pw, PROJECT_UUID, OBJECT_UUID,
                                  verify=False, all_records=True,
                                  simulate_success=False)
    print("trigger accepted:", ok)
    if not ok:
        print(raw)
        return

    print("\nWaiting for the job to finish...")
    finished = fa_cockpit.wait_for_activity(
        host, client, user, pw, PROJECT_UUID, verify=False,
        on_poll=lambda running, done: print(f"  running={running} done={done}"),
    )
    print("job stopped:", finished)

    print("\nChecking the real Errors/Successful counts...")
    status = fa_cockpit.migration_object_status(host, client, user, pw, PROJECT_UUID, verify=False)
    print(status)


if __name__ == "__main__":
    main()