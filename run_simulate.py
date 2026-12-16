"""run_simulate.py - full-project Simulate test for the Fixed Asset object in project ARC1/M13.
You already cleaned up the orphaned test records (asset keys '2' and '9001'), so an AllRecords
sweep now should only touch the real instances left in staging - asset 9300 included. Needs
fa_cockpit.py in the same folder.

Usage:
    py run_simulate.py
"""
import getpass

import fa_cockpit

PROJECT_UUID = "VEsDd}697z6zzckmQzK000"
OBJECT_UUID = "VEsDd}697z6zzcnXtxi000"


def main():
    host = input("SAP host (e.g. https://4.188.251.99:8443): ").strip()
    client = input("Client [200]: ").strip() or "200"
    user = input("User [rdas]: ").strip() or "rdas"
    pw = getpass.getpass("Password: ")

    print("\nTriggering Simulate for ALL instances in staging...")
    ok, raw = fa_cockpit.simulate(host, client, user, pw, PROJECT_UUID, OBJECT_UUID,
                                   verify=False, all_records=True)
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