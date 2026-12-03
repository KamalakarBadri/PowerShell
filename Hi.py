import os
import csv
import json
import time
import requests

# ---------------- CONFIG ----------------
access_token = os.environ.get("SP_TOKEN") or "PASTE_YOUR_BEARER_TOKEN_HERE"

onedrive_urls = [
    "https://yourtenant-my.sharepoint.com/personal/user1_domain_com",
    "https://yourtenant-my.sharepoint.com/personal/user2_domain_com",
]

users_to_remove = [
    "userA@yourtenant.com",
    "userB@yourtenant.com",
]

REPORT_CSV = "onedrive_user_removal_report.csv"
DRY_RUN    = True   # True = only build report; False = also delete
# ----------------------------------------

headers = {
    "Authorization": f"Bearer {access_token}",
    "Accept": "application/json;odata=verbose",
    "Content-Type": "application/json;odata=verbose",
}


def get_all_site_users(site_url):
    users, url = [], f"{site_url}/_api/web/siteusers?$select=Id,LoginName,Email,Title&$top=100"
    while url:
        resp = requests.get(url, headers=headers)
        resp.raise_for_status()
        d = resp.json().get("d", {})
        users.extend(d.get("results", []))
        url = d.get("__next")
    return users


def find_user(users, target):
    t = target.lower()
    for u in users:
        if (u.get("Email") or "").lower() == t:
            return u
    for u in users:
        if t in (u.get("LoginName") or "").lower():
            return u
    return None


# ---------------- PHASE 1: REPORT ----------------
def build_report():
    report = []
    for site_url in onedrive_urls:
        print(f"[Scan] {site_url}")
        try:
            all_users = get_all_site_users(site_url)
        except Exception as e:
            print(f"  [Error] could not list users: {e}")
            continue
        print(f"  -> {len(all_users)} site users found")

        for target in users_to_remove:
            match = find_user(all_users, target)
            if match:
                report.append({
                    "site_url": site_url,
                    "target_user": target,
                    "id": match["Id"],
                    "login_name": match.get("LoginName"),
                    "email": match.get("Email"),
                    "title": match.get("Title"),
                })
                print(f"  [Found] {target} -> Id={match['Id']}")
            else:
                print(f"  [Missing] {target} not present")

    with open(REPORT_CSV, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=[
            "site_url", "target_user", "id", "login_name", "email", "title"
        ])
        writer.writeheader()
        writer.writerows(report)

    print(f"\nReport saved: {REPORT_CSV} ({len(report)} entries)")
    return report


# ---------------- PHASE 2: DELETE ----------------
def delete_from_report(report):
    success, failed = 0, 0
    for row in report:
        site_url, uid, user = row["site_url"], row["id"], row["target_user"]
        del_url = f"{site_url}/_api/web/siteusers/removeById({uid})"
        resp = requests.post(del_url, headers=headers)

        if resp.status_code in (200, 204):
            print(f"[Deleted] {user} (Id={uid}) @ {site_url}")
            success += 1
        else:
            print(f"[Failed] {user} (Id={uid}) @ {site_url} -> {resp.status_code}: {resp.text[:200]}")
            failed += 1

        time.sleep(0.2)

    print(f"\nDone. Success={success}, Failed={failed}")


# ---------------- MAIN ----------------
if __name__ == "__main__":
    report = build_report()

    print("\n---- REPORT PREVIEW ----")
    print(json.dumps(report, indent=2))

    if DRY_RUN:
        print("\nDRY_RUN=True -> no deletions performed.")
    else:
        confirm = input("\nProceed with deletions? type 'DELETE' to confirm: ")
        if confirm == "DELETE":
            delete_from_report(report)
        else:
            print("Aborted.")
