#!/usr/bin/env python3
"""
SharePoint Site Access Auditor (Python port of the PowerShell script).

Audits every document library across a list of sites, finds items
that a target set of users can read / edit / fully control (directly,
via groups, or via sharing links).

Outputs TWO CSVs per site:
  1. {site}-UserAccessReport_{ts}.csv          -> ONE ROW PER FILE.
     Read / Edit / FullControl columns contain comma-separated UPNs.
  2. {site}-UserAccessReport_PerUser_{ts}.csv  -> legacy one-row-per-(file,user).

Auth: certificate-based (same approach as the OneDrive PUID repair script).
"""

import argparse
import base64
import csv
import json
import logging
import os
import sys
import time
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional

import requests
from cryptography.hazmat.backends import default_backend
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.asymmetric import padding
from cryptography.hazmat.primitives.serialization import load_pem_private_key
from cryptography.x509 import load_pem_x509_certificate


# ============================================================================
# CONFIG
# ============================================================================

CONFIG = {
    "tenant_id":     "0e439a1f-a497-462b-9e6b-4e582e203607",
    "client_id":     "73efa35d-6188-42d4-b258-838a977eb149",
    "certificate_path":  "certificate.pem",
    "private_key_path":  "private_key.pem",
    "certificate_pem":   os.environ.get("SP_CERT_PEM"),
    "private_key_pem":   os.environ.get("SP_KEY_PEM"),
    "scope":         "https://geekbyteonline.sharepoint.com/.default",
}

SITE_URLS = [
    "https://geekbyteonline.sharepoint.com/sites/New365",
    "https://geekbyteonline.sharepoint.com/sites/AnotherSite",
    "https://geekbyteonline.sharepoint.com/sites/ThirdSite",
]

USER_UPNS = [
    "nodownload@geekbyte.online",
    "read@geekbyte.online",
    "sharelink@geekbyte.online",
]

EXCLUDED_LISTS = {
    "Access Requests", "App Packages", "appdata", "appfiles", "Apps in Testing",
    "Cache Profiles", "Composed Looks", "Content and Structure Reports",
    "Content type publishing error log", "Converted Forms", "Device Channels",
    "Form Templates", "fpdatasources",
    "Get started with Apps for Office and SharePoint",
    "List Template Gallery", "Long Running Operation Status",
    "Maintenance Log Library", "Images", "site collection images",
    "Master Docs", "Master Page Gallery", "MicroFeed", "NintexFormXml",
    "Quick Deploy Items", "Relationships List", "Reusable Content",
    "Reporting Metadata", "Reporting Templates", "Search Config List",
    "Site Assets", "Preservation Hold Library", "Solution Gallery",
    "Style Library", "Suggested Content Browser Locations", "Theme Gallery",
    "TaxonomyHiddenList", "User Information List", "Web Part Gallery",
    "wfpub", "wfsvc", "Workflow History", "Workflow Tasks", "Pages",
}

ROLE_READ, ROLE_EDIT, ROLE_FULL = 1, 2, 3
PT_USER, PT_SEC_GROUP, PT_SP_GROUP = 1, 4, 8

# ---------------------------------------------------------------------------

def setup_logger() -> logging.Logger:
    log = logging.getLogger("sp_audit")
    log.setLevel(logging.INFO)
    if not log.handlers:
        fmt = logging.Formatter("%(asctime)s %(levelname)s %(message)s")
        sh = logging.StreamHandler(sys.stdout); sh.setFormatter(fmt)
        log.addHandler(sh)
        fh = logging.FileHandler("sp_audit.log", encoding="utf-8"); fh.setFormatter(fmt)
        log.addHandler(fh)
    return log


# ============================================================================
# CERT-BASED AUTH  (same flow as script #2)
# ============================================================================

class CertAuth:
    def __init__(self, cfg: Dict[str, Any], log: logging.Logger):
        self.cfg = cfg; self.log = log
        self._token: Optional[str] = None
        self._expires_at: float = 0.0

    def _assertion(self) -> str:
        cert = load_pem_x509_certificate(self._load_cert(), default_backend())
        key = load_pem_private_key(self._load_key(), password=None,
                                   backend=default_backend())
        now = int(time.time())
        header = {
            "alg": "RS256", "typ": "JWT",
            "x5t": base64.urlsafe_b64encode(
                cert.fingerprint(hashes.SHA1())
            ).decode().rstrip("="),
        }
        payload = {
            "aud": f"https://login.microsoftonline.com/{self.cfg['tenant_id']}/oauth2/v2.0/token",
            "exp": now + 300, "iss": self.cfg["client_id"],
            "jti": str(uuid.uuid4()), "nbf": now, "sub": self.cfg["client_id"],
        }
        eh = base64.urlsafe_b64encode(json.dumps(header).encode()).decode().rstrip("=")
        ep = base64.urlsafe_b64encode(json.dumps(payload).encode()).decode().rstrip("=")
        unsigned = f"{eh}.{ep}"
        sig = key.sign(unsigned.encode(), padding.PKCS1v15(), hashes.SHA256())
        return f"{unsigned}.{base64.urlsafe_b64encode(sig).decode().rstrip('=')}"

    def _load_cert(self) -> bytes:
        if self.cfg.get("certificate_pem"):
            return self.cfg["certificate_pem"].encode()
        with open(self.cfg["certificate_path"], "rb") as fh:
            return fh.read()

    def _load_key(self) -> bytes:
        if self.cfg.get("private_key_pem"):
            return self.cfg["private_key_pem"].encode()
        with open(self.cfg["private_key_path"], "rb") as fh:
            return fh.read()

    def token(self) -> str:
        if self._token and time.time() < self._expires_at - 60:
            return self._token
        assertion = self._assertion()
        url = f"https://login.microsoftonline.com/{self.cfg['tenant_id']}/oauth2/v2.0/token"
        data = {
            "client_id": self.cfg["client_id"],
            "client_assertion": assertion,
            "client_assertion_type":
                "urn:ietf:params:oauth:client-assertion-type:jwt-bearer",
            "scope": self.cfg["scope"], "grant_type": "client_credentials",
        }
        self.log.info("Acquiring SharePoint token (cert auth)...")
        r = requests.post(url, data=data, timeout=60)
        if r.status_code != 200:
            self.log.error("Token error %s: %s", r.status_code, r.text[:500])
            r.raise_for_status()
        tok = r.json()
        self._token = tok["access_token"]
        self._expires_at = time.time() + int(tok.get("expires_in", 3600))
        return self._token


# ============================================================================
# SHAREPOINT CLIENT
# ============================================================================

class SharePointClient:
    def __init__(self, auth: CertAuth, log: logging.Logger,
                 throttle: float = 0.15, timeout: int = 60):
        self.auth = auth; self.log = log
        self.throttle = throttle; self.timeout = timeout

    def _headers(self, digest: Optional[str] = None) -> Dict[str, str]:
        h = {
            "Authorization": f"Bearer {self.auth.token()}",
            "Accept": "application/json;odata=nometadata",
        }
        if digest:
            h["X-RequestDigest"] = digest
        return h

    def _wait(self):
        if self.throttle:
            time.sleep(self.throttle)

    def get(self, url: str) -> Dict[str, Any]:
        self._wait()
        r = requests.get(url, headers=self._headers(), timeout=self.timeout)
        if r.status_code >= 400:
            raise RuntimeError(f"GET {url} -> {r.status_code}: {r.text[:300]}")
        return r.json()

    def get_lists(self, site_url: str) -> List[Dict[str, Any]]:
        return self.get(f"{site_url.rstrip('/')}/_api/web/lists").get("value", [])

    def get_list_items(self, site_url: str, list_id: str,
                       next_link: Optional[str] = None) -> Dict[str, Any]:
        if next_link:
            return self.get(next_link)
        return self.get(
            f"{site_url.rstrip('/')}/_api/web/lists(guid'{list_id}')/items?$top=1000"
        )

    def get_item_file(self, site_url, list_id, item_id):
        return self.get(
            f"{site_url.rstrip('/')}/_api/web/lists(guid'{list_id}')/items({item_id})/file"
        )

    def get_item_folder(self, site_url, list_id, item_id):
        return self.get(
            f"{site_url.rstrip('/')}/_api/web/lists(guid'{list_id}')/items({item_id})/folder"
        )

    def has_unique_perms(self, site_url, list_id, item_id) -> bool:
        try:
            d = self.get(
                f"{site_url.rstrip('/')}/_api/web/lists(guid'{list_id}')/items({item_id})/HasUniqueRoleAssignments"
            )
            return bool(d.get("value"))
        except Exception as exc:
            self.log.warning("has_unique_perm(%s) failed: %s", item_id, exc)
            return False

    def get_sharing_information(self, site_url, list_id, item_id) -> Dict[str, Any]:
        return self.get(
            f"{site_url.rstrip('/')}/_api/web/lists(guid'{list_id}')"
            f"/items({item_id})/GetSharingInformation?$expand=permissionsInformation"
        )

    def get_group_members(self, site_url, group_id) -> List[Dict[str, Any]]:
        try:
            return self.get(
                f"{site_url.rstrip('/')}/_api/web/SiteGroups/GetById({group_id})/Users"
            ).get("value", [])
        except Exception as exc:
            self.log.warning("get_group_members(%s) failed: %s", group_id, exc)
            return []


# ============================================================================
# PERMISSION EVALUATION
# ============================================================================

def _upn_match(actual: Optional[str], target: str) -> bool:
    return bool(actual) and target.lower() in actual.lower()


def _apply_role(role: Optional[int], label: str,
                read_src: List[str], edit_src: List[str]) -> bool:
    """Returns True if this was a FullControl hit."""
    if role == ROLE_READ:
        read_src.append(label)
    elif role == ROLE_EDIT:
        edit_src.append(label)
    elif role == ROLE_FULL:
        edit_src.append(label)
        return True
    return False


def evaluate_permissions(
    perms_info: Dict[str, Any],
    sp: SharePointClient,
    site_url: str,
    target_upns: List[str],
    log: logging.Logger,
) -> Dict[str, Dict[str, Any]]:
    """
    Returns a dict keyed by target UPN:
      {
        upn: {
          "read_sources": [...],
          "edit_sources": [...],
          "full_control": bool,
          "sharing_links": [...]
        }
      }
    Only UPNs that actually have some access are returned.
    """
    results: Dict[str, Dict[str, Any]] = {
        u: {"read_sources": [], "edit_sources": [],
            "full_control": False, "sharing_links": []}
        for u in target_upns
    }
    pi = perms_info.get("permissionsInformation") or {}

    # ---- Direct principals + groups --------------------------------
    for pe in (pi.get("principals") or []):
        principal = pe.get("principal") or {}
        role = pe.get("role")
        ptype = principal.get("principalType")
        pname = principal.get("name") or principal.get("loginName") or ""

        if ptype == PT_USER:
            upn = principal.get("userPrincipalName") or principal.get("email") or ""
            for t in target_upns:
                if _upn_match(upn, t):
                    if _apply_role(role, f"Direct Permission: {pname}",
                                   results[t]["read_sources"],
                                   results[t]["edit_sources"]):
                        results[t]["full_control"] = True

        elif ptype in (PT_SEC_GROUP, PT_SP_GROUP):
            gid = principal.get("id")
            if not gid:
                continue
            members = sp.get_group_members(site_url, gid)
            for m in members:
                if m.get("PrincipalType") != PT_USER:
                    continue
                m_upn = m.get("UserPrincipalName") or m.get("Email") or ""
                m_name = m.get("Title") or m_upn
                for t in target_upns:
                    if _upn_match(m_upn, t):
                        if _apply_role(role,
                                       f"Group Membership ({pname}): {m_name}",
                                       results[t]["read_sources"],
                                       results[t]["edit_sources"]):
                            results[t]["full_control"] = True

    # ---- Sharing links ---------------------------------------------
    for link in (pi.get("links") or []):
        details = link.get("linkDetails") or {}
        link_url = details.get("Url")
        if not link_url:
            continue
        is_edit = bool(details.get("IsEditLink") or details.get("IsReviewLink"))
        link_type = "Edit" if is_edit else "Read"
        for t in target_upns:
            results[t]["sharing_links"].append(f"{link_url} ({link_type})")

        for member in (link.get("linkMembers") or []):
            m_upn = member.get("userPrincipalName") or member.get("email") or ""
            m_name = member.get("displayName") or m_upn
            for t in target_upns:
                if _upn_match(m_upn, t):
                    label = f"Sharing Link ({link_url}): {m_name}"
                    if is_edit:
                        results[t]["edit_sources"].append(label)
                    else:
                        results[t]["read_sources"].append(label)

    # Keep only UPNs with any access
    return {
        u: r for u, r in results.items()
        if r["read_sources"] or r["edit_sources"] or r["full_control"]
    }


# ============================================================================
# AUDIT
# ============================================================================

def audit_site(sp: SharePointClient, site_url: str,
               user_upns: List[str], excluded: set,
               log: logging.Logger) -> List[Dict[str, Any]]:
    """
    Returns ONE row per (file, user) — the "per-user" raw shape.
    The main loop later aggregates into one-row-per-file.
    """
    log.info("=" * 60); log.info("SITE: %s", site_url); log.info("=" * 60)
    rows: List[Dict[str, Any]] = []
    processed = 0

    try:
        lists = sp.get_lists(site_url)
    except Exception as exc:
        log.error("list libraries failed: %s", exc)
        return rows
    log.info("Found %d lists", len(lists))

    for lst in lists:
        if lst.get("BaseTemplate") != 101:
            continue
        title = lst.get("Title") or ""
        if title in excluded:
            log.info("Skipping excluded list: %s", title)
            continue

        log.info("Library: %s", title)
        list_id = lst.get("Id")
        next_link = None

        while True:
            try:
                resp = sp.get_list_items(site_url, list_id, next_link)
            except Exception as exc:
                log.error("items page failed %s: %s", title, exc); break
            items = resp.get("value", [])
            next_link = resp.get("odata.nextLink") or resp.get("@odata.nextLink")

            for item in items:
                processed += 1
                if processed % 100 == 0:
                    log.info("  %d items processed", processed)

                item_id = item.get("Id")
                fso = item.get("FileSystemObjectType")
                item_name = item_loc = item_size = None

                if fso == 0:
                    item_type = "File"
                    try:
                        fr = sp.get_item_file(site_url, list_id, item_id)
                        item_name, item_loc = fr.get("Name"), fr.get("ServerRelativeUrl")
                        item_size = fr.get("Length")
                    except Exception as exc:
                        log.warning("file detail failed %s: %s", item_id, exc); continue
                elif fso == 1:
                    item_type = "Folder"
                    try:
                        fr = sp.get_item_folder(site_url, list_id, item_id)
                        item_name, item_loc = fr.get("Name"), fr.get("ServerRelativeUrl")
                    except Exception as exc:
                        log.warning("folder detail failed %s: %s", item_id, exc); continue
                else:
                    item_type = "ListItem"; item_name = item.get("Title")

                unique_perms = sp.has_unique_perms(site_url, list_id, item_id)
                try:
                    perms_info = sp.get_sharing_information(site_url, list_id, item_id)
                except Exception as exc:
                    log.warning("perms info failed %s: %s", item_id, exc); continue

                per_user = evaluate_permissions(perms_info, sp, site_url, user_upns, log)
                for upn, r in per_user.items():
                    rows.append({
                        "SiteName":     site_url.rstrip("/").split("/")[-1],
                        "LibraryName":  title,
                        "ItemID":       item_id,
                        "UserUPN":      upn,
                        "ItemType":     item_type,
                        "Name":         item_name,
                        "Location":     item_loc,
                        "Size":         f"{round(item_size/1024,2)} KB" if item_size else "",
                        "Read":         "\n".join(r["read_sources"]),
                        "Edit":         "\n".join(r["edit_sources"]),
                        "FullControl":  "Yes" if r["full_control"] else "",
                        "UniquePerms":  "Yes" if unique_perms else "No",
                        "LastModified": item.get("Modified") or "",
                        "SharingLinks": "\n".join(r["sharing_links"]),
                    })
                    log.info("  MATCH %s -> %s %s (%s)", upn, item_type, item_name, title)
            if not next_link:
                break

    log.info("Site done: %d items processed, %d (file,user) rows", processed, len(rows))
    return rows


# ============================================================================
# AGGREGATION -> ONE ROW PER FILE
# ============================================================================

def aggregate_one_row_per_file(rows: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """
    Collapses the (file,user) rows so there's exactly one row per file.
    For each file we collect:
      - ReadUPNs       : comma-separated UPNs with read access
      - EditUPNs       : comma-separated UPNs with edit access
      - FullControlUPNs: comma-separated UPNs with full control
    UniquePerms / LastModified / Location etc. are taken from the first row
    (they are identical across users for the same file).
    """
    agg: Dict[tuple, Dict[str, Any]] = {}

    for r in rows:
        key = (r["SiteName"], r["LibraryName"], r["ItemID"], r["ItemType"])
        if key not in agg:
            agg[key] = {
                "SiteName":          r["SiteName"],
                "LibraryName":       r["LibraryName"],
                "ItemID":            r["ItemID"],
                "ItemType":          r["ItemType"],
                "Name":              r["Name"],
                "Location":          r["Location"],
                "Size":              r["Size"],
                "UniquePerms":       r["UniquePerms"],
                "LastModified":      r["LastModified"],
                "ReadUPNs":          set(),
                "EditUPNs":          set(),
                "FullControlUPNs":   set(),
                "SharingLinks":      set(),
            }
        a = agg[key]
        upn = r["UserUPN"]
        if r["Read"]:
            a["ReadUPNs"].add(upn)
        if r["Edit"]:
            a["EditUPNs"].add(upn)
        if r["FullControl"] == "Yes":
            a["FullControlUPNs"].add(upn)
        if r["SharingLinks"]:
            for ln in r["SharingLinks"].splitlines():
                if ln.strip():
                    a["SharingLinks"].add(ln.strip())

    out: List[Dict[str, Any]] = []
    for a in agg.values():
        out.append({
            "SiteName":          a["SiteName"],
            "LibraryName":       a["LibraryName"],
            "ItemID":            a["ItemID"],
            "ItemType":          a["ItemType"],
            "Name":              a["Name"],
            "Location":          a["Location"],
            "Size":              a["Size"],
            "UniquePerms":       a["UniquePerms"],
            "LastModified":      a["LastModified"],
            "ReadUPNs":          ", ".join(sorted(a["ReadUPNs"])),
            "EditUPNs":          ", ".join(sorted(a["EditUPNs"])),
            "FullControlUPNs":   ", ".join(sorted(a["FullControlUPNs"])),
            "SharingLinks":      "\n".join(sorted(a["SharingLinks"])),
        })
    return out


# ============================================================================
# CSV EXPORT
# ============================================================================

PER_USER_FIELDS = [
    "SiteName", "LibraryName", "ItemID", "UserUPN", "ItemType",
    "Name", "Location", "Size", "Read", "Edit", "FullControl",
    "UniquePerms", "LastModified", "SharingLinks",
]

PER_FILE_FIELDS = [
    "SiteName", "LibraryName", "ItemID", "ItemType", "Name", "Location",
    "Size", "UniquePerms", "LastModified",
    "ReadUPNs", "EditUPNs", "FullControlUPNs", "SharingLinks",
]


def _ts() -> str:
    return datetime.now(timezone.utc).strftime("%Y%m%d-%H%M%S")


def export_per_user(rows: List[Dict[str, Any]], site_name: str) -> Path:
    out = Path(f"{site_name}-UserAccessReport_PerUser_{_ts()}.csv")
    with open(out, "w", encoding="utf-8", newline="") as fh:
        w = csv.DictWriter(fh, fieldnames=PER_USER_FIELDS, extrasaction="ignore")
        w.writeheader(); w.writerows(rows)
    return out


def export_per_file(rows: List[Dict[str, Any]], site_name: str) -> Path:
    out = Path(f"{site_name}-UserAccessReport_{_ts()}.csv")
    with open(out, "w", encoding="utf-8", newline="") as fh:
        w = csv.DictWriter(fh, fieldnames=PER_FILE_FIELDS, extrasaction="ignore")
        w.writeheader(); w.writerows(rows)
    return out


# ============================================================================
# ENTRYPOINT
# ============================================================================

def main() -> int:
    ap = argparse.ArgumentParser(description="SharePoint access audit")
    ap.add_argument("--config", help="JSON config file")
    ap.add_argument("--sites", nargs="+")
    ap.add_argument("--users", nargs="+")
    args = ap.parse_args()

    cfg = dict(CONFIG)
    if args.config and os.path.exists(args.config):
        with open(args.config, encoding="utf-8") as fh:
            cfg.update(json.load(fh))

    log = setup_logger()
    sites = args.sites or SITE_URLS
    users = args.users or USER_UPNS

    sp = SharePointClient(CertAuth(cfg, log), log)

    for site in sites:
        try:
            per_user_rows = audit_site(sp, site, users, EXCLUDED_LISTS, log)
        except Exception as exc:
            log.exception("Site %s failed: %s", site, exc); continue

        if not per_user_rows:
            log.warning("No matching permissions for users in %s", site)
            continue

        site_name = site.rstrip("/").split("/")[-1]

        # Report 1: one row per file (new)
        per_file_rows = aggregate_one_row_per_file(per_user_rows)
        f1 = export_per_file(per_file_rows, site_name)
        log.info("Per-file report: %s (%d rows)", f1, len(per_file_rows))

        # Report 2: legacy per-(file,user) rows
        f2 = export_per_user(per_user_rows, site_name)
        log.info("Per-user report: %s (%d rows)", f2, len(per_user_rows))

    log.info("Done.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
