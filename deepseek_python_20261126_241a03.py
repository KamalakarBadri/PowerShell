#!/usr/bin/env python3
"""
SharePoint Site Access Auditor (Python port of the PowerShell script).

Audits every document library across a list of sites, finds items
that a target set of users can read / edit / fully control (directly,
via groups, or via sharing links), and writes one CSV per site.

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
import msal  # pip install msal
from cryptography.hazmat.backends import default_backend
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import padding
from cryptography.hazmat.primitives.serialization import load_pem_private_key
from cryptography.x509 import load_pem_x509_certificate


# ============================================================================
# CONFIG
# ============================================================================

CONFIG = {
    "tenant_id":     "0e439a1f-a497-462b-9e6b-4e582e203607",
    "client_id":     "73efa35d-6188-42d4-b258-838a977eb149",
    # Path to PEM cert + private key (or use certificate_thumbprint + cert in
    # the current user's cert store via msal's built-in integration).
    "certificate_path": "certificate.pem",
    "private_key_path": "private_key.pem",
    # Optional: pass PEM contents via env vars for CI
    "certificate_pem": os.environ.get("SP_CERT_PEM"),
    "private_key_pem": os.environ.get("SP_KEY_PEM"),
    "authority":     "https://login.microsoftonline.com/{tenant_id}",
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

# RoleTypeKind enum (SP.RoleType)
ROLE_READ, ROLE_EDIT, ROLE_FULL = 1, 2, 3

# PrincipalType enum
PT_USER, PT_SEC_GROUP, PT_SP_GROUP = 1, 4, 8

# ---------------------------------------------------------------------------
# Logging
# ---------------------------------------------------------------------------

def setup_logger() -> logging.Logger:
    log = logging.getLogger("sp_audit")
    log.setLevel(logging.INFO)
    if not log.handlers:
        fmt = logging.Formatter("%(asctime)s %(levelname)s %(message)s")
        sh = logging.StreamHandler(sys.stdout)
        sh.setFormatter(fmt)
        log.addHandler(sh)
        fh = logging.FileHandler("sp_audit.log", encoding="utf-8")
        fh.setFormatter(fmt)
        log.addHandler(fh)
    return log


# ============================================================================
# CERTIFICATE-BASED AUTH (mirrors script #2)
# ============================================================================

class CertAuth:
    """
    Builds a client assertion from a PEM cert + key (identical to the
    `_assertion` method in the PUID repair script). Returns the same
    things: a bearer token acquired via MSAL or via a manual POST.
    """

    def __init__(self, cfg: Dict[str, Any], log: logging.Logger):
        self.cfg = cfg
        self.log = log
        self._token: Optional[str] = None
        self._expires_at: float = 0.0

    # ---- JWT assertion -----------------------------------------------------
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
            "exp": now + 300,
            "iss": self.cfg["client_id"],
            "jti": str(uuid.uuid4()),
            "nbf": now,
            "sub": self.cfg["client_id"],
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

    # ---- Token acquisition -------------------------------------------------
    def token(self) -> str:
        # cache for ~50 min
        if self._token and time.time() < self._expires_at - 60:
            return self._token

        assertion = self._assertion()
        url = f"https://login.microsoftonline.com/{self.cfg['tenant_id']}/oauth2/v2.0/token"
        data = {
            "client_id": self.cfg["client_id"],
            "client_assertion": assertion,
            "client_assertion_type":
                "urn:ietf:params:oauth:client-assertion-type:jwt-bearer",
            "scope": self.cfg["scope"],
            "grant_type": "client_credentials",
        }
        self.log.info("Acquiring Graph/SharePoint token (certificate auth)...")
        r = requests.post(url, data=data, timeout=60)
        if r.status_code != 200:
            self.log.error("Token error %s: %s", r.status_code, r.text[:500])
            r.raise_for_status()
        tok = r.json()
        self._token = tok["access_token"]
        self._expires_at = time.time() + int(tok.get("expires_in", 3600))
        self.log.info("Token acquired, expires in %ss", tok.get("expires_in"))
        return self._token


# ============================================================================
# SHAREPOINT CLIENT
# ============================================================================

class SharePointClient:
    """
    Thin wrapper over the SharePoint REST API. Auth token comes from the
    certificate-based CertAuth above (same flow as script #2).
    """

    def __init__(self, auth: CertAuth, log: logging.Logger,
                 throttle: float = 0.15, timeout: int = 60):
        self.auth = auth
        self.log = log
        self.throttle = throttle
        self.timeout = timeout

    # ---- HTTP helpers ------------------------------------------------------
    def _headers(self, site_url: str, digest: Optional[str] = None) -> Dict[str, str]:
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

    def get(self, url: str, **kw) -> Dict[str, Any]:
        self._wait()
        r = requests.get(url, headers=self._headers(url), timeout=self.timeout, **kw)
        if r.status_code >= 400:
            raise RuntimeError(f"GET {url} -> {r.status_code}: {r.text[:300]}")
        return r.json()

    # ---- High-level endpoints used by the script --------------------------
    def get_lists(self, site_url: str) -> List[Dict[str, Any]]:
        data = self.get(f"{site_url.rstrip('/')}/_api/web/lists")
        return data.get("value", [])

    def get_list_items(self, site_url: str, list_id: str,
                       next_link: Optional[str] = None) -> Dict[str, Any]:
        if next_link:
            return self.get(next_link)
        url = f"{site_url.rstrip('/')}/_api/web/lists(guid'{list_id}')/items?$top=1000"
        return self.get(url)

    def get_item_file(self, site_url: str, list_id: str, item_id: int) -> Dict[str, Any]:
        url = f"{site_url.rstrip('/')}/_api/web/lists(guid'{list_id}')/items({item_id})/file"
        return self.get(url)

    def get_item_folder(self, site_url: str, list_id: str, item_id: int) -> Dict[str, Any]:
        url = f"{site_url.rstrip('/')}/_api/web/lists(guid'{list_id}')/items({item_id})/folder"
        return self.get(url)

    def has_unique_perms(self, site_url: str, list_id: str, item_id: int) -> bool:
        try:
            data = self.get(
                f"{site_url.rstrip('/')}/_api/web/lists(guid'{list_id}')/items({item_id})/HasUniqueRoleAssignments"
            )
            return bool(data.get("value"))
        except Exception as exc:
            self.log.warning("has_unique_perm check failed (%s): %s", item_id, exc)
            return False

    def get_sharing_information(self, site_url: str, list_id: str,
                                item_id: int) -> Dict[str, Any]:
        url = (
            f"{site_url.rstrip('/')}/_api/web/lists(guid'{list_id}')"
            f"/items({item_id})/GetSharingInformation?$expand=permissionsInformation"
        )
        return self.get(url)

    def get_group_members(self, site_url: str, group_id: int) -> List[Dict[str, Any]]:
        url = f"{site_url.rstrip('/')}/_api/web/SiteGroups/GetById({group_id})/Users"
        try:
            return self.get(url).get("value", [])
        except Exception as exc:
            self.log.warning("get_group_members(%s) failed: %s", group_id, exc)
            return []


# ============================================================================
# AUDIT LOGIC (mirrors the PowerShell foreach loop)
# ============================================================================

def _upn_match(actual: Optional[str], target: str) -> bool:
    if not actual:
        return False
    return target.lower() in actual.lower()


def evaluate_permissions(
    perms_info: Dict[str, Any],
    sp: SharePointClient,
    site_url: str,
    target_upn: str,
    log: logging.Logger,
) -> Dict[str, Any]:
    """
    Returns a dict:
      { read_sources, edit_sources, full_control,
        unique_perms (filled by caller), sharing_links }
    """
    read_sources: List[str] = []
    edit_sources: List[str] = []
    full_control = False
    sharing_links: List[str] = []

    pi = perms_info.get("permissionsInformation") or {}

    # --- Direct principals (users + groups) ---
    for pe in (pi.get("principals") or []):
        principal = pe.get("principal") or {}
        role = pe.get("role")
        ptype = principal.get("principalType")
        pname = principal.get("name") or principal.get("loginName") or ""

        # User direct
        if ptype == PT_USER:
            upn = principal.get("userPrincipalName") or principal.get("email")
            if _upn_match(upn, target_upn):
                _apply_role(role, f"Direct Permission: {pname}",
                            read_sources, edit_sources)
                if role == ROLE_FULL:
                    full_control = True

        # SharePoint / Security group -> expand members
        elif ptype in (PT_SEC_GROUP, PT_SP_GROUP):
            gid = principal.get("id")
            if not gid:
                continue
            members = sp.get_group_members(site_url, gid)
            log.debug("      group %s -> %d members", pname, len(members))
            for m in members:
                if m.get("PrincipalType") != PT_USER:
                    continue
                m_upn = m.get("UserPrincipalName") or m.get("Email")
                m_name = m.get("Title") or m_upn
                if _upn_match(m_upn, target_upn):
                    _apply_role(role, f"Group Membership ({pname}): {m_name}",
                                read_sources, edit_sources)
                    if role == ROLE_FULL:
                        full_control = True

    # --- Sharing links ---
    for link in (pi.get("links") or []):
        details = link.get("linkDetails") or {}
        link_url = details.get("Url")
        if not link_url:
            continue
        is_edit = details.get("IsEditLink") or details.get("IsReviewLink")
        link_type = "Edit" if is_edit else "Read"
        sharing_links.append(f"{link_url} ({link_type} access)")

        for member in (link.get("linkMembers") or []):
            m_upn = member.get("userPrincipalName") or member.get("email")
            m_name = member.get("displayName") or m_upn
            if _upn_match(m_upn, target_upn):
                if is_edit:
                    edit_sources.append(f"Sharing Link ({link_url}): {m_name}")
                else:
                    read_sources.append(f"Sharing Link ({link_url}): {m_name}")

    return {
        "read_sources": read_sources,
        "edit_sources": edit_sources,
        "full_control": full_control,
        "sharing_links": sharing_links,
    }


def _apply_role(role: Optional[int], label: str,
                read_sources: List[str], edit_sources: List[str]) -> None:
    if role == ROLE_READ:
        read_sources.append(label)
    elif role == ROLE_EDIT:
        edit_sources.append(label)
    elif role == ROLE_FULL:
        edit_sources.append(label)  # full control implies edit source too


def audit_site(
    sp: SharePointClient,
    site_url: str,
    user_upns: List[str],
    excluded_lists: set,
    log: logging.Logger,
) -> List[Dict[str, Any]]:
    log.info("=" * 60)
    log.info("SITE: %s", site_url)
    log.info("=" * 60)

    report: List[Dict[str, Any]] = []
    processed = 0
    hits = 0

    try:
        lists = sp.get_lists(site_url)
    except Exception as exc:
        log.error("Failed to list libraries: %s", exc)
        return report

    log.info("Found %d lists", len(lists))

    for lst in lists:
        if lst.get("BaseTemplate") != 101:
            continue
        title = lst.get("Title") or ""
        if title in excluded_lists:
            log.info("Skipping excluded list: %s", title)
            continue

        log.info("Processing library: %s", title)
        list_id = lst.get("Id")
        next_link = None

        while True:
            try:
                resp = sp.get_list_items(site_url, list_id, next_link)
            except Exception as exc:
                log.error("Items page failed for %s: %s", title, exc)
                break

            items = resp.get("value", [])
            next_link = resp.get("odata.nextLink") or resp.get("@odata.nextLink")

            for item in items:
                processed += 1
                if processed % 100 == 0:
                    log.info("  %d items processed (%d with matches)", processed, hits)

                # Resolve item name / location / size
                item_id = item.get("Id")
                fso = item.get("FileSystemObjectType")
                item_name, item_loc, item_size = None, None, None
                if fso == 0:
                    item_type = "File"
                    try:
                        fr = sp.get_item_file(site_url, list_id, item_id)
                        item_name = fr.get("Name")
                        item_loc = fr.get("ServerRelativeUrl")
                        item_size = fr.get("Length")
                    except Exception as exc:
                        log.warning("File detail failed for %s: %s", item_id, exc)
                        continue
                elif fso == 1:
                    item_type = "Folder"
                    try:
                        fr = sp.get_item_folder(site_url, list_id, item_id)
                        item_name = fr.get("Name")
                        item_loc = fr.get("ServerRelativeUrl")
                    except Exception as exc:
                        log.warning("Folder detail failed for %s: %s", item_id, exc)
                        continue
                else:
                    item_type = "ListItem"
                    item_name = item.get("Title")

                # Unique perms
                unique_perms = sp.has_unique_perms(site_url, list_id, item_id)

                # Sharing info
                try:
                    perms_info = sp.get_sharing_information(site_url, list_id, item_id)
                except Exception as exc:
                    log.warning("Perms info failed for item %s: %s", item_id, exc)
                    continue

                for upn in user_upns:
                    res = evaluate_permissions(perms_info, sp, site_url, upn, log)
                    if not (res["read_sources"] or res["edit_sources"] or res["full_control"]):
                        continue

                    hits += 1
                    report.append({
                        "SiteName":     site_url.rstrip("/").split("/")[-1],
                        "LibraryName":  title,
                        "ItemID":       item_id,
                        "UserUPN":      upn,
                        "ItemType":     item_type,
                        "Name":         item_name,
                        "Location":     item_loc,
                        "Size": (
                            f"{round(item_size / 1024, 2)} KB"
                            if item_size else ""
                        ),
                        "Read":         "\n".join(res["read_sources"]),
                        "Edit":         "\n".join(res["edit_sources"]),
                        "FullControl":  "Yes" if res["full_control"] else "",
                        "UniquePerms":  "Yes" if unique_perms else "No",
                        "LastModified": item.get("Modified") or "",
                        "SharingLinks": "\n".join(res["sharing_links"]),
                    })
                    log.info("  MATCH %s -> %s %s (%s)", upn, item_type, item_name, title)

            if not next_link:
                break

    log.info("Site done: %d items processed, %d matches", processed, hits)
    return report


# ============================================================================
# CSV EXPORT
# ============================================================================

def export_report(rows: List[Dict[str, Any]], site_name: str) -> Path:
    ts = datetime.now(timezone.utc).strftime("%Y%m%d-%H%M%S")
    out = Path(f"{site_name}-UserAccessReport_{ts}.csv")
    fields = [
        "SiteName", "LibraryName", "ItemID", "UserUPN", "ItemType",
        "Name", "Location", "Size", "Read", "Edit", "FullControl",
        "UniquePerms", "LastModified", "SharingLinks",
    ]
    with open(out, "w", encoding="utf-8", newline="") as fh:
        w = csv.DictWriter(fh, fieldnames=fields, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)
    return out


# ============================================================================
# ENTRYPOINT
# ============================================================================

def main() -> int:
    parser = argparse.ArgumentParser(description="SharePoint access audit")
    parser.add_argument("--config", help="Path to JSON config (optional)")
    parser.add_argument("--sites", nargs="+", help="Override site URLs")
    parser.add_argument("--users", nargs="+", help="Override user UPNs")
    args = parser.parse_args()

    cfg = dict(CONFIG)
    if args.config and os.path.exists(args.config):
        with open(args.config, encoding="utf-8") as fh:
            cfg.update(json.load(fh))

    log = setup_logger()
    sites = args.sites or SITE_URLS
    users = args.users or USER_UPNS

    auth = CertAuth(cfg, log)
    sp = SharePointClient(auth, log)

    for site in sites:
        try:
            rows = audit_site(sp, site, users, EXCLUDED_LISTS, log)
        except Exception as exc:
            log.exception("Site %s failed: %s", site, exc)
            continue

        if rows:
            fname = export_report(rows, site.rstrip("/").split("/")[-1])
            log.info("Report generated: %s (%d rows)", fname, len(rows))
        else:
            log.warning("No matching permissions for users in %s", site)

    log.info("Done.")
    return 0


if __name__ == "__main__":
    sys.exit(main())