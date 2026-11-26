#!/usr/bin/env python3
"""
SharePoint Site Access Auditor (Python port of the PowerShell script).

Audits every document library across a list of sites, finds items that a
target set of users can read / edit / fully control (directly, via groups,
or via sharing links), and writes TWO CSVs per site:

  1. {site}-UserAccessReport_{ts}.csv          -> ONE ROW PER FILE
     (ReadUPNs / EditUPNs / FullControlUPNs comma-separated)

  2. {site}-UserAccessReport_PerUser_{ts}.csv  -> one row per (file, user)
     (legacy format matching the original PowerShell output)

Auth: certificate-based, identical to the OneDrive PUID repair script.
      Token auto-refreshes ~5 min before the ~60-min expiry.
      Thread-safe: many workers share one token.

Parallelism: sites in parallel, libraries within a site in parallel.
Throttling:  per-thread delay + jitter, Retry-After honoured on 429/503/504.
Progress:    live on-screen (TTY) + periodic log lines (non-TTY).
"""

import argparse
import base64
import csv
import json
import logging
import os
import random
import sys
import threading
import time
import uuid
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import requests
from cryptography.hazmat.backends import default_backend
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.asymmetric import padding
from cryptography.hazmat.primitives.serialization import load_pem_private_key
from cryptography.x509 import load_pem_x509_certificate


# ============================================================================
# CONFIG
# ============================================================================

CONFIG: Dict[str, Any] = {
    "tenant_id":        "0e439a1f-a497-462b-9e6b-4e582e203607",
    "client_id":        "73efa35d-6188-42d4-b258-838a977eb149",
    "certificate_path": "certificate.pem",
    "private_key_path": "private_key.pem",
    "scope":            "https://geekbyteonline.sharepoint.com/.default",

    # Performance / throttling
    "site_workers":     4,
    "library_workers":  4,
    "api_delay":        0.05,
    "api_jitter":       0.05,
    "request_timeout":  60,
    "max_retries":      4,
    "retry_backoff":    2.0,

    # Token refresh margin (seconds before actual expiry)
    "token_refresh_skew": 300,

    # Progress display
    "progress_refresh_seconds": 1.0,
    "progress_force_tty":       False,  # set True to force live line in CI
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

# SP.RoleTypeKind
ROLE_READ, ROLE_EDIT, ROLE_FULL = 1, 2, 3

# SP.PrincipalType
PT_USER, PT_SEC_GROUP, PT_SP_GROUP = 1, 4, 8


# ============================================================================
# LOGGING
# ============================================================================

def setup_logger() -> logging.Logger:
    log = logging.getLogger("sp_audit")
    log.setLevel(logging.INFO)
    if not log.handlers:
        fmt = logging.Formatter(
            "%(asctime)s [%(threadName)s] %(levelname)s %(message)s"
        )
        sh = logging.StreamHandler(sys.stdout)
        sh.setFormatter(fmt)
        log.addHandler(sh)
        fh = logging.FileHandler("sp_audit.log", encoding="utf-8")
        fh.setFormatter(fmt)
        log.addHandler(fh)
    return log


# ============================================================================
# PROGRESS TRACKER
# ============================================================================

class ProgressTracker:
    """
    Thread-safe progress counters + live on-screen refresh.

    Counters:
      sites_total / sites_done
      libs_total  / libs_done
      items_total / items_done
      matches

    On a TTY (or progress_force_tty=True) it rewrites a single line using \\r.
    Otherwise it emits a normal log line every `interval` seconds.
    """

    def __init__(self, log: logging.Logger, interval: float = 1.0,
                 force_tty: bool = False):
        self.log = log
        self.interval = max(0.2, float(interval))
        self._lock = threading.Lock()
        self._last_render = 0.0
        self._start = time.time()

        # counters
        self.sites_total = 0
        self.sites_done = 0
        self.libs_total = 0
        self.libs_done = 0
        self.items_total = 0
        self.items_done = 0
        self.matches = 0

        # per-site "current library" hint
        self.current_lib: Dict[str, str] = {}

        self._tty = force_tty or sys.stdout.isatty()
        self._stop = threading.Event()
        self._thread: Optional[threading.Thread] = None

    # ---- counters ---------------------------------------------------------
    def set_sites(self, n: int) -> None:
        with self._lock:
            self.sites_total = n

    def set_libs(self, n: int) -> None:
        with self._lock:
            self.libs_total += n

    def add_items(self, n: int) -> None:
        with self._lock:
            self.items_total += n

    def site_started(self, site_name: str, libs: int) -> None:
        with self._lock:
            self.libs_total += libs
            self.current_lib[site_name] = ""
        self._render(force=True)

    def lib_started(self, site_name: str, title: str) -> None:
        with self._lock:
            self.current_lib[site_name] = title
        self._render(force=True)

    def item_done(self, matched: bool = False) -> None:
        with self._lock:
            self.items_done += 1
            if matched:
                self.matches += 1
        self._render(force=False)

    def lib_done(self) -> None:
        with self._lock:
            self.libs_done += 1
        self._render(force=True)

    def site_done(self) -> None:
        with self._lock:
            self.sites_done += 1
        self._render(force=True)

    # ---- background refresher --------------------------------------------
    def start(self) -> None:
        if self._thread is not None:
            return

        def _loop():
            while not self._stop.wait(self.interval):
                self._render(force=False)

        self._thread = threading.Thread(
            target=_loop, name="progress", daemon=True
        )
        self._thread.start()

    def stop(self) -> None:
        self._stop.set()
        if self._thread is not None:
            self._thread.join(timeout=2)
        # final render
        self._render(force=True)
        if self._tty:
            sys.stdout.write("\n")
            sys.stdout.flush()

    # ---- rendering --------------------------------------------------------
    def _bar(self, done: int, total: int, width: int = 20) -> str:
        if total <= 0:
            return "[" + ("-" * width) + "]"
        filled = int(width * done / total)
        filled = max(0, min(width, filled))
        return "[" + ("#" * filled) + ("-" * (width - filled)) + "]"

    def _fmt_elapsed(self) -> str:
        s = int(time.time() - self._start)
        h, rem = divmod(s, 3600)
        m, sec = divmod(rem, 60)
        if h:
            return f"{h}h{m:02d}m{sec:02d}s"
        if m:
            return f"{m}m{sec:02d}s"
        return f"{sec}s"

    def _line(self) -> str:
        with self._lock:
            st, sd = self.sites_total, self.sites_done
            lt, ld = self.libs_total, self.libs_done
            it, idn = self.items_total, self.items_done
            m = self.matches
            cur = next(
                (v for v in self.current_lib.values() if v), ""
            )

        return (
            f"PROGRESS | Sites {sd}/{st} {self._bar(sd, st, 10)} | "
            f"Libs {ld}/{lt} {self._bar(ld, lt, 10)} | "
            f"Items {idn}/{it} {self._bar(idn, it, 12)} | "
            f"Left {max(0, it - idn)} | Matches {m} | "
            f"Elapsed {self._fmt_elapsed()}"
            + (f" | {cur}" if cur else "")
        )

    def _render(self, force: bool) -> None:
        now = time.time()
        with self._lock:
            if not force and (now - self._last_render) < self.interval:
                return
            self._last_render = now

        line = self._line()
        if self._tty:
            # carriage-return live update, pad to erase leftovers
            try:
                cols = os.get_terminal_size().columns
            except OSError:
                cols = 120
            print("\r" + line[:max(0, cols - 1)].ljust(max(0, cols - 1)),
                  end="", flush=True)
        else:
            # periodic plain log line (no \\r in files/CI)
            self.log.info(line)


# ============================================================================
# SMALL UTILS
# ============================================================================

def _fmt_size(raw: Any) -> str:
    """Format a SharePoint Length value into 'N.NN KB' (defensive)."""
    if raw is None or raw == "":
        return ""
    try:
        n = int(raw)
    except (TypeError, ValueError):
        return ""
    if n <= 0:
        return ""
    return f"{round(n / 1024, 2)} KB"


def _upn_match(actual: Optional[str], target: str) -> bool:
    return bool(actual) and target.lower() in actual.lower()


def _apply_role(role: Optional[int], label: str,
                read_src: List[str], edit_src: List[str]) -> bool:
    if role == ROLE_READ:
        read_src.append(label)
    elif role == ROLE_EDIT:
        edit_src.append(label)
    elif role == ROLE_FULL:
        edit_src.append(label)
        return True
    return False


# ============================================================================
# CERT-BASED AUTH
# ============================================================================

class CertAuth:
    def __init__(self, cfg: Dict[str, Any], log: logging.Logger):
        self.cfg = cfg
        self.log = log
        self.refresh_skew = int(cfg.get("token_refresh_skew", 300))
        self._token: Optional[str] = None
        self._expires_at: float = 0.0
        self._lock = threading.Lock()

    def _assertion(self) -> str:
        with open(self.cfg["certificate_path"], "rb") as f:
            cert = load_pem_x509_certificate(f.read(), default_backend())
        with open(self.cfg["private_key_path"], "rb") as f:
            key = load_pem_private_key(
                f.read(), password=None, backend=default_backend()
            )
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

    def token(self, force_refresh: bool = False) -> str:
        with self._lock:
            now = time.time()
            fresh = (
                not force_refresh
                and self._token is not None
                and now < (self._expires_at - self.refresh_skew)
            )
            if fresh:
                return self._token  # type: ignore[return-value]
            if self._token:
                self.log.info("Refreshing token (old expires in %ds)",
                              max(0, int(self._expires_at - now)))
            else:
                self.log.info("Acquiring token (certificate auth)...")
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
            r = requests.post(url, data=data, timeout=60)
            if r.status_code != 200:
                self.log.error("Token error %s: %s", r.status_code, r.text[:500])
                r.raise_for_status()
            tok = r.json()
            self._token = tok["access_token"]
            self._expires_at = time.time() + int(tok.get("expires_in", 3600))
            self.log.info("Token acquired (valid %ss)",
                          tok.get("expires_in", 3600))
            return self._token  # type: ignore[return-value]


# ============================================================================
# SHAREPOINT CLIENT
# ============================================================================

class SharePointClient:
    def __init__(self, auth: CertAuth, cfg: Dict[str, Any], log: logging.Logger):
        self.auth = auth
        self.cfg = cfg
        self.log = log
        self.delay = float(cfg.get("api_delay", 0.05))
        self.jitter = float(cfg.get("api_jitter", 0.05))
        self.timeout = int(cfg.get("request_timeout", 60))
        self.retries = int(cfg.get("max_retries", 4))
        self.backoff = float(cfg.get("retry_backoff", 2.0))

    def _sleep_between_calls(self) -> None:
        if self.delay > 0 or self.jitter > 0:
            time.sleep(self.delay + random.random() * self.jitter)

    def _headers(self) -> Dict[str, str]:
        return {
            "Authorization": f"Bearer {self.auth.token()}",
            "Accept": "application/json;odata=nometadata",
        }

    def get(self, url: str) -> Dict[str, Any]:
        self._sleep_between_calls()
        last_exc: Optional[Exception] = None
        for attempt in range(1, self.retries + 1):
            try:
                r = requests.get(url, headers=self._headers(), timeout=self.timeout)

                if r.status_code == 401 and attempt < self.retries:
                    self.log.warning("401 on attempt %d, forcing token refresh",
                                     attempt)
                    self.auth.token(force_refresh=True)
                    time.sleep(1)
                    continue

                if r.status_code in (429, 503, 504):
                    ra = r.headers.get("Retry-After")
                    try:
                        sleep_s = float(ra) if ra else (
                            self.backoff ** attempt + random.random()
                        )
                    except ValueError:
                        sleep_s = self.backoff ** attempt + random.random()
                    self.log.warning(
                        "HTTP %s on %s; retry in %.1fs (attempt %d/%d)",
                        r.status_code, url[:90], sleep_s, attempt, self.retries,
                    )
                    time.sleep(sleep_s)
                    continue

                if r.status_code >= 400:
                    raise RuntimeError(
                        f"GET {url} -> {r.status_code}: {r.text[:300]}"
                    )
                return r.json()

            except requests.RequestException as exc:
                last_exc = exc
                sleep_s = self.backoff ** attempt + random.random()
                self.log.warning(
                    "Request error %s; retry in %.1fs (attempt %d/%d)",
                    exc, sleep_s, attempt, self.retries,
                )
                time.sleep(sleep_s)

        raise RuntimeError(
            f"GET {url} failed after {self.retries} attempts: {last_exc}"
        )

    def get_lists(self, site_url: str) -> List[Dict[str, Any]]:
        return self.get(f"{site_url.rstrip('/')}/_api/web/lists").get("value", [])

    def get_list_items(self, site_url: str, list_id: str,
                       next_link: Optional[str] = None) -> Dict[str, Any]:
        if next_link:
            return self.get(next_link)
        return self.get(
            f"{site_url.rstrip('/')}/_api/web/lists(guid'{list_id}')/items?$top=1000"
        )

    def get_list_item_count(self, site_url: str, list_id: str) -> int:
        try:
            d = self.get(
                f"{site_url.rstrip('/')}/_api/web/lists(guid'{list_id}')"
                f"/ItemCount"
            )
            v = d.get("value")
            return int(v) if v is not None else 0
        except Exception as exc:
            self.log.warning("itemcount(%s): %s", list_id, exc)
            return 0

    def get_item_file(self, site_url: str, list_id: str, item_id: int) -> Dict[str, Any]:
        return self.get(
            f"{site_url.rstrip('/')}/_api/web/lists(guid'{list_id}')"
            f"/items({item_id})/file"
        )

    def get_item_folder(self, site_url: str, list_id: str, item_id: int) -> Dict[str, Any]:
        return self.get(
            f"{site_url.rstrip('/')}/_api/web/lists(guid'{list_id}')"
            f"/items({item_id})/folder"
        )

    def has_unique_perms(self, site_url: str, list_id: str, item_id: int) -> bool:
        try:
            d = self.get(
                f"{site_url.rstrip('/')}/_api/web/lists(guid'{list_id}')"
                f"/items({item_id})/HasUniqueRoleAssignments"
            )
            return bool(d.get("value"))
        except Exception as exc:
            self.log.warning("has_unique_perm(item=%s): %s", item_id, exc)
            return False

    def get_sharing_information(self, site_url: str, list_id: str,
                                item_id: int) -> Dict[str, Any]:
        return self.get(
            f"{site_url.rstrip('/')}/_api/web/lists(guid'{list_id}')"
            f"/items({item_id})/GetSharingInformation"
            f"?$expand=permissionsInformation"
        )

    def get_group_members(self, site_url: str, group_id: int) -> List[Dict[str, Any]]:
        try:
            return self.get(
                f"{site_url.rstrip('/')}/_api/web/SiteGroups/GetById({group_id})/Users"
            ).get("value", [])
        except Exception as exc:
            self.log.warning("group members(%s): %s", group_id, exc)
            return []


# ============================================================================
# PERMISSION EVALUATION
# ============================================================================

def evaluate_permissions(perms_info: Dict[str, Any], sp: SharePointClient,
                         site_url: str, target_upns: List[str],
                         log: logging.Logger) -> Dict[str, Dict[str, Any]]:
    results: Dict[str, Dict[str, Any]] = {
        u: {"read_sources": [], "edit_sources": [],
            "full_control": False, "sharing_links": []}
        for u in target_upns
    }
    pi = perms_info.get("permissionsInformation") or {}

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
            for m in sp.get_group_members(site_url, gid):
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

    return {u: r for u, r in results.items()
            if r["read_sources"] or r["edit_sources"] or r["full_control"]}


# ============================================================================
# AUDIT — one library worker
# ============================================================================

def _process_library(sp: SharePointClient, site_url: str,
                     lst: Dict[str, Any], user_upns: List[str],
                     site_name: str, progress: ProgressTracker,
                     log: logging.Logger) -> List[Dict[str, Any]]:
    rows: List[Dict[str, Any]] = []
    title = lst.get("Title") or ""
    list_id = lst.get("Id")
    next_link: Optional[str] = None

    progress.lib_started(site_name, title)

    while True:
        try:
            resp = sp.get_list_items(site_url, list_id, next_link)
        except Exception as exc:
            log.error("[%s/%s] items page failed: %s", site_name, title, exc)
            break

        items = resp.get("value", [])
        next_link = resp.get("odata.nextLink") or resp.get("@odata.nextLink")

        for item in items:
            item_id = item.get("Id")
            fso = item.get("FileSystemObjectType")
            item_name: Optional[str] = None
            item_loc: Optional[str] = None
            item_size_raw: Any = None

            matched = False

            if fso == 0:
                item_type = "File"
                try:
                    fr = sp.get_item_file(site_url, list_id, item_id)
                    item_name = fr.get("Name")
                    item_loc = fr.get("ServerRelativeUrl")
                    item_size_raw = fr.get("Length")
                except Exception as exc:
                    log.warning("[%s/%s] file detail %s: %s",
                                site_name, title, item_id, exc)
                    progress.item_done(matched=False)
                    continue
            elif fso == 1:
                item_type = "Folder"
                try:
                    fr = sp.get_item_folder(site_url, list_id, item_id)
                    item_name = fr.get("Name")
                    item_loc = fr.get("ServerRelativeUrl")
                except Exception as exc:
                    log.warning("[%s/%s] folder detail %s: %s",
                                site_name, title, item_id, exc)
                    progress.item_done(matched=False)
                    continue
            else:
                item_type = "ListItem"
                item_name = item.get("Title")

            unique_perms = sp.has_unique_perms(site_url, list_id, item_id)

            try:
                perms_info = sp.get_sharing_information(site_url, list_id, item_id)
            except Exception as exc:
                log.warning("[%s/%s] perms info %s: %s",
                            site_name, title, item_id, exc)
                progress.item_done(matched=False)
                continue

            for upn, r in evaluate_permissions(
                perms_info, sp, site_url, user_upns, log
            ).items():
                rows.append({
                    "SiteName":     site_name,
                    "LibraryName":  title,
                    "ItemID":       item_id,
                    "UserUPN":      upn,
                    "ItemType":     item_type,
                    "Name":         item_name,
                    "Location":     item_loc,
                    "Size":         _fmt_size(item_size_raw),
                    "Read":         "\n".join(r["read_sources"]),
                    "Edit":         "\n".join(r["edit_sources"]),
                    "FullControl":  "Yes" if r["full_control"] else "",
                    "UniquePerms":  "Yes" if unique_perms else "No",
                    "LastModified": item.get("Modified") or "",
                    "SharingLinks": "\n".join(r["sharing_links"]),
                })
                matched = True
                log.info("[%s/%s] MATCH %s -> %s %s",
                         site_name, title, upn, item_type, item_name)

            progress.item_done(matched=matched)

        if not next_link:
            break

    progress.lib_done()
    return rows


# ============================================================================
# AUDIT — one site (libraries in parallel)
# ============================================================================

def audit_site(sp: SharePointClient, site_url: str, user_upns: List[str],
               excluded: set, library_workers: int,
               progress: ProgressTracker,
               log: logging.Logger) -> List[Dict[str, Any]]:
    site_name = site_url.rstrip("/").split("/")[-1]
    log.info("=" * 60)
    log.info("SITE START: %s", site_url)
    log.info("=" * 60)

    try:
        lists = sp.get_lists(site_url)
    except Exception as exc:
        log.error("[%s] list libraries failed: %s", site_name, exc)
        progress.site_done()
        return []

    todo = [
        l for l in lists
        if l.get("BaseTemplate") == 101
        and (l.get("Title") or "") not in excluded
    ]
    log.info("[%s] %d lists total, %d document libraries to audit",
             site_name, len(lists), len(todo))

    # Pre-count items per library so progress has a real denominator.
    total_items = 0
    for lst in todo:
        try:
            total_items += sp.get_list_item_count(site_url, lst.get("Id"))
        except Exception:
            pass

    progress.site_started(site_name, libs=len(todo))
    progress.add_items(total_items)

    all_rows: List[Dict[str, Any]] = []

    if library_workers <= 1 or len(todo) <= 1:
        for lst in todo:
            all_rows.extend(
                _process_library(sp, site_url, lst, user_upns,
                                 site_name, progress, log)
            )
    else:
        with ThreadPoolExecutor(
            max_workers=library_workers,
            thread_name_prefix=f"{site_name[:10]}-lib",
        ) as ex:
            futures = {
                ex.submit(_process_library, sp, site_url, lst, user_upns,
                          site_name, progress, log): lst
                for lst in todo
            }
            for fut in as_completed(futures):
                lib = futures[fut]
                try:
                    all_rows.extend(fut.result())
                except Exception as exc:
                    log.exception("[%s] library %s crashed: %s",
                                  site_name, lib.get("Title"), exc)
                    progress.lib_done()

    progress.site_done()
    log.info("[%s] SITE DONE: %d (file,user) rows",
             site_name, len(all_rows))
    return all_rows


# ============================================================================
# AGGREGATION + EXPORT
# ============================================================================

def aggregate_one_row_per_file(rows: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    agg: Dict[Tuple, Dict[str, Any]] = {}
    for r in rows:
        key = (r["SiteName"], r["LibraryName"], r["ItemID"], r["ItemType"])
        if key not in agg:
            agg[key] = {
                "SiteName": r["SiteName"], "LibraryName": r["LibraryName"],
                "ItemID": r["ItemID"], "ItemType": r["ItemType"],
                "Name": r["Name"], "Location": r["Location"],
                "Size": r["Size"], "UniquePerms": r["UniquePerms"],
                "LastModified": r["LastModified"],
                "ReadUPNs": set(), "EditUPNs": set(),
                "FullControlUPNs": set(), "SharingLinks": set(),
            }
        a = agg[key]
        upn = r["UserUPN"]
        if r["Read"]:       a["ReadUPNs"].add(upn)
        if r["Edit"]:       a["EditUPNs"].add(upn)
        if r["FullControl"] == "Yes": a["FullControlUPNs"].add(upn)
        for ln in (r["SharingLinks"] or "").splitlines():
            if ln.strip(): a["SharingLinks"].add(ln.strip())

    out = []
    for a in agg.values():
        out.append({
            "SiteName": a["SiteName"], "LibraryName": a["LibraryName"],
            "ItemID": a["ItemID"], "ItemType": a["ItemType"],
            "Name": a["Name"], "Location": a["Location"], "Size": a["Size"],
            "UniquePerms": a["UniquePerms"], "LastModified": a["LastModified"],
            "ReadUPNs":        ", ".join(sorted(a["ReadUPNs"])),
            "EditUPNs":        ", ".join(sorted(a["EditUPNs"])),
            "FullControlUPNs": ", ".join(sorted(a["FullControlUPNs"])),
            "SharingLinks":    "\n".join(sorted(a["SharingLinks"])),
        })
    return out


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
    ap = argparse.ArgumentParser(description="SharePoint access audit (parallel)")
    ap.add_argument("--config")
    ap.add_argument("--sites", nargs="+")
    ap.add_argument("--users", nargs="+")
    ap.add_argument("--site-workers", type=int)
    ap.add_argument("--library-workers", type=int)
    ap.add_argument("--delay", type=float)
    ap.add_argument("--jitter", type=float)
    ap.add_argument("--progress-interval", type=float,
                    help="Progress refresh interval seconds (default 1.0)")
    ap.add_argument("--progress-tty", action="store_true",
                    help="Force live single-line progress (useful in CI)")
    args = ap.parse_args()

    cfg: Dict[str, Any] = dict(CONFIG)
    if args.config and os.path.exists(args.config):
        with open(args.config, encoding="utf-8") as fh:
            cfg.update(json.load(fh))
    if args.site_workers         is not None: cfg["site_workers"]    = args.site_workers
    if args.library_workers      is not None: cfg["library_workers"] = args.library_workers
    if args.delay                is not None: cfg["api_delay"]       = args.delay
    if args.jitter               is not None: cfg["api_jitter"]      = args.jitter
    if args.progress_interval    is not None: cfg["progress_refresh_seconds"] = args.progress_interval
    if args.progress_tty:                     cfg["progress_force_tty"] = True

    log = setup_logger()
    sites = args.sites or SITE_URLS
    users = args.users or USER_UPNS

    progress = ProgressTracker(
        log,
        interval=float(cfg["progress_refresh_seconds"]),
        force_tty=bool(cfg["progress_force_tty"]),
    )
    progress.set_sites(len(sites))
    progress.start()

    sp = SharePointClient(CertAuth(cfg, log), cfg, log)

    t0 = time.time()
    results_by_site: Dict[str, List[Dict[str, Any]]] = {}

    try:
        if cfg["site_workers"] <= 1 or len(sites) <= 1:
            for site in sites:
                try:
                    results_by_site[site] = audit_site(
                        sp, site, users, EXCLUDED_LISTS,
                        int(cfg["library_workers"]), progress, log,
                    )
                except Exception as exc:
                    log.exception("site %s failed: %s", site, exc)
                    progress.site_done()
                    results_by_site[site] = []
        else:
            with ThreadPoolExecutor(
                max_workers=int(cfg["site_workers"]),
                thread_name_prefix="site",
            ) as ex:
                futures = {
                    ex.submit(audit_site, sp, site, users, EXCLUDED_LISTS,
                              int(cfg["library_workers"]), progress, log): site
                    for site in sites
                }
                for fut in as_completed(futures):
                    site = futures[fut]
                    try:
                        results_by_site[site] = fut.result()
                    except Exception as exc:
                        log.exception("site %s failed: %s", site, exc)
                        progress.site_done()
                        results_by_site[site] = []
    finally:
        progress.stop()

    # ---- Export ----------------------------------------------------------
    total_per_user = 0
    total_per_file = 0
    for site, rows in results_by_site.items():
        if not rows:
            log.warning("No matching permissions for users in %s", site)
            continue
        site_name = site.rstrip("/").split("/")[-1]
        per_file = aggregate_one_row_per_file(rows)
        f1 = export_per_file(per_file, site_name)
        f2 = export_per_user(rows, site_name)
        total_per_file += len(per_file)
        total_per_user += len(rows)
        log.info("[%s] per-file=%d rows -> %s", site_name, len(per_file), f1)
        log.info("[%s] per-user=%d rows -> %s", site_name, len(rows), f2)

    log.info(
        "ALL DONE in %.1fs | sites=%d | per-file rows=%d | per-user rows=%d",
        time.time() - t0, len(sites), total_per_file, total_per_user,
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())