import requests
import json
import csv
import uuid
import base64
import time
import os
from datetime import datetime
import re
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.asymmetric import padding
from cryptography.hazmat.primitives.serialization import load_pem_private_key
from cryptography.x509 import load_pem_x509_certificate
from cryptography.hazmat.backends import default_backend
from concurrent.futures import ThreadPoolExecutor, as_completed
import threading
from collections import defaultdict

# ============================================================
# CONFIGURATION
# ============================================================

TENANT_ID = "0e439a1f-a497-462b-9e6b-4e582e203607"
APP_ID = "73efa35d-6188-42d4-b258-838a977eb149"
SCOPE = "https://geekbyteonline.sharepoint.com/.default"

SITES = [
    "https://geekbyteonline.sharepoint.com/sites/Team_",
]

CONFIG = {
    "tenant_id": TENANT_ID,
    "app_id": APP_ID,
    "scope": SCOPE,
    "certificate_path": "certificate.pem",
    "private_key_path": "private_key.pem",
    "min_file_size_mb": 200,
    "keep_versions_options": [20, 50, 100],
    "item_range_start": 0,
    "item_range_end": 0,
    "output_all_files": True,
    "include_user_fields": True,
    "batch_size": 30,
    "max_workers": 5,
    "request_timeout": 120,
    "output_dir": "reports"
}

FILE_EXTENSIONS = ["docx", "pdf", "xlsx"]

# ============================================================
# GLOBAL VARIABLES
# ============================================================

TOKEN_CACHE = {"token": None, "expires": 0}
csv_writers = {}
csv_files = {}
csv_lock = threading.Lock()
ALLOWED_FILE_EXTENSIONS = None

# ============================================================
# AUTHENTICATION
# ============================================================

def load_certificate_and_key():
    try:
        if not os.path.exists(CONFIG['certificate_path']) or not os.path.exists(CONFIG['private_key_path']):
            raise Exception("Certificate files not found.")
        with open(CONFIG['certificate_path'], "rb") as cert_file:
            certificate = load_pem_x509_certificate(cert_file.read(), default_backend())
        with open(CONFIG['private_key_path'], "rb") as key_file:
            private_key = load_pem_private_key(key_file.read(), password=None, backend=default_backend())
        return certificate, private_key
    except Exception as e:
        print(f"Error loading certificate or private key: {str(e)}")
        raise

def get_jwt_token(certificate, private_key):
    try:
        now = int(time.time())
        expiration = now + 300
        thumbprint = certificate.fingerprint(hashes.SHA1())
        x5t = base64.urlsafe_b64encode(thumbprint).decode('utf-8').replace('=', '')
        jwt_header = {"alg": "RS256", "typ": "JWT", "x5t": x5t}
        jwt_payload = {
            "aud": f"https://login.microsoftonline.com/{CONFIG['tenant_id']}/oauth2/v2.0/token",
            "exp": expiration, "iss": CONFIG['app_id'],
            "jti": str(uuid.uuid4()), "nbf": now, "sub": CONFIG['app_id']
        }
        encoded_header = base64.urlsafe_b64encode(
            json.dumps(jwt_header, separators=(',', ':')).encode('utf-8')
        ).decode('utf-8').replace('=', '')
        encoded_payload = base64.urlsafe_b64encode(
            json.dumps(jwt_payload, separators=(',', ':')).encode('utf-8')
        ).decode('utf-8').replace('=', '')
        jwt_unsigned = f"{encoded_header}.{encoded_payload}"
        signature = private_key.sign(jwt_unsigned.encode('utf-8'), padding.PKCS1v15(), hashes.SHA256())
        encoded_signature = base64.urlsafe_b64encode(signature).decode('utf-8').replace('=', '')
        return f"{jwt_unsigned}.{encoded_signature}"
    except Exception as e:
        print(f"Error generating JWT: {str(e)}")
        raise

def get_access_token(jwt):
    print("  🔑 Requesting access token...")
    url = f"https://login.microsoftonline.com/{CONFIG['tenant_id']}/oauth2/v2.0/token"
    headers = {"Content-Type": "application/x-www-form-urlencoded"}
    data = {
        "client_id": CONFIG['app_id'], "client_assertion": jwt,
        "client_assertion_type": "urn:ietf:params:oauth:client-assertion-type:jwt-bearer",
        "scope": CONFIG['scope'], "grant_type": "client_credentials"
    }
    try:
        response = requests.post(url, headers=headers, data=data, timeout=CONFIG['request_timeout'])
        response.raise_for_status()
        print("  ✅ Access token obtained")
        return response.json()["access_token"]
    except Exception as e:
        print(f"  ❌ Error getting token: {str(e)}")
        raise

def get_cached_token(force_refresh=False):
    cache = TOKEN_CACHE
    if not force_refresh and cache["token"] and cache["expires"] > time.time() + 300:
        return cache["token"]
    try:
        certificate, private_key = load_certificate_and_key()
        jwt = get_jwt_token(certificate, private_key)
        token = get_access_token(jwt)
        if token:
            cache["token"] = token
            cache["expires"] = time.time() + 3600
            return token
        return None
    except Exception as e:
        print(f"  ❌ Authentication failed: {str(e)}")
        return None

def get_current_token():
    return get_cached_token()

def make_sharepoint_request(site_url, url, max_retries=2):
    for attempt in range(max_retries + 1):
        try:
            token = get_current_token()
            if not token:
                print("  ✗ No valid token available")
                return None
            headers = {
                "Authorization": f"Bearer {token}",
                "Accept": "application/json;odata=verbose",
                "Content-Type": "application/json"
            }
            response = requests.get(url, headers=headers, timeout=CONFIG['request_timeout'])
            if response.status_code == 401 and attempt < max_retries:
                TOKEN_CACHE["token"] = None
                TOKEN_CACHE["expires"] = 0
                continue
            response.raise_for_status()
            return response.json()
        except requests.exceptions.HTTPError as e:
            if e.response.status_code == 401 and attempt < max_retries:
                TOKEN_CACHE["token"] = None
                TOKEN_CACHE["expires"] = 0
                continue
            if attempt < max_retries:
                time.sleep(2 ** attempt)
                continue
            print(f"  Request failed: {str(e)}")
            return None
        except requests.exceptions.RequestException as e:
            if attempt < max_retries:
                time.sleep(2 ** attempt)
                continue
            print(f"  Request failed: {str(e)}")
            return None
    return None

# ============================================================
# UTILITIES
# ============================================================

def get_site_prefix(site_url):
    normalized = site_url.rstrip('/')
    parts = normalized.split('/')
    if 'sites' in parts:
        idx = parts.index('sites')
        if idx + 1 < len(parts):
            return parts[idx + 1]
    if parts:
        return parts[-1]
    return 'Site'

def get_report_filename(site_url):
    site_prefix = get_site_prefix(site_url)
    timestamp = datetime.now().strftime('%Y-%m-%d_%H-%M-%S')
    return f"{site_prefix}_Version_Report_{timestamp}.csv"

def normalize_extensions(extensions):
    if not extensions:
        return None
    if isinstance(extensions, str):
        extensions = [extensions]
    normalized = []
    for ext in extensions:
        if not ext:
            continue
        ext = ext.lower().strip()
        if ext.startswith('.'):
            ext = ext[1:]
        if ext:
            normalized.append(ext)
    return normalized or None

def should_process_file(file_name):
    if not ALLOWED_FILE_EXTENSIONS:
        return True
    _, ext = os.path.splitext(file_name or '')
    ext = ext.lower().lstrip('.')
    return ext in ALLOWED_FILE_EXTENSIONS

def safe_int_conversion(value):
    if value is None:
        return 0
    if isinstance(value, (int, float)):
        return int(value)
    if isinstance(value, str):
        cleaned = re.sub(r'[^\d.]', '', value)
        try:
            return int(float(cleaned)) if cleaned else 0
        except ValueError:
            return 0
    return 0

def bytes_to_mb(bytes_value):
    bytes_value = safe_int_conversion(bytes_value)
    if bytes_value == 0:
        return 0.00
    return round(bytes_value / (1024 * 1024), 2)

def bytes_to_gb(bytes_value):
    bytes_value = safe_int_conversion(bytes_value)
    if bytes_value == 0:
        return 0.00
    return round(bytes_value / (1024 * 1024 * 1024), 2)

def format_datetime(datetime_str):
    if not datetime_str or datetime_str in ("N/A", "0"):
        return "N/A"
    try:
        if 'T' in datetime_str:
            if '.' in datetime_str:
                dt = datetime.strptime(datetime_str, "%Y-%m-%dT%H:%M:%S.%fZ")
            else:
                dt = datetime.strptime(datetime_str, "%Y-%m-%dT%H:%M:%SZ")
            return dt.strftime("%Y-%m-%d %H:%M:%S")
        return datetime_str
    except:
        return datetime_str

def should_check_versions(file_size_mb):
    return file_size_mb > CONFIG.get('min_file_size_mb', 200)

def calculate_version_space_savings(versions, keep_last_n):
    if not versions:
        return {'total_versions': 0, 'keep_count': 0, 'delete_count': 0,
                'keep_size_bytes': 0, 'delete_size_bytes': 0, 'space_saved_gb': 0.0,
                'delete_range': 'N/A', 'created_by': 'N/A', 'modified_by': 'N/A'}
    sorted_versions = sorted(versions, key=lambda x: x.get('created', ''))
    total_versions = len(sorted_versions)
    first_version = sorted_versions[0] if sorted_versions else {}
    last_version = sorted_versions[-1] if sorted_versions else {}
    created_by = first_version.get('created_by', 'N/A')
    modified_by = last_version.get('modified_by', 'N/A')
    if total_versions <= keep_last_n:
        keep_count = total_versions
        delete_count = 0
        keep_size_bytes = sum(v.get('size', 0) for v in sorted_versions)
        delete_size_bytes = 0
        delete_range = 'None (already within limit)'
    else:
        keep_count = keep_last_n
        delete_count = total_versions - keep_last_n
        keep_versions = sorted_versions[-keep_last_n:]
        delete_versions = sorted_versions[:-keep_last_n]
        keep_size_bytes = sum(v.get('size', 0) for v in keep_versions)
        delete_size_bytes = sum(v.get('size', 0) for v in delete_versions)
        first_deleted = delete_versions[0].get('version_label', 'unknown') if delete_versions else 'N/A'
        last_deleted = delete_versions[-1].get('version_label', 'unknown') if delete_versions else 'N/A'
        delete_range = f"{first_deleted} to {last_deleted}" if first_deleted != 'N/A' else 'N/A'
    return {'total_versions': total_versions, 'keep_count': keep_count,
            'delete_count': delete_count, 'keep_size_bytes': keep_size_bytes,
            'delete_size_bytes': delete_size_bytes, 'space_saved_gb': bytes_to_gb(delete_size_bytes),
            'delete_range': delete_range, 'created_by': created_by, 'modified_by': modified_by}

def extract_user_from_claim(user_claim):
    if not user_claim:
        return 'N/A'
    if '|' in user_claim:
        parts = user_claim.split('|')
        if len(parts) > 1:
            return parts[-1]
    if '@' in user_claim:
        return user_claim
    return user_claim

def is_within_item_range(item_id):
    start = CONFIG.get('item_range_start', 0)
    end = CONFIG.get('item_range_end', 0)
    if start == 0 and end == 0:
        return True
    if start > 0 and item_id < start:
        return False
    if end > 0 and item_id > end:
        return False
    return True

# ============================================================
# SHAREPOINT DATA RETRIEVAL
# ============================================================

def get_all_libraries(site_url):
    print("\nGetting document libraries...")
    lists_url = f"{site_url}/_api/web/lists"
    all_libraries = []
    next_url = lists_url
    while next_url:
        print("  Fetching libraries page...")
        response = make_sharepoint_request(site_url, next_url)
        if not response or 'd' not in response:
            break
        if 'results' in response['d']:
            for lst in response['d']['results']:
                if lst['BaseTemplate'] == 101:
                    all_libraries.append({'id': lst['Id'], 'title': lst['Title']})
        next_url = None
        if '__next' in response.get('d', {}):
            next_url = response['d']['__next']
    return all_libraries

def get_all_items_from_library(site_url, library_id):
    print("    Fetching items from library...")
    items_url = f"{site_url}/_api/web/lists(guid'{library_id}')/items?$select=Id,Title,FileLeafRef,FileRef,Created,Modified,FileSystemObjectType&$top=5000"
    all_items = []
    next_url = items_url
    page_count = 0
    while next_url:
        page_count += 1
        print(f"    Fetching page {page_count}...", end="")
        response = make_sharepoint_request(site_url, next_url)
        if not response or 'd' not in response:
            print(" ✗ Failed")
            break
        if 'results' in response['d']:
            items_in_page = len(response['d']['results'])
            all_items.extend(response['d']['results'])
            print(f" ✓ Got {items_in_page} items")
        next_url = None
        if '__next' in response.get('d', {}):
            next_url = response['d']['__next']
    print(f"    Total items fetched: {len(all_items)}")
    return all_items

def get_version_stream_size(site_url, list_id, item_id, version_id):
    """
    Get the TRUE byte size of ONE version by reading Content-Length from that
    version's $value stream. This is the only reliable way when the /versions
    JSON does not carry a size field.
    """
    try:
        url = (
            f"{site_url}/_api/Web/Lists(guid'{list_id}')"
            f"/items({item_id})/versions({version_id})/$value"
        )
        token = get_current_token()
        if not token:
            return 0
        headers = {"Authorization": f"Bearer {token}"}

        # HEAD is cheap; if blocked or header missing, stream GET and read headers.
        resp = requests.head(url, headers=headers,
                             timeout=CONFIG['request_timeout'],
                             allow_redirects=True)
        cl = resp.headers.get('Content-Length')
        if cl is None:
            resp = requests.get(url, headers=headers,
                                timeout=CONFIG['request_timeout'],
                                stream=True)
            cl = resp.headers.get('Content-Length')
            resp.close()
        return safe_int_conversion(cl) if cl else 0
    except Exception:
        return 0

def get_file_versions(site_url, list_id, item_id):
    """
    Get ALL versions for a specific item.

    Each version's size is fetched independently from its own $value stream
    Content-Length. We then have N real sizes for N versions, and the caller
    sums them — NOT current_size * N.
    """
    try:
        versions_url = f"{site_url}/_api/Web/Lists(guid'{list_id}')/items({item_id})/versions"
        response = make_sharepoint_request(site_url, versions_url)
        if not response or 'd' not in response or 'results' not in response['d']:
            return []

        raw = response['d']['results']

        # Fetch each version's size in parallel
        sizes = {}
        with ThreadPoolExecutor(max_workers=4) as ex:
            futs = {
                ex.submit(get_version_stream_size, site_url, list_id, item_id,
                          v.get('VersionId', 0)): v.get('VersionId', 0)
                for v in raw if v.get('VersionId')
            }
            for f in as_completed(futs):
                vid = futs[f]
                try:
                    sizes[vid] = f.result()
                except Exception:
                    sizes[vid] = 0

        versions = []
        for v in raw:
            vid = v.get('VersionId', 0)
            created_by = 'N/A'
            cbf = v.get('Created_x005f_x0020_x005f_By', '')
            if cbf:
                created_by = extract_user_from_claim(cbf)
            modified_by = 'N/A'
            mbf = v.get('Modified_x005f_x0020_x005f_By', '')
            if mbf:
                modified_by = extract_user_from_claim(mbf)

            versions.append({
                'version_id': vid,
                'version_label': v.get('VersionLabel', ''),
                'created': v.get('Created', ''),
                'is_current': v.get('IsCurrentVersion', False),
                'size': sizes.get(vid, 0),   # real per-version bytes
                'checkin_comment': v.get('CheckInComment', ''),
                'created_by': created_by,
                'modified_by': modified_by
            })
        return versions
    except Exception as e:
        print(f"    Error getting versions for item {item_id}: {str(e)}")
        return []

def get_file_details_from_item(item):
    file_name = item.get('FileLeafRef', '')
    if not file_name:
        file_name = item.get('Title', f"Item_{item.get('Id', 0)}")
    return {
        'file_name': file_name,
        'file_path': item.get('FileRef', ''),
        'created': item.get('Created', 'N/A'),
        'modified': item.get('Modified', 'N/A'),
        'item_id': item.get('Id', 0)
    }

# ============================================================
# BATCH PROCESSING
# ============================================================

def process_file_batch(site_url, file_items, library_id, library_title,
                       batch_id, total_batches, output_file):
    results = []
    with ThreadPoolExecutor(max_workers=CONFIG['max_workers']) as executor:
        future_to_file = {
            executor.submit(process_single_file, site_url, library_id,
                            file_item, library_title, output_file): file_item
            for file_item in file_items
        }
        for future in as_completed(future_to_file):
            try:
                result = future.result()
                if result:
                    results.append(result)
            except Exception:
                pass
    return results

def process_single_file(site_url, list_id, item, library_title, output_file):
    try:
        item_id = item.get('Id')
        if item.get('FileSystemObjectType', 0) != 0:
            return None
        if not is_within_item_range(item_id):
            return None

        file_details = get_file_details_from_item(item)
        versions = get_file_versions(site_url, list_id, item_id)
        version_count = len(versions)

        current_file_size = 0
        first_version_created_by = 'N/A'
        last_version_modified_by = 'N/A'

        if versions:
            sorted_versions = sorted(versions, key=lambda x: x.get('created', ''))
            latest_version = sorted_versions[-1]
            current_file_size = latest_version.get('size', 0)
            first_version_created_by = sorted_versions[0].get('created_by', 'N/A')
            last_version_modified_by = latest_version.get('modified_by', 'N/A')

        file_size_mb = bytes_to_mb(current_file_size)
        check_versions = should_check_versions(file_size_mb)

        total_versions_size = 0
        first_version_date = 'N/A'
        last_version_date = 'N/A'
        savings_data = {}

        if check_versions and versions:
            sorted_versions = sorted(versions, key=lambda x: x.get('created', ''))
            first_version_date = sorted_versions[0].get('created', 'N/A')
            last_version_date = sorted_versions[-1].get('created', 'N/A')

            # TRUE total: sum of EACH version's own size
            for version in versions:
                total_versions_size += version.get('size', 0)

            for keep_versions in CONFIG['keep_versions_options']:
                savings = calculate_version_space_savings(versions, keep_versions)
                savings_data[f'Keep_{keep_versions}'] = {
                    'delete_count': savings['delete_count'],
                    'space_saved_gb': savings['space_saved_gb'],
                    'delete_range': savings['delete_range'],
                    'created_by': first_version_created_by,
                    'modified_by': last_version_modified_by
                }

        if version_count == 0:
            total_versions_size = current_file_size

        file_data = {
            'library': library_title, 'list_id': list_id, 'item_id': item_id,
            'file_name': file_details['file_name'], 'file_path': file_details['file_path'],
            'current_file_size': current_file_size, 'current_file_size_mb': file_size_mb,
            'version_count': version_count,
            'first_version_date': first_version_date, 'last_version_date': last_version_date,
            'total_versions_size': total_versions_size,
            'total_versions_size_mb': bytes_to_mb(total_versions_size),
            'versions_checked': check_versions,
            'created_formatted': format_datetime(file_details['created']),
            'modified_formatted': format_datetime(file_details['modified']),
            'first_version_formatted': format_datetime(first_version_date),
            'last_version_formatted': format_datetime(last_version_date),
            'first_version_created_by': first_version_created_by,
            'last_version_modified_by': last_version_modified_by,
            'savings_data': savings_data
        }

        if CONFIG.get('output_all_files', True) or check_versions:
            append_to_report(output_file, file_data)

        short = file_details['file_name']
        short = short[:30] + "..." if len(short) > 30 else short
        icon = "🟢" if file_size_mb > CONFIG['min_file_size_mb'] else "⚪"

        if check_versions and version_count > 0:
            first_policy = CONFIG['keep_versions_options'][0]
            s = savings_data.get(f'Keep_{first_policy}', {})
            dc = s.get('delete_count', 0)
            gb = s.get('space_saved_gb', 0)
            print(f"\n  {icon} {short} [ID:{item_id}] [{file_size_mb:.1f}MB] - {version_count} versions, "
                  f"{bytes_to_mb(total_versions_size):.1f}MB total", end="")
            if dc > 0:
                print(f" | Delete {dc} versions | Save: {gb:.2f}GB")
            else:
                print(f" | Created: {first_version_created_by[:20]} | Modified: {last_version_modified_by[:20]}")
        else:
            print(f"\n  ⚪ {short} [ID:{item_id}] [{file_size_mb:.1f}MB] - Skip (≤{CONFIG['min_file_size_mb']}MB)")

        return file_data
    except Exception as e:
        print(f"\n  ❌ Error processing item {item.get('Id')}: {str(e)}")
        return None

# ============================================================
# CSV REPORT
# ============================================================

def initialize_report(output_file):
    global csv_writers, csv_files
    base = ['Library', 'List ID', 'Item ID', 'File Name', 'File Path',
            'Current File Size (MB)', 'Version Count', 'First Version Date',
            'Last Version Date', 'Total Versions Size (MB)',
            'File Created', 'File Modified', 'Versions Checked']
    if CONFIG.get('include_user_fields', True):
        base.extend(['First Version Created By', 'Last Version Modified By'])
    policy = []
    for keep in CONFIG['keep_versions_options']:
        policy.extend([f'Keep_{keep}_Versions_To_Delete',
                       f'Keep_{keep}_Space_Saved_(GB)',
                       f'Keep_{keep}_Deleted_Range'])
    all_fields = base + policy + ['Processed At']
    csv_files[output_file] = open(output_file, 'w', newline='', encoding='utf-8-sig')
    csv_writers[output_file] = csv.DictWriter(csv_files[output_file], fieldnames=all_fields)
    csv_writers[output_file].writeheader()
    csv_files[output_file].flush()

def append_to_report(output_file, data):
    global csv_writers, csv_files
    with csv_lock:
        try:
            row = {
                'Library': data.get('library', ''),
                'List ID': data.get('list_id', ''),
                'Item ID': data.get('item_id', 0),
                'File Name': data.get('file_name', ''),
                'File Path': data.get('file_path', ''),
                'Current File Size (MB)': f"{data.get('current_file_size_mb', 0.00):.2f}",
                'Version Count': data.get('version_count', 0),
                'First Version Date': data.get('first_version_formatted', 'N/A'),
                'Last Version Date': data.get('last_version_formatted', 'N/A'),
                'Total Versions Size (MB)': f"{data.get('total_versions_size_mb', 0.00):.2f}",
                'File Created': data.get('created_formatted', 'N/A'),
                'File Modified': data.get('modified_formatted', 'N/A'),
                'Versions Checked': 'Yes' if data.get('versions_checked', False) else 'No'
            }
            if CONFIG.get('include_user_fields', True):
                row['First Version Created By'] = data.get('first_version_created_by', 'N/A')
                row['Last Version Modified By'] = data.get('last_version_modified_by', 'N/A')
            for keep in CONFIG['keep_versions_options']:
                k = f'Keep_{keep}'
                p = data.get('savings_data', {}).get(k, {})
                row[f'{k}_Versions_To_Delete'] = p.get('delete_count', 0)
                row[f'{k}_Space_Saved_(GB)'] = f"{p.get('space_saved_gb', 0.00):.2f}"
                row[f'{k}_Deleted_Range'] = p.get('delete_range', 'N/A')
            row['Processed At'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
            csv_writers[output_file].writerow(row)
            csv_files[output_file].flush()
            return True
        except Exception as e:
            print(f"Error appending to CSV: {str(e)}")
            return False

def close_reports():
    global csv_files
    for fh in csv_files.values():
        try:
            fh.close()
        except:
            pass

# ============================================================
# SITE PROCESSING
# ============================================================

def process_site(site_url):
    site_prefix = get_site_prefix(site_url)
    print(f"\n{'='*80}")
    print(f"📊 Processing Site: {site_url}")
    print(f"📌 Version Retention Policies: {CONFIG['keep_versions_options']}")
    print(f"{'='*80}")

    os.makedirs(CONFIG['output_dir'], exist_ok=True)
    output_file = os.path.join(CONFIG['output_dir'], get_report_filename(site_url))
    initialize_report(output_file)

    libraries = get_all_libraries(site_url)
    if not libraries:
        print("No document libraries found.")
        close_reports()
        return None

    print(f"\nFound {len(libraries)} document libraries:")
    for lib in libraries:
        print(f"  - {lib['title']}")

    all_file_data = []
    skipped_ext = 0
    skipped_rng = 0
    batch_count = 0

    site_stats = {
        'site_url': site_url, 'site_prefix': site_prefix,
        'keep_versions': CONFIG['keep_versions_options'],
        'total_files': 0, 'files_checked': 0,
        'total_current_size_bytes': 0, 'total_versions_size_bytes': 0,
        'total_versions_count': 0,
        'total_versions_to_delete_count': {},
        'total_versions_to_delete_bytes': {},
        'files_with_more_versions': {},
        'report_file': output_file
    }
    for keep in CONFIG['keep_versions_options']:
        site_stats['total_versions_to_delete_count'][keep] = 0
        site_stats['total_versions_to_delete_bytes'][keep] = 0
        site_stats['files_with_more_versions'][keep] = 0

    for library in libraries:
        print(f"\n{'='*60}")
        print(f"📁 Processing library: {library['title']}")
        print(f"{'='*60}")

        items = get_all_items_from_library(site_url, library['id'])
        if not items:
            print(f"  No items found in {library['title']}")
            continue

        files = [i for i in items if i.get('FileSystemObjectType') == 0]
        if not files:
            print(f"  No files found in {library['title']}")
            continue

        valid = []
        for f in files:
            fn = f.get('FileLeafRef', f"Item_{f.get('Id', 0)}")
            iid = f.get('Id', 0)
            if not should_process_file(fn):
                skipped_ext += 1
                continue
            if not is_within_item_range(iid):
                skipped_rng += 1
                continue
            valid.append(f)

        print(f"  Found {len(files)} files, {len(valid)} match filters")

        bs = CONFIG['batch_size']
        tb = (len(valid) + bs - 1) // bs

        for i in range(0, len(valid), bs):
            batch_count += 1
            batch = valid[i:i + bs]
            print(f"\n  🚀 Processing Batch {batch_count}/{tb} ({len(batch)} files)...")
            results = process_file_batch(site_url, batch, library['id'],
                                         library['title'], batch_count, tb, output_file)

            for r in results:
                if r:
                    site_stats['total_files'] += 1
                    site_stats['total_current_size_bytes'] += r['current_file_size']
                    site_stats['total_versions_size_bytes'] += r['total_versions_size']
                    site_stats['total_versions_count'] += r['version_count']
                    if r['versions_checked']:
                        site_stats['files_checked'] += 1
                    for keep, sv in r.get('savings_data', {}).items():
                        kn = int(keep.split('_')[1])
                        site_stats['total_versions_to_delete_count'][kn] += sv.get('delete_count', 0)
                        site_stats['total_versions_to_delete_bytes'][kn] += int(sv.get('space_saved_gb', 0) * 1024 * 1024 * 1024)
                        if sv.get('delete_count', 0) > 0:
                            site_stats['files_with_more_versions'][kn] += 1

            all_file_data.extend(results)
            print(f"  ✅ Batch {batch_count} completed ({len(results)} files processed)")

    print(f"\n{'='*60}")
    print(f"✅ Site processing completed: {site_prefix}")
    print(f"   Processed {len(all_file_data)} files")
    print(f"   Skipped by extension: {skipped_ext}")
    print(f"   Skipped by range: {skipped_rng}")
    print(f"   Report saved: {output_file}")

    close_reports()
    return site_stats

# ============================================================
# SUMMARY REPORT
# ============================================================

def create_summary_report(all_site_stats):
    summary_file = os.path.join(
        CONFIG['output_dir'],
        f"Summary_All_Sites_{datetime.now().strftime('%Y-%m-%d_%H-%M-%S')}.csv"
    )
    base = ['Site URL', 'Site Prefix', 'Total Files', 'Files Checked',
            'Current Size (GB)', 'Versions Size (GB)', 'Total Versions',
            'Item Range Start', 'Item Range End']
    policy = []
    for keep in CONFIG['keep_versions_options']:
        policy.extend([f'Keep_{keep}_Versions_To_Delete',
                       f'Keep_{keep}_Space_To_Save_(GB)',
                       f'Keep_{keep}_Files_With_More_Versions'])
    all_fields = base + policy + ['Report File']

    with open(summary_file, 'w', newline='', encoding='utf-8-sig') as f:
        w = csv.DictWriter(f, fieldnames=all_fields)
        w.writeheader()
        for s in all_site_stats:
            row = {
                'Site URL': s['site_url'], 'Site Prefix': s['site_prefix'],
                'Total Files': s['total_files'], 'Files Checked': s['files_checked'],
                'Current Size (GB)': f"{bytes_to_gb(s['total_current_size_bytes']):.2f}",
                'Versions Size (GB)': f"{bytes_to_gb(s['total_versions_size_bytes']):.2f}",
                'Total Versions': s['total_versions_count'],
                'Item Range Start': CONFIG.get('item_range_start', 0),
                'Item Range End': CONFIG.get('item_range_end', 0)
            }
            for keep in CONFIG['keep_versions_options']:
                row[f'Keep_{keep}_Versions_To_Delete'] = s['total_versions_to_delete_count'].get(keep, 0)
                row[f'Keep_{keep}_Space_To_Save_(GB)'] = f"{bytes_to_gb(s['total_versions_to_delete_bytes'].get(keep, 0)):.2f}"
                row[f'Keep_{keep}_Files_With_More_Versions'] = s['files_with_more_versions'].get(keep, 0)
            row['Report File'] = s.get('report_file', '')
            w.writerow(row)
    return summary_file

def print_global_summary(all_site_stats):
    print("\n" + "="*100)
    print("🌍 GLOBAL SUMMARY - ALL SITES")
    print("="*100)
    total_files = sum(s['total_files'] for s in all_site_stats)
    total_cs = sum(s['total_current_size_bytes'] for s in all_site_stats)
    total_vs = sum(s['total_versions_size_bytes'] for s in all_site_stats)
    total_v = sum(s['total_versions_count'] for s in all_site_stats)

    print(f"\n📊 OVERALL STATISTICS:")
    print(f"  Total Files Processed: {total_files}")
    print(f"  Total Versions Found: {total_v}")
    print(f"\n💾 SIZE STATISTICS:")
    print(f"  Total Current File Size: {bytes_to_gb(total_cs):.2f} GB")
    print(f"  Total Versions Size: {bytes_to_gb(total_vs):.2f} GB")
    if total_cs > 0:
        print(f"  Version Overhead: {((total_vs / total_cs) * 100):.1f}%")

    print(f"\n💰 SPACE SAVINGS BY POLICY:")
    print("-" * 80)
    print(f"{'Policy':<15} {'Versions To Delete':<20} {'Space To Save (GB)':<20} {'Files Affected':<15}")
    print("-" * 80)
    for keep in CONFIG['keep_versions_options']:
        dc = sum(s['total_versions_to_delete_count'].get(keep, 0) for s in all_site_stats)
        db = sum(s['total_versions_to_delete_bytes'].get(keep, 0) for s in all_site_stats)
        fa = sum(s['files_with_more_versions'].get(keep, 0) for s in all_site_stats)
        print(f"Keep {keep:<10} {dc:<20} {bytes_to_gb(db):<20.2f} {fa:<15}")
    print("-" * 80)
    print("="*100)

# ============================================================
# MAIN
# ============================================================

def main():
    print("="*100)
    print("📊 BULK SITE VERSION HISTORY REPORT GENERATOR")
    print("(Total version size = Σ each version's $value Content-Length)")
    print("="*100)

    global ALLOWED_FILE_EXTENSIONS
    ALLOWED_FILE_EXTENSIONS = normalize_extensions(FILE_EXTENSIONS)

    os.makedirs(CONFIG['output_dir'], exist_ok=True)

    print("\n🔐 Authenticating to SharePoint...")
    if not get_cached_token():
        print("❌ Authentication failed.")
        return
    print("✅ Authentication successful\n")

    all_site_stats = []
    start_time = time.time()

    for site_url in SITES:
        print(f"\n{'#'*100}")
        print(f"📍 SITE: {site_url}")
        print(f"{'#'*100}")
        stats = process_site(site_url)
        if stats:
            all_site_stats.append(stats)
        time.sleep(1)

    elapsed = time.time() - start_time

    if not all_site_stats:
        print("\n❌ No sites were processed successfully.")
        return

    summary_file = create_summary_report(all_site_stats)
    print_global_summary(all_site_stats)

    print(f"\n⏱️ Total processing time: {elapsed:.2f} seconds ({elapsed/60:.2f} minutes)")
    print(f"\n📁 Output Files:")
    print(f"  - Summary Report: {summary_file}")
    for s in all_site_stats:
        if 'report_file' in s:
            print(f"    • {os.path.basename(s['report_file'])}")

    print("\n" + "="*100)
    print("✅ PROCESSING COMPLETED SUCCESSFULLY!")
    print("="*100)

if __name__ == "__main__":
    main()