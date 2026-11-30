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
# CONFIGURATION - UPDATE THESE VALUES
# ============================================================

# Common authentication credentials for all sites
TENANT_ID = "0e439a1f-a497-462b-9e6b-4e582e203607"
APP_ID = "73efa35d-6188-42d4-b258-838a977eb149"
SCOPE = "https://geekbyteonline.sharepoint.com/.default"

# List of SharePoint sites to process
SITES = [
    "https://geekbyteonline.sharepoint.com/sites/Team_",
    # Add more sites here
]

CONFIG = {
    "tenant_id": TENANT_ID,
    "app_id": APP_ID,
    "scope": SCOPE,
    "certificate_path": "certificate.pem",
    "private_key_path": "private_key.pem",
    
    # Version settings
    "min_file_size_mb": 200,  # Only check files > 200 MB
    "keep_versions_options": [20, 50, 100],  # Retention policies
    
    # Item range filter (set both to 0 to process all items)
    "item_range_start": 0,  # Starting item ID (inclusive)
    "item_range_end": 0,    # Ending item ID (inclusive) - 0 means no limit
    
    # Output options
    "output_all_files": True,   # True: Output all files, False: Output only files with versions checked
    "include_user_fields": True, # True: Include Created By and Modified By fields
    
    # Performance
    "batch_size": 30,
    "max_workers": 5,
    "request_timeout": 120,
    
    "output_dir": "reports"
}

# File extensions to process (set to [] to process all files)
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
# AUTHENTICATION FUNCTIONS
# ============================================================

def load_certificate_and_key():
    """Load certificate and private key from PEM files"""
    try:
        if not os.path.exists(CONFIG['certificate_path']) or not os.path.exists(CONFIG['private_key_path']):
            raise Exception(f"Certificate files not found.")
        
        with open(CONFIG['certificate_path'], "rb") as cert_file:
            certificate = load_pem_x509_certificate(cert_file.read(), default_backend())
        
        with open(CONFIG['private_key_path'], "rb") as key_file:
            private_key = load_pem_private_key(key_file.read(), password=None, backend=default_backend())
        
        return certificate, private_key
    except Exception as e:
        print(f"Error loading certificate or private key: {str(e)}")
        raise

def get_jwt_token(certificate, private_key):
    """Generate JWT token using certificate and private key"""
    try:
        now = int(time.time())
        expiration = now + 300
        
        thumbprint = certificate.fingerprint(hashes.SHA1())
        x5t = base64.urlsafe_b64encode(thumbprint).decode('utf-8').replace('=', '')
        
        jwt_header = {
            "alg": "RS256",
            "typ": "JWT",
            "x5t": x5t
        }
        
        jwt_payload = {
            "aud": f"https://login.microsoftonline.com/{CONFIG['tenant_id']}/oauth2/v2.0/token",
            "exp": expiration,
            "iss": CONFIG['app_id'],
            "jti": str(uuid.uuid4()),
            "nbf": now,
            "sub": CONFIG['app_id']
        }
        
        encoded_header = base64.urlsafe_b64encode(
            json.dumps(jwt_header, separators=(',', ':')).encode('utf-8')
        ).decode('utf-8').replace('=', '')
        
        encoded_payload = base64.urlsafe_b64encode(
            json.dumps(jwt_payload, separators=(',', ':')).encode('utf-8')
        ).decode('utf-8').replace('=', '')
        
        jwt_unsigned = f"{encoded_header}.{encoded_payload}"
        
        signature = private_key.sign(
            jwt_unsigned.encode('utf-8'),
            padding.PKCS1v15(),
            hashes.SHA256()
        )
        encoded_signature = base64.urlsafe_b64encode(signature).decode('utf-8').replace('=', '')
        
        jwt = f"{jwt_unsigned}.{encoded_signature}"
        return jwt
    except Exception as e:
        print(f"Error generating JWT: {str(e)}")
        raise

def get_access_token(jwt):
    """Get access token from Microsoft Identity Platform"""
    print("  🔑 Requesting access token...")
    url = f"https://login.microsoftonline.com/{CONFIG['tenant_id']}/oauth2/v2.0/token"
    
    headers = {"Content-Type": "application/x-www-form-urlencoded"}
    
    data = {
        "client_id": CONFIG['app_id'],
        "client_assertion": jwt,
        "client_assertion_type": "urn:ietf:params:oauth:client-assertion-type:jwt-bearer",
        "scope": CONFIG['scope'],
        "grant_type": "client_credentials"
    }
    
    try:
        response = requests.post(url, headers=headers, data=data, timeout=CONFIG['request_timeout'])
        response.raise_for_status()
        result = response.json()
        print("  ✅ Access token obtained")
        return result["access_token"]
    except Exception as e:
        print(f"  ❌ Error getting token: {str(e)}")
        raise

def get_cached_token(force_refresh=False):
    """Get cached token if it's still valid, otherwise get a new one"""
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
    """Get current valid token, refreshing if needed"""
    return get_cached_token()

def make_sharepoint_request(site_url, url, max_retries=2):
    """Make a request to SharePoint REST API with automatic token refresh"""
    for attempt in range(max_retries + 1):
        try:
            token = get_current_token()
            if not token:
                print(f"  ✗ No valid token available")
                return None
            
            headers = {
                "Authorization": f"Bearer {token}",
                "Accept": "application/json;odata=verbose",
                "Content-Type": "application/json"
            }
            
            response = requests.get(url, headers=headers, timeout=CONFIG['request_timeout'])
            
            if response.status_code == 401 and attempt < max_retries:
                print(f"  ⚠️ Token expired, refreshing...")
                TOKEN_CACHE["token"] = None
                TOKEN_CACHE["expires"] = 0
                continue
            
            response.raise_for_status()
            return response.json()
            
        except requests.exceptions.HTTPError as e:
            if e.response.status_code == 401 and attempt < max_retries:
                print(f"  ⚠️ Token expired, refreshing...")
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
# UTILITY FUNCTIONS
# ============================================================

def get_site_prefix(site_url):
    """Extract site prefix from a SharePoint URL"""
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
    """Create output filename using the site prefix"""
    site_prefix = get_site_prefix(site_url)
    timestamp = datetime.now().strftime('%Y-%m-%d_%H-%M-%S')
    return f"{site_prefix}_Version_Report_{timestamp}.csv"

def normalize_extensions(extensions):
    """Normalize configured file extensions for comparison"""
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
    """Decide whether a file matches the configured extension filter"""
    if not ALLOWED_FILE_EXTENSIONS:
        return True
    _, ext = os.path.splitext(file_name or '')
    ext = ext.lower().lstrip('.')
    return ext in ALLOWED_FILE_EXTENSIONS

def safe_int_conversion(value):
    """Safely convert a value to integer"""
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
    """Convert bytes to MB with 2 decimal places"""
    bytes_value = safe_int_conversion(bytes_value)
    if bytes_value == 0:
        return 0.00
    return round(bytes_value / (1024 * 1024), 2)

def bytes_to_gb(bytes_value):
    """Convert bytes to GB with 2 decimal places"""
    bytes_value = safe_int_conversion(bytes_value)
    if bytes_value == 0:
        return 0.00
    return round(bytes_value / (1024 * 1024 * 1024), 2)

def format_datetime(datetime_str):
    """Format datetime string to readable format"""
    if not datetime_str or datetime_str == "N/A" or datetime_str == "0":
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
    """Check if file size meets the minimum threshold for version checking"""
    min_size = CONFIG.get('min_file_size_mb', 200)
    return file_size_mb > min_size

def calculate_version_space_savings(versions, keep_last_n):
    """
    Calculate space savings if we keep only the last N versions.
    Expects each version dict to have a populated 'size' (bytes) per version.
    """
    if not versions:
        return {
            'total_versions': 0,
            'keep_count': 0,
            'delete_count': 0,
            'keep_size_bytes': 0,
            'delete_size_bytes': 0,
            'space_saved_gb': 0.0,
            'delete_range': 'N/A',
            'created_by': 'N/A',
            'modified_by': 'N/A'
        }
    
    sorted_versions = sorted(versions, key=lambda x: x.get('created', ''))
    total_versions = len(sorted_versions)
    
    # Get first and last version users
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
    
    return {
        'total_versions': total_versions,
        'keep_count': keep_count,
        'delete_count': delete_count,
        'keep_size_bytes': keep_size_bytes,
        'delete_size_bytes': delete_size_bytes,
        'space_saved_gb': bytes_to_gb(delete_size_bytes),
        'delete_range': delete_range,
        'created_by': created_by,
        'modified_by': modified_by
    }

def extract_user_from_claim(user_claim):
    """Extract username from claim string"""
    if not user_claim:
        return 'N/A'
    
    # Handle different claim formats
    if '|' in user_claim:
        parts = user_claim.split('|')
        if len(parts) > 1:
            # Check if it's email format
            if '@' in parts[-1]:
                return parts[-1]
            return parts[-1]
    
    # Check if it's already an email
    if '@' in user_claim:
        return user_claim
    
    return user_claim

def is_within_item_range(item_id):
    """Check if item ID is within the configured range"""
    start = CONFIG.get('item_range_start', 0)
    end = CONFIG.get('item_range_end', 0)
    
    if start == 0 and end == 0:
        return True  # No range filter
    
    if start > 0 and item_id < start:
        return False
    
    if end > 0 and item_id > end:
        return False
    
    return True

# ============================================================
# SHAREPOINT DATA RETRIEVAL
# ============================================================

def get_all_libraries(site_url):
    """Get all document libraries from SharePoint site"""
    print("\nGetting document libraries...")
    lists_url = f"{site_url}/_api/web/lists"
    all_libraries = []
    next_url = lists_url
    
    while next_url:
        print(f"  Fetching libraries page...")
        response = make_sharepoint_request(site_url, next_url)
        
        if not response or 'd' not in response:
            break
        
        if 'results' in response['d']:
            for lst in response['d']['results']:
                if lst['BaseTemplate'] == 101:
                    all_libraries.append({
                        'id': lst['Id'],
                        'title': lst['Title']
                    })
        
        next_url = None
        if '__next' in response.get('d', {}):
            next_url = response['d']['__next']
    
    return all_libraries

def get_all_items_from_library(site_url, library_id):
    """Get all items from a library - NO expand, just basic fields"""
    print(f"    Fetching items from library...")
    
    # Only select basic fields - NO expand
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

def get_version_size_detail(site_url, list_id, item_id, version_id):
    """Fetch a single version's size explicitly as a fallback"""
    try:
        detail_url = (
            f"{site_url}/_api/Web/Lists(guid'{list_id}')"
            f"/items({item_id})/versions({version_id})?$select=Size,VersionLabel,Created"
        )
        detail = make_sharepoint_request(site_url, detail_url)
        if detail and 'd' in detail:
            return safe_int_conversion(detail['d'].get('Size', 0))
    except Exception:
        pass
    return 0

def get_file_versions(site_url, list_id, item_id):
    """Get ALL versions for a specific item with creator and modifier info.
    
    FIX: The /versions endpoint exposes file size via the 'Size' property
    (NOT 'File_x005f_x0020_x005f_Size'). If 'Size' is missing/zero we fall
    back to fetching the individual version's Size explicitly.
    Each version's size is then summed upstream to get the TRUE total
    version size (not current_size * version_count).
    """
    try:
        # Explicitly request Size so it's returned
        versions_url = (
            f"{site_url}/_api/Web/Lists(guid'{list_id}')/items({item_id})/versions"
            f"?$select=VersionId,VersionLabel,Created,IsCurrentVersion,Size,"
            f"CheckInComment,Created_x005f_x0020_x005f_By,Modified_x005f_x0020_x005f_By"
        )
        
        response = make_sharepoint_request(site_url, versions_url)
        
        if not response or 'd' not in response:
            return []
        
        if 'results' not in response['d']:
            return []
        
        versions = []
        for version in response['d']['results']:
            # FIX: correct property name is 'Size'
            raw_size = version.get('Size', None)
            # Some tenants return the legacy internal name too - try both
            if raw_size is None:
                raw_size = version.get('File_x005f_x0020_x005f_Size', 0)
            version_size = safe_int_conversion(raw_size)
            
            # Fallback: if size still 0, fetch this version's details explicitly
            if version_size == 0:
                version_id = version.get('VersionId', 0)
                if version_id:
                    version_size = get_version_size_detail(
                        site_url, list_id, item_id, version_id
                    )
            
            # Get created by - directly from the field
            created_by = 'N/A'
            created_by_field = version.get('Created_x005f_x0020_x005f_By', '')
            if created_by_field:
                created_by = extract_user_from_claim(created_by_field)
            
            # Get modified by - directly from the field
            modified_by = 'N/A'
            modified_by_field = version.get('Modified_x005f_x0020_x005f_By', '')
            if modified_by_field:
                modified_by = extract_user_from_claim(modified_by_field)
            
            version_data = {
                'version_id': version.get('VersionId', 0),
                'version_label': version.get('VersionLabel', ''),
                'created': version.get('Created', ''),
                'is_current': version.get('IsCurrentVersion', False),
                'size': version_size,
                'checkin_comment': version.get('CheckInComment', ''),
                'created_by': created_by,
                'modified_by': modified_by
            }
            versions.append(version_data)
        
        return versions
        
    except Exception as e:
        print(f"    Error getting versions for item {item_id}: {str(e)}")
        return []

def get_file_details_from_item(item):
    """Extract file details from item - NO expand needed"""
    # File name from direct fields
    file_name = item.get('FileLeafRef', '')
    if not file_name:
        file_name = item.get('Title', f"Item_{item.get('Id', 0)}")
    
    # File path
    file_path = item.get('FileRef', '')
    
    return {
        'file_name': file_name,
        'file_path': file_path,
        'created': item.get('Created', 'N/A'),
        'modified': item.get('Modified', 'N/A'),
        'item_id': item.get('Id', 0)
    }

# ============================================================
# BATCH PROCESSING FUNCTIONS
# ============================================================

def process_file_batch(site_url, file_items, library_id, library_title, batch_id, total_batches, output_file):
    """Process a batch of files in parallel"""
    results = []
    
    with ThreadPoolExecutor(max_workers=CONFIG['max_workers']) as executor:
        future_to_file = {
            executor.submit(
                process_single_file, 
                site_url, 
                library_id, 
                file_item, 
                library_title,
                output_file
            ): file_item
            for file_item in file_items
        }
        
        for future in as_completed(future_to_file):
            try:
                result = future.result()
                if result:
                    results.append(result)
            except Exception as e:
                pass
    
    return results

def process_single_file(site_url, list_id, item, library_title, output_file):
    """Process a single file item"""
    try:
        item_id = item.get('Id')
        fsob_type = item.get('FileSystemObjectType', 0)
        
        # Check if it's a file
        if fsob_type != 0:
            return None
        
        # Check item range
        if not is_within_item_range(item_id):
            return None
        
        file_details = get_file_details_from_item(item)
        
        # Get ALL versions first
        versions = get_file_versions(site_url, list_id, item_id)
        version_count = len(versions)
        
        # Get current file size from the latest version
        current_file_size = 0
        first_version_created_by = 'N/A'
        last_version_modified_by = 'N/A'
        
        if versions:
            # Sort by created date to get latest
            sorted_versions = sorted(versions, key=lambda x: x.get('created', ''))
            latest_version = sorted_versions[-1]  # Last one is newest
            current_file_size = latest_version.get('size', 0)
            
            # Get creator of first version
            first_version = sorted_versions[0]
            first_version_created_by = first_version.get('created_by', 'N/A')
            
            # Get modifier of last version
            last_version_modified_by = latest_version.get('modified_by', 'N/A')
        
        file_size_mb = bytes_to_mb(current_file_size)
        
        # Check if we should process this file
        check_versions = should_check_versions(file_size_mb)
        
        total_versions_size = 0
        first_version_date = 'N/A'
        last_version_date = 'N/A'
        savings_data = {}
        
        if check_versions and versions:
            # Sort versions for analysis
            sorted_versions = sorted(versions, key=lambda x: x.get('created', ''))
            first_version = sorted_versions[0]
            last_version = sorted_versions[-1]
            
            first_version_date = first_version.get('created', 'N/A')
            last_version_date = last_version.get('created', 'N/A')
            
            # FIX: Sum each version's individual size to get TRUE total version size
            for version in versions:
                total_versions_size += version.get('size', 0)
            
            # Calculate savings for each policy
            for keep_versions in CONFIG['keep_versions_options']:
                savings = calculate_version_space_savings(versions, keep_versions)
                savings_data[f'Keep_{keep_versions}'] = {
                    'delete_count': savings['delete_count'],
                    'space_saved_gb': savings['space_saved_gb'],
                    'delete_range': savings['delete_range'],
                    'created_by': first_version_created_by,
                    'modified_by': last_version_modified_by
                }
        
        # If no versions, use current file size as total
        if version_count == 0:
            total_versions_size = current_file_size
        
        file_data = {
            'library': library_title,
            'list_id': list_id,
            'item_id': item_id,
            'file_name': file_details['file_name'],
            'file_path': file_details['file_path'],
            'current_file_size': current_file_size,
            'current_file_size_mb': file_size_mb,
            'version_count': version_count,
            'first_version_date': first_version_date,
            'last_version_date': last_version_date,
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
        
        # Check if we should output this file based on configuration
        output_all_files = CONFIG.get('output_all_files', True)
        if output_all_files or check_versions:
            append_to_report(output_file, file_data)
        
        # Print progress
        file_name_short = file_details['file_name'][:30] + "..." if len(file_details['file_name']) > 30 else file_details['file_name']
        size_indicator = "🟢" if file_size_mb > CONFIG['min_file_size_mb'] else "⚪"
        
        if check_versions and version_count > 0:
            first_policy = CONFIG['keep_versions_options'][0]
            savings_first = savings_data.get(f'Keep_{first_policy}', {})
            delete_count = savings_first.get('delete_count', 0)
            space_saved = savings_first.get('space_saved_gb', 0)
            
            print(f"\n  {size_indicator} {file_name_short} [ID:{item_id}] [{file_size_mb:.1f}MB] - {version_count} versions, {bytes_to_mb(total_versions_size):.1f}MB total", end="")
            if delete_count > 0:
                print(f" | Delete {delete_count} versions | Save: {space_saved:.2f}GB | Created: {first_version_created_by[:20]} | Modified: {last_version_modified_by[:20]}")
            else:
                print(f" | Created: {first_version_created_by[:20]} | Modified: {last_version_modified_by[:20]}")
        else:
            print(f"\n  ⚪ {file_name_short} [ID:{item_id}] [{file_size_mb:.1f}MB] - Skip (≤{CONFIG['min_file_size_mb']}MB)")
        
        return file_data
        
    except Exception as e:
        print(f"\n  ❌ Error processing item {item.get('Id')}: {str(e)}")
        return None

# ============================================================
# CSV REPORT FUNCTIONS
# ============================================================

def initialize_report(output_file):
    """Initialize CSV file with headers for ALL policies"""
    global csv_writers, csv_files
    
    base_fieldnames = [
        'Library', 'List ID', 'Item ID', 'File Name', 'File Path', 
        'Current File Size (MB)', 'Version Count', 'First Version Date', 
        'Last Version Date', 'Total Versions Size (MB)', 
        'File Created', 'File Modified', 'Versions Checked'
    ]
    
    # Add user fields if configured
    if CONFIG.get('include_user_fields', True):
        base_fieldnames.extend(['First Version Created By', 'Last Version Modified By'])
    
    policy_fieldnames = []
    for keep in CONFIG['keep_versions_options']:
        policy_fieldnames.extend([
            f'Keep_{keep}_Versions_To_Delete',
            f'Keep_{keep}_Space_Saved_(GB)',
            f'Keep_{keep}_Deleted_Range'
        ])
    
    final_fieldnames = ['Processed At']
    all_fieldnames = base_fieldnames + policy_fieldnames + final_fieldnames
    
    csv_files[output_file] = open(output_file, 'w', newline='', encoding='utf-8-sig')
    csv_writers[output_file] = csv.DictWriter(csv_files[output_file], fieldnames=all_fieldnames)
    csv_writers[output_file].writeheader()
    csv_files[output_file].flush()

def append_to_report(output_file, data):
    """Append a row to the report - thread-safe"""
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
            
            # Add user fields if configured
            if CONFIG.get('include_user_fields', True):
                row['First Version Created By'] = data.get('first_version_created_by', 'N/A')
                row['Last Version Modified By'] = data.get('last_version_modified_by', 'N/A')
            
            savings_data = data.get('savings_data', {})
            for keep in CONFIG['keep_versions_options']:
                policy_key = f'Keep_{keep}'
                policy_data = savings_data.get(policy_key, {})
                row[f'{policy_key}_Versions_To_Delete'] = policy_data.get('delete_count', 0)
                row[f'{policy_key}_Space_Saved_(GB)'] = f"{policy_data.get('space_saved_gb', 0.00):.2f}"
                row[f'{policy_key}_Deleted_Range'] = policy_data.get('delete_range', 'N/A')
            
            row['Processed At'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
            
            csv_writers[output_file].writerow(row)
            csv_files[output_file].flush()
            return True
        except Exception as e:
            print(f"Error appending to CSV: {str(e)}")
            return False

def close_reports():
    """Close all CSV files"""
    global csv_files
    for key, file_handle in csv_files.items():
        try:
            file_handle.close()
        except:
            pass

# ============================================================
# SITE PROCESSING FUNCTIONS
# ============================================================

def process_site(site_url):
    """Process a single SharePoint site"""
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
    
    # Display range filter information
    start = CONFIG.get('item_range_start', 0)
    end = CONFIG.get('item_range_end', 0)
    range_filter = "No range filter" if (start == 0 and end == 0) else f"Item ID {start} to {end}"
    
    print(f"\n⚡ Performance Settings:")
    print(f"  - Batch size: {CONFIG['batch_size']} files per batch")
    print(f"  - Max workers: {CONFIG['max_workers']} concurrent threads")
    print(f"  - Min size for version check: {CONFIG['min_file_size_mb']} MB")
    print(f"  - Policies: {CONFIG['keep_versions_options']} in ONE report")
    print(f"  - Item Range: {range_filter}")
    print(f"  - Output all files: {CONFIG.get('output_all_files', True)}")
    print(f"  - Include user fields: {CONFIG.get('include_user_fields', True)}\n")
    
    all_file_data = []
    total_files = 0
    skipped_by_extension = 0
    skipped_by_range = 0
    batch_count = 0
    
    site_stats = {
        'site_url': site_url,
        'site_prefix': site_prefix,
        'keep_versions': CONFIG['keep_versions_options'],
        'total_files': 0,
        'files_checked': 0,
        'total_current_size_bytes': 0,
        'total_versions_size_bytes': 0,
        'total_versions_count': 0,
        'total_versions_to_delete_count': {},
        'total_versions_to_delete_bytes': {},
        'files_with_more_versions': {},
        'report_file': output_file
    }
    
    # Initialize policy stats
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
        
        # Filter out folders
        files = [item for item in items if item.get('FileSystemObjectType') == 0]
        
        if not files:
            print(f"  No files found in {library['title']}")
            continue
        
        # Filter by extension and range
        valid_files = []
        for f in files:
            file_name = f.get('FileLeafRef', f"Item_{f.get('Id', 0)}")
            item_id = f.get('Id', 0)
            
            # Check extension
            if not should_process_file(file_name):
                skipped_by_extension += 1
                continue
            
            # Check range
            if not is_within_item_range(item_id):
                skipped_by_range += 1
                continue
            
            valid_files.append(f)
        
        print(f"  Found {len(files)} files in {library['title']}")
        print(f"  - Files matching extension filter: {len(valid_files)}")
        print(f"  - Files skipped by extension filter: {len(files) - len(valid_files)}")
        print(f"  - Files skipped by range filter: {skipped_by_range}")
        
        total_files += len(valid_files)
        
        batch_size = CONFIG['batch_size']
        total_batches = (len(valid_files) + batch_size - 1) // batch_size
        
        for i in range(0, len(valid_files), batch_size):
            batch_count += 1
            batch = valid_files[i:i + batch_size]
            
            print(f"\n  🚀 Processing Batch {batch_count}/{total_batches} ({len(batch)} files)...")
            
            batch_results = process_file_batch(
                site_url, 
                batch, 
                library['id'], 
                library['title'],
                batch_count,
                total_batches,
                output_file
            )
            
            # Update site stats
            for result in batch_results:
                if result:
                    site_stats['total_files'] += 1
                    site_stats['total_current_size_bytes'] += result['current_file_size']
                    site_stats['total_versions_size_bytes'] += result['total_versions_size']
                    site_stats['total_versions_count'] += result['version_count']
                    
                    if result['versions_checked']:
                        site_stats['files_checked'] += 1
                    
                    # Update per-policy stats
                    for keep, savings in result.get('savings_data', {}).items():
                        keep_num = int(keep.split('_')[1])
                        site_stats['total_versions_to_delete_count'][keep_num] += savings.get('delete_count', 0)
                        site_stats['total_versions_to_delete_bytes'][keep_num] += int(savings.get('space_saved_gb', 0) * 1024 * 1024 * 1024)
                        if savings.get('delete_count', 0) > 0:
                            site_stats['files_with_more_versions'][keep_num] += 1
            
            all_file_data.extend(batch_results)
            print(f"  ✅ Batch {batch_count} completed ({len(batch_results)} files processed)")
    
    print(f"\n{'='*60}")
    print(f"✅ Site processing completed: {site_prefix}")
    print(f"   Processed {len(all_file_data)} files")
    print(f"   Skipped by extension: {skipped_by_extension} files")
    print(f"   Skipped by range: {skipped_by_range} files")
    print(f"   Report saved: {output_file}")
    
    close_reports()
    
    return site_stats

# ============================================================
# SUMMARY REPORT FUNCTIONS
# ============================================================

def create_summary_report(all_site_stats):
    """Create a comprehensive summary report for all sites"""
    summary_file = os.path.join(CONFIG['output_dir'], f"Summary_All_Sites_{datetime.now().strftime('%Y-%m-%d_%H-%M-%S')}.csv")
    
    base_fieldnames = ['Site URL', 'Site Prefix', 'Total Files', 'Files Checked', 'Current Size (GB)', 'Versions Size (GB)', 'Total Versions']
    
    # Add range info to summary
    start = CONFIG.get('item_range_start', 0)
    end = CONFIG.get('item_range_end', 0)
    base_fieldnames.extend(['Item Range Start', 'Item Range End'])
    
    policy_fieldnames = []
    for keep in CONFIG['keep_versions_options']:
        policy_fieldnames.extend([
            f'Keep_{keep}_Versions_To_Delete',
            f'Keep_{keep}_Space_To_Save_(GB)',
            f'Keep_{keep}_Files_With_More_Versions'
        ])
    
    final_fieldnames = ['Report File']
    all_fieldnames = base_fieldnames + policy_fieldnames + final_fieldnames
    
    with open(summary_file, 'w', newline='', encoding='utf-8-sig') as f:
        writer = csv.DictWriter(f, fieldnames=all_fieldnames)
        writer.writeheader()
        
        for stats in all_site_stats:
            row = {
                'Site URL': stats['site_url'],
                'Site Prefix': stats['site_prefix'],
                'Total Files': stats['total_files'],
                'Files Checked': stats['files_checked'],
                'Current Size (GB)': f"{bytes_to_gb(stats['total_current_size_bytes']):.2f}",
                'Versions Size (GB)': f"{bytes_to_gb(stats['total_versions_size_bytes']):.2f}",
                'Total Versions': stats['total_versions_count'],
                'Item Range Start': CONFIG.get('item_range_start', 0),
                'Item Range End': CONFIG.get('item_range_end', 0)
            }
            
            for keep in CONFIG['keep_versions_options']:
                row[f'Keep_{keep}_Versions_To_Delete'] = stats['total_versions_to_delete_count'].get(keep, 0)
                row[f'Keep_{keep}_Space_To_Save_(GB)'] = f"{bytes_to_gb(stats['total_versions_to_delete_bytes'].get(keep, 0)):.2f}"
                row[f'Keep_{keep}_Files_With_More_Versions'] = stats['files_with_more_versions'].get(keep, 0)
            
            row['Report File'] = stats.get('report_file', '')
            writer.writerow(row)
    
    return summary_file

def print_global_summary(all_site_stats):
    """Print a comprehensive global summary"""
    print("\n" + "="*100)
    print("🌍 GLOBAL SUMMARY - ALL SITES")
    print("="*100)
    
    site_groups = defaultdict(list)
    for stats in all_site_stats:
        site_groups[stats['site_url']].append(stats)
    
    total_files = sum(s['total_files'] for s in all_site_stats)
    total_files_checked = sum(s['files_checked'] for s in all_site_stats)
    total_current_size = sum(s['total_current_size_bytes'] for s in all_site_stats)
    total_versions_size = sum(s['total_versions_size_bytes'] for s in all_site_stats)
    total_versions = sum(s['total_versions_count'] for s in all_site_stats)
    
    print(f"\n📊 OVERALL STATISTICS:")
    print(f"  Total Sites Processed: {len(site_groups)}")
    print(f"  Version Policies: {CONFIG['keep_versions_options']}")
    print(f"  Total Files Processed: {total_files}")
    print(f"  Files with Version Check: {total_files_checked}")
    
    # Display range filter
    start = CONFIG.get('item_range_start', 0)
    end = CONFIG.get('item_range_end', 0)
    if start > 0 or end > 0:
        print(f"  Item Range Filter: {start} to {end}")
    else:
        print(f"  Item Range Filter: No filter")
    
    print(f"\n💾 SIZE STATISTICS:")
    print(f"  Total Current File Size: {bytes_to_gb(total_current_size):.2f} GB")
    print(f"  Total Versions Size: {bytes_to_gb(total_versions_size):.2f} GB")
    if total_current_size > 0:
        print(f"  Version Overhead: {((total_versions_size / total_current_size) * 100):.1f}%")
    
    print(f"\n📄 VERSION STATISTICS:")
    print(f"  Total Versions Found: {total_versions}")
    
    print(f"\n💰 SPACE SAVINGS BY POLICY:")
    print("-" * 80)
    print(f"{'Policy':<15} {'Versions To Delete':<20} {'Space To Save (GB)':<20} {'Files Affected':<15}")
    print("-" * 80)
    
    for keep in CONFIG['keep_versions_options']:
        total_delete_count = sum(s['total_versions_to_delete_count'].get(keep, 0) for s in all_site_stats)
        total_delete_bytes = sum(s['total_versions_to_delete_bytes'].get(keep, 0) for s in all_site_stats)
        total_files_affected = sum(s['files_with_more_versions'].get(keep, 0) for s in all_site_stats)
        
        print(f"Keep {keep:<10} {total_delete_count:<20} {bytes_to_gb(total_delete_bytes):<20.2f} {total_files_affected:<15}")
    
    print("-" * 80)
    
    print(f"\n🎯 RECOMMENDATION:")
    best_policy = max(
        CONFIG['keep_versions_options'],
        key=lambda k: sum(s['total_versions_to_delete_bytes'].get(k, 0) for s in all_site_stats)
    )
    best_savings = sum(s['total_versions_to_delete_bytes'].get(best_policy, 0) for s in all_site_stats)
    
    print(f"  Best policy for maximum space savings: Keep {best_policy} versions")
    print(f"  Total space to save: {bytes_to_gb(best_savings):.2f} GB")
    
    print("="*100)

# ============================================================
# MAIN FUNCTION
# ============================================================

def main():
    """Main function"""
    print("="*100)
    print("📊 BULK SITE VERSION HISTORY REPORT GENERATOR")
    print("(Gets file size from versions - with creator/modifier info)")
    print("="*100)
    
    global ALLOWED_FILE_EXTENSIONS
    ALLOWED_FILE_EXTENSIONS = normalize_extensions(FILE_EXTENSIONS)
    
    os.makedirs(CONFIG['output_dir'], exist_ok=True)
    
    start = CONFIG.get('item_range_start', 0)
    end = CONFIG.get('item_range_end', 0)
    range_filter = "No range filter" if (start == 0 and end == 0) else f"{start} to {end}"
    
    print(f"\n📌 Configuration:")
    print(f"  Total Sites: {len(SITES)}")
    print(f"  Version Policies: {CONFIG['keep_versions_options']}")
    print(f"  Min File Size: {CONFIG['min_file_size_mb']} MB")
    print(f"  File Extensions: {FILE_EXTENSIONS if FILE_EXTENSIONS else 'All files'}")
    print(f"  Item Range: {range_filter}")
    print(f"  Output All Files: {CONFIG.get('output_all_files', True)}")
    print(f"  Include User Fields: {CONFIG.get('include_user_fields', True)}")
    print(f"  Output Directory: {CONFIG['output_dir']}")
    print("="*100)
    
    print("\n🔐 Authenticating to SharePoint...")
    access_token = get_cached_token()
    
    if not access_token:
        print("❌ Authentication failed.")
        return
    
    print("✅ Authentication successful\n")
    
    all_site_stats = []
    start_time = time.time()
    
    for site_url in SITES:
        print(f"\n{'#'*100}")
        print(f"📍 SITE: {site_url}")
        print(f"{'#'*100}")
        
        site_stats = process_site(site_url)
        
        if site_stats:
            all_site_stats.append(site_stats)
        
        time.sleep(1)
    
    elapsed_time = time.time() - start_time
    
    if not all_site_stats:
        print("\n❌ No sites were processed successfully.")
        return
    
    summary_file = create_summary_report(all_site_stats)
    print_global_summary(all_site_stats)
    
    print(f"\n⏱️ Total processing time: {elapsed_time:.2f} seconds ({elapsed_time/60:.2f} minutes)")
    print(f"\n📁 Output Files:")
    print(f"  - Summary Report: {summary_file}")
    print(f"\n  - Individual Site Reports:")
    for stats in all_site_stats:
        if 'report_file' in stats:
            print(f"    • {os.path.basename(stats['report_file'])}")
    
    print("\n" + "="*100)
    print("✅ PROCESSING COMPLETED SUCCESSFULLY!")
    print("="*100)

if __name__ == "__main__":
    main()