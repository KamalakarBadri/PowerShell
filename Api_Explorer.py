from flask import Flask, render_template_string, request, jsonify
import requests
import json
import uuid
import base64
import time
import logging
import os
import xml.dom.minidom
from datetime import datetime
from collections import deque

from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.asymmetric import padding
from cryptography.hazmat.primitives.serialization import load_pem_private_key
from cryptography.x509 import load_pem_x509_certificate
from cryptography.hazmat.backends import default_backend

HISTORY_FILE = 'api_history.json'
SAVED_REQUESTS_FILE = 'saved_requests.json'

logging.basicConfig(level=logging.DEBUG)
logger = logging.getLogger(__name__)

app = Flask(__name__)

# ---------------------------------------------------------------------------
# Tenants
# ---------------------------------------------------------------------------
TENANTS = {
    "tenant1": {
        "name": "GeekByte Online",
        "tenant_id": "0e439a1f-a497-462b-9e6b-4e582e203607",
        "tenant_name": "geekbyteonline.onmicrosoft.com",
        "app_id": "73efa35d-6188-42d4-b258-838a977eb149",
        "client_secret": "3uD8Q~tD6IvIoGI~hM6WYuc7SgdLhmo-Y-yyAbg~",
        "certificate_path": "certificate.pem",
        "private_key_path": "private_key.pem",
        "scopes": {
            "graph": "https://graph.microsoft.com/.default",
            "sharepoint": "https://geekbyteonline.sharepoint.com/.default"
        }
    },
    "tenant2": {
        "name": "Second Tenant",
        "tenant_id": "YOUR_SECOND_TENANT_ID",
        "tenant_name": "secondtenant.onmicrosoft.com",
        "app_id": "YOUR_SECOND_APP_ID",
        "client_secret": "YOUR_SECOND_CLIENT_SECRET",
        "certificate_path": "certificate2.pem",
        "private_key_path": "private_key2.pem",
        "scopes": {
            "graph": "https://graph.microsoft.com/.default",
            "sharepoint": "https://secondtenant.sharepoint.com/.default"
        }
    }
}

DEFAULT_TENANT = "tenant1"
TOKEN_CACHE = {}

PREDEFINED_URLS = {
    "Graph": [
        "https://graph.microsoft.com/v1.0/users",
        "https://graph.microsoft.com/v1.0/sites",
        "https://graph.microsoft.com/v1.0/me",
        "https://graph.microsoft.com/v1.0/groups"
    ],
    "SharePoint": [
        "https://graph.microsoft.com/v1.0/sites/geekbyteonline.sharepoint.com",
        "https://graph.microsoft.com/v1.0/sites/geekbyteonline.sharepoint.com/drives",
        "https://graph.microsoft.com/v1.0/sites/geekbyteonline.sharepoint.com/lists"
    ]
}

# ---------------------------------------------------------------------------
# History / saved requests helpers
# ---------------------------------------------------------------------------
def save_history(url):
    try:
        history = []
        if os.path.exists(HISTORY_FILE):
            with open(HISTORY_FILE, 'r') as f:
                history = json.load(f)
        if url in history:
            history.remove(url)
        history.insert(0, url)
        with open(HISTORY_FILE, 'w') as f:
            json.dump(history, f)
    except Exception as e:
        logger.error("Error saving history: %s", e)

def load_history():
    try:
        if os.path.exists(HISTORY_FILE):
            with open(HISTORY_FILE, 'r') as f:
                return json.load(f)
    except Exception as e:
        logger.error("Error loading history: %s", e)
    return []

def save_request(request_data):
    try:
        saved_requests = []
        if os.path.exists(SAVED_REQUESTS_FILE):
            with open(SAVED_REQUESTS_FILE, 'r') as f:
                saved_requests = json.load(f)
        request_data['saved_at'] = datetime.now().isoformat()
        request_data['id'] = str(uuid.uuid4())[:8]
        saved_requests.insert(0, request_data)
        saved_requests = saved_requests[:50]
        with open(SAVED_REQUESTS_FILE, 'w') as f:
            json.dump(saved_requests, f, indent=2)
        return request_data['id']
    except Exception as e:
        logger.error("Error saving request: %s", e)
        return None

def load_saved_requests():
    try:
        if os.path.exists(SAVED_REQUESTS_FILE):
            with open(SAVED_REQUESTS_FILE, 'r') as f:
                return json.load(f)
    except Exception as e:
        logger.error("Error loading saved requests: %s", e)
    return []

def delete_saved_request(request_id):
    try:
        saved_requests = []
        if os.path.exists(SAVED_REQUESTS_FILE):
            with open(SAVED_REQUESTS_FILE, 'r') as f:
                saved_requests = json.load(f)
        saved_requests = [r for r in saved_requests if r.get('id') != request_id]
        with open(SAVED_REQUESTS_FILE, 'w') as f:
            json.dump(saved_requests, f, indent=2)
        return True
    except Exception as e:
        logger.error("Error deleting saved request: %s", e)
        return False

# ---------------------------------------------------------------------------
# HTML template
# ---------------------------------------------------------------------------
HTML_TEMPLATE = r"""
<!DOCTYPE html>
<html>
<head>
    <title>Graph API Explorer</title>
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <style>
        * { margin: 0; padding: 0; box-sizing: border-box; }
        body { font-family: Arial, sans-serif; font-size: 12px; background: #f5f5f5; }
        .container { max-width: 1200px; margin: 5px auto; background: white; padding: 8px; border-radius: 3px; }
        .header { background: #0078d4; color: white; padding: 6px; margin: -8px -8px 8px -8px; text-align: center; }
        .header h1 { font-size: 16px; margin: 0; }
        .top-row { display: flex; gap: 8px; margin-bottom: 8px; align-items: center; flex-wrap: wrap; }
        .auth-controls { display: flex; gap: 10px; align-items: center; font-size: 11px; flex-wrap: wrap; }
        .auth-controls input[type="radio"] { margin: 0 3px 0 8px; }
        .auth-controls select { padding: 3px; font-size: 11px; }
        .url-row { display: flex; gap: 8px; margin-bottom: 8px; align-items: center; }
        .url-input { flex: 1; width: 100%; padding: 6px; border: 1px solid #ccc; border-radius: 2px; font-size: 12px; font-family: monospace; }
        .btn { padding: 4px 8px; background: #0078d4; color: white; border: none; border-radius: 2px; cursor: pointer; font-size: 11px; }
        .btn:hover { background: #106ebe; }
        .btn-secondary { background: #6c757d; }
        .btn-secondary:hover { background: #5a6268; }
        .btn-success { background: #28a745; }
        .btn-success:hover { background: #218838; }
        .btn-danger { background: #dc3545; }
        .btn-danger:hover { background: #c82333; }
        .btn-warning { background: #ffc107; color: #212529; }
        .btn-warning:hover { background: #e0a800; }
        .token-box { background: #f8f9fa; border: 1px solid #ddd; padding: 4px; margin: 4px 0; border-radius: 2px; }
        .token-display { font-family: monospace; font-size: 10px; color: #666; word-break: break-all; max-height: 40px; overflow-y: auto; }
        .shortcuts { background: #f8f9fa; border: 1px solid #ddd; padding: 4px; margin: 4px 0; border-radius: 2px; }
        .shortcuts-header { font-weight: bold; font-size: 10px; color: #0078d4; cursor: pointer; }
        .shortcuts-content { display: none; margin-top: 4px; }
        .url-group { margin-bottom: 4px; }
        .url-group-title { font-weight: bold; font-size: 10px; color: #666; }
        .url-item { background: #fff; border: 1px solid #ddd; padding: 2px 4px; margin: 1px 0; font-size: 9px; cursor: pointer; border-radius: 1px; word-break: break-all; }
        .url-item:hover { background: #e3f2fd; }
        .history { background: #f8f9fa; border: 1px solid #ddd; padding: 4px; margin: 4px 0; border-radius: 2px; }
        .history-header { font-weight: bold; font-size: 10px; color: #0078d4; cursor: pointer; }
        .history-content { display: none; margin-top: 4px; max-height: 200px; overflow-y: auto; }
        .history-item { background: #fff; border: 1px solid #ddd; padding: 2px 4px; margin: 1px 0; font-size: 9px; cursor: pointer; border-radius: 1px; word-break: break-all; }
        .history-item:hover { background: #e3f2fd; }
        .saved-requests { background: #f8f9fa; border: 1px solid #ddd; padding: 4px; margin: 4px 0; border-radius: 2px; }
        .saved-requests-header { font-weight: bold; font-size: 10px; color: #0078d4; cursor: pointer; }
        .saved-requests-content { display: none; margin-top: 4px; max-height: 200px; overflow-y: auto; }
        .saved-item { background: #fff; border: 1px solid #ddd; padding: 3px 4px; margin: 2px 0; font-size: 9px; border-radius: 1px; }
        .saved-item-header { display: flex; justify-content: space-between; align-items: center; cursor: pointer; }
        .saved-item-method { background: #0078d4; color: white; padding: 1px 4px; border-radius: 2px; font-weight: bold; margin-right: 5px; }
        .saved-item-url { flex: 1; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
        .saved-item-actions { display: flex; gap: 3px; }
        .saved-item-details { display: none; margin-top: 4px; padding: 4px; background: #f8f9fa; border-radius: 2px; border: 1px solid #e9ecef; }
        .saved-item-detail { margin-bottom: 2px; }
        .saved-item-detail-label { font-weight: bold; color: #666; }
        .status { padding: 4px 6px; margin: 4px 0; border-radius: 2px; font-size: 11px; }
        .status-ready { background: #d1ecf1; color: #0c5460; }
        .status-loading { background: #fff3cd; color: #856404; }
        .status-success { background: #d4edda; color: #155724; }
        .status-error { background: #f8d7da; color: #721c24; }
        .response-area { border: 1px solid #ddd; border-radius: 2px; margin-top: 8px; }
        .response-header { background: #f8f9fa; padding: 4px 6px; border-bottom: 1px solid #ddd; display: flex; justify-content: space-between; align-items: center; }
        .tab-btn { padding: 2px 6px; background: #e9ecef; border: 1px solid #ccc; cursor: pointer; font-size: 10px; margin-right: 2px; }
        .tab-btn.active { background: #0078d4; color: white; }
        .response-content { padding: 6px; font-family: monospace; font-size: 10px; white-space: pre-wrap; word-break: break-word; min-height: 300px; background: #f8f9fa; }
        .request-details { background: #e8f4f8; border: 1px solid #b8daff; padding: 6px; margin: 8px 0; border-radius: 2px; font-size: 10px; }
        .request-details-header { font-weight: bold; color: #004085; cursor: pointer; display: flex; justify-content: space-between; align-items: center; }
        .request-details-content { display: none; margin-top: 6px; padding: 4px; background: white; border-radius: 2px; max-height: 200px; overflow-y: auto; }
        .request-section { margin-bottom: 8px; }
        .request-section-title { font-weight: bold; color: #0078d4; margin-bottom: 4px; border-bottom: 1px solid #dee2e6; padding-bottom: 2px; }
        .request-kv-row { display: flex; font-family: monospace; padding: 2px 0; border-bottom: 1px solid #f0f0f0; }
        .request-kv-key { font-weight: bold; min-width: 150px; color: #0066cc; }
        .request-kv-value { color: #333; word-break: break-all; }
        .request-body-preview { font-family: monospace; white-space: pre-wrap; background: #f8f9fa; padding: 4px; margin: 4px 0; max-height: 150px; overflow-y: auto; }
        .kv-section { margin-bottom: 8px; }
        .kv-header { display: flex; justify-content: space-between; align-items: center; margin-bottom: 4px; font-size: 10px; font-weight: bold; }
        .kv-controls { display: flex; gap: 4px; }
        .kv-row { display: flex; gap: 4px; margin-bottom: 3px; align-items: center; }
        .kv-key { flex: 1; padding: 3px; border: 1px solid #ccc; border-radius: 2px; font-size: 10px; min-width: 0; }
        .kv-value { flex: 2; padding: 3px; border: 1px solid #ccc; border-radius: 2px; font-size: 10px; min-width: 0; }
        .kv-remove { background: #dc3545; color: white; border: none; border-radius: 2px; cursor: pointer; padding: 3px 6px; font-size: 10px; }
        .kv-remove:hover { background: #c82333; }
        .table-view { display: none; width: 100%; overflow: auto; max-height: 400px; }
        .table-toolbar { display: none; background: #f8f9fa; border: 1px solid #ddd; border-radius: 2px; padding: 4px 6px; margin-bottom: 4px; }
        .table-toolbar-row { display: flex; align-items: center; gap: 6px; flex-wrap: wrap; margin-bottom: 4px; }
        .table-toolbar-row:last-child { margin-bottom: 0; }
        .table-toolbar-label { font-weight: bold; font-size: 10px; color: #0078d4; }
        .column-selector { display: flex; flex-wrap: wrap; gap: 2px 8px; max-height: 80px; overflow-y: auto; padding: 3px; background: #fff; border: 1px solid #e9ecef; border-radius: 2px; width: 100%; }
        .column-selector label { font-size: 10px; display: inline-flex; align-items: center; gap: 2px; cursor: pointer; white-space: nowrap; }
        .column-selector input[type="checkbox"] { margin: 0; }
        .data-table { width: 100%; border-collapse: collapse; font-family: Arial, sans-serif; font-size: 10px; }
        .data-table th { background-color: #0078d4; color: white; padding: 4px 8px; text-align: left; position: sticky; top: 0; white-space: nowrap; }
        .data-table td { padding: 4px 8px; border: 1px solid #ddd; vertical-align: top; }
        .data-table tr:nth-child(even) { background-color: #f2f2f2; }
        .data-table tr:hover { background-color: #e3f2fd; }
        .json-value { font-family: monospace; }
        .json-string { color: #d14; }
        .json-number { color: #099; }
        .json-boolean { color: #00c; }
        .json-null { color: #999; }
        .json-object { color: #708; }
        .json-array { color: #708; }
        .nested-table { width: 100%; margin: 0; padding: 0; border: none; }
        .nested-table td { border: none; padding: 2px 4px; }
        .expand-btn { cursor: pointer; color: #0078d4; font-weight: bold; margin-right: 5px; }
        .grid-3 { display: grid; grid-template-columns: 1fr 1fr 1fr; gap: 4px; }
        @media (max-width: 768px) {
            .top-row { flex-direction: column; align-items: flex-start; }
            .auth-controls { flex-wrap: wrap; }
            .grid-3 { grid-template-columns: 1fr; }
            .kv-row { flex-direction: column; }
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>Graph API Explorer</h1>
        </div>

        <div class="top-row">
            <div class="auth-controls">
                <strong>Method:</strong>
                <select id="http-method" style="padding: 3px; font-size: 11px;">
                    <option value="GET">GET</option>
                    <option value="POST">POST</option>
                    <option value="PUT">PUT</option>
                    <option value="PATCH">PATCH</option>
                    <option value="DELETE">DELETE</option>
                </select>

                <strong>Tenant:</strong>
                {% for t in tenant_list %}
                <label><input type="radio" name="tenant" value="{{ t.key }}" {% if t.checked %}checked{% endif %}>{{ t.name }}</label>
                {% endfor %}

                <strong>Auth:</strong>
                <label><input type="radio" name="auth-method" value="certificate" checked>Cert</label>
                <label><input type="radio" name="auth-method" value="secret">Secret</label>

                <strong>Scope:</strong>
                <label><input type="radio" name="scope" value="graph" checked>Graph</label>
                <label><input type="radio" name="scope" value="sharepoint">SP</label>
            </div>
        </div>

        <div class="url-row">
            <input type="text" id="api-url" class="url-input" value="https://graph.microsoft.com/v1.0/users" placeholder="Enter API URL">
            <button class="btn" onclick="callApi()">Send</button>
        </div>

        <div id="post-options" style="margin-bottom: 8px;">
            <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 8px;">
                <div class="kv-section">
                    <div class="kv-header">
                        <span>Headers</span>
                        <div class="kv-controls">
                            <button class="btn btn-success" onclick="addHeaderRow()" style="font-size: 9px; padding: 2px 4px;">+ Add</button>
                            <button class="btn btn-secondary" onclick="addCommonHeaders()" style="font-size: 9px; padding: 2px 4px;">Common</button>
                            <button class="btn btn-danger" onclick="clearAllHeaders()" style="font-size: 9px; padding: 2px 4px;">Clear</button>
                        </div>
                    </div>
                    <div id="headers-container"></div>
                </div>

                <div class="kv-section" id="body-section">
                    <div class="kv-header">
                        <span>Body (for POST/PUT/PATCH)</span>
                        <div class="kv-controls">
                            <button class="btn btn-success" onclick="addBodyRow()" style="font-size: 9px; padding: 2px 4px;">+ Add</button>
                            <button class="btn btn-secondary" onclick="addCommonBody()" style="font-size: 9px; padding: 2px 4px;">Common</button>
                            <button class="btn btn-danger" onclick="clearAllBody()" style="font-size: 9px; padding: 2px 4px;">Clear</button>
                        </div>
                    </div>
                    <div id="body-container"></div>
                </div>
            </div>
        </div>

        <div class="token-box">
            <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 2px;">
                <div style="font-size: 10px; font-weight: bold;">Token:</div>
                <div>
                    <button class="btn" onclick="copyToken()" style="font-size: 9px; padding: 2px 4px;">Copy</button>
                    <button class="btn" onclick="refreshToken()" style="font-size: 9px; padding: 2px 4px;">Refresh</button>
                </div>
            </div>
            <div class="token-display" id="token-display">No token obtained yet</div>
        </div>

        <div class="grid-3">
            <div class="shortcuts">
                <div class="shortcuts-header" onclick="toggleSection('shortcuts')">Quick URLs</div>
                <div class="shortcuts-content" id="shortcuts-content">
                    {% for category, urls in predefined_urls.items() %}
                    <div class="url-group">
                        <div class="url-group-title">{{ category }}</div>
                        {% for url in urls %}
                        <div class="url-item" onclick="setUrl('{{ url }}')">{{ url }}</div>
                        {% endfor %}
                    </div>
                    {% endfor %}
                </div>
            </div>

            <div class="history">
                <div class="history-header" onclick="toggleSection('history')">History <span id="history-count">(0)</span></div>
                <div class="history-content" id="history-content">
                    <div style="color: #666; text-align: center; padding: 10px; font-size: 9px;">No history</div>
                </div>
            </div>

            <div class="saved-requests">
                <div class="saved-requests-header" onclick="toggleSection('saved-requests')">Saved Requests <span id="saved-count">(0)</span></div>
                <div class="saved-requests-content" id="saved-requests-content">
                    <div style="color: #666; text-align: center; padding: 10px; font-size: 9px;">No saved requests</div>
                </div>
            </div>
        </div>

        <div id="status" class="status status-ready">Ready</div>

        <div id="request-details" class="request-details" style="display: none;">
            <div class="request-details-header" onclick="toggleRequestDetails()">
                <span>Request Details</span>
                <span id="request-details-arrow">&#9660;</span>
            </div>
            <div class="request-details-content" id="request-details-content"></div>
        </div>

        <div class="response-area">
            <div class="response-header">
                <div>
                    <button class="tab-btn active" onclick="switchTab('formatted')">Formatted</button>
                    <button class="tab-btn" onclick="switchTab('raw')">Raw</button>
                    <button class="tab-btn" onclick="switchTab('table')">Table</button>
                </div>
                <div>
                    <button class="btn btn-warning" onclick="saveCurrentRequest()" style="font-size: 9px; padding: 2px 4px; margin-right: 5px;">Save Request</button>
                    <button class="btn" onclick="copyResponse()">Copy</button>
                </div>
            </div>

            <div class="table-toolbar" id="table-toolbar">
                <div class="table-toolbar-row">
                    <span class="table-toolbar-label">Columns:</span>
                    <button class="btn btn-success" onclick="selectAllColumns()" style="font-size: 9px; padding: 2px 6px;">Select All</button>
                    <button class="btn btn-secondary" onclick="clearAllColumns()" style="font-size: 9px; padding: 2px 6px;">Clear All</button>
                    <button class="btn" onclick="applyColumnSelection()" style="font-size: 9px; padding: 2px 6px;">Apply</button>
                    <span id="column-count-label" style="font-size: 10px; color: #666; margin-left: 4px;"></span>
                </div>
                <div class="table-toolbar-row">
                    <div class="column-selector" id="column-selector">
                        <span style="font-size: 10px; color: #999;">Run a request and switch to Table view to see columns</span>
                    </div>
                </div>
                <div class="table-toolbar-row">
                    <button class="btn btn-warning" onclick="exportTableToCSV()" style="font-size: 10px; padding: 3px 8px;">Export to CSV</button>
                    <span style="font-size: 10px; color: #666;">Exports only the checked columns &amp; all rows</span>
                </div>
            </div>

            <div class="response-content" id="response-formatted">Response will appear here...</div>
            <div class="response-content" id="response-raw" style="display: none;">Raw response will appear here...</div>
            <div class="response-content table-view" id="response-table">
                <table class="data-table" id="data-table"></table>
            </div>
        </div>
    </div>

    <script>
        var currentResponse = '';
        var currentRawResponse = '';
        var currentJsonData = null;
        var activeTab = 'formatted';
        var currentToken = '';
        var currentRequestData = null;

        var currentTableColumns = [];
        var visibleTableColumns = [];
        var currentTableRows = [];

        window.apiHistory = [];
        window.savedRequests = [];

        fetch('/load_history')
            .then(function(r){ return r.json(); })
            .then(function(history){ window.apiHistory = history; renderHistory(); })
            .catch(function(e){ console.error('history load', e); });

        fetch('/load_saved_requests')
            .then(function(r){ return r.json(); })
            .then(function(saved){ window.savedRequests = saved; renderSavedRequests(); })
            .catch(function(e){ console.error('saved load', e); });

        document.getElementById('http-method').addEventListener('change', function() {
            var bodySection = document.getElementById('body-section');
            var method = this.value;
            bodySection.style.opacity = (method === 'POST' || method === 'PUT' || method === 'PATCH') ? '1' : '0.5';
        });

        function setUrl(url) {
            document.getElementById('api-url').value = url;
        }

        function toggleSection(sectionName) {
            var content = document.getElementById(sectionName + '-content');
            var isVisible = content.style.display === 'block';
            var all = document.querySelectorAll('.shortcuts-content, .history-content, .saved-requests-content');
            for (var i = 0; i < all.length; i++) { all[i].style.display = 'none'; }
            if (!isVisible) { content.style.display = 'block'; }
        }

        function toggleRequestDetails() {
            var content = document.getElementById('request-details-content');
            var arrow = document.getElementById('request-details-arrow');
            if (content.style.display === 'none' || !content.style.display) {
                content.style.display = 'block';
                arrow.innerHTML = '&#9650;';
            } else {
                content.style.display = 'none';
                arrow.innerHTML = '&#9660;';
            }
        }

        function displayRequestDetails(headers, body, method, url, authMethod, scope, tenant) {
            var detailsDiv = document.getElementById('request-details');
            var contentDiv = document.getElementById('request-details-content');
            var html = '';
            html += '<div class="request-section"><div class="request-section-title">Request Information</div>';
            html += '<div class="request-kv-row"><div class="request-kv-key">Method:</div><div class="request-kv-value">' + escapeHtml(method) + '</div></div>';
            html += '<div class="request-kv-row"><div class="request-kv-key">URL:</div><div class="request-kv-value">' + escapeHtml(url) + '</div></div>';
            html += '<div class="request-kv-row"><div class="request-kv-key">Tenant:</div><div class="request-kv-value">' + escapeHtml(tenant) + '</div></div>';
            html += '<div class="request-kv-row"><div class="request-kv-key">Auth Method:</div><div class="request-kv-value">' + escapeHtml(authMethod) + '</div></div>';
            html += '<div class="request-kv-row"><div class="request-kv-key">Scope:</div><div class="request-kv-value">' + escapeHtml(scope) + '</div></div>';
            html += '</div>';

            html += '<div class="request-section"><div class="request-section-title">Headers</div>';
            if (headers && Object.keys(headers).length > 0) {
                for (var k in headers) {
                    if (headers.hasOwnProperty(k)) {
                        html += '<div class="request-kv-row"><div class="request-kv-key">' + escapeHtml(k) + ':</div><div class="request-kv-value">' + escapeHtml(headers[k]) + '</div></div>';
                    }
                }
            } else {
                html += '<div class="request-kv-row"><div class="request-kv-value" style="color:#999;">No custom headers</div></div>';
            }
            html += '</div>';

            if (body && Object.keys(body).length > 0) {
                html += '<div class="request-section"><div class="request-section-title">Request Body</div><div class="request-body-preview">' + escapeHtml(JSON.stringify(body, null, 2)) + '</div></div>';
            } else if (method === 'POST' || method === 'PUT' || method === 'PATCH') {
                html += '<div class="request-section"><div class="request-section-title">Request Body</div><div class="request-kv-row"><div class="request-kv-value" style="color:#999;">No body provided</div></div></div>';
            }
            contentDiv.innerHTML = html;
            detailsDiv.style.display = 'block';
        }

        function switchTab(tabName) {
            var tabs = document.querySelectorAll('.tab-btn');
            var formattedDiv = document.getElementById('response-formatted');
            var rawDiv = document.getElementById('response-raw');
            var tableView = document.getElementById('response-table');
            var toolbar = document.getElementById('table-toolbar');
            for (var i = 0; i < tabs.length; i++) { tabs[i].classList.remove('active'); }
            if (tabName === 'formatted') {
                tabs[0].classList.add('active');
                formattedDiv.style.display = 'block';
                rawDiv.style.display = 'none';
                tableView.style.display = 'none';
                toolbar.style.display = 'none';
                activeTab = 'formatted';
            } else if (tabName === 'raw') {
                tabs[1].classList.add('active');
                formattedDiv.style.display = 'none';
                rawDiv.style.display = 'block';
                tableView.style.display = 'none';
                toolbar.style.display = 'none';
                activeTab = 'raw';
            } else {
                tabs[2].classList.add('active');
                formattedDiv.style.display = 'none';
                rawDiv.style.display = 'none';
                tableView.style.display = 'block';
                toolbar.style.display = 'block';
                activeTab = 'table';
                renderTable();
                renderColumnSelector();
            }
        }

        function updateTokenDisplay(token) {
            var tokenDisplay = document.getElementById('token-display');
            if (token) {
                currentToken = token;
                var truncated = token.length > 40 ? token.substring(0, 20) + '...' + token.substring(token.length - 20) : token;
                tokenDisplay.textContent = truncated;
                tokenDisplay.title = token;
            } else {
                tokenDisplay.textContent = 'Failed to obtain token';
                tokenDisplay.title = '';
            }
        }

        function copyToken() {
            if (currentToken) {
                navigator.clipboard.writeText(currentToken).then(function(){
                    setStatus('success', 'Token copied!');
                    setTimeout(function(){ setStatus('ready', 'Ready'); }, 2000);
                });
            } else {
                setStatus('error', 'No token to copy');
            }
        }

        function refreshToken() {
            setStatus('loading', 'Refreshing token...');
            var authMethod = document.querySelector('input[name="auth-method"]:checked').value;
            var scope = document.querySelector('input[name="scope"]:checked').value;
            var tenant = document.querySelector('input[name="tenant"]:checked').value;
            fetch('/get_token', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ auth_method: authMethod, scope: scope, tenant: tenant, force_refresh: true })
            })
            .then(function(res){ return res.json(); })
            .then(function(data){
                if (data.token) { updateTokenDisplay(data.token); setStatus('success', 'Token refreshed'); }
                else { setStatus('error', 'Failed to refresh token'); }
            })
            .catch(function(){ setStatus('error', 'Token refresh failed'); });
        }

        function addHeaderRow() {
            var container = document.getElementById('headers-container');
            var row = document.createElement('div');
            row.className = 'kv-row';
            row.innerHTML = '<input type="text" class="kv-key" placeholder="Header name"><input type="text" class="kv-value" placeholder="Header value"><button class="kv-remove" onclick="removeRow(this)">x</button>';
            container.appendChild(row);
        }

        function addBodyRow() {
            var container = document.getElementById('body-container');
            var row = document.createElement('div');
            row.className = 'kv-row';
            row.innerHTML = '<input type="text" class="kv-key" placeholder="Property name"><input type="text" class="kv-value" placeholder="Property value"><button class="kv-remove" onclick="removeRow(this)">x</button>';
            container.appendChild(row);
        }

        function removeRow(button) { button.parentElement.remove(); }

        function clearAllHeaders() {
            document.getElementById('headers-container').innerHTML = '';
            addHeaderRow();
        }

        function clearAllBody() {
            document.getElementById('body-container').innerHTML = '';
            addBodyRow();
        }

        function addCommonHeaders() {
            var commonHeaders = [
                { key: 'Content-Type', value: 'application/json' },
                { key: 'Accept', value: 'application/json' },
                { key: 'User-Agent', value: 'GraphAPI-Explorer' }
            ];
            var container = document.getElementById('headers-container');
            container.innerHTML = '';
            for (var i = 0; i < commonHeaders.length; i++) {
                var h = commonHeaders[i];
                var row = document.createElement('div');
                row.className = 'kv-row';
                row.innerHTML = '<input type="text" class="kv-key" value="' + escapeAttr(h.key) + '"><input type="text" class="kv-value" value="' + escapeAttr(h.value) + '"><button class="kv-remove" onclick="removeRow(this)">x</button>';
                container.appendChild(row);
            }
        }

        function addCommonBody() {
            var commonBody = [
                { key: 'displayName', value: 'New Item' },
                { key: 'description', value: 'Created via API' }
            ];
            var container = document.getElementById('body-container');
            container.innerHTML = '';
            for (var i = 0; i < commonBody.length; i++) {
                var b = commonBody[i];
                var row = document.createElement('div');
                row.className = 'kv-row';
                row.innerHTML = '<input type="text" class="kv-key" value="' + escapeAttr(b.key) + '"><input type="text" class="kv-value" value="' + escapeAttr(b.value) + '"><button class="kv-remove" onclick="removeRow(this)">x</button>';
                container.appendChild(row);
            }
        }

        function getHeadersFromUI() {
            var headers = {};
            var rows = document.querySelectorAll('#headers-container .kv-row');
            for (var i = 0; i < rows.length; i++) {
                var k = rows[i].querySelector('.kv-key').value.trim();
                var v = rows[i].querySelector('.kv-value').value.trim();
                if (k && v) headers[k] = v;
            }
            return headers;
        }

        function getBodyFromUI() {
            var body = {};
            var rows = document.querySelectorAll('#body-container .kv-row');
            for (var i = 0; i < rows.length; i++) {
                var k = rows[i].querySelector('.kv-key').value.trim();
                var v = rows[i].querySelector('.kv-value').value.trim();
                if (k && v) {
                    try { body[k] = JSON.parse(v); } catch (e) { body[k] = v; }
                }
            }
            return body;
        }

        function callApi() {
            var url = document.getElementById('api-url').value.trim();
            var method = document.getElementById('http-method').value;
            var authMethod = document.querySelector('input[name="auth-method"]:checked').value;
            var scope = document.querySelector('input[name="scope"]:checked').value;
            var tenant = document.querySelector('input[name="tenant"]:checked').value;
            var formattedResponseDiv = document.getElementById('response-formatted');
            var rawResponseDiv = document.getElementById('response-raw');

            if (!url) { setStatus('error', 'Enter URL'); return; }

            var headers = getHeadersFromUI();
            var body = getBodyFromUI();

            displayRequestDetails(headers, body, method, url, authMethod, scope, tenant);

            setStatus('loading', 'Sending...');
            formattedResponseDiv.textContent = 'Loading...';
            rawResponseDiv.textContent = 'Loading...';

            currentTableColumns = [];
            visibleTableColumns = [];
            currentTableRows = [];
            renderColumnSelector();

            fetch('/call_graph', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({
                    url: url, method: method, auth_method: authMethod, scope: scope,
                    tenant: tenant, headers: headers,
                    body: Object.keys(body).length > 0 ? body : null
                })
            })
            .then(function(res){ return res.json(); })
            .then(function(data){
                if (data.token) updateTokenDisplay(data.token);
                currentRequestData = {
                    url: url, method: method, auth_method: authMethod, scope: scope,
                    tenant: tenant, headers: headers,
                    body: Object.keys(body).length > 0 ? body : null,
                    response: data.response, status_code: data.status_code,
                    formatted_response: data.formatted_response, raw_response: data.raw_response
                };
                if (data.error) {
                    setStatus('error', 'Error: ' + data.error);
                    var err = JSON.stringify(data, null, 2);
                    formattedResponseDiv.textContent = err;
                    rawResponseDiv.textContent = err;
                    currentResponse = err; currentRawResponse = err; currentJsonData = null;
                } else {
                    setStatus('success', 'Success (' + data.status_code + ')');
                    currentRawResponse = data.raw_response || JSON.stringify(data.response, null, 2);
                    currentResponse = data.formatted_response || JSON.stringify(data.response, null, 2);
                    currentJsonData = data.response;
                    formattedResponseDiv.textContent = currentResponse;
                    rawResponseDiv.textContent = currentRawResponse;
                    if (data.status_code < 400) addToHistory(url);
                    resetTableDataFromJson();
                    if (activeTab === 'table') { renderTable(); renderColumnSelector(); }
                }
            })
            .catch(function(err){
                setStatus('error', 'Request failed');
                var msg = 'Error: ' + err.message;
                formattedResponseDiv.textContent = msg;
                rawResponseDiv.textContent = msg;
                currentResponse = msg; currentRawResponse = msg; currentJsonData = null;
            });
        }

        function saveCurrentRequest() {
            if (!currentRequestData) { setStatus('error', 'No request to save. Make an API call first.'); return; }
            setStatus('loading', 'Saving request...');
            fetch('/save_request', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify(currentRequestData)
            })
            .then(function(res){ return res.json(); })
            .then(function(data){
                if (data.success) {
                    setStatus('success', 'Request saved successfully!');
                    fetch('/load_saved_requests').then(function(r){ return r.json(); }).then(function(saved){ window.savedRequests = saved; renderSavedRequests(); });
                } else { setStatus('error', 'Failed to save request: ' + data.error); }
            })
            .catch(function(){ setStatus('error', 'Failed to save request'); });
        }

        function loadSavedRequest(requestId) {
            var savedRequest = null;
            for (var i = 0; i < window.savedRequests.length; i++) {
                if (window.savedRequests[i].id === requestId) { savedRequest = window.savedRequests[i]; break; }
            }
            if (!savedRequest) { setStatus('error', 'Saved request not found'); return; }
            document.getElementById('api-url').value = savedRequest.url;
            document.getElementById('http-method').value = savedRequest.method;
            var radios = document.querySelectorAll('input[name="tenant"]');
            for (var i = 0; i < radios.length; i++) { if (radios[i].value === savedRequest.tenant) radios[i].checked = true; }
            radios = document.querySelectorAll('input[name="auth-method"]');
            for (var i = 0; i < radios.length; i++) { if (radios[i].value === savedRequest.auth_method) radios[i].checked = true; }
            radios = document.querySelectorAll('input[name="scope"]');
            for (var i = 0; i < radios.length; i++) { if (radios[i].value === savedRequest.scope) radios[i].checked = true; }
            clearAllHeaders();
            if (savedRequest.headers) {
                for (var k in savedRequest.headers) {
                    if (savedRequest.headers.hasOwnProperty(k)) {
                        addHeaderRow();
                        var rows = document.querySelectorAll('#headers-container .kv-row');
                        var last = rows[rows.length - 1];
                        last.querySelector('.kv-key').value = k;
                        last.querySelector('.kv-value').value = savedRequest.headers[k];
                    }
                }
            }
            clearAllBody();
            if (savedRequest.body) {
                for (var k in savedRequest.body) {
                    if (savedRequest.body.hasOwnProperty(k)) {
                        addBodyRow();
                        var rows = document.querySelectorAll('#body-container .kv-row');
                        var last = rows[rows.length - 1];
                        last.querySelector('.kv-key').value = k;
                        var v = savedRequest.body[k];
                        last.querySelector('.kv-value').value = (typeof v === 'object') ? JSON.stringify(v) : v;
                    }
                }
            }
            setStatus('success', 'Request loaded successfully!');
        }

        function deleteSavedRequest(requestId) {
            if (!confirm('Delete this saved request?')) return;
            fetch('/delete_saved_request', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ request_id: requestId })
            })
            .then(function(res){ return res.json(); })
            .then(function(data){
                if (data.success) {
                    setStatus('success', 'Request deleted successfully!');
                    fetch('/load_saved_requests').then(function(r){ return r.json(); }).then(function(saved){ window.savedRequests = saved; renderSavedRequests(); });
                } else { setStatus('error', 'Failed to delete: ' + data.error); }
            })
            .catch(function(){ setStatus('error', 'Failed to delete request'); });
        }

        function setStatus(type, message) {
            var statusDiv = document.getElementById('status');
            statusDiv.className = 'status status-' + type;
            statusDiv.textContent = message;
        }

        function addToHistory(url) {
            if (!window.apiHistory) window.apiHistory = [];
            window.apiHistory = window.apiHistory.filter(function(item){ return item !== url; });
            window.apiHistory.unshift(url);
            fetch('/save_history', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ url: url })
            }).catch(function(e){ console.error('history save', e); });
            renderHistory();
        }

        function renderHistory() {
            var container = document.getElementById('history-content');
            var countSpan = document.getElementById('history-count');
            var history = window.apiHistory || [];
            countSpan.textContent = '(' + history.length + ')';
            if (history.length === 0) {
                container.innerHTML = '<div style="color:#666;text-align:center;padding:10px;font-size:9px;">No history</div>';
                return;
            }
            container.innerHTML = '';
            for (var i = 0; i < history.length; i++) {
                var div = document.createElement('div');
                div.className = 'history-item';
                div.textContent = history[i];
                (function(u){ div.onclick = function(){ setUrl(u); }; })(history[i]);
                container.appendChild(div);
            }
        }

        function renderSavedRequests() {
            var container = document.getElementById('saved-requests-content');
            var countSpan = document.getElementById('saved-count');
            var saved = window.savedRequests || [];
            countSpan.textContent = '(' + saved.length + ')';
            if (saved.length === 0) {
                container.innerHTML = '<div style="color:#666;text-align:center;padding:10px;font-size:9px;">No saved requests</div>';
                return;
            }
            container.innerHTML = '';
            for (var i = 0; i < saved.length; i++) {
                (function(request){
                    var item = document.createElement('div');
                    item.className = 'saved-item';
                    var header = document.createElement('div');
                    header.className = 'saved-item-header';
                    header.innerHTML = '<div style="display:flex;align-items:center;flex:1;min-width:0;"><span class="saved-item-method">' + escapeHtml(request.method) + '</span><span class="saved-item-url" title="' + escapeAttr(request.url) + '">' + escapeHtml(request.url) + '</span></div><div class="saved-item-actions"><button class="btn btn-success" style="font-size:8px;padding:1px 3px;">Load</button> <button class="btn btn-danger" style="font-size:8px;padding:1px 3px;">Delete</button></div>';
                    var btns = header.querySelectorAll('button');
                    btns[0].onclick = function(e){ e.stopPropagation(); loadSavedRequest(request.id); };
                    btns[1].onclick = function(e){ e.stopPropagation(); deleteSavedRequest(request.id); };
                    var details = document.createElement('div');
                    details.className = 'saved-item-details';
                    details.innerHTML = '<div class="saved-item-detail"><span class="saved-item-detail-label">Status:</span> ' + escapeHtml(String(request.status_code)) + '</div><div class="saved-item-detail"><span class="saved-item-detail-label">Saved:</span> ' + escapeHtml(new Date(request.saved_at).toLocaleString()) + '</div><div class="saved-item-detail"><span class="saved-item-detail-label">Tenant:</span> ' + escapeHtml(request.tenant) + '</div><div class="saved-item-detail"><span class="saved-item-detail-label">Auth:</span> ' + escapeHtml(request.auth_method) + '</div>';
                    header.onclick = function(){ details.style.display = (details.style.display === 'block') ? 'none' : 'block'; };
                    item.appendChild(header);
                    item.appendChild(details);
                    container.appendChild(item);
                })(saved[i]);
            }
        }

        function copyResponse() {
            var responseText;
            if (activeTab === 'formatted') responseText = currentResponse;
            else if (activeTab === 'raw') responseText = currentRawResponse;
            else responseText = document.getElementById('data-table').outerHTML;
            navigator.clipboard.writeText(responseText).then(function(){
                setStatus('success', 'Copied!');
                setTimeout(function(){ setStatus('ready', 'Ready'); }, 2000);
            });
        }

        function resetTableDataFromJson() {
            currentTableColumns = [];
            visibleTableColumns = [];
            currentTableRows = [];
            if (!currentJsonData) return;
            var items = null;
            if (Array.isArray(currentJsonData)) items = currentJsonData;
            else if (currentJsonData.value && Array.isArray(currentJsonData.value)) items = currentJsonData.value;
            if (!items || items.length === 0) return;
            var propSet = {};
            for (var i = 0; i < items.length; i++) {
                var it = items[i];
                if (it && typeof it === 'object') {
                    for (var k in it) { if (it.hasOwnProperty(k)) propSet[k] = true; }
                }
            }
            currentTableColumns = Object.keys(propSet);
            visibleTableColumns = currentTableColumns.slice();
            currentTableRows = items;
        }

        function renderColumnSelector() {
            var selector = document.getElementById('column-selector');
            var countLabel = document.getElementById('column-count-label');
            if (!currentTableColumns || currentTableColumns.length === 0) {
                selector.innerHTML = '<span style="font-size:10px;color:#999;">Run a request and switch to Table view to see columns</span>';
                countLabel.textContent = '';
                return;
            }
            selector.innerHTML = '';
            for (var i = 0; i < currentTableColumns.length; i++) {
                var col = currentTableColumns[i];
                var checked = visibleTableColumns.indexOf(col) !== -1;
                var label = document.createElement('label');
                label.innerHTML = '<input type="checkbox" data-col="' + escapeAttr(col) + '"' + (checked ? ' checked' : '') + '> ' + escapeHtml(col);
                selector.appendChild(label);
            }
            countLabel.textContent = visibleTableColumns.length + ' of ' + currentTableColumns.length + ' columns';
        }

        function selectAllColumns() {
            visibleTableColumns = currentTableColumns.slice();
            renderColumnSelector();
            if (activeTab === 'table') renderTable();
        }

        function clearAllColumns() {
            visibleTableColumns = [];
            renderColumnSelector();
            if (activeTab === 'table') renderTable();
        }

        function applyColumnSelection() {
            var selector = document.getElementById('column-selector');
            var boxes = selector.querySelectorAll('input[type="checkbox"]:checked');
            var newVisible = [];
            for (var i = 0; i < boxes.length; i++) newVisible.push(boxes[i].getAttribute('data-col'));
            visibleTableColumns = newVisible;
            renderColumnSelector();
            if (activeTab === 'table') renderTable();
            setStatus('success', 'Showing ' + visibleTableColumns.length + ' column(s)');
            setTimeout(function(){ setStatus('ready', 'Ready'); }, 1500);
        }

        function renderTable() {
            var table = document.getElementById('data-table');
            table.innerHTML = '';
            if (!currentJsonData) { table.innerHTML = '<tr><td>No data available</td></tr>'; return; }
            try {
                if (currentTableRows && currentTableRows.length > 0) {
                    renderArrayAsTable(table, currentTableRows, visibleTableColumns);
                } else if (typeof currentJsonData === 'object') {
                    renderObjectAsTable(table, currentJsonData);
                } else {
                    table.innerHTML = '<tr><td>Data format not supported</td></tr>';
                }
            } catch (e) {
                console.error('renderTable', e);
                table.innerHTML = '<tr><td>Error rendering table</td></tr>';
            }
        }

        function renderArrayAsTable(table, items, columns) {
            if (!items || items.length === 0) { table.innerHTML = '<tr><td>No data available</td></tr>'; return; }
            if (!columns || columns.length === 0) { table.innerHTML = '<tr><td>No columns selected</td></tr>'; return; }
            var headerRow = document.createElement('tr');
            for (var c = 0; c < columns.length; c++) {
                var th = document.createElement('th');
                th.textContent = columns[c];
                headerRow.appendChild(th);
            }
            table.appendChild(headerRow);
            for (var i = 0; i < items.length; i++) {
                var row = document.createElement('tr');
                for (var c = 0; c < columns.length; c++) {
                    var td = document.createElement('td');
                    var val = items[i] ? items[i][columns[c]] : undefined;
                    td.innerHTML = formatValueForTable(val, columns[c]);
                    row.appendChild(td);
                }
                table.appendChild(row);
            }
        }

        function renderObjectAsTable(table, obj, depth) {
            depth = depth || 0;
            if (!obj || Object.keys(obj).length === 0) { table.innerHTML = '<tr><td>No data available</td></tr>'; return; }
            if (depth === 0) {
                var headerRow = document.createElement('tr');
                var th1 = document.createElement('th'); th1.textContent = 'Property';
                var th2 = document.createElement('th'); th2.textContent = 'Value';
                headerRow.appendChild(th1); headerRow.appendChild(th2);
                table.appendChild(headerRow);
            }
            for (var key in obj) {
                if (!obj.hasOwnProperty(key)) continue;
                var row = document.createElement('tr');
                var tdKey = document.createElement('td');
                tdKey.textContent = key;
                row.appendChild(tdKey);
                var tdValue = document.createElement('td');
                tdValue.innerHTML = formatValueForTable(obj[key], key);
                row.appendChild(tdValue);
                table.appendChild(row);
            }
        }

        function formatValueForTable(value, key) {
            if (value === undefined || value === null) return '<span class="json-value json-null">null</span>';
            if (typeof value === 'string') return '<span class="json-value json-string">"' + escapeHtml(value) + '"</span>';
            if (typeof value === 'number') return '<span class="json-value json-number">' + value + '</span>';
            if (typeof value === 'boolean') return '<span class="json-value json-boolean">' + value + '</span>';
            if (Array.isArray(value)) {
                if (value.length === 0) return '<span class="json-value json-array">[ ]</span>';
                return '<span class="json-value json-array">' + escapeHtml(JSON.stringify(value)) + '</span>';
            }
            if (typeof value === 'object') return '<span class="json-value json-object">' + escapeHtml(JSON.stringify(value)) + '</span>';
            return escapeHtml(String(value));
        }

        function exportTableToCSV() {
            if (!currentTableRows || currentTableRows.length === 0) {
                setStatus('error', 'No table data to export. Run a request and switch to Table view.');
                return;
            }
            if (!visibleTableColumns || visibleTableColumns.length === 0) {
                setStatus('error', 'No columns selected to export.');
                return;
            }
            var columns = visibleTableColumns;
            var headerLine = columns.map(function(c){ return csvEscape(c); }).join(',');
            var dataLines = [];
            for (var i = 0; i < currentTableRows.length; i++) {
                var row = currentTableRows[i];
                var cells = [];
                for (var c = 0; c < columns.length; c++) {
                    var val = row ? row[columns[c]] : undefined;
                    cells.push(csvEscape(csvCellValue(val)));
                }
                dataLines.push(cells.join(','));
            }
            var csvContent = '\uFEFF' + [headerLine].concat(dataLines).join('\r\n');
            var blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
            var link = document.createElement('a');
            var url = URL.createObjectURL(blob);
            var ts = new Date().toISOString().replace(/[:.]/g, '-').slice(0, 19);
            link.setAttribute('href', url);
            link.setAttribute('download', 'graph_export_' + ts + '.csv');
            document.body.appendChild(link);
            link.click();
            document.body.removeChild(link);
            URL.revokeObjectURL(url);
            setStatus('success', 'Exported ' + currentTableRows.length + ' rows x ' + columns.length + ' columns');
            setTimeout(function(){ setStatus('ready', 'Ready'); }, 2500);
        }

        function csvCellValue(val) {
            if (val === undefined || val === null) return '';
            if (typeof val === 'string') return val;
            if (typeof val === 'number' || typeof val === 'boolean') return String(val);
            try { return JSON.stringify(val); } catch (e) { return String(val); }
        }

        function csvEscape(value) {
            if (value === undefined || value === null) return '';
            var s = String(value);
            if (/[",\r\n]/.test(s)) s = '"' + s.replace(/"/g, '""') + '"';
            return s;
        }

        function escapeHtml(unsafe) {
            return String(unsafe)
                .replace(/&/g, '&amp;')
                .replace(/</g, '&lt;')
                .replace(/>/g, '&gt;')
                .replace(/"/g, '&quot;')
                .replace(/'/g, '&#039;');
        }

        function escapeAttr(unsafe) {
            return String(unsafe).replace(/"/g, '&quot;').replace(/'/g, '&#039;');
        }

        document.getElementById('api-url').addEventListener('keypress', function(e){
            if (e.key === 'Enter') callApi();
        });

        // Initialize default rows on load
        addCommonHeaders();
        addBodyRow();
        document.getElementById('data-table').innerHTML = '<tr><td>Make a request to see data in table view</td></tr>';
    </script>
</body>
</html>
"""

# ---------------------------------------------------------------------------
# Routes
# ---------------------------------------------------------------------------
@app.route('/')
def index():
    # Build a plain list for the template (no template-side conditionals)
    tenant_list = []
    for key, data in TENANTS.items():
        tenant_list.append({
            "key": key,
            "name": data.get("name", key),
            "checked": (key == DEFAULT_TENANT),
        })
    return render_template_string(
        HTML_TEMPLATE,
        predefined_urls=PREDEFINED_URLS,
        tenant_list=tenant_list,
    )

@app.route('/load_history')
def get_history():
    return jsonify(load_history())

@app.route('/save_history', methods=['POST'])
def save_history_endpoint():
    try:
        data = request.get_json(silent=True) or {}
        url = data.get('url')
        if not url:
            return jsonify({"error": "URL not provided"}), 400
        save_history(url)
        return jsonify({"message": "URL saved successfully"})
    except Exception as e:
        logger.exception("save_history failed")
        return jsonify({"error": str(e)}), 500

@app.route('/load_saved_requests')
def get_saved_requests():
    return jsonify(load_saved_requests())

@app.route('/save_request', methods=['POST'])
def save_request_endpoint():
    try:
        data = request.get_json(silent=True) or {}
        if not data:
            return jsonify({"success": False, "error": "No data provided"}), 400
        rid = save_request(data)
        if rid:
            return jsonify({"success": True, "id": rid})
        return jsonify({"success": False, "error": "Failed to save"}), 500
    except Exception as e:
        logger.exception("save_request failed")
        return jsonify({"success": False, "error": str(e)}), 500

@app.route('/delete_saved_request', methods=['POST'])
def delete_saved_request_endpoint():
    try:
        data = request.get_json(silent=True) or {}
        rid = data.get('request_id')
        if not rid:
            return jsonify({"success": False, "error": "Request ID not provided"}), 400
        ok = delete_saved_request(rid)
        if ok:
            return jsonify({"success": True})
        return jsonify({"success": False, "error": "Failed to delete"}), 500
    except Exception as e:
        logger.exception("delete_saved_request failed")
        return jsonify({"success": False, "error": str(e)}), 500

@app.route('/get_token', methods=['POST'])
def get_token():
    try:
        data = request.get_json(silent=True) or {}
        auth_method = data.get('auth_method', 'certificate')
        scope_type = data.get('scope', 'graph')
        tenant_key = data.get('tenant', DEFAULT_TENANT)
        force_refresh = data.get('force_refresh', False)
        if tenant_key not in TENANTS:
            return jsonify({"error": "Invalid tenant: " + tenant_key}), 400
        tenant_config = TENANTS[tenant_key]
        cache_key = "%s_%s_%s" % (tenant_key, auth_method, scope_type)
        if not force_refresh and cache_key in TOKEN_CACHE:
            td = TOKEN_CACHE[cache_key]
            if time.time() < td['expires_at']:
                return jsonify({"token": td['token']})
        scope = tenant_config['scopes'][scope_type]
        if auth_method == 'certificate':
            token = get_token_with_certificate(scope, tenant_config)
        else:
            token = get_token_with_secret(scope, tenant_config)
        if token:
            TOKEN_CACHE[cache_key] = {'token': token, 'expires_at': time.time() + 3300}
            return jsonify({"token": token})
        return jsonify({"error": "Failed to obtain token"}), 500
    except Exception as e:
        logger.exception("get_token failed")
        return jsonify({"error": str(e)}), 500

@app.route('/call_graph', methods=['POST'])
def handle_call_graph():
    try:
        data = request.get_json(silent=True) or {}
        api_url = data.get('url')
        if not api_url:
            return jsonify({"error": "URL not provided"}), 400
        method = data.get('method', 'GET')
        auth_method = data.get('auth_method', 'certificate')
        scope_type = data.get('scope', 'graph')
        tenant_key = data.get('tenant', DEFAULT_TENANT)
        custom_headers = data.get('headers', {}) or {}
        body = data.get('body')
        if tenant_key not in TENANTS:
            return jsonify({"error": "Invalid tenant: " + tenant_key}), 400
        tenant_config = TENANTS[tenant_key]
        cache_key = "%s_%s_%s" % (tenant_key, auth_method, scope_type)
        access_token = None
        if cache_key in TOKEN_CACHE:
            td = TOKEN_CACHE[cache_key]
            if time.time() < td['expires_at']:
                access_token = td['token']
        if not access_token:
            scope = tenant_config['scopes'][scope_type]
            if auth_method == 'certificate':
                access_token = get_token_with_certificate(scope, tenant_config)
            else:
                access_token = get_token_with_secret(scope, tenant_config)
            if access_token:
                TOKEN_CACHE[cache_key] = {'token': access_token, 'expires_at': time.time() + 3300}
        if not access_token:
            return jsonify({"error": "Failed to obtain access token"}), 500
        headers = {"Authorization": "Bearer " + access_token, "Content-Type": "application/json"}
        headers.update(custom_headers)
        try:
            if method == 'GET':
                response = requests.get(api_url, headers=headers, timeout=60)
            elif method == 'POST':
                response = requests.post(api_url, headers=headers, json=body, timeout=60)
            elif method == 'PUT':
                response = requests.put(api_url, headers=headers, json=body, timeout=60)
            elif method == 'PATCH':
                response = requests.patch(api_url, headers=headers, json=body, timeout=60)
            elif method == 'DELETE':
                response = requests.delete(api_url, headers=headers, timeout=60)
            else:
                return jsonify({"error": "Unsupported method: " + method}), 400
        except requests.exceptions.RequestException as e:
            return jsonify({"error": "Request failed: " + str(e)}), 500

        content_type = response.headers.get('content-type', '')
        raw_response = response.text
        try:
            response_data = response.json()
            formatted_response = json.dumps(response_data, indent=2, ensure_ascii=False)
        except ValueError:
            if is_xml_content(content_type, raw_response):
                response_data = {"content_type": "XML", "raw": raw_response}
                formatted_response = format_xml_response(raw_response)
            else:
                response_data = {"content_type": content_type or "text/plain", "raw": raw_response}
                formatted_response = raw_response

        if response.status_code < 400:
            try:
                save_history(api_url)
            except Exception as e:
                logger.error("history save failed: %s", e)

        return jsonify({
            "status_code": response.status_code,
            "response": response_data,
            "formatted_response": formatted_response,
            "raw_response": raw_response,
            "content_type": content_type,
            "auth_method": auth_method,
            "scope": scope_type,
            "tenant": tenant_key,
            "token": access_token,
            "method": method
        })
    except Exception as e:
        logger.exception("call_graph failed")
        return jsonify({"error": str(e), "token": None}), 500

# ---------------------------------------------------------------------------
# Token helpers
# ---------------------------------------------------------------------------
def get_token_with_certificate(scope, tenant_config):
    try:
        if not os.path.exists(tenant_config['certificate_path']) or not os.path.exists(tenant_config['private_key_path']):
            logger.error("Certificate/key file missing for tenant")
            return None
        with open(tenant_config['certificate_path'], "rb") as cert_file:
            certificate = load_pem_x509_certificate(cert_file.read(), default_backend())
        with open(tenant_config['private_key_path'], "rb") as key_file:
            private_key = load_pem_private_key(key_file.read(), password=None, backend=default_backend())
        now = int(time.time())
        jwt_header = {
            "alg": "RS256",
            "typ": "JWT",
            "x5t": base64.urlsafe_b64encode(certificate.fingerprint(hashes.SHA1())).decode().rstrip('=')
        }
        jwt_payload = {
            "aud": "https://login.microsoftonline.com/%s/oauth2/v2.0/token" % tenant_config['tenant_id'],
            "exp": now + 300,
            "iss": tenant_config['app_id'],
            "jti": str(uuid.uuid4()),
            "nbf": now,
            "sub": tenant_config['app_id']
        }
        encoded_header = base64.urlsafe_b64encode(json.dumps(jwt_header).encode()).decode().rstrip('=')
        encoded_payload = base64.urlsafe_b64encode(json.dumps(jwt_payload).encode()).decode().rstrip('=')
        jwt_unsigned = encoded_header + "." + encoded_payload
        signature = private_key.sign(jwt_unsigned.encode(), padding.PKCS1v15(), hashes.SHA256())
        encoded_signature = base64.urlsafe_b64encode(signature).decode().rstrip('=')
        jwt = jwt_unsigned + "." + encoded_signature
        token_response = requests.post(
            "https://login.microsoftonline.com/%s/oauth2/v2.0/token" % tenant_config['tenant_id'],
            data={
                "client_id": tenant_config['app_id'],
                "client_assertion": jwt,
                "client_assertion_type": "urn:ietf:params:oauth:client-assertion-type:jwt-bearer",
                "scope": scope,
                "grant_type": "client_credentials"
            },
            timeout=60
        )
        if token_response.status_code == 200:
            return token_response.json()["access_token"]
        logger.error("Cert token request failed: %s", token_response.text)
        return None
    except Exception as e:
        logger.exception("Certificate auth failed")
        return None

def get_token_with_secret(scope, tenant_config):
    try:
        token_url = "https://login.microsoftonline.com/%s/oauth2/v2.0/token" % tenant_config['tenant_id']
        token_data = {
            "client_id": tenant_config['app_id'],
            "client_secret": tenant_config['client_secret'],
            "scope": scope,
            "grant_type": "client_credentials"
        }
        token_response = requests.post(token_url, data=token_data, timeout=60)
        if token_response.status_code == 200:
            return token_response.json()["access_token"]
        logger.error("Secret token request failed: %s", token_response.text)
        return None
    except Exception as e:
        logger.exception("Secret auth failed")
        return None

def format_xml_response(xml_string):
    try:
        dom = xml.dom.minidom.parseString(xml_string)
        return dom.toprettyxml(indent="  ")
    except Exception:
        return xml_string

def is_xml_content(content_type, response_text):
    if content_type and ('xml' in content_type.lower()):
        return True
    stripped = response_text.strip()
    if stripped.startswith('<?xml') or stripped.startswith('<'):
        return True
    return False

if __name__ == '__main__':
    print("Starting Graph API Explorer on http://0.0.0.0:5001")
    app.run(host='0.0.0.0', port=5001, debug=True)
